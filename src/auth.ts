// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { AzureCliCredential, ChainedTokenCredential, DefaultAzureCredential, TokenCredential } from "@azure/identity";
import { AccountInfo, AuthenticationResult, PublicClientApplication } from "@azure/msal-node";
import { getBasicHandler, getBearerHandler, getPersonalAccessTokenHandler } from "azure-devops-node-api";
import open from "open";
import { logger } from "./logger.js";

const scopes = ["499b84ac-1321-427f-aa17-267ca6975798/.default"];
const JWT_REGEX = /^[A-Za-z0-9-_]+\.[A-Za-z0-9-_]+\.[A-Za-z0-9-_]+$/;

interface Authenticator {
  getAuthorizationHeader: () => Promise<string>;
  getWebApiAuthHandler: () => Promise<unknown>;
}

class OAuthAuthenticator {
  static clientId = "0d50963b-7bb9-4fe7-94c7-a99af00b5136";
  static defaultAuthority = "https://login.microsoftonline.com/common";
  static zeroTenantId = "00000000-0000-0000-0000-000000000000";

  private accountId: AccountInfo | null;
  private publicClientApp: PublicClientApplication;

  constructor(tenantId?: string) {
    this.accountId = null;

    let authority = OAuthAuthenticator.defaultAuthority;
    if (tenantId && tenantId !== OAuthAuthenticator.zeroTenantId) {
      authority = `https://login.microsoftonline.com/${tenantId}`;
      logger.debug(`OAuthAuthenticator: Using tenant-specific authority for tenantId='${tenantId}'`);
    } else {
      logger.debug("OAuthAuthenticator: Using default common authority");
    }

    this.publicClientApp = new PublicClientApplication({
      auth: {
        clientId: OAuthAuthenticator.clientId,
        authority,
      },
    });
    logger.debug(`OAuthAuthenticator: Initialized with clientId='${OAuthAuthenticator.clientId}'`);
  }

  public async getToken(): Promise<string> {
    let authResult: AuthenticationResult | null = null;
    if (this.accountId) {
      logger.debug("OAuthAuthenticator: Attempting silent token acquisition for cached account");
      try {
        authResult = await this.publicClientApp.acquireTokenSilent({
          scopes,
          account: this.accountId,
        });
        logger.debug("OAuthAuthenticator: Successfully acquired token silently");
      } catch (error) {
        logger.debug(`OAuthAuthenticator: Silent token acquisition failed: ${error instanceof Error ? error.message : String(error)}`);
        authResult = null;
      }
    } else {
      logger.debug("OAuthAuthenticator: No cached account available, interactive auth required");
    }

    if (!authResult) {
      logger.debug("OAuthAuthenticator: Starting interactive token acquisition");
      authResult = await this.publicClientApp.acquireTokenInteractive({
        scopes,
        openBrowser: async (url) => {
          logger.debug("OAuthAuthenticator: Opening browser for authentication");
          open(url);
        },
      });
      this.accountId = authResult.account;
      logger.debug("OAuthAuthenticator: Successfully acquired token interactively, account cached");
    }

    if (!authResult.accessToken) {
      logger.error("OAuthAuthenticator: Authentication result contains no access token");
      throw new Error("Failed to obtain Azure DevOps OAuth token.");
    }
    logger.debug("OAuthAuthenticator: Token obtained successfully");
    return authResult.accessToken;
  }
}

function readRequiredEnvVar(name: string, description: string): string {
  const value = process.env[name];
  if (!value || value.trim().length === 0) {
    throw new Error(`Environment variable '${name}' is not set or empty. ${description}`);
  }
  return value.trim();
}

function toBasicHeader(username: string, password: string): string {
  const encoded = Buffer.from(`${username}:${password}`, "utf8").toString("base64");
  return `Basic ${encoded}`;
}

function parseBasicHeader(headerValue: string): { username: string; password: string } {
  const encoded = headerValue.slice("Basic ".length).trim();
  const decoded = Buffer.from(encoded, "base64").toString("utf8");
  const separatorIndex = decoded.indexOf(":");
  if (separatorIndex < 0) {
    throw new Error("Invalid Basic authorization value in ADO_MCP_AUTH_TOKEN. Expected base64(username:password).");
  }
  return {
    username: decoded.slice(0, separatorIndex),
    password: decoded.slice(separatorIndex + 1),
  };
}

function buildPatAuthenticator(): Authenticator {
  const pat = readRequiredEnvVar("ADO_MCP_AUTH_TOKEN", "Set it to a Personal Access Token (PAT).");
  return {
    getAuthorizationHeader: async () => toBasicHeader("", pat),
    getWebApiAuthHandler: async () => getPersonalAccessTokenHandler(pat),
  };
}

function buildBasicAuthenticator(): Authenticator {
  const username = readRequiredEnvVar("ADO_MCP_USERNAME", "Set it to the Azure DevOps Server username.");
  const password = readRequiredEnvVar("ADO_MCP_PASSWORD", "Set it to the Azure DevOps Server password.");
  return {
    getAuthorizationHeader: async () => toBasicHeader(username, password),
    getWebApiAuthHandler: async () => getBasicHandler(username, password),
  };
}

function buildBearerAuthenticator(getToken: () => Promise<string>): Authenticator {
  return {
    getAuthorizationHeader: async () => {
      const token = await getToken();
      return `Bearer ${token}`;
    },
    getWebApiAuthHandler: async () => {
      const token = await getToken();
      return getBearerHandler(token);
    },
  };
}

function buildEnvVarAuthenticator(): Authenticator {
  const token = readRequiredEnvVar("ADO_MCP_AUTH_TOKEN", "Set it to an Azure DevOps access token, PAT, or a full Authorization header value.");

  if (token.toLowerCase().startsWith("bearer ")) {
    const bearerToken = token.slice("Bearer ".length).trim();
    return buildBearerAuthenticator(async () => bearerToken);
  }

  if (token.toLowerCase().startsWith("basic ")) {
    const basicHeader = `Basic ${token.slice("Basic ".length).trim()}`;
    const { username, password } = parseBasicHeader(basicHeader);
    return {
      getAuthorizationHeader: async () => basicHeader,
      getWebApiAuthHandler: async () => {
        if (username.length === 0) {
          return getPersonalAccessTokenHandler(password);
        }
        return getBasicHandler(username, password);
      },
    };
  }

  if (JWT_REGEX.test(token)) {
    return buildBearerAuthenticator(async () => token);
  }

  // Backward/forward compatible default for on-prem and PAT usage.
  return buildPatAuthenticator();
}

function buildAzureCredentialAuthenticator(type: "azcli" | "env", tenantId?: string): Authenticator {
  if (type !== "env") {
    logger.debug(`${type}: Setting AZURE_TOKEN_CREDENTIALS to 'dev' for development credential chain`);
    process.env.AZURE_TOKEN_CREDENTIALS = "dev";
  }

  let credential: TokenCredential = new DefaultAzureCredential(); // CodeQL [SM05138] resolved by explicitly setting AZURE_TOKEN_CREDENTIALS
  if (tenantId) {
    const azureCliCredential = new AzureCliCredential({ tenantId });
    credential = new ChainedTokenCredential(azureCliCredential, credential);
  }

  return buildBearerAuthenticator(async () => {
    const result = await credential.getToken(scopes);
    if (!result) {
      logger.error(`${type}: Failed to obtain token - credential.getToken returned null/undefined`);
      throw new Error("Failed to obtain Azure DevOps token. Ensure you have Azure CLI logged in or use a different authentication type.");
    }
    logger.debug(`${type}: Successfully obtained Azure DevOps token`);
    return result.token;
  });
}

function createAuthenticator(type: string, tenantId?: string): Authenticator {
  logger.debug(`Creating authenticator of type '${type}' with tenantId='${tenantId ?? "undefined"}'`);

  switch (type) {
    case "pat":
      logger.debug("Authenticator: Using PAT authentication via ADO_MCP_AUTH_TOKEN");
      return buildPatAuthenticator();
    case "basic":
      logger.debug("Authenticator: Using basic authentication via ADO_MCP_USERNAME/ADO_MCP_PASSWORD");
      return buildBasicAuthenticator();
    case "envvar":
      logger.debug("Authenticator: Using environment variable authentication via ADO_MCP_AUTH_TOKEN");
      return buildEnvVarAuthenticator();
    case "azcli":
      return buildAzureCredentialAuthenticator("azcli", tenantId);
    case "env":
      return buildAzureCredentialAuthenticator("env", tenantId);
    case "interactive":
    default: {
      logger.debug("Authenticator: Using OAuth interactive authentication");
      const authenticator = new OAuthAuthenticator(tenantId);
      return buildBearerAuthenticator(async () => authenticator.getToken());
    }
  }
}

export { createAuthenticator, type Authenticator };
