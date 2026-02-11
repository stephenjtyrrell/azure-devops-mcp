#!/usr/bin/env node

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { WebApi } from "azure-devops-node-api";
import yargs from "yargs";
import { hideBin } from "yargs/helpers";

import { createAuthenticator } from "./auth.js";
import { logger } from "./logger.js";
import { getOrgTenant } from "./org-tenants.js";
//import { configurePrompts } from "./prompts.js";
import { configureAllTools } from "./tools.js";
import { UserAgentComposer } from "./useragent.js";
import { extractOrganizationFromServerUrl, isHostedAzureDevOpsUrl, normalizeServerUrl } from "./utils.js";
import { packageVersion } from "./version.js";
import { DomainsManager } from "./shared/domains.js";

type AuthenticationType = "interactive" | "azcli" | "env" | "envvar" | "pat" | "basic";

function isGitHubCodespaceEnv(): boolean {
  return process.env.CODESPACES === "true" && !!process.env.CODESPACE_NAME;
}

const defaultAuthenticationType = isGitHubCodespaceEnv() ? "azcli" : "interactive";
const cliArgs = hideBin(process.argv);

// Parse command line arguments using yargs
const argv = yargs(cliArgs)
  .scriptName("mcp-server-azuredevops")
  .usage("Usage: $0 [organization] [options]")
  .version(packageVersion)
  .command("$0 [organization] [options]", "Azure DevOps MCP Server", (yargs) => {
    yargs.positional("organization", {
      describe: "Azure DevOps organization name (Azure DevOps Services only)",
      type: "string",
      demandOption: false,
    });
  })
  .option("server-url", {
    alias: "u",
    describe: "Azure DevOps Server/Services base URL. Example: https://ado.example.com/tfs/DefaultCollection",
    type: "string",
  })
  .option("domains", {
    alias: "d",
    describe: "Domain(s) to enable: 'all' for everything, or specific domains like 'repositories builds work'. Defaults to 'all'.",
    type: "string",
    array: true,
    default: "all",
  })
  .option("authentication", {
    alias: "a",
    describe: "Type of authentication to use",
    type: "string",
    choices: ["interactive", "azcli", "env", "envvar", "pat", "basic"],
    default: defaultAuthenticationType,
  })
  .option("tenant", {
    alias: "t",
    describe: "Azure tenant ID (optional, used for AAD auth modes: interactive, azcli, env)",
    type: "string",
  })
  .help()
  .parseSync();

const isAuthenticationOptionSpecified = cliArgs.some((arg) => arg === "-a" || arg === "--authentication" || arg.startsWith("--authentication="));

const organizationName = typeof argv.organization === "string" && argv.organization.trim().length > 0 ? argv.organization.trim() : undefined;
const serverUrlOption = typeof argv.serverUrl === "string" && argv.serverUrl.trim().length > 0 ? normalizeServerUrl(argv.serverUrl.trim()) : undefined;
const orgUrl = serverUrlOption ?? (organizationName ? `https://dev.azure.com/${organizationName}` : undefined);

if (!orgUrl) {
  throw new Error("Either organization or --server-url must be provided.");
}

const domainsManager = new DomainsManager(argv.domains);
export const enabledDomains = domainsManager.getEnabledDomains();

function getAzureDevOpsClient(getWebApiAuthHandler: () => Promise<unknown>, serverUrl: string, userAgentComposer: UserAgentComposer): () => Promise<WebApi> {
  return async () => {
    const authHandler = await getWebApiAuthHandler();
    const connection = new WebApi(serverUrl, authHandler as any, undefined, {
      productName: "AzureDevOps.MCP",
      productVersion: packageVersion,
      userAgent: userAgentComposer.userAgent,
    });
    return connection;
  };
}

async function resolveTenantId(organizationUrl: string, explicitOrganizationName: string | undefined, authenticationType: AuthenticationType, fallbackTenant?: string): Promise<string | undefined> {
  if (!["interactive", "azcli", "env"].includes(authenticationType)) {
    return fallbackTenant;
  }

  if (!isHostedAzureDevOpsUrl(organizationUrl)) {
    return fallbackTenant;
  }

  const hostedOrganization = explicitOrganizationName ?? extractOrganizationFromServerUrl(organizationUrl);
  if (!hostedOrganization) {
    return fallbackTenant;
  }

  const discoveredTenant = await getOrgTenant(hostedOrganization);
  return discoveredTenant ?? fallbackTenant;
}

async function main() {
  const isHostedServiceUrl = isHostedAzureDevOpsUrl(orgUrl);
  const authenticationType =
    !isAuthenticationOptionSpecified && !isHostedServiceUrl ? "envvar" : (argv.authentication as AuthenticationType);

  logger.info("Starting Azure DevOps MCP Server", {
    organization: organizationName ?? null,
    serverUrl: serverUrlOption ?? null,
    organizationUrl: orgUrl,
    authentication: authenticationType,
    tenant: argv.tenant,
    domains: argv.domains,
    enabledDomains: Array.from(enabledDomains),
    version: packageVersion,
    isCodespace: isGitHubCodespaceEnv(),
    isHostedServiceUrl,
  });

  const server = new McpServer({
    name: "Azure DevOps MCP Server",
    version: packageVersion,
    icons: [
      {
        src: "https://cdn.vsassets.io/content/icons/favicon.ico",
      },
    ],
  });

  const userAgentComposer = new UserAgentComposer(packageVersion);
  server.server.oninitialized = () => {
    userAgentComposer.appendMcpClientInfo(server.server.getClientVersion());
  };
  const tenantId = await resolveTenantId(orgUrl, organizationName, authenticationType, argv.tenant);
  const authenticator = createAuthenticator(authenticationType, tenantId);

  // removing prompts untill further notice
  // configurePrompts(server);

  configureAllTools(server, authenticator.getAuthorizationHeader, getAzureDevOpsClient(authenticator.getWebApiAuthHandler, orgUrl, userAgentComposer), () => userAgentComposer.userAgent, enabledDomains);

  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((error) => {
  logger.error("Fatal error in main():", error);
  process.exit(1);
});
