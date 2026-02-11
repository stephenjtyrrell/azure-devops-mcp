// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { WebApi } from "azure-devops-node-api";
import { apiVersion, extractOrganizationFromServerUrl, isHostedAzureDevOpsUrl, normalizeServerUrl, toAuthorizationHeader } from "../utils.js";
import { IdentityBase } from "azure-devops-node-api/interfaces/IdentitiesInterfaces.js";

interface IdentitiesResponse {
  value: IdentityBase[];
}

async function getCurrentUserDetails(tokenProvider: () => Promise<string>, connectionProvider: () => Promise<WebApi>, userAgentProvider: () => string) {
  const connection = await connectionProvider();
  const url = `${normalizeServerUrl(connection.serverUrl)}/_apis/connectionData`;
  const tokenOrHeader = await tokenProvider();
  const response = await fetch(url, {
    method: "GET",
    headers: {
      "Authorization": toAuthorizationHeader(tokenOrHeader),
      "Content-Type": "application/json",
      "User-Agent": userAgentProvider(),
    },
  });
  const data = await response.json();
  if (!response.ok) {
    throw new Error(`Error fetching user details: ${data.message}`);
  }
  return data;
}

/**
 * Searches for identities using Azure DevOps Identity API
 */
async function searchIdentities(identity: string, tokenProvider: () => Promise<string>, connectionProvider: () => Promise<WebApi>, userAgentProvider: () => string): Promise<IdentitiesResponse> {
  const tokenOrHeader = await tokenProvider();
  const connection = await connectionProvider();
  const normalizedServerUrl = normalizeServerUrl(connection.serverUrl);
  const isHosted = isHostedAzureDevOpsUrl(normalizedServerUrl);

  let baseUrl: string;
  if (isHosted) {
    const orgName = extractOrganizationFromServerUrl(normalizedServerUrl);
    if (!orgName) {
      throw new Error(`Could not determine Azure DevOps organization from URL: ${normalizedServerUrl}`);
    }
    baseUrl = `https://vssps.dev.azure.com/${orgName}/_apis/identities`;
  } else {
    // Azure DevOps Server (on-prem) can expose identities API on the server URL.
    baseUrl = `${normalizedServerUrl}/_apis/identities`;
  }

  const params = new URLSearchParams({
    "api-version": apiVersion,
    "searchFilter": "General",
    "filterValue": identity,
  });

  const response = await fetch(`${baseUrl}?${params}`, {
    headers: {
      "Authorization": toAuthorizationHeader(tokenOrHeader),
      "Content-Type": "application/json",
      "User-Agent": userAgentProvider(),
    },
  });

  if (!response.ok) {
    const errorText = await response.text();
    if (!isHosted && response.status === 404) {
      throw new Error("Identity lookup endpoint is not available on this Azure DevOps Server instance. Provide identity IDs directly.");
    }
    throw new Error(`HTTP ${response.status}: ${errorText}`);
  }

  return await response.json();
}

function isGuid(value: string): boolean {
  return /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(value);
}

/**
 * Gets the user ID from email or unique name using Azure DevOps Identity API
 */
async function getUserIdFromEmail(userEmail: string, tokenProvider: () => Promise<string>, connectionProvider: () => Promise<WebApi>, userAgentProvider: () => string): Promise<string> {
  if (isGuid(userEmail)) {
    return userEmail;
  }

  const identities = await searchIdentities(userEmail, tokenProvider, connectionProvider, userAgentProvider);

  if (!identities || identities.value?.length === 0) {
    throw new Error(`No user found with email/unique name: ${userEmail}`);
  }

  const firstIdentity = identities.value[0];
  if (!firstIdentity.id) {
    throw new Error(`No ID found for user with email/unique name: ${userEmail}`);
  }

  return firstIdentity.id;
}

export { getCurrentUserDetails, getUserIdFromEmail, searchIdentities };
