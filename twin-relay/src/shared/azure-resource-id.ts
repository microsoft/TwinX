// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

export const UAMI_RESOURCE_TYPE = 'Microsoft.ManagedIdentity/userAssignedIdentities';
export const BOT_RESOURCE_TYPE = 'Microsoft.BotService/botServices';
export const SITE_RESOURCE_TYPE = 'Microsoft.Web/sites';

export function parseAzureResourceId(id: string, type: string, subscriptionId?: string) {
  const match = /^\/subscriptions\/([a-z0-9-]+)\/resourceGroups\/([a-z0-9_.()-]+)\/providers\/([a-z0-9.]+\/[a-z0-9]+)\/([a-z0-9_.()-]+)$/i.exec(id);
  if (!match || match[3].toLowerCase() !== type.toLowerCase() ||
      (subscriptionId && match[1].toLowerCase() !== subscriptionId.toLowerCase())) {
    throw new Error(`Invalid ${type} resource ID or subscription`);
  }
  return {
    subscriptionId: match[1], resourceGroup: match[2], name: match[4],
    resourceGroupId: `/subscriptions/${match[1]}/resourceGroups/${match[2]}`,
  };
}

export function azureResourceId(subscriptionId: string, resourceGroup: string, type: string, name: string): string {
  const id = `/subscriptions/${subscriptionId}/resourceGroups/${resourceGroup}/providers/${type}/${name}`;
  parseAzureResourceId(id, type, subscriptionId);
  return id;
}
