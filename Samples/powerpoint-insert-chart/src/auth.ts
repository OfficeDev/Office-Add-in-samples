// Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
/* global window */

import {
  createNestablePublicClientApplication,
  InteractionRequiredAuthError,
  type IPublicClientApplication,
} from "@azure/msal-browser";
import { clientId } from "./config.ts";

let client: IPublicClientApplication;

export async function initializeAuth(): Promise<void> {
  if (!Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")) {
    throw new Error(
      "This sample requires a PowerPoint client that supports nested app authentication."
    );
  }
  if (!/^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(clientId)) {
    throw new Error(
      "Set your Microsoft Entra application client ID in src/config.ts, then rebuild the sample."
    );
  }
  client = await createNestablePublicClientApplication({
    auth: {
      clientId,
      authority: "https://login.microsoftonline.com/organizations",
      redirectUri: `${window.location.origin}/taskpane.html`,
    },
    cache: { cacheLocation: "memoryStorage" },
  });
}

export async function getAccessToken(): Promise<string> {
  if (!client) {
    throw new Error("Authentication has not been initialized.");
  }
  const loginHint =
    Office.context.platform === Office.PlatformType.OfficeOnline
      ? (await Office.auth.getAuthContext()).userPrincipalName
      : undefined;
  const request = {
    scopes: ["Files.ReadWrite"],
    loginHint: loginHint || undefined,
  };
  try {
    return (await client.ssoSilent(request)).accessToken;
  } catch (error) {
    if (!(error instanceof InteractionRequiredAuthError)) {
      throw error;
    }
    return (await client.acquireTokenPopup(request)).accessToken;
  }
}
