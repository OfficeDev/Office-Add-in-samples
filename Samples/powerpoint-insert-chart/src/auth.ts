// Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
/* global window, console */

import {
  BrowserAuthError,
  createNestablePublicClientApplication,
  InteractionRequiredAuthError,
  LogLevel,
  type AccountInfo,
  type AuthenticationResult,
  type IPublicClientApplication,
} from "@azure/msal-browser";
import { authConfiguration, scopes } from "./auth-settings.ts";
import { getDialogToken } from "./dialog-auth.ts";
import { clientId } from "./config.ts";

let client: IPublicClientApplication;
let account: AccountInfo | null = null;
let dialogToken: { accessToken: string; expiresAt: number } | undefined;
let pendingToken: Promise<string> | undefined;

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
    ...authConfiguration,
    system: {
      loggerOptions: {
        logLevel: LogLevel.Verbose,
        piiLoggingEnabled: false,
        loggerCallback: (level, message, containsPii) => {
          if (containsPii) {
            return;
          }
          switch (level) {
            case LogLevel.Error:
              console.error(`[MSAL] ${message}`);
              break;
            case LogLevel.Warning:
              console.warn(`[MSAL] ${message}`);
              break;
            case LogLevel.Info:
              console.info(`[MSAL] ${message}`);
              break;
            default:
              console.debug(`[MSAL] ${message}`);
          }
        },
      },
    },
  });
  account = null;
  dialogToken = undefined;
}

export function getAccessToken(): Promise<string> {
  if (!pendingToken) {
    pendingToken = acquireToken().finally(() => {
      pendingToken = undefined;
    });
  }
  return pendingToken;
}

async function acquireToken(): Promise<string> {
  if (!client) {
    throw new Error("Authentication has not been initialized.");
  }
  if (dialogToken) {
    if (dialogToken.expiresAt <= Date.now() + 60000) {
      dialogToken = await getDialogToken();
    }
    return dialogToken.accessToken;
  }
  const loginHint =
    !account && Office.context.platform === Office.PlatformType.OfficeOnline
      ? (await Office.auth.getAuthContext()).userPrincipalName
      : undefined;
  const request = {
    scopes,
    loginHint: loginHint || undefined,
    account: account || undefined,
  };
  let result: AuthenticationResult;
  try {
    result = account
      ? await client.acquireTokenSilent({ ...request, account })
      : await client.ssoSilent(request);
  } catch (error) {
    if (!(error instanceof InteractionRequiredAuthError)) {
      throw error;
    }
    try {
      result = await client.acquireTokenPopup(request);
    } catch (popupError) {
      if (!(popupError instanceof BrowserAuthError) || popupError.errorCode !== "popup_window_error") {
        throw popupError;
      }
      console.warn("The sign-in popup could not open. Continuing with the Office dialog.");
      dialogToken = await getDialogToken();
      return dialogToken.accessToken;
    }
  }
  account = result.account;
  return result.accessToken;
}
