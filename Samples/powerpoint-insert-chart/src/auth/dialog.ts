import {
  createStandardPublicClientApplication,
  InteractionRequiredAuthError,
  type AuthenticationResult,
} from "@azure/msal-browser";
import { authConfiguration, scopes } from "../auth-settings.ts";

async function sendResult(result: AuthenticationResult): Promise<void> {
  if (!result.expiresOn) {
    throw new Error("Microsoft sign-in did not return a token expiry.");
  }
  await Office.onReady();
  Office.context.ui.messageParent(
    JSON.stringify({ accessToken: result.accessToken, expiresAt: result.expiresOn.getTime() }),
    { targetOrigin: window.location.origin }
  );
}

async function signIn(): Promise<void> {
  const client = await createStandardPublicClientApplication(authConfiguration);
  const result = await client.handleRedirectPromise();
  if (result) {
    client.setActiveAccount(result.account);
    await sendResult(result);
    return;
  }
  const accounts = client.getAllAccounts();
  const account = client.getActiveAccount() || (accounts.length === 1 ? accounts[0] : undefined);
  if (account) {
    try {
      await sendResult(await client.acquireTokenSilent({ scopes, account }));
      return;
    } catch (error) {
      if (!(error instanceof InteractionRequiredAuthError)) {
        throw error;
      }
    }
  }
  await client.acquireTokenRedirect({ scopes, prompt: "select_account" });
}

void signIn().catch(async (error: unknown) => {
  console.error(error);
  const message = error instanceof Error ? error.message : String(error);
  const alert = document.getElementById("error");
  if (alert) {
    alert.textContent = message;
    alert.hidden = false;
  }
  await Office.onReady();
  Office.context.ui.messageParent(JSON.stringify({ error: message }), { targetOrigin: window.location.origin });
});
