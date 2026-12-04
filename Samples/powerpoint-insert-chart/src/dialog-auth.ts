export interface DialogToken {
  accessToken: string;
  expiresAt: number;
}

export function getDialogToken(): Promise<DialogToken> {
  return new Promise((resolve, reject) => {
    Office.context.ui.displayDialogAsync(
      `${window.location.origin}/dialog.html`,
      { height: 60, width: 30, displayInIframe: false },
      (result) => {
        if (result.status !== Office.AsyncResultStatus.Succeeded) {
          reject(new Error(`Unable to open sign-in dialog: ${result.error.message}`));
          return;
        }
        const dialog = result.value;
        dialog.addEventHandler(Office.EventType.DialogEventReceived, (event: { error: number }) => {
          dialog.close();
          reject(new Error(event.error === 12006 ? "Sign-in dialog closed." : `Sign-in dialog failed (${event.error}).`));
        });
        dialog.addEventHandler(
          Office.EventType.DialogMessageReceived,
          (event: { message: string; origin?: string }) => {
            try {
              if (event.origin !== window.location.origin) {
                throw new Error("Rejected sign-in response from an unexpected origin.");
              }
              const message: unknown = JSON.parse(event.message);
              if (typeof message !== "object" || message === null) {
                throw new Error("Invalid sign-in dialog response.");
              }
              if ("error" in message && typeof message.error === "string") {
                throw new Error(`Sign-in failed: ${message.error}`);
              }
              if (
                !("accessToken" in message) || typeof message.accessToken !== "string" || !message.accessToken ||
                !("expiresAt" in message) || typeof message.expiresAt !== "number" ||
                !Number.isFinite(message.expiresAt) || message.expiresAt <= Date.now() + 60000
              ) {
                throw new Error("Sign-in dialog returned an invalid or expiring token.");
              }
              dialog.close();
              resolve({ accessToken: message.accessToken, expiresAt: message.expiresAt });
            } catch (error) {
              dialog.close();
              reject(error);
            }
          }
        );
      }
    );
  });
}
