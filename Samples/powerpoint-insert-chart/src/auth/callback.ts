import { broadcastResponseToMainFrame } from "@azure/msal-browser/redirect-bridge";

void broadcastResponseToMainFrame().catch((error: unknown) => {
  console.error("Unable to complete the sign-in callback.", error);
  const status = document.getElementById("status");
  if (status) {
    status.textContent = "Sign-in could not be completed. Close this window and retry in the task pane.";
  }
});
