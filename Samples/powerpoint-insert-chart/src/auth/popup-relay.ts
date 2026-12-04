import { runPopupRelay } from "@azure/msal-browser/popup-relay";

const button = document.getElementById("continue");
if (!(button instanceof HTMLButtonElement)) {
  throw new Error("The sign-in relay Continue button is missing.");
}

button.addEventListener("click", () => {
  button.disabled = true;
  try {
    runPopupRelay({
      protocolVersion: 2,
      allowedAuthorityOrigins: ["https://login.microsoftonline.com"],
    });
  } catch (error) {
    console.error("Unable to complete relayed sign-in.", error);
    const status = document.getElementById("status");
    if (status) {
      status.textContent = "Sign-in could not be completed. Close this window and retry in the task pane.";
    }
  }
});
