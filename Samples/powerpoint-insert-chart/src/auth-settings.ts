import { type Configuration } from "@azure/msal-browser";
import { clientId } from "./config.ts";

export const scopes = ["Files.ReadWrite"];
export const authConfiguration: Configuration = {
  auth: {
    clientId,
    authority: "https://login.microsoftonline.com/organizations",
    redirectUri: `${window.location.origin}/auth.html`,
    popupRelayUri: `${window.location.origin}/popup-relay.html`,
    popupRelayProtocolVersion: 2,
  },
  cache: { cacheLocation: "localStorage" },
};
