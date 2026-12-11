import { PublicClientApplication } from "@azure/msal-browser";

// Read application details from environment variables.
const clientId = import.meta.env.VITE_ENTRA_CLIENT_ID;
const tenantId = import.meta.env.VITE_ENTRA_TENANT_ID;
const apiClientId = import.meta.env.VITE_ENTRA_API_CLIENT_ID;

// Microsoft Entra ID configuration.
export const msalConfig = {
  auth: {
    clientId,
    authority: `https://login.microsoftonline.com/${tenantId}`,
    redirectUri: window.location.origin,
  },

  cache: {
    cacheLocation: "sessionStorage",
    storeAuthStateInCookie: false,
  },
};

// Request an access token for our ASP.NET Core API.
export const apiRequest = {
  scopes: [
    `api://${import.meta.env.VITE_ENTRA_API_CLIENT_ID}/access_as_user`,
  ],
};

// Permissions requested during login.
export const loginRequest = {
  scopes: [
    "openid",
    "profile",
    "email",
    `api://${apiClientId}/access_as_user`,
  ],
};

// Create the MSAL application instance.
export const msalInstance = new PublicClientApplication(msalConfig);
