
import { PublicClientApplication } from "@azure/msal-browser";

// Microsoft Entra application configuration
const msalConfig = {
    auth: {
        clientId: "YOUR_CLIENT_ID",
        authority: "https://login.microsoftonline.com/YOUR_TENANT_ID",
        redirectUri: window.location.origin
    },
    cache: {
        cacheLocation: "sessionStorage"
    }
};

// Create authentication instance
const msalInstance = new PublicClientApplication(msalConfig);

// Initialise Microsoft authentication
export async function initialiseAuth() {
    await msalInstance.initialize();

    const response = await msalInstance.handleRedirectPromise();

    if (response?.account) {
        msalInstance.setActiveAccount(response.account);
    }

    const accounts = msalInstance.getAllAccounts();

    if (!msalInstance.getActiveAccount() && accounts.length > 0) {
        msalInstance.setActiveAccount(accounts[0]);
    }

    return msalInstance.getActiveAccount();
}

// Sign in
export async function login() {
    await msalInstance.loginRedirect({
        scopes: ["openid", "profile", "email"]
    });
}

// Get current signed-in user
export function getCurrentUser() {
    return msalInstance.getActiveAccount();
}

// Sign out
export async function logout() {
    await msalInstance.logoutRedirect({
        account: msalInstance.getActiveAccount()
    });
}

// Get Microsoft access token when needed
export async function getAccessToken() {
    const account = msalInstance.getActiveAccount();

    if (!account) {
        throw new Error("User is not signed in.");
    }

    try {
        const response = await msalInstance.acquireTokenSilent({
            scopes: ["User.Read"],
            account
        });

        return response.accessToken;

    } catch (error) {
        if (error instanceof Error) {
            await msalInstance.acquireTokenRedirect({
                scopes: ["User.Read"],
                account
            });
        }

        throw error;
    }
}
