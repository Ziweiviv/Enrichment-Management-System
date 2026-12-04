
const msalConfig = {
    auth: {
        clientId: "YOUR_CLIENT_ID",
        authority: "https://login.microsoftonline.com/YOUR_TENANT_ID",
        redirectUri: window.location.origin +
            window.location.pathname.replace(/[^/]*$/, "")
    },
    cache: {
        cacheLocation: "sessionStorage"
    }
};

// Initialise Microsoft authentication
const msalInstance = new msal.PublicClientApplication(msalConfig);

// Handle login and existing sessions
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

// Sign in with Microsoft
export async function login() {
    await msalInstance.loginRedirect({
        scopes: ["openid", "profile", "email"]
    });
}

// Get signed-in user
export function getCurrentUser() {
    return msalInstance.getActiveAccount();
}

// Sign out
export async function logout() {
    await msalInstance.logoutRedirect({
        account: msalInstance.getActiveAccount()
    });
}

// Get Microsoft Graph access token
export async function getAccessToken() {
    const account = msalInstance.getActiveAccount();

    if (!account) {
        throw new Error("User is not signed in.");
    }

    const response = await msalInstance.acquireTokenSilent({
        scopes: ["User.Read"],
        account
    });

    return response.accessToken;
}
