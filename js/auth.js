
const msalConfig = {
    auth: {
        clientId: "2840a731-76ee-40c7-8922-12deaaa72c39",
        authority: "https://login.microsoftonline.com/dc781727-710e-4855-bc4c-690266a1b551",
        redirectUri: window.location.origin +
            window.location.pathname.replace(/[^/]*$/, "")
    },
    cache: {
        cacheLocation: "sessionStorage"
    }
};

const msalInstance = new msal.PublicClientApplication(msalConfig);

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

// Sign in with Microsoft
export async function login() {
    await msalInstance.loginRedirect({
        scopes: ["openid", "profile", "email", "User.Read", "Files.Read"]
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
        scopes: ["Files.Read"],
        account
    });

    return response.accessToken;
}
