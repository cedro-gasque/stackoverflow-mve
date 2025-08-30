const msal = require("@azure/msal-browser");

// fill these yourself
const CLIENT_ID = '{client_id}'
const AUTHORITY = '{authority}'

const msalConfig = {
    auth: {
        clientId: CLIENT_ID,
        authority: AUTHORITY,
        redirectUri: '/',
        postLogoutRedirectUri: '/'
    },
    cache: {
        cacheLocation: 'localStorage'
    },
};

const loginRequest = {
    scopes: [`${CLIENT_ID}/.default`],
};

const instance = new msal.PublicClientApplication(msalConfig);

function setup() {
    const accounts = instance.getAllAccounts();
    if (accounts.length > 0) {
        instance.setActiveAccount(accounts[0]);
        callAPI();
    } else {
        instance.loginRedirect(loginRequest)
    }
}

async function callAPI() {
    const response = await instance.acquireTokenSilent({
        ...loginRequest
    }).catch(async (e) => {
        if (e instanceof msal.InteractionRequiredAuthError) {
            await instance.acquireTokenRedirect(loginRequest);
        } else throw e;
    });

    const headers = new Headers()
    const bearer = `Bearer ${response.accessToken}`
    headers.append("Authorization", bearer)

    const options = {
        method: "GET",
        headers: headers
    }

    return fetch('api/test', options)
        .then(async response => response.json())
        .catch(error => {
            console.log(error);
            throw error;
        });
}

instance.initialize().then(() => instance.handleRedirectPromise()).then(setup);