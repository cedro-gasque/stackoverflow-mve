import json
from msal import ConfidentialClientApplication
import os
import azure.functions as func

app = func.FunctionApp(http_auth_level=func.AuthLevel.ANONYMOUS)

authority = os.getenv("APPSETTING_MSAL_AUTHORITY")
client_id = os.getenv("APPSETTING_MSAL_CLIENT_ID")

msal_credential = {
    "private_key": os.getenv("APPSETTING_MSAL_PRIVATE_KEY"),
    "thumbprint": os.getenv("APPSETTING_MSAL_THUMBPRINT")
}

msal_app = ConfidentialClientApplication(
    client_id, authority=authority,
    client_credential=msal_credential
    )

@app.route("test", methods=[func.HttpMethod.GET], auth_level=func.AuthLevel.ANONYMOUS)
def leads(req: func.HttpRequest) -> func.HttpResponse:

    authorization: str = req.headers.get("Authorization") # type: ignore
    ua = authorization.removeprefix("Bearer ")
    scopes = ["https://sql.azuresynapse-dogfood.net/user_impersonation"]

    result = msal_app.acquire_token_on_behalf_of(ua, scopes)
    if "access_token" not in result:
        body = {
            "result": result
        }
        return func.HttpResponse(json.dumps(body), status_code=500)
    else:
        return func.HttpResponse("{'result': 'success'}", status_code=200)