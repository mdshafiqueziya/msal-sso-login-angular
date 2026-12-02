# Angular MSAL SSO for a .NET API

A standalone Angular single-page application (SPA) that signs users in with Microsoft Entra ID and requests a delegated access token for a protected .NET API. It uses MSAL Browser, keeps the token out of view, and provides a button to copy it for development and API testing.

## What the app does

- Signs in and out using popup-based Microsoft Entra authentication.
- Requests only the configured custom API scope; it does not request Microsoft Graph permissions.
- Acquires the API access token silently when possible and uses a popup if user interaction is required.
- Shows the signed-in account and provides a **Copy access token** button after token acquisition.
- Clears the in-memory token when signing out. MSAL stores authentication cache data in `sessionStorage`.
- Automatically signs out after 10 minutes without browser activity while signed in.

The app does not include a .NET API implementation or call an API endpoint itself. The copied token can be sent to your API as a bearer token.

## Prerequisites

- Node.js 20.19 or later and npm.
- A Microsoft Entra tenant.
- An Entra app registration for the Angular SPA, and an API app registration that exposes a delegated scope. The registrations can be combined, but separate registrations are generally easier to configure and secure.
- A .NET API configured to accept access tokens issued for that API.

## Microsoft Entra app registration

### Register the SPA

1. In the [Microsoft Entra admin center](https://entra.microsoft.com/), go to **App registrations** and create or select the SPA registration.
2. Under **Authentication**, add a **Single-page application** platform with redirect URI `http://localhost:4200`.
3. Use this SPA registration's **Application (client) ID** as `msal.clientId` in the Angular environment configuration.

### Expose a delegated API scope

1. Create or select the app registration representing the .NET API.
2. Under **Expose an API**, set or confirm the API's **Application ID URI**. Use the URI configured for your own API:

   ```text
   api://<API-application-client-id>
   ```

3. Add a delegated scope for your API. Configure Angular with its full scope value:

   ```text
   <API-application-id-uri>/<scope-name>
   ```

4. Configure the API to authorize the SPA as a client if your tenant/API setup requires it, and grant consent as required by your organization.
5. Set the API registration's expected audience and delegated scope in the .NET API. The API registration's ID/URI is not necessarily the same as the SPA's client ID.

If you use one registration for both SPA and API, configure both the SPA redirect URI and the exposed API scope on that registration. In either setup, ensure the full scope in Angular matches the API's actual Application ID URI and exposed scope exactly.

## Configure the Angular app

Edit [`src/environments/environment.ts`](./src/environments/environment.ts):

```typescript
export const environment = {
  msal: {
    clientId: '<SPA-application-client-id>',
    authority: 'https://login.microsoftonline.com/<tenant-id>',
    customApiScope: '<API-application-id-uri>/<scope-name>',
  },
};
```

- `clientId`: the SPA application's client ID.
- `authority`: the tenant-specific Microsoft Entra authority.
- `customApiScope`: the API's full delegated scope (Application ID URI plus scope name).
- `inactivityTimeoutMs`: idle duration before automatic sign-out; the default is 10 minutes.

[`src/app/auth/auth-config.ts`](./src/app/auth/auth-config.ts) passes those environment values to MSAL and uses the configured API scope for token requests. The redirect and post-logout redirect URIs default to `window.location.origin`.

Angular environment values are compiled into JavaScript delivered to the browser. Client ID, authority, and scope are public identifiers, not secrets. Never put a client secret, certificate, or other credential in this file or any browser code. Use separate environment files and Angular build file replacements if you need different public settings for different deployments.

## Install and run

From the project directory:

```bash
npm install
npm start
```

Open `http://localhost:4200`, choose **Sign in with Microsoft**, and complete the popup sign-in. If the token is acquired successfully, choose **Copy access token**. Clipboard access requires a secure context; `localhost` and HTTPS are supported.

Other useful commands:

```bash
npm test -- --watch=false
npm run build
```

## SonarCloud analysis

The [SonarCloud GitHub Actions workflow](./.github/workflows/sonar.yml) runs on pushes and pull requests. It installs dependencies, builds the Angular app, runs unit tests, and then scans the source. The scan configuration is in [`sonar-project.properties`](./sonar-project.properties).

To enable analysis for this repository:

1. Create/import the project in SonarCloud and create a SonarCloud token.
2. Add the token as a repository **Actions secret** named `SONAR_TOKEN`.
3. Add repository **Actions variables** named `SONAR_PROJECT_KEY` and `SONAR_ORGANIZATION` with the values shown in SonarCloud's project configuration.

The workflow uses SonarCloud at `https://sonarcloud.io`. Do not put the token in the workflow, source code, or repository variables.

## Use the token with a .NET API

The Angular service exposes `getCustomApiAccessToken()` for application code. It returns an access token for the configured custom API scope:

```typescript
const accessToken = await this.msalAuth.getCustomApiAccessToken();
const response = await fetch('https://localhost:5001/api/values', {
  headers: {
    Authorization: `Bearer ${accessToken}`,
  },
});

if (!response.ok) {
  throw new Error(`API request failed (${response.status}).`);
}
```

The example endpoint is illustrative; replace it with your API URL and endpoint. Configure CORS on the API to allow the Angular origin. Use HTTPS for deployed applications.

## Validate tokens in .NET

Token signature validation belongs in the API, not Angular. For ASP.NET Core, `Microsoft.Identity.Web` configures JWT bearer authentication using the API's tenant and audience. It reads OpenID Connect metadata and Microsoft's public signing keys (JWKS), selects the key matching the token's `kid`, and can refresh signing keys as Microsoft rotates them. Do not hard-code or pin a signing key, and do not use the SPA client ID as the API audience unless the API registration is intentionally the same application.

Install the `Microsoft.Identity.Web` package in the API project, then configure authentication and scope authorization:

```csharp
using Microsoft.Identity.Web;

builder.Services
    .AddAuthentication()
    .AddMicrosoftIdentityWebApi(
        builder.Configuration.GetSection("AzureAd"));

builder.Services.AddAuthorization(options =>
{
    options.AddPolicy("ApiScope", policy =>
        policy.RequireScope("<scope-name>"));
});
```

Example API configuration (`ClientId` here is the **API** app registration's client ID):

```json
{
  "AzureAd": {
    "Instance": "https://login.microsoftonline.com/",
    "TenantId": "<tenant-id>",
    "ClientId": "<API-application-client-id>"
  }
}
```

Add authentication and authorization middleware in the API pipeline, before mapping protected endpoints:

```csharp
app.UseAuthentication();
app.UseAuthorization();

app.MapGet("/api/values", () => Results.Ok(new[] { "value" }))
    .RequireAuthorization("ApiScope");
```

The authority discovery document is:

```text
https://login.microsoftonline.com/<tenant-id>/v2.0/.well-known/openid-configuration
```

The middleware uses the metadata's `jwks_uri` to obtain Entra's public signing keys. The API must also validate the token's issuer and audience and require the appropriate delegated scope. For a v2 access token, verify that `aud` identifies the API and `scp` includes the scope configured for your API.

## Troubleshooting

- **Redirect URI mismatch:** the Entra SPA redirect URI must exactly match the origin being used, including scheme, host, port, and path.
- **Scope or consent error:** confirm that the API exposes the delegated scope with the exact Application ID URI and scope name used by `customApiScope`, and that consent/authorized-client settings are correct.
- **API returns 401 or signature validation fails:** send the **access token** for the API, not an ID token. Check that the API uses the correct tenant and API audience, and standard Entra metadata/JWKS-based JWT bearer validation. Ensure the API can reach Microsoft's metadata endpoints and that the server clock is correct.
- **API returns 403:** token authentication may have succeeded, but the API may not authorize the required delegated scope or user.
- **Copy button fails:** clipboard access generally requires `localhost` or HTTPS and a user-triggered browser action. The app shows clipboard errors in the UI.
- **Inspecting tokens:** decoding JWT claims alone does not verify a signature. Avoid pasting live bearer tokens into online tools. If troubleshooting claims, use a trusted local tool and never share the encoded token or signature.

Treat access tokens like passwords. Anyone who obtains a token may use it against the API until it expires or is otherwise rejected. Copy it only when needed, do not log it or commit it, and sign out/clear copied values after testing.
