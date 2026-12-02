export const environment = {
  msal: {
    clientId: '<YOUR_CLIENT_ID>',
    authority: 'https://login.microsoftonline.com/<YOUR_TENANT_ID>',
    customApiScope:
      'api://<YOUR_CUSTOM_API_CLIENT_ID>/<YOUR_CUSTOM_API_SCOPE_NAME>',
    inactivityTimeoutMs: 10 * 60 * 1000,
  },
};
