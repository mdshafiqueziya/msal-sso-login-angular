import { Injectable, signal } from '@angular/core';
import {
  AccountInfo,
  AuthenticationResult,
  InteractionRequiredAuthError,
  PublicClientApplication,
} from '@azure/msal-browser';
import { customApiScopes, msalConfig } from './auth-config';

@Injectable({ providedIn: 'root' })
export class MsalAuthService {
  private readonly msal = new PublicClientApplication(msalConfig);
  readonly account = signal<AccountInfo | null>(null);
  readonly customApiAuthorized = signal(false);

  async initialize(): Promise<void> {
    await this.msal.initialize();
    const result = await this.msal.handleRedirectPromise();
    const account =
      result?.account ??
      this.msal.getActiveAccount() ??
      this.msal.getAllAccounts()[0] ??
      null;

    if (account) {
      this.msal.setActiveAccount(account);
      this.account.set(account);
    }
  }

  async signIn(): Promise<string> {
    const result = await this.msal.loginPopup({ scopes: customApiScopes });
    this.setAccount(result);
    return this.getCustomApiAccessToken();
  }

  async getCustomApiAccessToken(): Promise<string> {
    const account = this.account();

    if (!account) {
      throw new Error('Sign in before requesting a custom API access token.');
    }

    const result = await this.acquireToken(account);
    this.customApiAuthorized.set(true);
    return result.accessToken;
  }

  async signOut(): Promise<void> {
    await this.msal.logoutPopup({
      account: this.account() ?? undefined,
      postLogoutRedirectUri: window.location.origin,
    });
    this.account.set(null);
    this.customApiAuthorized.set(false);
  }

  private async acquireToken(account: AccountInfo): Promise<AuthenticationResult> {
    try {
      return await this.msal.acquireTokenSilent({ account, scopes: customApiScopes });
    } catch (error: unknown) {
      if (!(error instanceof InteractionRequiredAuthError)) {
        throw error;
      }

      return this.msal.acquireTokenPopup({ account, scopes: customApiScopes });
    }
  }

  private setAccount(result: AuthenticationResult): void {
    if (!result.account) {
      throw new Error('Microsoft sign-in completed without returning an account.');
    }

    this.msal.setActiveAccount(result.account);
    this.account.set(result.account);
  }
}
