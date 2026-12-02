import { Injectable, signal } from '@angular/core';
import {
  AccountInfo,
  AuthenticationResult,
  InteractionRequiredAuthError,
  PublicClientApplication,
} from '@azure/msal-browser';
import { fromEvent, merge, Subscription } from 'rxjs';
import { customApiScopes, msalConfig } from './auth-config';
import { environment } from '../../environments/environment';

@Injectable({ providedIn: 'root' })
export class MsalAuthService {
  private readonly msal = new PublicClientApplication(msalConfig);
  readonly account = signal<AccountInfo | null>(null);
  readonly customApiAuthorized = signal(false);
  readonly inactivityLogoutError = signal<string | null>(null);
  private activitySubscription: Subscription | null = null;
  private inactivityTimer: ReturnType<typeof setTimeout> | null = null;

  async initialize(): Promise<void> {
    await this.msal.initialize();
    this.startActivityTracking();
    const result = await this.msal.handleRedirectPromise();
    const account =
      result?.account ??
      this.msal.getActiveAccount() ??
      this.msal.getAllAccounts()[0] ??
      null;

    if (account) {
      this.msal.setActiveAccount(account);
      this.account.set(account);
      this.resetInactivityTimer();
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
    this.stopInactivityTimer();
    try {
      await this.msal.logoutPopup({
        account: this.account() ?? undefined,
        postLogoutRedirectUri: window.location.origin,
      });
      this.account.set(null);
      this.customApiAuthorized.set(false);
    } catch (error: unknown) {
      this.resetInactivityTimer();
      throw error;
    }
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
    this.resetInactivityTimer();
  }

  private startActivityTracking(): void {
    if (this.activitySubscription) {
      return;
    }

    this.activitySubscription = merge(
      fromEvent(document, 'pointerdown'),
      fromEvent(document, 'pointermove'),
      fromEvent(document, 'keydown'),
      fromEvent(document, 'wheel'),
      fromEvent(document, 'touchstart'),
    ).subscribe(() => this.resetInactivityTimer());
  }

  private resetInactivityTimer(): void {
    if (!this.account()) {
      return;
    }

    this.inactivityLogoutError.set(null);
    this.scheduleInactivityTimer();
  }

  private scheduleInactivityTimer(): void {
    if (this.inactivityTimer !== null) {
      clearTimeout(this.inactivityTimer);
    }
    this.inactivityTimer = setTimeout(
      () => void this.logoutAfterInactivity(),
      environment.msal.inactivityTimeoutMs,
    );
  }

  private async logoutAfterInactivity(): Promise<void> {
    this.inactivityTimer = null;
    const account = this.account();

    if (!account) {
      return;
    }

    try {
      await this.msal.logoutRedirect({
        account,
        postLogoutRedirectUri: window.location.origin,
      });
      this.account.set(null);
      this.customApiAuthorized.set(false);
    } catch (error: unknown) {
      this.inactivityLogoutError.set(
        error instanceof Error ? error.message : 'Automatic sign-out failed.',
      );
      this.scheduleInactivityTimer();
    }
  }

  private stopInactivityTimer(): void {
    if (this.inactivityTimer !== null) {
      clearTimeout(this.inactivityTimer);
      this.inactivityTimer = null;
    }
  }
}
