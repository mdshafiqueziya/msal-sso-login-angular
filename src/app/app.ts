import { Component, computed, inject, signal } from '@angular/core';
import { MsalAuthService } from './auth/msal-auth.service';

@Component({
  selector: 'app-root',
  styleUrl: './app.css',
  templateUrl: './app.html',
})
export class App {
  private readonly auth = inject(MsalAuthService);
  protected readonly account = this.auth.account;
  protected readonly customApiAuthorized = this.auth.customApiAuthorized;
  protected readonly inactivityLogoutError = this.auth.inactivityLogoutError;
  protected readonly isSignedIn = computed(() => this.account() !== null);
  protected readonly accessToken = signal<string | null>(null);
  protected readonly busy = signal(false);
  protected readonly error = signal<string | null>(null);
  protected readonly copied = signal(false);

  protected async signIn(): Promise<void> {
    await this.runAction(async () => {
      this.accessToken.set(await this.auth.signIn());
    });
  }

  protected async authorizeCustomApi(): Promise<void> {
    await this.runAction(async () => {
      this.accessToken.set(await this.auth.getCustomApiAccessToken());
    });
  }

  protected async copyAccessToken(): Promise<void> {
    const token = this.accessToken();
    if (!token) {
      return;
    }

    await this.runAction(async () => {
      await navigator.clipboard.writeText(token);
      this.copied.set(true);
    });
  }

  protected async signOut(): Promise<void> {
    await this.runAction(async () => {
      await this.auth.signOut();
      this.accessToken.set(null);
      this.copied.set(false);
    });
  }

  private async runAction(action: () => Promise<void>): Promise<void> {
    this.busy.set(true);
    this.error.set(null);
    this.copied.set(false);

    try {
      await action();
    } catch (error: unknown) {
      this.error.set(
        error instanceof Error ? error.message : 'Authentication request failed.',
      );
    } finally {
      this.busy.set(false);
    }
  }
}
