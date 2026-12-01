import { Component, OnInit, signal } from '@angular/core';
import { RouterOutlet } from '@angular/router';
import { MsalService } from '@azure/msal-angular';
import { HttpClient, HttpHeaders } from '@angular/common/http';

@Component({
  selector: 'app-root',
  imports: [RouterOutlet],
  templateUrl: './app.html',
  styleUrl: './app.css'
})
export class App implements OnInit {
  protected readonly title = signal('myEcommapp');
  private readonly apiScope = 'api://ba55993a-c451-4cf5-93a0-41c23edb094b/access_as_user';

  constructor(private authService: MsalService, private http: HttpClient) {}

  ngOnInit(): void {
    this.authService.instance.initialize()
      .then(() => this.authService.instance.handleRedirectPromise())
      .then(() => {
        const accounts = this.authService.instance.getAllAccounts();
        if (accounts.length > 0) {
          this.authService.instance.setActiveAccount(accounts[0]);
          console.log('Active account successfully set:', accounts[0].username);
        }
      })
      .catch((error) => {
        console.error('Initialization or redirect error:', error);
      });
  }

  checkToken(): void {
    let account = this.authService.instance.getActiveAccount();

    if (!account) {
      const allAccounts = this.authService.instance.getAllAccounts();
      if (allAccounts.length > 0) {
        account = allAccounts[0];
        this.authService.instance.setActiveAccount(account);
      }
    }

    if (!account) {
      console.log('No session found. Redirecting to Microsoft login...');
      this.authService.loginRedirect({ scopes: [this.apiScope] });
      return;
    }

    this.authService.acquireTokenSilent({
      scopes: [this.apiScope],
      account
    }).subscribe({
      next: (response) => {
        console.log('Token acquired successfully:', response.accessToken);

        const headers = new HttpHeaders({
          Authorization: `Bearer ${response.accessToken}`
        });

        this.http.get('https://my-ecommerce-app-gkgvexcbcfbnavhf.centralindia-01.azurewebsites.net/api/product', { headers }).subscribe({
          next: (res) => console.log('API Response:', res),
          error: (err) => console.error('API Error:', err)
        });
      },
      error: (err) => {
        console.warn('Silent token acquisition failed, redirecting...', err);
        this.authService.acquireTokenRedirect({ scopes: [this.apiScope] });
      }
    });
      
  }
}