import { ApplicationConfig, APP_INITIALIZER, importProvidersFrom } from '@angular/core';
import { provideRouter } from '@angular/router';
import { HTTP_INTERCEPTORS, provideHttpClient, withInterceptorsFromDi } from '@angular/common/http';
import { IPublicClientApplication, PublicClientApplication, InteractionType } from '@azure/msal-browser';
import { MsalGuard, MsalInterceptor, MsalModule, MsalService } from '@azure/msal-angular';

export function MSALInstanceFactory(): IPublicClientApplication {
  return new PublicClientApplication({
    auth: {
      clientId: '925a9220-0082-4efe-a548-3af935fc9bfe', // Your Angular App's Client ID
      authority: 'https://login.microsoftonline.com/6bbe8edb-da12-46e4-98d8-382ea7c92442',
      redirectUri: 'https://gentle-pebble-0220b2f00.3.azurestaticapps.net'
    },
    cache: {
      cacheLocation: 'sessionStorage'
    }
  });
}

// 1. ADD THIS INITIALIZER FACTORY FUNCTION
export function MSALInitializerFactory(authService: MsalService) {
  return () => authService.instance.initialize().then(() => {
    return authService.instance.handleRedirectPromise();
  }).then(() => {
    const accounts = authService.instance.getAllAccounts();
    if (accounts.length > 0) {
      authService.instance.setActiveAccount(accounts[0]);
    }
  });
}

export const appConfig: ApplicationConfig = {
  providers: [
    provideHttpClient(withInterceptorsFromDi()),
    importProvidersFrom(
      MsalModule.forRoot(MSALInstanceFactory(), {
        interactionType: InteractionType.Redirect,
        authRequest: {
          scopes: ['api://ba55993a-c451-4cf5-93a0-41c23edb094b/access_as_user']
        }
      }, {
        interactionType: InteractionType.Redirect,
        protectedResourceMap: new Map([
          ['https://my-ecommerce-app-gkgvexcbcfbnavhf.centralindia-01.azurewebsites.net/api/', ['api://ba55993a-c451-4cf5-93a0-41c23edb094b/access_as_user']]
        ])
      })
    ),
    // 2. ADD THIS PROVIDER TO BLOCK APP STARTUP UNTIL MSAL IS READY
    {
      provide: APP_INITIALIZER,
      useFactory: MSALInitializerFactory,
      deps: [MsalService],
      multi: true
    },
    {
      provide: HTTP_INTERCEPTORS,
      useClass: MsalInterceptor,
      multi: true
    },
    MsalGuard
  ]
};