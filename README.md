# spfx-insights

## Summary

Short summary on functionality and used technologies.

[picture of the solution in action, if possible]

## Used SharePoint Framework Version

![version](https://img.shields.io/badge/version-1.22.1-green.svg)

## Applies to

- [SharePoint Framework](https://aka.ms/spfx)
- [Microsoft 365 tenant](https://docs.microsoft.com/sharepoint/dev/spfx/set-up-your-developer-tenant)

> Get your own free development tenant by subscribing to [Microsoft 365 developer program](http://aka.ms/o365devprogram)

## Prerequisites

> Any special pre-requisites?

## Solution

| Solution    | Author(s)                                               |
| ----------- | ------------------------------------------------------- |
| folder name | Author details (name, company, twitter alias with link) |

## Version history

| Version | Date             | Comments        |
| ------- | ---------------- | --------------- |
| 1.1     | March 10, 2021   | Update comment  |
| 1.0     | January 29, 2021 | Initial release |

## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**

---

## Minimal Path to Awesome

- Clone this repository
- Ensure that you are at the solution folder
- in the command-line run:
  - `npm install -g @rushstack/heft`
  - `npm install`
  - `heft start`

> Include any additional steps as needed.

Other build commands can be listed using `heft --help`.

## Features

This SPFx solution demonstrates the integration of Azure Application Insights for comprehensive telemetry and logging capabilities.

### Azure Application Insights Integration

This project includes a **singleton-based Application Insights service** that provides centralized logging and telemetry tracking throughout the application.

**Key Features:**
- **Singleton Pattern**: Ensures only one Application Insights instance exists across the entire application
- **Error Logging**: Track and log errors with custom properties and context
- **Warning Logging**: Log warning messages with severity levels
- **Information Logging**: Track informational messages and application flow
- **Custom Event Tracking**: Monitor user interactions and custom business events
- **Page View Tracking**: Automatically track page views with custom properties
- **User Context**: Associate telemetry with authenticated users

### Usage Examples

The `SpfxInsightsWebPart.ts` file demonstrates all logging capabilities:

```typescript
import { AppInsightsService } from '../../services/AppInsightsService';

// Get singleton instance
const logger = AppInsightsService.getInstance();

// Log information
logger.logInformation('User action completed', { 
  userId: '123', 
  action: 'submit' 
});

// Log warning
logger.logWarning('API response slow', { 
  endpoint: '/api/data', 
  responseTime: 5000 
});

// Log error
try {
  // Your code
} catch (error) {
  logger.logError(error as Error, { 
    component: 'DataService',
    context: 'fetchData' 
  });
}

// Track custom event
logger.trackEvent('ButtonClicked', { 
  buttonId: 'submit' 
}, { 
  clickCount: 1 
});

// Track page view
logger.trackPageView('Dashboard', window.location.href);

// Set user context
logger.setAuthenticatedUserContext('user@example.com', 'account123');
```

### Viewing Telemetry in Azure Portal

1. Navigate to [Azure Portal](https://portal.azure.com)
2. Go to your Application Insights resource (ID: `7515ebbc-3452-4d05-9e37-d3d41821d616`)
3. Use the following features to view telemetry:
   - **Logs**: Query telemetry data using KQL
   - **Transaction Search**: Search for specific events, traces, and exceptions
   - **Failures**: View all logged errors and exceptions
   - **Performance**: Monitor page views and custom events
   - **Live Metrics**: Real-time telemetry stream

**Note**: Telemetry data may take 1-5 minutes to appear in the Azure Portal after being logged.

> Share your web part with others through Microsoft 365 Patterns and Practices program to get visibility and exposure. More details on the community, open-source projects and other activities from http://aka.ms/m365pnp.

> Share your web part with others through Microsoft 365 Patterns and Practices program to get visibility and exposure. More details on the community, open-source projects and other activities from http://aka.ms/m365pnp.

## References

- [Getting started with SharePoint Framework](https://docs.microsoft.com/sharepoint/dev/spfx/set-up-your-developer-tenant)
- [Building for Microsoft teams](https://docs.microsoft.com/sharepoint/dev/spfx/build-for-teams-overview)
- [Use Microsoft Graph in your solution](https://docs.microsoft.com/sharepoint/dev/spfx/web-parts/get-started/using-microsoft-graph-apis)
- [Publish SharePoint Framework applications to the Marketplace](https://docs.microsoft.com/sharepoint/dev/spfx/publish-to-marketplace-overview)
- [Microsoft 365 Patterns and Practices](https://aka.ms/m365pnp) - Guidance, tooling, samples and open-source controls for your Microsoft 365 development
- [Heft Documentation](https://heft.rushstack.io/)