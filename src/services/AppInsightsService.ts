import { ApplicationInsights, SeverityLevel } from '@microsoft/applicationinsights-web';

/**
 * Singleton service for Azure Application Insights telemetry logging.
 * Provides centralized methods for tracking errors, warnings, information, events, and page views.
 * 
 * @example
 * ```typescript
 * const logger = AppInsightsService.getInstance();
 * logger.logInformation('Application started', { version: '1.0.0' });
 * logger.logError(new Error('Something went wrong'), { userId: '123' });
 * ```
 */
export class AppInsightsService {
  private static instance: AppInsightsService;
  private appInsights: ApplicationInsights | null = null;
  private isInitialized: boolean = false;

  /**
   * Private constructor to enforce singleton pattern.
   * Initializes Application Insights with the provided connection string.
   */
  private constructor() {
    try {
      // Initialize Application Insights
      this.appInsights = new ApplicationInsights({
        config: {
          connectionString: 'InstrumentationKey=5866e4aa-fc82-41b1-b975-72aaaa5aef36;IngestionEndpoint=https://eastus-8.in.applicationinsights.azure.com/;LiveEndpoint=https://eastus.livediagnostics.monitor.azure.com/;ApplicationId=7515ebbc-3452-4d05-9e37-d3d41821d616',
          enableAutoRouteTracking: true, // Automatically track route changes
          disableFetchTracking: false, // Track fetch requests
          enableCorsCorrelation: true, // Enable CORS correlation
          enableRequestHeaderTracking: true,
          enableResponseHeaderTracking: true,
        }
      });

      this.appInsights.loadAppInsights();
      this.isInitialized = true;

      console.log('Application Insights initialized successfully');
    } catch (error) {
      console.error('Failed to initialize Application Insights:', error);
      this.isInitialized = false;
    }
  }

  /**
   * Gets the singleton instance of AppInsightsService.
   * Creates the instance if it doesn't exist.
   * 
   * @returns The singleton instance of AppInsightsService
   */
  public static getInstance(): AppInsightsService {
    if (!AppInsightsService.instance) {
      AppInsightsService.instance = new AppInsightsService();
    }
    return AppInsightsService.instance;
  }

  /**
   * Logs an error to Application Insights.
   * 
   * @param error - The error object to log
   * @param properties - Optional custom properties to include with the error
   * 
   * @example
   * ```typescript
   * try {
   *   // Some code that might throw
   * } catch (error) {
   *   logger.logError(error, { component: 'UserService', action: 'fetchUser' });
   * }
   * ```
   */
  public logError(error: Error, properties?: { [key: string]: any }): void {
    if (!this.isInitialized || !this.appInsights) {
      console.error('Application Insights not initialized. Error:', error, properties);
      return;
    }

    try {
      this.appInsights.trackException({
        exception: error,
        severityLevel: SeverityLevel.Error,
        properties: properties
      });

      console.error('Error logged to Application Insights:', error.message, properties);
    } catch (loggingError) {
      console.error('Failed to log error to Application Insights:', loggingError);
    }
  }

  /**
   * Logs a warning message to Application Insights.
   * 
   * @param message - The warning message to log
   * @param properties - Optional custom properties to include with the warning
   * 
   * @example
   * ```typescript
   * logger.logWarning('User session about to expire', { userId: '123', timeRemaining: 60 });
   * ```
   */
  public logWarning(message: string, properties?: { [key: string]: any }): void {
    if (!this.isInitialized || !this.appInsights) {
      console.warn('Application Insights not initialized. Warning:', message, properties);
      return;
    }

    try {
      this.appInsights.trackTrace({
        message: message,
        severityLevel: SeverityLevel.Warning,
        properties: properties
      });

      console.warn('Warning logged to Application Insights:', message, properties);
    } catch (loggingError) {
      console.error('Failed to log warning to Application Insights:', loggingError);
    }
  }

  /**
   * Logs an informational message to Application Insights.
   * 
   * @param message - The informational message to log
   * @param properties - Optional custom properties to include with the message
   * 
   * @example
   * ```typescript
   * logger.logInformation('User logged in successfully', { userId: '123', loginMethod: 'SSO' });
   * ```
   */
  public logInformation(message: string, properties?: { [key: string]: any }): void {
    if (!this.isInitialized || !this.appInsights) {
      console.info('Application Insights not initialized. Info:', message, properties);
      return;
    }

    try {
      this.appInsights.trackTrace({
        message: message,
        severityLevel: SeverityLevel.Information,
        properties: properties
      });

      console.info('Information logged to Application Insights:', message, properties);
    } catch (loggingError) {
      console.error('Failed to log information to Application Insights:', loggingError);
    }
  }

  /**
   * Tracks a custom event in Application Insights.
   * 
   * @param eventName - The name of the event to track
   * @param properties - Optional custom properties to include with the event
   * @param measurements - Optional numeric measurements to include with the event
   * 
   * @example
   * ```typescript
   * logger.trackEvent('ButtonClicked', { buttonId: 'submitBtn', page: 'checkout' }, { clickCount: 1 });
   * ```
   */
  public trackEvent(eventName: string, properties?: { [key: string]: any }, measurements?: { [key: string]: number }): void {
    if (!this.isInitialized || !this.appInsights) {
      console.log('Application Insights not initialized. Event:', eventName, properties, measurements);
      return;
    }

    try {
      this.appInsights.trackEvent({
        name: eventName,
        properties: properties,
        measurements: measurements
      });

      console.log('Event tracked in Application Insights:', eventName, properties, measurements);
    } catch (loggingError) {
      console.error('Failed to track event in Application Insights:', loggingError);
    }
  }

  /**
   * Tracks a page view in Application Insights.
   * 
   * @param pageName - The name of the page being viewed
   * @param url - Optional URL of the page
   * @param properties - Optional custom properties to include with the page view
   * 
   * @example
   * ```typescript
   * logger.trackPageView('Dashboard', window.location.href, { userId: '123' });
   * ```
   */
  public trackPageView(pageName: string, url?: string, properties?: { [key: string]: any }): void {
    if (!this.isInitialized || !this.appInsights) {
      console.log('Application Insights not initialized. Page view:', pageName, url, properties);
      return;
    }

    try {
      this.appInsights.trackPageView({
        name: pageName,
        uri: url,
        properties: properties
      });

      console.log('Page view tracked in Application Insights:', pageName, url, properties);
    } catch (loggingError) {
      console.error('Failed to track page view in Application Insights:', loggingError);
    }
  }

  /**
   * Manually flush all pending telemetry to Application Insights.
   * Useful before page unload or when you need to ensure data is sent immediately.
   * 
   * @example
   * ```typescript
   * logger.flush();
   * ```
   */
  public flush(): void {
    if (!this.isInitialized || !this.appInsights) {
      console.warn('Application Insights not initialized. Cannot flush.');
      return;
    }

    try {
      void this.appInsights.flush();
      console.log('Application Insights telemetry flushed');
    } catch (error) {
      console.error('Failed to flush Application Insights telemetry:', error);
    }
  }

  /**
   * Sets the authenticated user context for telemetry.
   * 
   * @param userId - The user ID to associate with telemetry
   * @param accountId - Optional account ID
   * 
   * @example
   * ```typescript
   * logger.setAuthenticatedUserContext('user@example.com', 'account123');
   * ```
   */
  public setAuthenticatedUserContext(userId: string, accountId?: string): void {
    if (!this.isInitialized || !this.appInsights) {
      console.warn('Application Insights not initialized. Cannot set user context.');
      return;
    }

    try {
      this.appInsights.setAuthenticatedUserContext(userId, accountId);
      console.log('User context set in Application Insights:', userId, accountId);
    } catch (error) {
      console.error('Failed to set user context in Application Insights:', error);
    }
  }
}
