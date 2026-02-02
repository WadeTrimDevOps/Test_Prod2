import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'SpfxInsightsWebPartStrings';
import SpfxInsights from './components/SpfxInsights';
import { ISpfxInsightsProps } from './components/ISpfxInsightsProps';
import { AppInsightsService } from '../../services/AppInsightsService';

export interface ISpfxInsightsWebPartProps {
  description: string;
}

export default class SpfxInsightsWebPart extends BaseClientSideWebPart<ISpfxInsightsWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  public render(): void {
    const element: React.ReactElement<ISpfxInsightsProps> = React.createElement(
      SpfxInsights,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    return this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
      
      // Initialize Application Insights logger
      const logger = AppInsightsService.getInstance();
      
      // Example 1: Log informational message with custom properties
      logger.logInformation('SpfxInsights WebPart initialized successfully', {
        webPartId: this.context.instanceId,
        pageUrl: window.location.href,
        userDisplayName: this.context.pageContext.user.displayName,
        userEmail: this.context.pageContext.user.email,
        siteUrl: this.context.pageContext.web.absoluteUrl,
        environment: message
      });
      
      // Example 2: Log a warning with context
      logger.logWarning('This is a demonstration warning message', {
        component: 'SpfxInsightsWebPart',
        action: 'onInit',
        timestamp: new Date().toISOString()
      });
      
      // Example 3: Log an error with detailed information
      try {
        // Simulate an error for demonstration purposes
        throw new Error('This is a demonstration error - testing Application Insights error logging');
      } catch (error) {
        logger.logError(error as Error, {
          component: 'SpfxInsightsWebPart',
          method: 'onInit',
          webPartId: this.context.instanceId,
          errorContext: 'Demonstration of error logging capabilities',
          userAgent: navigator.userAgent
        });
      }
      
      // Example 4: Track a custom event
      logger.trackEvent('WebPartLoaded', {
        webPartTitle: 'SpfxInsights',
        loadTime: new Date().toISOString(),
        isTeamsContext: !!this.context.sdks.microsoftTeams,
        isDarkTheme: this._isDarkTheme
      }, {
        loadDuration: performance.now() // Numeric measurement
      });
      
      // Example 5: Track a page view
      logger.trackPageView('SpfxInsights WebPart', window.location.href, {
        pageTitle: document.title,
        webPartInstanceId: this.context.instanceId,
        siteTitle: this.context.pageContext.web.title
      });
      
      // Example 6: Set authenticated user context for all telemetry
      if (this.context.pageContext.user.email) {
        logger.setAuthenticatedUserContext(
          this.context.pageContext.user.email,
          this.context.pageContext.web.id.toString()
        );
      }
      
      console.log('Application Insights logging examples executed. Check Azure Portal for telemetry data.');
    });
  }



  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }

  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
