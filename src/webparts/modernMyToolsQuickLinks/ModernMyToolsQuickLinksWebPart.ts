import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'ModernMyToolsQuickLinksWebPartStrings';
import ModernMyToolsQuickLinks from './components/ModernMyToolsQuickLinks';
import { IModernMyToolsQuickLinksProps } from './components/IModernMyToolsQuickLinksProps';
import {
  DEFAULT_MASTER_LIST_NAME,
  DEFAULT_MAX_PERSONALIZED_TOOLS,
  DEFAULT_PERSONALIZATION_COLUMN_NAME,
  DEFAULT_PERSONALIZATION_LIST_NAME
} from '../../constants/constants';

export interface IModernMyToolsQuickLinksWebPartProps {
  title: string;
  masterListName: string;
  personalizationListName: string;
  personalizationColumnName: string;
  sourceSiteUrl: string;
  preferencesPageUrl: string;
  maximumPersonalizedTools: number;
  enableCountryFiltering: boolean;
  enableDateFiltering: boolean;
}

export default class ModernMyToolsQuickLinksWebPart
  extends BaseClientSideWebPart<IModernMyToolsQuickLinksWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IModernMyToolsQuickLinksProps> = React.createElement(
      ModernMyToolsQuickLinks,
      {
        context: this.context,
        title: this.properties.title || strings.DefaultTitle,
        masterListName: this.properties.masterListName || DEFAULT_MASTER_LIST_NAME,
        personalizationListName: this.properties.personalizationListName || DEFAULT_PERSONALIZATION_LIST_NAME,
        personalizationColumnName: this.properties.personalizationColumnName || DEFAULT_PERSONALIZATION_COLUMN_NAME,
        sourceSiteUrl: this.properties.sourceSiteUrl || this.context.pageContext.web.absoluteUrl,
        preferencesPageUrl: this.properties.preferencesPageUrl || '',
        maximumPersonalizedTools: this.properties.maximumPersonalizedTools || DEFAULT_MAX_PERSONALIZED_TOOLS,
        enableCountryFiltering: this.properties.enableCountryFiltering !== false,
        enableDateFiltering: this.properties.enableDateFiltering !== false
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    this.properties.title = this.properties.title || strings.DefaultTitle;
    this.properties.masterListName = this.properties.masterListName || DEFAULT_MASTER_LIST_NAME;
    this.properties.personalizationListName =
      this.properties.personalizationListName || DEFAULT_PERSONALIZATION_LIST_NAME;
    this.properties.personalizationColumnName =
      this.properties.personalizationColumnName || DEFAULT_PERSONALIZATION_COLUMN_NAME;
    this.properties.sourceSiteUrl =
      this.properties.sourceSiteUrl || this.context.pageContext.web.absoluteUrl;
    this.properties.preferencesPageUrl = this.properties.preferencesPageUrl || '';
    this.properties.maximumPersonalizedTools =
      this.properties.maximumPersonalizedTools || DEFAULT_MAX_PERSONALIZED_TOOLS;
    this.properties.enableCountryFiltering = this.properties.enableCountryFiltering !== false;
    this.properties.enableDateFiltering = this.properties.enableDateFiltering !== false;
    return Promise.resolve();
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme || !currentTheme.semanticColors) {
      return;
    }

    this.domElement.style.setProperty('--bodyText', currentTheme.semanticColors.bodyText || null);
    this.domElement.style.setProperty('--link', currentTheme.semanticColors.link || null);
    this.domElement.style.setProperty('--linkHovered', currentTheme.semanticColors.linkHovered || null);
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
                PropertyPaneTextField('title', { label: strings.TitleFieldLabel }),
                PropertyPaneTextField('sourceSiteUrl', { label: strings.SourceSiteUrlFieldLabel }),
                PropertyPaneTextField('masterListName', { label: strings.MasterListNameFieldLabel }),
                PropertyPaneTextField('personalizationListName', {
                  label: strings.PersonalizationListNameFieldLabel
                }),
                PropertyPaneTextField('personalizationColumnName', {
                  label: strings.PersonalizationColumnNameFieldLabel
                }),
                PropertyPaneTextField('preferencesPageUrl', { label: strings.PreferencesPageUrlFieldLabel }),
                PropertyPaneSlider('maximumPersonalizedTools', {
                  label: strings.MaximumPersonalizedToolsFieldLabel,
                  min: 1,
                  max: 50,
                  value: DEFAULT_MAX_PERSONALIZED_TOOLS
                }),
                PropertyPaneToggle('enableCountryFiltering', {
                  label: strings.EnableCountryFilteringFieldLabel
                }),
                PropertyPaneToggle('enableDateFiltering', {
                  label: strings.EnableDateFilteringFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
