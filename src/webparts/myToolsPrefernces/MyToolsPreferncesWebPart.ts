import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle,
  PropertyPaneSlider
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'MyToolsPreferncesWebPartStrings';
import MyToolsPrefernces from './components/MyToolsPrefernces';
import { IMyToolsPreferncesProps } from './components/IMyToolsPreferncesProps';
import {
  DEFAULT_MASTER_LIST_NAME,
  DEFAULT_MAX_PERSONALIZED_TOOLS,
  DEFAULT_PERSONALIZATION_COLUMN_NAME,
  DEFAULT_PERSONALIZATION_LIST_NAME
} from '../../constants/constants';

export interface IMyToolsPreferncesWebPartProps {
  defaultToolsTitle: string;
  myToolsTitle: string;
  allToolsTitle: string;
  masterListName: string;
  personalizationListName: string;
  personalizationColumnName: string;
  sourceSiteUrl: string;
  maximumPersonalizedTools: number;
  enableCountryFiltering: boolean;
  enableDateFiltering: boolean;
}

export default class MyToolsPreferncesWebPart extends BaseClientSideWebPart<IMyToolsPreferncesWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IMyToolsPreferncesProps> = React.createElement(
      MyToolsPrefernces,
      {
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        context: this.context,
        defaultToolsTitle: this.properties.defaultToolsTitle || 'Default Tools',
        myToolsTitle: this.properties.myToolsTitle || 'My Tools',
        allToolsTitle: this.properties.allToolsTitle || 'All Tools',
        masterListName: this.properties.masterListName || DEFAULT_MASTER_LIST_NAME,
        personalizationListName: this.properties.personalizationListName || DEFAULT_PERSONALIZATION_LIST_NAME,
        personalizationColumnName: this.properties.personalizationColumnName || DEFAULT_PERSONALIZATION_COLUMN_NAME,
        sourceSiteUrl: this.properties.sourceSiteUrl || this.context.pageContext.web.absoluteUrl,
        maximumPersonalizedTools: this.properties.maximumPersonalizedTools || DEFAULT_MAX_PERSONALIZED_TOOLS,
        enableCountryFiltering: this.properties.enableCountryFiltering !== false,
        enableDateFiltering: this.properties.enableDateFiltering !== false
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    this.properties.defaultToolsTitle = this.properties.defaultToolsTitle || 'Default Tools';
    this.properties.myToolsTitle = this.properties.myToolsTitle || 'My Tools';
    this.properties.allToolsTitle = this.properties.allToolsTitle || 'All Tools';
    this.properties.masterListName = this.properties.masterListName || DEFAULT_MASTER_LIST_NAME;
    this.properties.personalizationListName = this.properties.personalizationListName || DEFAULT_PERSONALIZATION_LIST_NAME;
    this.properties.personalizationColumnName = this.properties.personalizationColumnName || DEFAULT_PERSONALIZATION_COLUMN_NAME;
    this.properties.sourceSiteUrl = this.properties.sourceSiteUrl || this.context.pageContext.web.absoluteUrl;
    this.properties.maximumPersonalizedTools = this.properties.maximumPersonalizedTools || DEFAULT_MAX_PERSONALIZED_TOOLS;
    this.properties.enableCountryFiltering = this.properties.enableCountryFiltering !== false;
    this.properties.enableDateFiltering = this.properties.enableDateFiltering !== false;
    return Promise.resolve();
  }



  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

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
                PropertyPaneTextField('defaultToolsTitle', { label: 'Default Tools Title' }),
                PropertyPaneTextField('myToolsTitle', { label: 'My Tools Title' }),
                PropertyPaneTextField('allToolsTitle', { label: 'All Tools Title' }),
                PropertyPaneTextField('masterListName', { label: 'Master Tools List Name' }),
                PropertyPaneTextField('personalizationListName', { label: 'Personalization List Name' }),
                PropertyPaneTextField('personalizationColumnName', { label: 'Personalization Column Name' }),
                PropertyPaneTextField('sourceSiteUrl', { label: 'Source Site URL' }),
                PropertyPaneSlider('maximumPersonalizedTools', {
                  label: 'Maximum Personalized Tools',
                  min: 1,
                  max: 50,
                  value: 10
                }),
                PropertyPaneToggle('enableCountryFiltering', { label: 'Enable Country Filtering' }),
                PropertyPaneToggle('enableDateFiltering', { label: 'Enable Date Filtering' })
              ]
            }
          ]
        }
      ]
    };
  }
}
