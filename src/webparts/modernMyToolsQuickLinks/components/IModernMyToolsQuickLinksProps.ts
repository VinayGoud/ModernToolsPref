import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IModernMyToolsQuickLinksProps {
  context: WebPartContext;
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
