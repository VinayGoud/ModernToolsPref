import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IMyToolsPreferncesProps {
  hasTeamsContext: boolean;
  context: WebPartContext;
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
