import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export class UserProfileService {
  public constructor(private context: WebPartContext) {}

  public getCountry(sourceSiteUrl: string): Promise<string> {
    const baseUrl: string = sourceSiteUrl || this.context.pageContext.web.absoluteUrl;
    const url: string = `${baseUrl}/_api/SP.UserProfiles.PeopleManager/GetMyProperties`;
    return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        if (!response.ok) {
          throw new Error('Unable to retrieve the SharePoint user profile.');
        }
        return response.json();
      })
      .then((data: {
        UserProfileProperties?: Array<{ Key: string; Value: string }>;
      }) => {
        const properties: Array<{ Key: string; Value: string }> = data.UserProfileProperties || [];
        const country: { Key: string; Value: string } | undefined =
          properties.filter((property: { Key: string; Value: string }) => property.Key === 'Country')[0];
        return country && country.Value ? country.Value.trim() : '';
      })
      .catch(() => '');
  }
}
