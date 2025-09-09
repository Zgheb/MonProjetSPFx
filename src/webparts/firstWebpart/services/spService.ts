import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { ISPListItem } from '../FirstWebpartWebPart';

export default class SpService {
  private siteUrl: string;
  private spHttpClient: SPHttpClient;

  constructor(siteUrl: string, spHttpClient: SPHttpClient) {
    this.siteUrl = siteUrl;
    this.spHttpClient = spHttpClient;
  }

  public async getListItems(listName: string, selectedFields: string[]): Promise<ISPListItem[]> {
    const fields = selectedFields.length > 0 ? selectedFields.join(',') : 'Title,Status';
    const response: SPHttpClientResponse = await this.spHttpClient.get(
      `${this.siteUrl}/_api/web/lists/getbytitle('${listName}')/items?$select=${fields}`,
      SPHttpClient.configurations.v1
    );

    const data: { value: ISPListItem[] } = await response.json();
    return data.value;
  }

  public async getFields(listName: string): Promise<{ key: string; text: string }[]> {
    const response: SPHttpClientResponse = await this.spHttpClient.get(
      `${this.siteUrl}/_api/web/lists/getbytitle('${listName}')/fields?$filter=Hidden eq false and ReadOnlyField eq false`,
      SPHttpClient.configurations.v1
    );

    const data: { value: any[] } = await response.json();
    return data.value.map(f => ({
      key: f.InternalName,
      text: f.Title
    }));
  }
}
