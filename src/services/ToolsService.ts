import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { IToolItem } from '../models/IToolItem';
import { IPersonalizedTool } from '../models/IPersonalizedTool';
import { DEFAULT_USER_COLUMN_NAME } from '../constants/constants';

interface ISpFieldValue {
  Url?: string;
  url?: string;
  description?: string;
}

interface ISpToolRow {
  Id: number | string;
  Title?: string;
  Link?: unknown;
  ToolIcon?: unknown;
  Description?: string;
  Sequence?: unknown;
  GoLocation?: string;
  IsVisible?: unknown;
  IsDefault?: unknown;
  AlertStartDate?: string;
  AlertEndDate?: string;
  [fieldName: string]: unknown;
}

interface ISpCollectionResponse<T> {
  value?: T[];
  'odata.nextLink'?: string;
  '@odata.nextLink'?: string;
  d?: {
    results?: T[];
    __next?: string;
  };
}

export class SharePointApiError extends Error {
  public constructor(
    message: string,
    public status: number,
    public details: string
  ) {
    super(message);
    this.name = 'SharePointApiError';
  }
}

export class ToolsService {
  public constructor(private context: WebPartContext) {}

  public getMasterTools(sourceSiteUrl: string, masterListName: string): Promise<IToolItem[]> {
    const baseUrl: string = sourceSiteUrl || this.context.pageContext.web.absoluteUrl;
    const escapedListName: string = masterListName.replace(/'/g, "''");
    const select: string =
      '$select=Id,Title,Link,ToolIcon,Description,Sequence,GoLocation,IsVisible,IsDefault,AlertStartDate,AlertEndDate';
    const url: string =
      `${baseUrl}/_api/web/lists/getbytitle('${escapedListName}')/items?${select}&$top=5000`;
    console.info(`[MyToolsPreferences] Master tools GET ${url}`);
    return this.getPagedRows<ISpToolRow>(url).then((rows: ISpToolRow[]) => this.mapMasterRows(rows));
  }

  public getDefaultTools(sourceSiteUrl: string, masterListName: string): Promise<IToolItem[]> {
    const baseUrl: string = sourceSiteUrl || this.context.pageContext.web.absoluteUrl;
    const escapedListName: string = masterListName.replace(/'/g, "''");
    const select: string =
      '$select=Id,Title,Link,ToolIcon,Description,Sequence,GoLocation,IsVisible,IsDefault,AlertStartDate,AlertEndDate';
    const filter: string = '$filter=IsVisible eq 1 and IsDefault eq 1';
    const orderBy: string = '$orderby=Sequence asc,Id asc';
    const url: string =
      `${baseUrl}/_api/web/lists/getbytitle('${escapedListName}')/items?${select}&${filter}&${orderBy}&$top=5000`;
    console.info(`[MyToolsPreferences] Default tools GET ${url}`);
    return this.getPagedRows<ISpToolRow>(url).then((rows: ISpToolRow[]) => this.mapMasterRows(rows));
  }

  public filterEligibleTools(
    tools: IToolItem[],
    country: string,
    enableCountryFiltering: boolean,
    enableDateFiltering: boolean
  ): IToolItem[] {
    const now: number = Date.now();
    const normalizedCountry: string = (country || '').trim().toLowerCase();
    return tools.filter((tool: IToolItem) => {
      if (!tool.isVisible) {
        return false;
      }
      if (enableCountryFiltering) {
        const location: string = (tool.goLocation || '').trim();
        if (location) {
          if (location.toLowerCase() !== 'global' &&
              (!normalizedCountry || location.toLowerCase() !== normalizedCountry)) {
            return false;
          }
        }
      }
      if (enableDateFiltering) {
        if (tool.alertStartDate) {
          const start: number = new Date(tool.alertStartDate).getTime();
          if (!isNaN(start) && start > now) {
            return false;
          }
        }
        if (tool.alertEndDate) {
          const end: number = new Date(tool.alertEndDate).getTime();
          if (!isNaN(end) && end < now) {
            return false;
          }
        }
      }
      return true;
    }).sort((a: IToolItem, b: IToolItem) => {
      if (a.sequence !== b.sequence) {
        return a.sequence - b.sequence;
      }
      return a.itemId - b.itemId;
    });
  }

  public getPreferences(
    sourceSiteUrl: string,
    personalizationListName: string,
    personalizationColumnName: string
  ): Promise<{ itemId?: number; selections: IPersonalizedTool[]; parseError?: string }> {
    const baseUrl: string = sourceSiteUrl || this.context.pageContext.web.absoluteUrl;
    const email: string = this.context.pageContext.user.email || '';
    if (!email) {
      return Promise.reject(new Error('The signed-in user email is unavailable; personalization cannot be queried.'));
    }
    const escapedListName: string = personalizationListName.replace(/'/g, "''");
    const escapedEmail: string = email.replace(/'/g, "''");
    const escapedColumn: string = personalizationColumnName.replace(/'/g, "''");
    const userColumn: string = DEFAULT_USER_COLUMN_NAME;
    const url: string =
      `${baseUrl}/_api/web/lists/getbytitle('${escapedListName}')/items` +
      `?$select=Id,${userColumn},${escapeRestFieldName(escapedColumn)}` +
      `&$filter=${encodeURIComponent(`${userColumn} eq '${escapedEmail}'`)}&$top=1`;
    console.info(
      `[MyToolsPreferences] Personalization GET ${baseUrl}/_api/web/lists/getbytitle('${escapedListName}')/items` +
      `?$select=Id,${userColumn},${escapedColumn}&$filter=${userColumn} eq '[redacted]'&$top=1`
    );
    return this.validatePersonalizationSchema(baseUrl, personalizationListName, personalizationColumnName)
      .then(() => this.context.spHttpClient.get(url, SPHttpClient.configurations.v1))
      .then((response: SPHttpClientResponse) => {
        console.info(`[MyToolsPreferences] Personalization response status: ${response.status}`);
        return this.ensureOk(response, 'Unable to retrieve personalization preferences.');
      })
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: { value: Array<{ Id: number; [key: string]: unknown }> }) => {
        if (!Array.isArray(data.value)) {
          throw new Error('The personalization REST response did not contain a value array.');
        }
        if (data.value.length === 0) {
          console.info('[MyToolsPreferences] No personalization record found.');
          return { selections: [] };
        }
        const row: { Id: number; [key: string]: unknown } = data.value[0];
        console.info('[MyToolsPreferences] Existing personalization record found.');
        try {
          const selections: IPersonalizedTool[] = this.parseSelections(row[personalizationColumnName]);
          console.info(`[MyToolsPreferences] Loaded ${selections.length} selected tools.`);
          return { itemId: row.Id, selections: selections };
        } catch (error) {
          const details: string = error instanceof Error ? error.message : 'The stored Tools value is invalid.';
          console.error('[MyToolsPreferences] Invalid personalization JSON:', details);
          return {
            itemId: row.Id,
            selections: [],
            parseError: 'Saved preferences contain invalid Tools JSON. No changes will be allowed to avoid overwriting the record.'
          };
        }
      });
  }

  public savePreferences(
    sourceSiteUrl: string,
    personalizationListName: string,
    personalizationColumnName: string,
    selections: IPersonalizedTool[],
    existingItemId?: number
  ): Promise<number> {
    const baseUrl: string = sourceSiteUrl || this.context.pageContext.web.absoluteUrl;
    const escapedListName: string = personalizationListName.replace(/'/g, "''");
    const listUrl: string = `${baseUrl}/_api/web/lists/getbytitle('${escapedListName}')`;
    const email: string = this.context.pageContext.user.email || '';
    if (!email) {
      return Promise.reject(new Error('The signed-in user email is unavailable; preferences cannot be saved.'));
    }
    const serialized: string = JSON.stringify(selections);
    const fieldName: string = personalizationColumnName;
    const headers: { [key: string]: string } = {
      'Accept': 'application/json;odata=nometadata',
      'Content-type': 'application/json;odata=nometadata',
      'IF-MATCH': '*',
      'X-HTTP-Method': 'MERGE'
    };

    const updateExisting: (itemId: number) => Promise<number> = (itemId: number): Promise<number> => {
      const body: { [key: string]: string } = {};
      body[fieldName] = serialized;
      return this.context.spHttpClient.post(
        `${listUrl}/items(${itemId})`,
        SPHttpClient.configurations.v1,
        { headers: headers, body: JSON.stringify(body) }
      ).then((response: SPHttpClientResponse) =>
        this.ensureOk(response, 'Unable to update personalization preferences.').then(() => itemId));
    };

    if (existingItemId) {
      return updateExisting(existingItemId);
    }

    const createBody: { [key: string]: string } = {
      Title: email,
      [DEFAULT_USER_COLUMN_NAME]: email
    };
    createBody[fieldName] = serialized;
    return this.context.spHttpClient.post(
      `${listUrl}/items`,
      SPHttpClient.configurations.v1,
      { headers: { 'Accept': 'application/json;odata=nometadata', 'Content-type': 'application/json;odata=nometadata' }, body: JSON.stringify(createBody) }
    ).then((response: SPHttpClientResponse) => {
      if (response.ok) {
        return response.json().then((created: { Id: number }) => {
          if (!created || !created.Id) {
            throw new Error('SharePoint created the personalization record without returning its item ID.');
          }
          return this.applyItemPermissions(listUrl, created.Id).then(() => created.Id);
        });
      }
      return this.readApiError(response, 'Unable to create personalization preferences.').then((createError: SharePointApiError) => {
        if (createError.status === 400 || createError.status === 409) {
          return this.getPreferences(sourceSiteUrl, personalizationListName, personalizationColumnName)
            .then((record: { itemId?: number; selections: IPersonalizedTool[]; parseError?: string }) => {
              if (record.itemId && !record.parseError) {
                return updateExisting(record.itemId);
              }
              throw createError;
            });
        }
        throw createError;
      });
    });
  }

  public parseSelections(raw: unknown): IPersonalizedTool[] {
    if (raw === null || raw === undefined || (typeof raw === 'string' && !raw.trim())) {
      return [];
    }
    if (typeof raw !== 'string') {
      throw new Error('The Tools column is not plain-text JSON.');
    }
    try {
      const parsed: unknown = JSON.parse(raw);
      if (!Array.isArray(parsed)) {
        throw new Error('The Tools column must contain a JSON array.');
      }
      const selections: IPersonalizedTool[] = [];
      parsed.forEach((entry: unknown) => {
        if (entry && typeof entry === 'object') {
          const candidate: { itemId?: unknown; isSelected?: unknown; order?: unknown } =
            entry as { itemId?: unknown; isSelected?: unknown; order?: unknown };
          if (typeof candidate.itemId === 'number' && candidate.isSelected === true &&
              typeof candidate.order === 'number') {
            selections.push({
              itemId: candidate.itemId,
              isSelected: true,
              order: candidate.order
            });
          }
        }
      });
      const uniqueSelections: IPersonalizedTool[] = [];
      const seenIds: { [itemId: number]: boolean } = {};
      selections.sort((a: IPersonalizedTool, b: IPersonalizedTool) => a.order - b.order)
        .forEach((selection: IPersonalizedTool) => {
          if (!seenIds[selection.itemId]) {
            seenIds[selection.itemId] = true;
            uniqueSelections.push(selection);
          }
        });
      return uniqueSelections;
    } catch (error) {
      if (error instanceof Error && error.message !== 'Unexpected end of JSON input') {
        throw error;
      }
      throw new Error('The Tools column contains malformed JSON.');
    }
  }

  public parseLinkUrl(value: unknown): string {
    return this.getSafeUrl(this.parseHyperlinkValue(value));
  }

  public parseImageUrl(value: unknown): string {
    return this.getSafeUrl(this.parseHyperlinkValue(value));
  }

  private parseHyperlinkValue(value: unknown): string {
    if (!value) {
      return '';
    }
    if (typeof value === 'string') {
      if (value.indexOf('{') === 0) {
        try {
          const parsed: unknown = JSON.parse(value);
          if (parsed && typeof parsed === 'object') {
            const hyperlink: ISpFieldValue = parsed as ISpFieldValue;
            return hyperlink.Url || hyperlink.url || '';
          }
          return '';
        } catch {
          return '';
        }
      }
      return value;
    }
    if (typeof value === 'object') {
      const hyperlink: ISpFieldValue = value as ISpFieldValue;
      return hyperlink.Url || hyperlink.url || '';
    }
    return '';
  }

  private getSafeUrl(url: string): string {
    if (!url) {
      return '';
    }
    const trimmed: string = url.trim();
    if (/^https?:\/\//i.test(trimmed) || /^\//.test(trimmed)) {
      return trimmed;
    }
    return '';
  }

  private applyItemPermissions(listUrl: string, itemId: number): Promise<void> {
    const breakUrl: string =
      `${listUrl}/items(${itemId})/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)`;
    return this.context.spHttpClient.post(
      breakUrl,
      SPHttpClient.configurations.v1,
      { headers: { 'Accept': 'application/json;odata=nometadata', 'Content-type': 'application/json;odata=nometadata' } }
    ).then((breakResponse: SPHttpClientResponse) => {
      if (!breakResponse.ok) {
        return;
      }
      return Promise.all([
        this.context.spHttpClient.get(`${listUrl}/items(${itemId})?&$expand=RoleAssignments`, SPHttpClient.configurations.v1),
        this.context.spHttpClient.get(`${listUrl}/roledefinitions?$filter=Name eq 'Contribute'`, SPHttpClient.configurations.v1),
        this.context.spHttpClient.get(`${this.context.pageContext.web.absoluteUrl}/_api/web/currentuser`, SPHttpClient.configurations.v1)
      ]).then((responses: SPHttpClientResponse[]) => {
        if (!responses[0].ok || !responses[1].ok || !responses[2].ok) {
          return;
        }
        return Promise.all([responses[1].json(), responses[2].json()]).then((values: Array<{ value?: Array<{ Id: number }> } | { Id: number }>) => {
          const roleDefinitions: Array<{ Id: number }> = (values[0] as { value: Array<{ Id: number }> }).value || [];
          const currentUser: { Id: number } = values[1] as { Id: number };
          const role: { Id: number } | undefined = roleDefinitions.filter((item: { Id: number }) => item.Id)[0];
          if (!role) {
            return;
          }
          const roleUrl: string =
            `${listUrl}/items(${itemId})/roleassignments/addroleassignment(principalid=${currentUser.Id},roledefid=${role.Id})`;
          return this.context.spHttpClient.post(
            roleUrl,
            SPHttpClient.configurations.v1,
            { headers: { 'Accept': 'application/json;odata=nometadata', 'Content-type': 'application/json;odata=nometadata' } }
          ).then(() => undefined);
        });
      });
    }).then(() => undefined);
  }

  private getPagedRows<T>(url: string): Promise<T[]> {
    const rows: T[] = [];
    const requestPage: (pageUrl: string) => Promise<T[]> = (pageUrl: string): Promise<T[]> => {
      return this.context.spHttpClient.get(pageUrl, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          console.info(`[MyToolsPreferences] SharePoint list response status: ${response.status}`);
          return this.ensureOk(response, 'Unable to retrieve SharePoint list data.');
        })
        .then((response: SPHttpClientResponse) => response.json())
        .then((data: ISpCollectionResponse<T>) => {
          const pageRows: T[] = data.value || (data.d && data.d.results) || [];
          rows.push(...pageRows);
          const nextLink: string | undefined =
            data['odata.nextLink'] || data['@odata.nextLink'] || (data.d && data.d.__next);
          if (nextLink) {
            return requestPage(nextLink);
          }
          return rows;
        });
    };
    return requestPage(url);
  }

  private ensureOk(response: SPHttpClientResponse, message: string): Promise<SPHttpClientResponse> {
    if (!response.ok) {
      return this.readApiError(response, message).then((error: SharePointApiError) => {
        throw error;
      });
    }
    return Promise.resolve(response);
  }

  private normalizeBoolean(value: unknown): boolean {
    return value === true ||
      value === 1 ||
      (
        typeof value === 'string' &&
        ['true', '1', 'yes'].indexOf(value.trim().toLowerCase()) !== -1
      );
  }

  private normalizeId(value: number | string): number {
    const itemId: number = typeof value === 'number' ? value : Number(value);
    return isFinite(itemId) && itemId > 0 ? itemId : 0;
  }

  private normalizeSequence(value: unknown): number {
    if (typeof value === 'number') {
      return isFinite(value) ? value : 0;
    }
    if (typeof value === 'string' && value.trim()) {
      const sequence: number = Number(value);
      return isFinite(sequence) ? sequence : 0;
    }
    return 0;
  }

  private mapMasterRows(rows: ISpToolRow[]): IToolItem[] {
    console.table(rows.map((row: ISpToolRow) => ({
      ID: row.Id,
      Title: row.Title,
      Sequence: row.Sequence,
      IsDefaultRaw: row.IsDefault,
      IsVisibleRaw: row.IsVisible
    })));
    const tools: IToolItem[] = [];
    const seenIds: { [itemId: number]: boolean } = {};
    rows.forEach((row: ISpToolRow) => {
      const itemId: number = this.normalizeId(row.Id);
      if (!itemId || seenIds[itemId]) {
        return;
      }
      seenIds[itemId] = true;
      tools.push({
        itemId: itemId,
        title: this.readString(row.Title),
        description: this.readString(row.Description),
        linkUrl: this.parseLinkUrl(row.Link),
        imageUrl: this.parseImageUrl(row.ToolIcon),
        sequence: this.normalizeSequence(row.Sequence),
        isDefault: this.normalizeBoolean(row.IsDefault),
        isVisible: this.normalizeBoolean(row.IsVisible),
        goLocation: this.readString(row.GoLocation).trim(),
        alertStartDate: this.readOptionalString(row.AlertStartDate),
        alertEndDate: this.readOptionalString(row.AlertEndDate)
      });
    });
    if (tools.length !== rows.length) {
      console.warn(`[MyToolsPreferences] Removed ${rows.length - tools.length} duplicate or invalid master item IDs.`);
    }
    console.info(`[MyToolsPreferences] Mapped ${tools.length} unique master-list items.`);
    return tools;
  }

  private readString(value: unknown): string {
    return typeof value === 'string' ? value : '';
  }

  private readOptionalString(value: unknown): string | undefined {
    return typeof value === 'string' && value ? value : undefined;
  }

  private validatePersonalizationSchema(
    sourceSiteUrl: string,
    personalizationListName: string,
    personalizationColumnName: string
  ): Promise<void> {
    const listName: string = personalizationListName.replace(/'/g, "''");
    const fields: string[] = [DEFAULT_USER_COLUMN_NAME, personalizationColumnName];
    const filter: string = fields.map((field: string) => `InternalName eq '${field.replace(/'/g, "''")}'`).join(' or ');
    const url: string =
      `${sourceSiteUrl}/_api/web/lists/getbytitle('${listName}')/fields` +
      `?$select=InternalName,TypeAsString&$filter=${encodeURIComponent(filter)}`;
    return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        console.info(`[MyToolsPreferences] Personalization schema response status: ${response.status}`);
        return this.ensureOk(response, 'Unable to verify personalization list columns.');
      })
      .then((response: SPHttpClientResponse) => response.json())
      .then((data: { value: Array<{ InternalName: string; TypeAsString: string }> }) => {
        const found: { [name: string]: string } = {};
        (data.value || []).forEach((field: { InternalName: string; TypeAsString: string }) => {
          found[field.InternalName] = field.TypeAsString;
        });
        if (found[DEFAULT_USER_COLUMN_NAME] !== 'Text') {
          throw new Error(
            `Personalization column "${DEFAULT_USER_COLUMN_NAME}" must be a single-line text field; ` +
            `SharePoint reports "${found[DEFAULT_USER_COLUMN_NAME] || 'missing'}".`
          );
        }
        if (found[personalizationColumnName] !== 'Note') {
          throw new Error(
            `Personalization column "${personalizationColumnName}" must be a multiple-lines plain-text field; ` +
            `SharePoint reports "${found[personalizationColumnName] || 'missing'}".`
          );
        }
      });
  }

  private readApiError(response: SPHttpClientResponse, message: string): Promise<SharePointApiError> {
    return response.text().then((body: string) => {
      let detail: string = body || response.statusText || 'No response details were returned.';
      try {
        const parsed: {
          error?: { message?: string | { value?: string } };
          'odata.error'?: { message?: { value?: string } };
        } = JSON.parse(body);
        const apiMessage: string | { value?: string } | undefined =
          parsed.error && parsed.error.message ? parsed.error.message :
            parsed['odata.error'] && parsed['odata.error'].message
              ? parsed['odata.error'].message
              : undefined;
        if (typeof apiMessage === 'string') {
          detail = apiMessage;
        } else if (apiMessage && apiMessage.value) {
          detail = apiMessage.value;
        }
      } catch {
        // Keep the response body as diagnostic detail when it is not JSON.
      }
      const error: SharePointApiError = new SharePointApiError(
        `${message} (HTTP ${response.status}) ${detail}`,
        response.status,
        detail
      );
      console.error(`[MyToolsPreferences] SharePoint REST failure ${response.status}: ${detail}`);
      return error;
    });
  }
}

function escapeRestFieldName(fieldName: string): string {
  return fieldName.replace(/[^A-Za-z0-9_]/g, '');
}
