import { SPHttpClient } from '@microsoft/sp-http';
import { IJourneyStreak } from './IJourneyStreak';
import { IJourneyStreaksService } from './IJourneyStreaksService';

interface IListCollection<T> {
  value: T[];
  '@odata.nextLink'?: string;
  'odata.nextLink'?: string;
}

interface IListItem {
  Id: number;
  [fieldName: string]: unknown;
}

interface IResolvedFields {
  title: string;
  subTitle: string;
  color: string;
  contentArea: string;
  displayOrder: string;
  journyIcon: string;
}

const LIST_TITLE: string = 'NTA_OB_JourneyStreaks';
const ACCEPT_HEADER: string = 'application/json;odata=nometadata';
const FIELDS: IResolvedFields = {
  title: 'Title',
  subTitle: 'SubTitle',
  color: 'Color',
  contentArea: 'ContentArea',
  displayOrder: 'DisplayOrder',
  journyIcon: 'JournyIcon'
};

export default class SharePointJourneyStreaksService implements IJourneyStreaksService {
  private readonly _webUrl: string;

  public constructor(
    private readonly _spHttpClient: SPHttpClient,
    webUrl: string
  ) {
    this._webUrl = webUrl.replace(/\/$/, '');
  }

  public async getAll(): Promise<IJourneyStreak[]> {
    const select: string = encodeURIComponent([
      'Id',
      FIELDS.title,
      FIELDS.subTitle,
      FIELDS.color,
      FIELDS.contentArea,
      FIELDS.displayOrder,
      FIELDS.journyIcon
    ].join(','));
    const orderBy: string = encodeURIComponent(`${FIELDS.displayOrder} asc`);
    const items: IListItem[] = await this._getAllItems<IListItem>(
      `${this._listUrl()}/items?$select=${select}&$orderby=${orderBy}&$top=5000`,
      LIST_TITLE
    );

    return items
      .map((item: IListItem) => this._readStreak(item))
      .sort((a: IJourneyStreak, b: IJourneyStreak) =>
        a.displayOrder - b.displayOrder || a.id - b.id
      );
  }

  private _readStreak(item: IListItem): IJourneyStreak {
    if (!Number.isInteger(item.Id) || item.Id < 1) {
      throw new Error(`A ${LIST_TITLE} item has an invalid ID.`);
    }

    const title: string = this._readText(item[FIELDS.title], 'Title');
    const subTitle: string = this._readText(item[FIELDS.subTitle], 'SubTitle');
    const contentArea: string = this._readText(item[FIELDS.contentArea], 'ContentArea');
    const color: string = this._readText(item[FIELDS.color], 'Color');
    if (!/^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i.test(color)) {
      throw new Error(`The Color field in ${LIST_TITLE} must contain a 3- or 6-digit hex color.`);
    }

    const displayOrder: unknown = item[FIELDS.displayOrder];
    if (typeof displayOrder !== 'number' || !Number.isInteger(displayOrder)) {
      throw new Error(`The DisplayOrder field in ${LIST_TITLE} must be a whole number.`);
    }

    return {
      id: item.Id,
      title,
      subTitle,
      color,
      contentArea,
      displayOrder,
      journyIcon: this._readIconUrl(item[FIELDS.journyIcon])
    };
  }

  private _readText(value: unknown, fieldTitle: string): string {
    const text: unknown = typeof value === 'object' && value !== null
      ? ('Title' in value ? value.Title : ('Value' in value ? value.Value : undefined))
      : value;
    if (typeof text !== 'string' || !text.trim()) {
      throw new Error(`The ${fieldTitle} field in ${LIST_TITLE} is empty or invalid.`);
    }
    return text.trim();
  }

  private _readIconUrl(value: unknown): string | undefined {
    let image: unknown = value;
    if (typeof image === 'string' && image.trim().startsWith('{')) {
      try {
        image = JSON.parse(image) as unknown;
      } catch (error) {
        if (!(error instanceof SyntaxError)) {
          throw error;
        }
      }
    }

    let url: string | undefined;
    if (typeof image === 'string') {
      url = image.trim();
    } else if (typeof image === 'object' && image !== null) {
      const imageValue: { [key: string]: unknown } = image as { [key: string]: unknown };
      const directUrl: unknown = imageValue.Url || imageValue.url;
      const serverUrl: unknown = imageValue.serverUrl;
      const relativeUrl: unknown = imageValue.serverRelativeUrl;
      if (typeof directUrl === 'string') {
        url = directUrl;
      } else if (typeof relativeUrl === 'string') {
        url = typeof serverUrl === 'string'
          ? `${serverUrl.replace(/\/$/, '')}${relativeUrl}`
          : relativeUrl;
      }
    }
    if (!url) {
      return undefined;
    }

    const resolvedUrl: URL = new URL(url, `${this._webUrl}/`);
    if (resolvedUrl.protocol !== 'http:' && resolvedUrl.protocol !== 'https:') {
      throw new Error(`The JourneyIcon field in ${LIST_TITLE} must be an HTTP(S) image URL.`);
    }
    return resolvedUrl.toString();
  }

  private _listUrl(): string {
    return `${this._webUrl}/_api/web/lists/GetByTitle('${LIST_TITLE}')`;
  }

  private async _getAllItems<T>(url: string, sourceName: string): Promise<T[]> {
    const items: T[] = [];
    let nextUrl: string | undefined = url;
    while (nextUrl) {
      const response = await this._spHttpClient.get(
        nextUrl,
        SPHttpClient.configurations.v1,
        { headers: { Accept: ACCEPT_HEADER } }
      );
      if (!response.ok) {
        throw new Error(`Could not read ${sourceName} (${response.status} ${response.statusText}).`);
      }
      const result = await response.json() as IListCollection<T>;
      if (!Array.isArray(result.value)) {
        throw new Error(`The ${sourceName} response did not contain a valid item collection.`);
      }
      items.push(...result.value);
      nextUrl = result['@odata.nextLink'] || result['odata.nextLink'];
    }
    return items;
  }
}
