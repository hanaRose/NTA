import { SPHttpClient } from '@microsoft/sp-http';
import { IOnboardingTip } from './IOnboardingTip';
import { IOnboardingTipsService } from './IOnboardingTipsService';
import { resolveSharePointImageUrl } from '../sharepoint/resolveSharePointImageUrl';
import {
  IJourneyTaskEligibility,
  readEligibilityFlag,
  readTaskEmployeeTypeOptions,
  taskMatchesJourneyEligibility
} from '../onboarding/employeeTypeEligibility';

interface IListField {
  Title: string;
  EntityPropertyName?: string;
}

interface IListItem {
  Id: unknown;
  Created: unknown;
  Title: unknown;
  [fieldName: string]: unknown;
}

interface IResolvedTip {
  tip: IOnboardingTip;
  createdAt: Date;
}

interface IReadTipItem {
  TipId: unknown;
}

interface IListCollection<T> {
  value: T[];
  '@odata.nextLink'?: string;
  'odata.nextLink'?: string;
}

interface IHyperlinkValue {
  Url?: unknown;
}

const TIPS_LIST_TITLE: string = 'NTA_OB_Tips';
const TIP_READS_LIST_TITLE: string = 'NTA_OB_TipReads';
//const CLUSTER_FIELD_TITLE: string = 'אשכול';
const DAY_FIELD_TITLE: string = 'יום במסע';
const STATUS_FIELD_TITLE: string = 'מצב פרסום';
const TEXT_FIELD_TITLE: string = 'תוכן הטיפ';
const LINK_FIELD_TITLE: string = 'קישור';
const LINK_LABEL_FIELD_TITLE: string = 'מלל הכפתור';
const SHOW_QR_FIELD_TITLE: string = 'הצגת QR';
const QR_IMAGE_FIELD_TITLE: string = 'קישור לתמונה';
const EMPLOYEE_TYPE_FIELD_NAME: string = 'EmployeeType';
const HAS_A_CAR_FIELD_NAME: string = 'HasACar';
const SENSITIVE_ROLE_FIELD_NAME: string = 'SensitiveRoleOnly';
const PUBLISHED_STATUS: string = 'פורסם';
const ACCEPT_HEADER: string = 'application/json;odata=nometadata';

function readRequiredFieldName(fields: Map<string, string>, title: string): string {
  const fieldName: string | undefined = fields.get(title);
  if (!fieldName) {
    throw new Error(`The SharePoint field "${title}" was not resolved.`);
  }
  return fieldName;
}

function readRequiredText(value: unknown, title: string): string {
  if (typeof value !== 'string' || !value.trim()) {
    throw new Error(`The ${title} field is empty or invalid.`);
  }
  return value.trim();
}

function readTipId(value: unknown): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 1) {
    throw new Error('A tip item has an invalid SharePoint ID.');
  }
  return value;
}

function readTipText(value: unknown): string {
  if (typeof value !== 'string') {
    throw new Error(`The ${TEXT_FIELD_TITLE} field contains an invalid value.`);
  }
  return value;
}

function readDay(value: unknown): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 0) {
    throw new Error(`The ${DAY_FIELD_TITLE} field must contain a non-negative whole number.`);
  }
  return value;
}

function readCreatedDate(value: unknown): Date {
  if (typeof value !== 'string') {
    throw new Error('A tip item has no valid SharePoint Created date.');
  }
  const createdAt: Date = new Date(value);
  if (Number.isNaN(createdAt.getTime())) {
    throw new Error('A tip item has an invalid SharePoint Created date.');
  }
  return createdAt;
}

// function readLookupTitle(value: unknown): string {
//   if (
//     typeof value !== 'object' ||
//     value === null ||
//     !('Title' in value) ||
//     typeof value.Title !== 'string' ||
//     !value.Title.trim()
//   ) {
//     throw new Error(`The ${CLUSTER_FIELD_TITLE} lookup does not contain a title.`);
//   }
//   return value.Title.trim();
// }

function readOptionalText(value: unknown, fieldTitle: string): string | undefined {
  if (value === null || value === undefined || value === '') {
    return undefined;
  }
  if (typeof value !== 'string') {
    throw new Error(`The ${fieldTitle} field contains an invalid value.`);
  }
  return value.trim() || undefined;
}

function readShowQr(value: unknown): boolean {
  if (value === null || value === undefined) {
    return false;
  }
  if (typeof value !== 'boolean') {
    throw new Error(`The ${SHOW_QR_FIELD_TITLE} field must contain a Yes/No value.`);
  }
  return value;
}

function resolveHttpUrl(rawUrl: string, baseUrl: string, fieldTitle: string): string {
  let url: URL;
  try {
    url = new URL(rawUrl.trim(), baseUrl);
  } catch {
    throw new Error(`The ${fieldTitle} field contains an invalid URL.`);
  }
  if (url.protocol !== 'http:' && url.protocol !== 'https:') {
    throw new Error(`The ${fieldTitle} field URL must use HTTP or HTTPS.`);
  }
  return url.toString();
}

function readOptionalTipLink(value: unknown, baseUrl: string): string | undefined {
  if (value === null || value === undefined || value === '') {
    return undefined;
  }
  const rawUrl: unknown = typeof value === 'object' && value !== null && 'Url' in value
    ? (value as IHyperlinkValue).Url
    : value;
  if (typeof rawUrl !== 'string' || !rawUrl.trim()) {
    throw new Error(`The ${LINK_FIELD_TITLE} field contains an invalid hyperlink.`);
  }
  return resolveHttpUrl(rawUrl, baseUrl, LINK_FIELD_TITLE);
}

function readQrImageUrl(value: unknown, baseUrl: string): string | undefined {
  if (value === null || value === undefined || value === '') {
    return undefined;
  }

  let imageValue: unknown = value;
  if (typeof imageValue === 'string') {
    const rawValue: string = imageValue.trim();
    if (!rawValue) {
      return undefined;
    }
    if (rawValue.charAt(0) === '{') {
      try {
        imageValue = JSON.parse(rawValue) as unknown;
      } catch {
        throw new Error(`The ${QR_IMAGE_FIELD_TITLE} field contains invalid image data.`);
      }
    } else {
      return resolveHttpUrl(rawValue, baseUrl, QR_IMAGE_FIELD_TITLE);
    }
  }

  if (typeof imageValue !== 'object' || imageValue === null || Array.isArray(imageValue)) {
    throw new Error(`The ${QR_IMAGE_FIELD_TITLE} field contains an unsupported image value.`);
  }

  const image = imageValue as Record<string, unknown>;
  const thumbnail: unknown = image.thumbnail !== undefined ? image.thumbnail : image.Thumbnail;
  if (thumbnail !== null && thumbnail !== undefined) {
    return readQrImageUrl(thumbnail, baseUrl);
  }

  const thumbnailUrl: unknown = image.thumbnailUrl !== undefined
    ? image.thumbnailUrl
    : image.ThumbnailUrl;
  if (typeof thumbnailUrl === 'string' && thumbnailUrl.trim()) {
    return resolveHttpUrl(thumbnailUrl, baseUrl, QR_IMAGE_FIELD_TITLE);
  }

  const serverRelativeUrl: unknown = image.serverRelativeUrl !== undefined
    ? image.serverRelativeUrl
    : image.ServerRelativeUrl;
  if (typeof serverRelativeUrl === 'string' && serverRelativeUrl.trim()) {
    const serverUrl: unknown = image.serverUrl !== undefined ? image.serverUrl : image.ServerUrl;
    const imageBaseUrl: string = typeof serverUrl === 'string' ? serverUrl : baseUrl;
    return resolveHttpUrl(serverRelativeUrl, imageBaseUrl, QR_IMAGE_FIELD_TITLE);
  }

  const imageUrl: unknown = image.Url !== undefined ? image.Url : image.url;
  if (typeof imageUrl === 'string' && imageUrl.trim()) {
    return resolveHttpUrl(imageUrl, baseUrl, QR_IMAGE_FIELD_TITLE);
  }

  const nativeFile: unknown = image.nativeFile !== undefined ? image.nativeFile : image.NativeFile;
  if (nativeFile !== undefined) {
    return readQrImageUrl(nativeFile, baseUrl);
  }

  throw new Error(`The ${QR_IMAGE_FIELD_TITLE} field does not contain an image URL.`);
}

export default class SharePointOnboardingTipsService implements IOnboardingTipsService {
  private readonly _webUrl: string;

  public constructor(
    private readonly _spHttpClient: SPHttpClient,
    webUrl: string
  ) {
    this._webUrl = webUrl.replace(/\/$/, '');
  }

  public async getPublishedTips(
    currentDay: number,
    eligibility: IJourneyTaskEligibility
  ): Promise<IOnboardingTip[]> {
    if (!Number.isInteger(currentDay) || currentDay < 0) {
      throw new Error('The current onboarding journey day is invalid.');
    }

    const fields: Map<string, string> = await this._getFieldNames();
   // const clusterField: string = readRequiredFieldName(fields, CLUSTER_FIELD_TITLE);
    const dayField: string = readRequiredFieldName(fields, DAY_FIELD_TITLE);
    const statusField: string = readRequiredFieldName(fields, STATUS_FIELD_TITLE);
    const textField: string = readRequiredFieldName(fields, TEXT_FIELD_TITLE);
    const linkField: string = readRequiredFieldName(fields, LINK_FIELD_TITLE);
    const linkLabelField: string = readRequiredFieldName(fields, LINK_LABEL_FIELD_TITLE);
    const showQrField: string = readRequiredFieldName(fields, SHOW_QR_FIELD_TITLE);
    const qrImageField: string = readRequiredFieldName(fields, QR_IMAGE_FIELD_TITLE);
    const employeeTypeField: string = readRequiredFieldName(fields, EMPLOYEE_TYPE_FIELD_NAME);
    const hasACarField: string = readRequiredFieldName(fields, HAS_A_CAR_FIELD_NAME);
    const sensitiveRoleField: string = readRequiredFieldName(fields, SENSITIVE_ROLE_FIELD_NAME);
    const selectedFields: string[] = [
      'Id',
      'Title',
      'Created',
    //  `${clusterField}/Title`,
      dayField,
      statusField,
      textField,
      linkField,
      linkLabelField,
      showQrField,
      qrImageField,
      employeeTypeField,
      hasACarField,
      sensitiveRoleField
    ];
    const filter: string = encodeURIComponent(
      `${statusField} eq '${PUBLISHED_STATUS}' and ${dayField} le ${currentDay}`
    );
    const query: string =
      `?$select=${encodeURIComponent(selectedFields.join(','))}` +
     // `&$expand=${encodeURIComponent(clusterField)}` +
      `&$filter=${filter}&$orderby=Created desc&$top=5000`;
    const items: IListItem[] = await this._getAllItems<IListItem>(
      `${this._listItemsUrl()}${query}`,
      TIPS_LIST_TITLE
    );

    const resolvedTips: IResolvedTip[] = (await Promise.all(items
      .filter((item: IListItem) =>
        item[statusField] === PUBLISHED_STATUS &&
        readDay(item[dayField]) <= currentDay &&
        taskMatchesJourneyEligibility(eligibility, {
          employeeTypeOptions: readTaskEmployeeTypeOptions(item[employeeTypeField]),
          hasACar: readEligibilityFlag(item[hasACarField], HAS_A_CAR_FIELD_NAME),
          sensitiveRole: readEligibilityFlag(item[sensitiveRoleField], SENSITIVE_ROLE_FIELD_NAME)
        })
      )
      .map(async (item: IListItem) => {
        const showQr: boolean = readShowQr(item[showQrField]);
        let qrImageUrl: string | undefined = showQr
          ? readQrImageUrl(item[qrImageField], this._webUrl)
          : undefined;
        let qrImageError: string | undefined;
        if (qrImageUrl) {
          try {
            qrImageUrl = await resolveSharePointImageUrl(
              this._spHttpClient,
              qrImageUrl,
              this._webUrl
            );
          } catch (error) {
            qrImageUrl = undefined;
            qrImageError = 'לא ניתן לטעון את תמונת ה-QR. בדקו את הקישור ואת הרשאות הגישה.';
            console.error(`Could not resolve the QR image for tip ${String(item.Id)}.`, error);
          }
        }
        const linkLabel: string | undefined = readOptionalText(
          item[linkLabelField],
          LINK_LABEL_FIELD_TITLE
        );
        const link: string | undefined = readOptionalTipLink(item[linkField], this._webUrl);

        return {
          tip: {
            id: readTipId(item.Id),
            title: readRequiredText(item.Title, 'Title'),
            text: readTipText(item[textField]),
            day: readDay(item[dayField]),
       //     category: readLookupTitle(item[clusterField]),
            link,
            linkLabel,
            showQr,
            qrImageUrl,
            qrImageError
          },
          createdAt: readCreatedDate(item.Created)
        };
      })))
      .sort((first: IResolvedTip, second: IResolvedTip) =>
        second.createdAt.getTime() - first.createdAt.getTime() ||
        second.tip.id - first.tip.id
      );
    return resolvedTips.map((resolvedTip: IResolvedTip) => resolvedTip.tip);
  }

  public async recordTipRead(
    journeyId: number,
    tipId: number,
    tipTitle: string,
    journeyDay: number
  ): Promise<void> {
    if (!Number.isInteger(journeyId) || journeyId < 1) {
      throw new Error('The onboarding journey ID is invalid.');
    }
    if (!Number.isInteger(tipId) || tipId < 1) {
      throw new Error('The onboarding tip ID is invalid.');
    }
    if (!Number.isInteger(journeyDay) || journeyDay < 0) {
      throw new Error('The onboarding journey day at tip read is invalid.');
    }
    const title: string = tipTitle.trim();
    if (!title) {
      throw new Error('A tip title is required to record a tip read.');
    }

    const item: Record<string, number | string> = {
      Title: title,
      JourneyId: journeyId,
      TipId: tipId,
      JourneyDayAtRead: journeyDay,
      DateTipRead: new Date().toISOString()
    };
    const response = await this._spHttpClient.post(
      this._listItemsUrl(TIP_READS_LIST_TITLE),
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: ACCEPT_HEADER,
          'Content-Type': 'application/json;odata=nometadata'
        },
        body: JSON.stringify(item)
      }
    );

    if (!response.ok) {
      throw new Error(
        `Could not create a ${TIP_READS_LIST_TITLE} item (${response.status} ${response.statusText}).`
      );
    }
  }

  public async getReadTipIds(journeyId: number): Promise<number[]> {
    if (!Number.isInteger(journeyId) || journeyId < 1) {
      throw new Error('The onboarding journey ID is invalid.');
    }

    const filter: string = encodeURIComponent(`JourneyId eq ${journeyId}`);
    const url: string = `${this._listItemsUrl(TIP_READS_LIST_TITLE)}` +
      `?$select=TipId&$filter=${filter}&$top=5000`;
    const items: IReadTipItem[] = await this._getAllItems<IReadTipItem>(
      url,
      TIP_READS_LIST_TITLE
    );
    console.log(`Retrieved ${items.length} read tip IDs for journey ${journeyId}.`);
    return Array.from(new Set(items.map((item: IReadTipItem) => readTipId(item.TipId))));
  }

  private async _getFieldNames(): Promise<Map<string, string>> {
    const url: string = `${this._listUrl()}/fields?$select=Title,EntityPropertyName&$top=5000`;
    const fields: IListField[] = await this._getAllItems<IListField>(
      url,
      `${TIPS_LIST_TITLE} fields`
    );
    const titles: string[] = [
      //CLUSTER_FIELD_TITLE,
      DAY_FIELD_TITLE,
      STATUS_FIELD_TITLE,
      TEXT_FIELD_TITLE,
      LINK_FIELD_TITLE,
      LINK_LABEL_FIELD_TITLE,
      SHOW_QR_FIELD_TITLE,
      QR_IMAGE_FIELD_TITLE,
      EMPLOYEE_TYPE_FIELD_NAME,
      HAS_A_CAR_FIELD_NAME,
      SENSITIVE_ROLE_FIELD_NAME
    ];
    const fieldNames: Map<string, string> = new Map<string, string>();

    titles.forEach((title: string) => {
      const matches: IListField[] = fields.filter(
        (field: IListField) => field.Title === title || field.EntityPropertyName === title
      );
      if (matches.length !== 1 || !matches[0].EntityPropertyName) {
        throw new Error(`Could not uniquely resolve the "${title}" field in ${TIPS_LIST_TITLE}.`);
      }
      fieldNames.set(title, matches[0].EntityPropertyName);
    });

    return fieldNames;
  }

  private _listUrl(listTitle: string = TIPS_LIST_TITLE): string {
    const escapedTitle: string = listTitle.replace(/'/g, "''");
    return `${this._webUrl}/_api/web/lists/GetByTitle('${escapedTitle}')`;
  }

  private _listItemsUrl(listTitle: string = TIPS_LIST_TITLE): string {
    return `${this._listUrl(listTitle)}/items`;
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
