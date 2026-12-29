import { SPHttpClient } from '@microsoft/sp-http';
import { IOnboardingProgress, OnboardingGender } from './IOnboardingProgress';
import { IOnboardingProgressService } from './IOnboardingProgressService';
import {
  calculateOnboardingProgress,
  IOnboardingFreezePeriod
} from './calculateOnboardingProgress';
import {
  readEligibilityFlag,
  readJourneyEmployeeType
} from './employeeTypeEligibility';

interface IProgressListItem {
  Id: number;
  StartDate?: string;
  EndDate?: string;
  Gender?: unknown;
  EmployeeType?: unknown;
  HasACar?: unknown;
  SensitiveRole?: unknown;
}

interface ISharePointCollection<T> {
  value: T[];
  '@odata.nextLink'?: string;
  'odata.nextLink'?: string;
}

interface IListField {
  Title: string;
  EntityPropertyName?: string;
}

interface IFreezePeriodListItem {
  FreezeStartDate?: unknown;
  FreezeEndDate?: unknown;
}

const LIST_TITLE: string = 'NTA_OB_Journeys';
const FREEZE_PERIODS_LIST_TITLE: string = 'NTA_OB_FreezePeriods';
const SHAREPOINT_ACCEPT_HEADER: string = 'application/json;odata=nometadata';

function normalizeGender(value: unknown): OnboardingGender | undefined {
  if (typeof value !== 'string') {
    return undefined;
  }
  const gender: string = value.trim().toLowerCase();
  return gender === 'male' || gender === 'female' ? gender : undefined;
}

export default class SharePointOnboardingProgressService implements IOnboardingProgressService {
  private readonly _webUrl: string;

  public constructor(
    private readonly _spHttpClient: SPHttpClient,
    webUrl: string
  ) {
    this._webUrl = webUrl.replace(/\/$/, '');
  }

  public async getForUser(userEmail: string): Promise<IOnboardingProgress> {
    console.log(`Fetching onboarding progress for user: ${userEmail}`);
    const normalizedEmail: string = userEmail.trim();
    if (!normalizedEmail) {
      throw new Error('The current SharePoint user email is unavailable.');
    }

    const escapedEmail: string = normalizedEmail.replace(/'/g, "''");
    const filter: string = encodeURIComponent(`SPUser/EMail eq '${escapedEmail}'`);
    const url: string = `${this._webUrl}/_api/web/lists/GetByTitle('${LIST_TITLE}')/items` +
      `?$select=Id,StartDate,EndDate,Gender,EmployeeType,HasACar,SensitiveRole,SPUser/EMail` +
      `&$expand=SPUser&$filter=${filter}&$top=2`;
    const response = await this._spHttpClient.get(
      url,
      SPHttpClient.configurations.v1,
      { headers: { Accept: SHAREPOINT_ACCEPT_HEADER } }
    );

    if (!response.ok) {
      throw new Error(
        `Could not read the ${LIST_TITLE} list (${response.status} ${response.statusText}).`
      );
    }

    console.log(`Successfully fetched onboarding progress for user: ${userEmail}`);
    const result = await response.json() as { value: IProgressListItem[] };
    if (!result.value || result.value.length === 0) {
      throw new Error(`No ${LIST_TITLE} record was found for the current SharePoint user.`);
    }
    if (result.value.length > 1) {
      throw new Error(`More than one ${LIST_TITLE} record exists for the current SharePoint user.`);
    }

    const startDateValue: string | undefined = result.value[0].StartDate;
    if (!startDateValue) {
      throw new Error(`The ${LIST_TITLE} record has no StartDate value.`);
    }

    const startDate: Date = new Date(startDateValue);
    if (Number.isNaN(startDate.getTime())) {
      throw new Error(`The ${LIST_TITLE} StartDate value is invalid.`);
    }

    const endDateValue: string | undefined = result.value[0].EndDate;


    const freezePeriods: IOnboardingFreezePeriod[] = await this._getFreezePeriods(
      result.value[0].Id
    );
    const calculatedProgress = calculateOnboardingProgress(
      endDateValue,
      startDateValue,
      freezePeriods
    );

    console.log("calculatedProgress", calculatedProgress);
    return {
      journeyId: result.value[0].Id,
      startDate,
      currentDay: calculatedProgress.currentDay,
      isFrozen: calculatedProgress.isFrozen,
      isComplete: calculatedProgress.isComplete,
      gender: normalizeGender(result.value[0].Gender),
      employeeType: readJourneyEmployeeType(result.value[0].EmployeeType),
      hasACar: readEligibilityFlag(result.value[0].HasACar, 'HasACar'),
      sensitiveRole: readEligibilityFlag(result.value[0].SensitiveRole, 'SensitiveRole')
    };
  }

  private async _getFreezePeriods(journeyId: number): Promise<IOnboardingFreezePeriod[]> {
    const fieldsUrl: string = `${this._webUrl}/_api/web/lists/GetByTitle('${FREEZE_PERIODS_LIST_TITLE}')/fields` +
      '?$select=Title,EntityPropertyName&$top=5000';
    const fields: IListField[] = await this._getAllItems<IListField>(
      fieldsUrl,
      `${FREEZE_PERIODS_LIST_TITLE} fields`
    );
    const resolveFieldName = (title: string): string => {
      const matches: IListField[] = fields.filter((field: IListField) => field.Title === title);
      if (matches.length !== 1 || !matches[0].EntityPropertyName) {
        throw new Error(
          `Could not uniquely resolve the "${title}" field in the ${FREEZE_PERIODS_LIST_TITLE} list.`
        );
      }
      return matches[0].EntityPropertyName;
    };
    const journeyField: string = resolveFieldName('UserJourney');
    const startField: string = resolveFieldName('FreezeStartDate');
    const endField: string = resolveFieldName('FreezeEndDate');
    const select: string = encodeURIComponent(
      `${journeyField}Id,${startField},${endField}`
    );
    const filter: string = encodeURIComponent(`${journeyField}Id eq ${journeyId}`);
    const itemsUrl: string = `${this._webUrl}/_api/web/lists/GetByTitle('${FREEZE_PERIODS_LIST_TITLE}')/items` +
      `?$select=${select}&$filter=${filter}&$top=5000`;
    const items: IFreezePeriodListItem[] = await this._getAllItems<IFreezePeriodListItem>(
      itemsUrl,
      FREEZE_PERIODS_LIST_TITLE
    );

    return items.map((item: IFreezePeriodListItem) => {
      if (typeof item.FreezeStartDate !== 'string' || !item.FreezeStartDate.trim()) {
        throw new Error(`A ${FREEZE_PERIODS_LIST_TITLE} item has no valid FreezeStartDate.`);
      }
      if (
        item.FreezeEndDate !== undefined &&
        item.FreezeEndDate !== null &&
        typeof item.FreezeEndDate !== 'string'
      ) {
        throw new Error(`A ${FREEZE_PERIODS_LIST_TITLE} item has an invalid FreezeEndDate.`);
      }
      return {
        freezeStartDate: item.FreezeStartDate,
        freezeEndDate: typeof item.FreezeEndDate === 'string' ? item.FreezeEndDate : undefined
      };
    });
  }

  private async _getAllItems<T>(url: string, sourceName: string): Promise<T[]> {
    const items: T[] = [];
    let nextUrl: string | undefined = url;
    while (nextUrl) {
      const response = await this._spHttpClient.get(
        nextUrl,
        SPHttpClient.configurations.v1,
        { headers: { Accept: SHAREPOINT_ACCEPT_HEADER } }
      );
      if (!response.ok) {
        throw new Error(
          `Could not read ${sourceName} (${response.status} ${response.statusText}).`
        );
      }
      const result = await response.json() as ISharePointCollection<T>;
      if (!Array.isArray(result.value)) {
        throw new Error(`The ${sourceName} response did not contain a valid item collection.`);
      }
      items.push(...result.value);
      nextUrl = result['@odata.nextLink'] || result['odata.nextLink'];
    }
    return items;
  }
}
