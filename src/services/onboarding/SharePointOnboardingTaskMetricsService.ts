import { SPHttpClient } from '@microsoft/sp-http';
import { IOnboardingTask } from './IOnboardingTask';
import { IOnboardingTaskMetrics } from './IOnboardingTaskMetrics';
import { IOnboardingTaskMetricsService } from './IOnboardingTaskMetricsService';
import { IOnboardingTasksService } from './IOnboardingTasksService';
import {
  readOnboardingTaskContentUrl,
  readOptionalOnboardingTaskContentUrl
} from './readOnboardingTaskContentUrl';
import { resolveSharePointImageUrl } from '../sharepoint/resolveSharePointImageUrl';
import {
  calculateOnboardingTaskMetrics,
  ICompletedTaskReference,
  ITaskMetricCandidate
} from './calculateOnboardingTaskMetrics';
import {
  readTaskEmployeeTypeOptions,
  readEligibilityFlag,
  taskMatchesJourneyEligibility,
  IJourneyTaskEligibility
} from './employeeTypeEligibility';

interface IListField {
  Title: string;
  EntityPropertyName?: string;
}

interface ISharePointCollection<T> {
  value: T[];
  '@odata.nextLink'?: string;
  'odata.nextLink'?: string;
}

interface ITaskListItem {
  Id: number;
  Title?: unknown;
  Created?: unknown;
  [fieldName: string]: unknown;
}

interface ITaskCompletionListItem {
  Id: number;
  [fieldName: string]: unknown;
}

interface ITaskVersion {
  Created?: unknown;
  [fieldName: string]: unknown;
}

interface ICreatedTaskCompletion {
  Id?: unknown;
  ID?: unknown;
}

interface IOnboardingJourneyData {
  taskDayField: string;
  taskAmountOfDaysOpenField: string;
  taskStatusField: string;
  taskDurationField: string;
  taskClusterField: string;
  taskContentTypeField?: string;
  taskLookupIdField: string;
  tasks: ITaskListItem[];
  completions: ITaskCompletionListItem[];
}

const TASKS_LIST_TITLE: string = 'NTA_OB_Tasks';
const COMPLETIONS_LIST_TITLE: string = 'NTA_OB_TaskCompletions';
const PUBLISHED_STATUS: string = 'פורסם';
const TASK_DAY_FIELD_NAME: string = 'DayInJourney';
const TASK_AMOUNT_OF_DAYS_OPEN: string = 'ימים למשימה';
const TASK_STATUS_FIELD_TITLE: string = 'מצב פרסום';
const TASK_DURATION_FIELD_TITLE: string = 'משך';
const TASK_CLUSTER_FIELD_TITLE: string = 'אשכול';
const TASK_CONTENT_TYPE_FIELD_TITLE: string = 'סיווג התוכן';
const TASK_CONTENT_URL_FIELD_NAME: string = 'ContentUrl';
const TASK_ICON_URL_FIELD_NAME: string = 'LongIconUrl';
const TASK_EMPLOYEE_TYPE_FIELD_NAME: string = 'EmployeeType';
const TASK_HAS_A_CAR_FIELD_NAME: string = 'HasACar';
const TASK_SENSITIVE_ROLE_FIELD_NAME: string = 'SensitiveRoleOnly';
const COMPLETION_JOURNEY_FIELD_TITLE: string = 'Journey';
const COMPLETION_TASK_FIELD_TITLE: string = 'Task';
const COMPLETION_JOURNEY_DAY_FIELD_TITLE: string = 'JourneyDayAtComplete';
const COMPLETION_DATE_FIELD_TITLE: string = 'CompletionDate';
const SHAREPOINT_ACCEPT_HEADER: string = 'application/json;odata=nometadata';

function readOptionalNumber(value: unknown, fieldTitle: string): number | undefined {
  if (value === null || value === undefined) {
    return undefined;
  }
  if (typeof value !== 'number' || !Number.isFinite(value)) {
    throw new Error(`The ${fieldTitle} field contains a non-numeric value.`);
  }
  return value;
}

function readOptionalWholeNumber(value: unknown, fieldTitle: string): number | undefined {
  const parsedValue: number | undefined = readOptionalNumber(value, fieldTitle);
  if (parsedValue !== undefined && !Number.isInteger(parsedValue)) {
    throw new Error(`The ${fieldTitle} field must contain a whole number.`);
  }
  return parsedValue;
}

function readRequiredNumber(value: unknown, fieldTitle: string): number {
  const parsedValue: number | undefined = readOptionalNumber(value, fieldTitle);
  if (parsedValue === undefined || !Number.isInteger(parsedValue) || parsedValue < 0) {
    throw new Error(`The ${fieldTitle} field must contain a non-negative whole number.`);
  }
  return parsedValue;
}

function readRequiredText(value: unknown, fieldTitle: string): string {
  if (typeof value !== 'string' || !value.trim()) {
    throw new Error(`The ${fieldTitle} field is empty or invalid.`);
  }
  return value.trim();
}

function readOptionalText(value: unknown, fieldTitle: string): string | undefined {
  if (value === null || value === undefined) {
    return undefined;
  }
  if (typeof value !== 'string') {
    throw new Error(`The ${fieldTitle} field contains an invalid value.`);
  }
  return value.trim() || undefined;
}

function readOptionalTaskIconUrl(value: unknown, baseUrl: string): string | undefined {
  if (value === null || value === undefined || value === '') {
    return undefined;
  }
  if (
    typeof value === 'object' &&
    value !== null &&
    'Url' in value &&
    typeof value.Url === 'string' &&
    !value.Url.trim()
  ) {
    return undefined;
  }
  return readOnboardingTaskContentUrl(value, baseUrl);
}

function readCreatedDate(value: unknown): Date {
  if (typeof value !== 'string') {
    throw new Error('A task item has no valid SharePoint Created date.');
  }
  const createdAt: Date = new Date(value);
  if (Number.isNaN(createdAt.getTime())) {
    throw new Error('A task item has an invalid SharePoint Created date.');
  }
  return createdAt;
}

function readLookupTitle(value: unknown, fieldTitle: string): string {
  if (
    typeof value !== 'object' ||
    value === null ||
    !('Title' in value) ||
    typeof value.Title !== 'string' ||
    !value.Title.trim()
  ) {
    throw new Error(`The ${fieldTitle} lookup does not contain a title.`);
  }
  return value.Title;
}

export default class SharePointOnboardingTaskMetricsService implements
  IOnboardingTaskMetricsService,
  IOnboardingTasksService {
  private readonly _webUrl: string;

  public constructor(
    private readonly _spHttpClient: SPHttpClient,
    webUrl: string
  ) {
    this._webUrl = webUrl.replace(/\/$/, '');
  }

  public async getForJourney(
    journeyId: number,
    currentDay: number,
    eligibility: IJourneyTaskEligibility
  ): Promise<IOnboardingTaskMetrics> {
    console.log(`Fetching onboarding task metrics for journey: ${journeyId}, currentDay: ${currentDay}`);
    if (!Number.isFinite(currentDay) || currentDay < 1) {
      throw new Error('The current onboarding journey day is invalid.');
    }

    const journeyData: IOnboardingJourneyData = await this._getJourneyData(journeyId, true);
    if (!journeyData.taskContentTypeField) {
      throw new Error(`The SharePoint field "${TASK_CONTENT_TYPE_FIELD_TITLE}" was not resolved.`);
    }
    const taskContentTypeField: string = journeyData.taskContentTypeField;
    const tasks: ITaskMetricCandidate[] = journeyData.tasks.map((task: ITaskListItem) => ({
      id: task.Id,
      title: readRequiredText(task.Title, 'Title'),
      taskContentType: readOptionalText(
        task[taskContentTypeField],
        TASK_CONTENT_TYPE_FIELD_TITLE
      ),
      isPublished: task[journeyData.taskStatusField] === PUBLISHED_STATUS,
      clusterName: readLookupTitle(task[journeyData.taskClusterField], TASK_CLUSTER_FIELD_TITLE),
      journeyDay: readOptionalWholeNumber(task[journeyData.taskDayField], TASK_DAY_FIELD_NAME),
      amountOfDaysOpen: readOptionalWholeNumber(
        task[journeyData.taskAmountOfDaysOpenField],
        TASK_AMOUNT_OF_DAYS_OPEN
      ) ?? 0,
      duration: readOptionalNumber(task[journeyData.taskDurationField], TASK_DURATION_FIELD_TITLE),
      employeeTypeOptions: readTaskEmployeeTypeOptions(
        task[TASK_EMPLOYEE_TYPE_FIELD_NAME]
      ),
      hasACar: readEligibilityFlag(task[TASK_HAS_A_CAR_FIELD_NAME], 'HasACar'),
      sensitiveRole: readEligibilityFlag(
        task[TASK_SENSITIVE_ROLE_FIELD_NAME],
        'SensitiveRoleOnly'
      ),
      url: task[journeyData.taskStatusField] === PUBLISHED_STATUS
        ? readOptionalOnboardingTaskContentUrl(
          task[TASK_CONTENT_URL_FIELD_NAME],
          this._webUrl
        )
        : undefined
    }));
    const completedTaskIds: Set<number> = this._readCompletedTaskIds(
      journeyData.completions,
      journeyData.taskLookupIdField
    );
    const completions: ICompletedTaskReference[] = Array.from(completedTaskIds).map(
      (taskId: number) => ({ taskId })
    );

    return calculateOnboardingTaskMetrics(tasks, completions, currentDay, eligibility);
  }

  public async getIncompleteForJourney(
    journeyId: number,
    eligibility: IJourneyTaskEligibility
  ): Promise<IOnboardingTask[]> {
    const journeyData: IOnboardingJourneyData = await this._getJourneyData(journeyId, true);
    if (!journeyData.taskContentTypeField) {
      throw new Error(`The SharePoint field "${TASK_CONTENT_TYPE_FIELD_TITLE}" was not resolved.`);
    }
    const taskContentTypeField: string = journeyData.taskContentTypeField;
    const completedTaskIds: Set<number> = this._readCompletedTaskIds(
      journeyData.completions,
      journeyData.taskLookupIdField
    );

    const incompleteTasks: ITaskListItem[] = journeyData.tasks
      .filter((task: ITaskListItem) =>
        task[journeyData.taskStatusField] === PUBLISHED_STATUS &&
        !completedTaskIds.has(task.Id) &&
        taskMatchesJourneyEligibility(eligibility, {
          employeeTypeOptions: readTaskEmployeeTypeOptions(
            task[TASK_EMPLOYEE_TYPE_FIELD_NAME]
          ),
          hasACar: readEligibilityFlag(task[TASK_HAS_A_CAR_FIELD_NAME], 'HasACar'),
          sensitiveRole: readEligibilityFlag(
            task[TASK_SENSITIVE_ROLE_FIELD_NAME],
            'SensitiveRoleOnly'
          )
        })
      );
    const scheduleChangeResults: Array<{ taskId: number; changedToday: boolean }> =
      await Promise.all(incompleteTasks.map(async (task: ITaskListItem) => ({
        taskId: task.Id,
        changedToday: await this._didScheduleChangeToday(task, journeyData)
      })));
    const scheduleChangedTodayIds: Set<number> = new Set<number>(
      scheduleChangeResults
        .filter((result: { taskId: number; changedToday: boolean }) => result.changedToday)
        .map((result: { taskId: number; changedToday: boolean }) => result.taskId)
    );

    return Promise.all(incompleteTasks.map(async (task: ITaskListItem) => {
      const duration: number | undefined = readOptionalNumber(
        task[journeyData.taskDurationField],
        TASK_DURATION_FIELD_TITLE
      );
      if (duration !== undefined && duration < 0) {
        throw new Error('The משך field cannot contain a negative value.');
      }

      let iconUrl: string | undefined = readOptionalTaskIconUrl(
        task[TASK_ICON_URL_FIELD_NAME],
        this._webUrl
      );
      if (iconUrl) {
        try {
          iconUrl = await resolveSharePointImageUrl(this._spHttpClient, iconUrl, this._webUrl);
        } catch (error) {
          iconUrl = undefined;
          console.error(`Could not resolve the icon image for onboarding task ${task.Id}.`, error);
        }
      }

      return {
        id: task.Id,
        title: readRequiredText(task.Title, 'Title'),
        taskContentType: readRequiredText(
          task[taskContentTypeField],
          TASK_CONTENT_TYPE_FIELD_TITLE
        ),
        url: readOptionalOnboardingTaskContentUrl(
          task[TASK_CONTENT_URL_FIELD_NAME],
          this._webUrl
        ),
        journeyDay: readRequiredNumber(task[journeyData.taskDayField], TASK_DAY_FIELD_NAME),
        duration,
        amountOfDaysOpen: readOptionalWholeNumber(
          task[journeyData.taskAmountOfDaysOpenField],
          TASK_AMOUNT_OF_DAYS_OPEN
        ) ?? 0,
        clusterName: readLookupTitle(
          task[journeyData.taskClusterField],
          TASK_CLUSTER_FIELD_TITLE
        ),
        iconUrl,
        createdAt: readCreatedDate(task.Created),
        updatedAt: readCreatedDate(task['Modified']),
        scheduleChangedToday: scheduleChangedTodayIds.has(task.Id)
      };
    }));
  }

  private async _didScheduleChangeToday(
    task: ITaskListItem,
    journeyData: IOnboardingJourneyData
  ): Promise<boolean> {
    const today: Date = new Date();
    const createdAt: Date = readCreatedDate(task.Created);
    if (this._isSameLocalDay(createdAt, today)) {
      return true;
    }

    const modifiedAt: Date = readCreatedDate(task['Modified']);
    if (!this._isSameLocalDay(modifiedAt, today)) {
      return false;
    }

    const selectedFields: string = encodeURIComponent([
      'Created',
      journeyData.taskDayField,
      journeyData.taskAmountOfDaysOpenField
    ].join(','));
    const versionsUrl: string = `${this._listItemsUrl(TASKS_LIST_TITLE)}(${task.Id})/versions` +
      `?$select=${selectedFields}&$top=5000`;
    const versions: ITaskVersion[] = await this._getAllItems<ITaskVersion>(
      versionsUrl,
      `${TASKS_LIST_TITLE} item ${task.Id} version history`
    );
    const orderedVersions: ITaskVersion[] = versions
      .slice()
      .sort((first: ITaskVersion, second: ITaskVersion) =>
        readCreatedDate(first.Created).getTime() - readCreatedDate(second.Created).getTime()
      );

    for (let index: number = 1; index < orderedVersions.length; index++) {
      const currentVersion: ITaskVersion = orderedVersions[index];
      const previousVersion: ITaskVersion = orderedVersions[index - 1];
      if (!this._isSameLocalDay(readCreatedDate(currentVersion.Created), today)) {
        continue;
      }

      const dayChanged: boolean = readRequiredNumber(
        currentVersion[journeyData.taskDayField],
        TASK_DAY_FIELD_NAME
      ) !== readRequiredNumber(
        previousVersion[journeyData.taskDayField],
        TASK_DAY_FIELD_NAME
      );
      const amountChanged: boolean = (readOptionalWholeNumber(
        currentVersion[journeyData.taskAmountOfDaysOpenField],
        TASK_AMOUNT_OF_DAYS_OPEN
      ) || 0) !== (readOptionalWholeNumber(
        previousVersion[journeyData.taskAmountOfDaysOpenField],
        TASK_AMOUNT_OF_DAYS_OPEN
      ) || 0);
      if (dayChanged || amountChanged) {
        return true;
      }
    }
    return false;
  }

  private _isSameLocalDay(firstDate: Date, secondDate: Date): boolean {
    return firstDate.getFullYear() === secondDate.getFullYear() &&
      firstDate.getMonth() === secondDate.getMonth() &&
      firstDate.getDate() === secondDate.getDate();
  }

  public async createCompletion(
    journeyId: number,
    taskId: number,
    taskTitle: string,
    journeyDay: number
  ): Promise<number> {
    this._validateId(journeyId, 'journey');
    this._validateId(taskId, 'task');
    if (!Number.isInteger(journeyDay) || journeyDay < 0) {
      throw new Error('The journey day at completion is invalid.');
    }
    const title: string = taskTitle.trim();
    if (!title) {
      throw new Error('A task title is required to record completion.');
    }
    const completionDate: string = new Date().toISOString();

    const fields: Map<string, string> = await this._getFieldNames(COMPLETIONS_LIST_TITLE, [
      COMPLETION_JOURNEY_FIELD_TITLE,
      COMPLETION_TASK_FIELD_TITLE,
      COMPLETION_JOURNEY_DAY_FIELD_TITLE,
      COMPLETION_DATE_FIELD_TITLE
    ]);
    const journeyLookupIdField: string =
      `${this._getRequiredFieldName(fields, COMPLETION_JOURNEY_FIELD_TITLE)}Id`;
    const taskLookupIdField: string =
      `${this._getRequiredFieldName(fields, COMPLETION_TASK_FIELD_TITLE)}Id`;
    const journeyDayField: string = this._getRequiredFieldName(
      fields,
      COMPLETION_JOURNEY_DAY_FIELD_TITLE
    );
    const completionDateField: string = this._getRequiredFieldName(
      fields,
      COMPLETION_DATE_FIELD_TITLE
    );
    const item: Record<string, number | string> = {
      Title: title,
      [journeyLookupIdField]: journeyId,
      [taskLookupIdField]: taskId,
      [journeyDayField]: journeyDay,
      [completionDateField]: completionDate
    };
    const response = await this._spHttpClient.post(
      this._listItemsUrl(COMPLETIONS_LIST_TITLE),
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: SHAREPOINT_ACCEPT_HEADER,
          'Content-Type': 'application/json;odata=nometadata'
        },
        body: JSON.stringify(item)
      }
    );

    if (!response.ok) {
      throw new Error(
        `Could not create a ${COMPLETIONS_LIST_TITLE} item (${response.status} ${response.statusText}).`
      );
    }

    const createdItem = await response.json() as ICreatedTaskCompletion;
    const completionId: unknown = createdItem.Id !== undefined ? createdItem.Id : createdItem.ID;
    if (typeof completionId !== 'number' || !Number.isInteger(completionId) || completionId < 1) {
      throw new Error(`The created ${COMPLETIONS_LIST_TITLE} item did not return a valid ID.`);
    }
    return completionId;
  }

  public async deleteCompletion(completionId: number): Promise<void> {
    this._validateId(completionId, 'completion');
    const response = await this._spHttpClient.post(
      `${this._listItemsUrl(COMPLETIONS_LIST_TITLE)}(${completionId})`,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: SHAREPOINT_ACCEPT_HEADER,
          'X-HTTP-Method': 'DELETE',
          'IF-MATCH': '*'
        }
      }
    );

    if (!response.ok) {
      throw new Error(
        `Could not delete the ${COMPLETIONS_LIST_TITLE} item (${response.status} ${response.statusText}).`
      );
    }
  }

  private async _getJourneyData(
    journeyId: number,
    includeContentType: boolean = false
  ): Promise<IOnboardingJourneyData> {
    if (!Number.isInteger(journeyId) || journeyId < 1) {
      throw new Error('The current SharePoint journey ID is invalid.');
    }

    const taskFieldTitles: string[] = [
      TASK_STATUS_FIELD_TITLE,
      TASK_DURATION_FIELD_TITLE,
      TASK_CLUSTER_FIELD_TITLE,
      TASK_AMOUNT_OF_DAYS_OPEN
    ];
    if (includeContentType) {
      taskFieldTitles.push(TASK_CONTENT_TYPE_FIELD_TITLE);

    }

    const [taskFields, completionFields] = await Promise.all([
      this._getFieldNames(TASKS_LIST_TITLE, taskFieldTitles),
      this._getFieldNames(COMPLETIONS_LIST_TITLE, [
        COMPLETION_JOURNEY_FIELD_TITLE,
        COMPLETION_TASK_FIELD_TITLE,
      ])
    ]);

    const taskDayField: string = TASK_DAY_FIELD_NAME;
    const taskAmountOfDaysOpenField: string = this._getRequiredFieldName(taskFields, TASK_AMOUNT_OF_DAYS_OPEN);
    const taskStatusField: string = this._getRequiredFieldName(taskFields, TASK_STATUS_FIELD_TITLE);
    const taskDurationField: string = this._getRequiredFieldName(taskFields, TASK_DURATION_FIELD_TITLE);
    const taskClusterField: string = this._getRequiredFieldName(taskFields, TASK_CLUSTER_FIELD_TITLE);
    const taskContentTypeField: string | undefined = includeContentType
      ? this._getRequiredFieldName(taskFields, TASK_CONTENT_TYPE_FIELD_TITLE)
      : undefined;
    const journeyLookupIdField: string =
      `${this._getRequiredFieldName(completionFields, COMPLETION_JOURNEY_FIELD_TITLE)}Id`;
    const taskLookupIdField: string =
      `${this._getRequiredFieldName(completionFields, COMPLETION_TASK_FIELD_TITLE)}Id`;

    const selectedTaskFields: string[] = [
      'Id',
      'Title',
      'Created',
      'Modified',
      taskDayField,
      taskStatusField,
      taskAmountOfDaysOpenField,
      taskDurationField,
      TASK_CONTENT_URL_FIELD_NAME,
      TASK_EMPLOYEE_TYPE_FIELD_NAME,
      TASK_HAS_A_CAR_FIELD_NAME,
      TASK_SENSITIVE_ROLE_FIELD_NAME,
      `${taskClusterField}/Title`
    ];
    if (taskContentTypeField) {
      selectedTaskFields.push(taskContentTypeField);
      selectedTaskFields.push(TASK_ICON_URL_FIELD_NAME);
      selectedTaskFields.push(taskAmountOfDaysOpenField);
    }
    const taskSelect: string = encodeURIComponent(selectedTaskFields.join(','));
    const tasksUrl: string = `${this._listItemsUrl(TASKS_LIST_TITLE)}?` +
      `$select=${taskSelect}&$expand=${encodeURIComponent(taskClusterField)}&$top=5000`;
   
      console.log('tasksUrl', tasksUrl);
   
      const completionSelect: string = encodeURIComponent(
      ['Id', journeyLookupIdField, taskLookupIdField].join(',')
    );
    const completionFilter: string = encodeURIComponent(`${journeyLookupIdField} eq ${journeyId}`);
    const completionsUrl: string = `${this._listItemsUrl(COMPLETIONS_LIST_TITLE)}?` +
      `$select=${completionSelect}&$filter=${completionFilter}&$top=5000`;

    const [tasks, completions] = await Promise.all([
      this._getAllItems<ITaskListItem>(tasksUrl, TASKS_LIST_TITLE),
      this._getAllItems<ITaskCompletionListItem>(completionsUrl, COMPLETIONS_LIST_TITLE)
    ]);

    return {
      taskDayField,
      taskAmountOfDaysOpenField,
      taskStatusField,
      taskDurationField,
      taskClusterField,
      taskContentTypeField,
      taskLookupIdField,
      tasks,
      completions
    };
  }

  private _readCompletedTaskIds(
    completions: ITaskCompletionListItem[],
    taskLookupIdField: string
  ): Set<number> {
    const taskIds: Set<number> = new Set<number>();
    completions.forEach((completion: ITaskCompletionListItem) => {
      const taskId: unknown = completion[taskLookupIdField];
      if (typeof taskId !== 'number' || !Number.isInteger(taskId) || taskId < 1) {
        throw new Error(
          `A ${COMPLETIONS_LIST_TITLE} item for this journey has an invalid Task lookup.`
        );
      }
      taskIds.add(taskId);
    });
    return taskIds;
  }

  private async _getFieldNames(listTitle: string, fieldTitles: string[]): Promise<Map<string, string>> {
    console.log('listTitle', listTitle, 'fieldTitles', fieldTitles);
    const url: string = `${this._listUrl(listTitle)}/fields?$select=Title,EntityPropertyName&$top=5000`;
    const fields: IListField[] = await this._getAllItems<IListField>(url, `${listTitle} fields`);
    const fieldNames: Map<string, string> = new Map<string, string>();

    fieldTitles.forEach((fieldTitle: string) => {
      const matches: IListField[] = fields.filter((field: IListField) => field.Title === fieldTitle);
      if (matches.length !== 1 || !matches[0].EntityPropertyName) {
        throw new Error(
          `Could not uniquely resolve the "${fieldTitle}" field in the ${listTitle} list.`
        );
      }
      fieldNames.set(fieldTitle, matches[0].EntityPropertyName);
    });

    return fieldNames;
  }

  private _getRequiredFieldName(fields: Map<string, string>, title: string): string {
    const fieldName: string | undefined = fields.get(title);
    if (!fieldName) {
      throw new Error(`The SharePoint field "${title}" was not resolved.`);
    }
    return fieldName;
  }

  private _validateId(value: number, entityName: string): void {
    if (!Number.isInteger(value) || value < 1) {
      throw new Error(`The ${entityName} ID is invalid.`);
    }
  }

  private _listUrl(listTitle: string): string {
    const escapedTitle: string = listTitle.replace(/'/g, "''");
    return `${this._webUrl}/_api/web/lists/GetByTitle('${escapedTitle}')`;
  }

  private _listItemsUrl(listTitle: string): string {
    return `${this._listUrl(listTitle)}/items`;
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
