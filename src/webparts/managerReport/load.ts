import { MSGraphClientV3, SPHttpClient } from '@microsoft/sp-http';
import { IJourney, IRow, report } from './report';
import { readOptionalOnboardingTaskContentUrl } from '../../services/onboarding/readOnboardingTaskContentUrl';
import {
  readEligibilityFlag,
  readTaskEmployeeTypeOptions
} from '../../services/onboarding/employeeTypeEligibility';

interface IField { Title:string; EntityPropertyName:string }
interface IPage<T> { value:T[]; '@odata.nextLink'?:string; 'odata.nextLink'?:string }
type Item = Record<string, unknown>;

interface IGraphUser {
  onPremisesExtensionAttributes?: {
    extensionAttribute7?: unknown;
  };
}

interface IGraphUsersResponse {
  value?: IGraphUser[];
}

interface IGraphBatchResponseItem {
  id: string;
  status: number;
  body?: IGraphUsersResponse;
}

interface IGraphBatchResponse {
  responses?: IGraphBatchResponseItem[];
}

interface IUserRoleLookup {
  email: string;
  key: string;
}

function group<T>(items:Item[], field:string, convert:(item:Item)=>T):Map<number,T[]> {
  const groups = new Map<number,T[]>();
  for (const item of items) {
    const id = Number(item[field+'Id']);
    if (!id) continue;
    const list = groups.get(id) || [];
    list.push(convert(item));
    groups.set(id,list);
  }
  return groups;
}

async function getExtensionAttribute7ByEmail(
  graphClient: MSGraphClientV3,
  journeys: IJourney[]
): Promise<Map<string, string>> {
  const usersByEmail: Map<string, IUserRoleLookup> = new Map<string, IUserRoleLookup>();
  journeys.forEach((journey: IJourney) => {
    const email: string | undefined = journey.SPUser?.EMail?.trim();
    if (!email) {
      return;
    }
    const key: string = email.toLowerCase();
    if (!usersByEmail.has(key)) {
      usersByEmail.set(key, { email, key });
    }
  });

  const users: IUserRoleLookup[] = Array.from(usersByEmail.values());
  const roles: Map<string, string> = new Map<string, string>();
  const batchSize: number = 20;
  for (let offset: number = 0; offset < users.length; offset += batchSize) {
    const batch: IUserRoleLookup[] = users.slice(offset, offset + batchSize);
    const requests = batch.map((user: IUserRoleLookup, index: number) => ({
      id: String(index + 1),
      method: 'GET',
      url: `/users?$filter=${encodeURIComponent(
        `mail eq '${user.email.replace(/'/g, "''")}'`
      )}&$select=onPremisesExtensionAttributes`
    }));
    const result = await graphClient.api('/$batch').post({
      requests
    }) as IGraphBatchResponse;
    if (!Array.isArray(result.responses)) {
      throw new Error('Microsoft Graph returned an invalid user batch response.');
    }

    const responsesById: Map<string, IGraphBatchResponseItem> =
      new Map<string, IGraphBatchResponseItem>();
    result.responses.forEach((response: IGraphBatchResponseItem) =>
      responsesById.set(response.id, response)
    );
    for (let index: number = 0; index < batch.length; index++) {
      const response: IGraphBatchResponseItem | undefined = responsesById.get(String(index + 1));
      const user: IUserRoleLookup = batch[index];
      if (!response) {
        throw new Error(`Microsoft Graph did not return a response for ${user.email}.`);
      }
      if (response.status < 200 || response.status >= 300) {
        throw new Error(
          `Could not read ExtensionAttribute7 for ${user.email} from Microsoft Graph ` +
          `(${response.status}). Verify that User.Read.All has admin consent.`
        );
      }

      const graphUsers: IGraphUser[] | undefined = response.body?.value;
      if (!Array.isArray(graphUsers)) {
        throw new Error(`Microsoft Graph returned an invalid user profile for ${user.email}.`);
      }
      if (graphUsers.length > 1) {
        throw new Error(`More than one Microsoft Graph user matched ${user.email}.`);
      }

      const value: unknown = graphUsers[0]?.onPremisesExtensionAttributes?.extensionAttribute7;
      if (value !== undefined && value !== null && typeof value !== 'string') {
        throw new Error(`ExtensionAttribute7 for ${user.email} contains an invalid value.`);
      }
      const role: string = typeof value === 'string' ? value.trim() : '';
      if (role) {
        roles.set(user.key, role);
      }
    }
  }
  return roles;
}

export async function load(
  client: SPHttpClient,
  web: string,
  graphClient: MSGraphClientV3
): Promise<IRow[]> {
  async function read<T>(list:string, query:string):Promise<T[]> {
    let url = web+"/_api/web/lists/GetByTitle('NTA_OB_"+list+"')/"+query+'&$top=2000';
    const rows:T[] = [];
    while (url) {
      const response = await client.get(url,SPHttpClient.configurations.v1,
        {headers:{Accept:'application/json;odata=nometadata','odata-version':''}});
      if (!response.ok) throw new Error(list+' ('+response.status+')');
      const page:IPage<T> = await response.json();
      rows.push(...page.value);
      url = page['odata.nextLink'] || page['@odata.nextLink'] || '';
    }
    return rows;
  }
  async function fields(list:string, titles:string[]):Promise<string[]> {
    const all = await read<IField>(list,'fields?$select=Title,EntityPropertyName');
    return titles.map(title=>{
      const field = all.find(f=>f.Title===title || f.EntityPropertyName===title);
      if (!field?.EntityPropertyName) throw new Error(list+' / '+title);
      return field.EntityPropertyName;
    });
  }
  const [[status,cluster,daysOpen],[journey,task],[user,start,end]] = await Promise.all([
    fields('Tasks',['מצב פרסום','אשכול','AmountOfDaysOpen']),fields('TaskCompletions',['Journey','Task']),
    fields('FreezePeriods',['UserJourney','FreezeStartDate','FreezeEndDate'])
  ]);
  const [journeys,tasks,done,freeze] = await Promise.all([
    read<IJourney>(
      'Journeys',
      'items?$select=Id,StartDate,EndDate,IsActive,SPUser/Id,SPUser/Title,' +
      'SPUser/EMail,SPUser/Department,SPUser/JobTitle,EmployeeType,HasACar,SensitiveRole' +
      '&$expand=SPUser' +
      '&$filter=SPUser/Id ne null'
    ),
    read<Item>('Tasks','items?$select=Id,Title,DayInJourney,ContentUrl,EmployeeType,HasACar,SensitiveRoleOnly,'+daysOpen+','+status+','+cluster+'/Title&$expand='+cluster),
    read<Item>('TaskCompletions','items?$select='+journey+'Id,'+task+'Id'),
    read<Item>('FreezePeriods','items?$select='+user+'Id,'+start+','+end)
  ]);
  const extensionAttribute7ByEmail: Map<string, string> =
    await getExtensionAttribute7ByEmail(graphClient, journeys);
  const journeysWithRoles: IJourney[] = journeys.map((journey: IJourney) => ({
    ...journey,
    extensionAttribute7: journey.SPUser?.EMail
      ? extensionAttribute7ByEmail.get(journey.SPUser.EMail.trim().toLowerCase())
      : undefined
  }));
  return report(journeysWithRoles,tasks.map(t=>({
    id:Number(t.Id),title:String(t.Title || ''),isPublished:t[status]==='פורסם',
    clusterName:(t[cluster] as {Title?:string}|null)?.Title || 'ללא אשכול',
    url:readOptionalOnboardingTaskContentUrl(t.ContentUrl,web),
    employeeTypeOptions:readTaskEmployeeTypeOptions(t.EmployeeType),
    hasACar:readEligibilityFlag(t.HasACar,'HasACar'),
    sensitiveRole:readEligibilityFlag(t.SensitiveRoleOnly,'SensitiveRoleOnly'),
    amountOfDaysOpen:
      typeof t[daysOpen] === 'number' && Number.isInteger(t[daysOpen]) && t[daysOpen] >= 0
        ? t[daysOpen] as number
        : 0,
    journeyDay:
      t.DayInJourney === null || t.DayInJourney === undefined
        ? undefined
        : Number(t.DayInJourney)
  })),group(freeze,user,f=>({freezeStartDate:String(f[start]),freezeEndDate:f[end] as string|null})),
  group(done,journey,d=>({taskId:Number(d[task+'Id'])})));
}