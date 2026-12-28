import { SPHttpClient } from '@microsoft/sp-http';
import { IJourney, IRow, report } from './report';
import { readOptionalOnboardingTaskContentUrl } from '../../services/onboarding/readOnboardingTaskContentUrl';

interface IField { Title:string; EntityPropertyName:string }
interface IPage<T> { value:T[]; '@odata.nextLink'?:string; 'odata.nextLink'?:string }
type Item = Record<string, unknown>;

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

export async function load(client:SPHttpClient, web:string):Promise<IRow[]> {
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
      'SPUser/EMail,SPUser/Department,SPUser/JobTitle' +
      '&$expand=SPUser' +
      '&$filter=SPUser/Id ne null'
    ),
    read<Item>('Tasks','items?$select=Id,Title,DayInJourney,ContentUrl,'+daysOpen+','+status+','+cluster+'/Title&$expand='+cluster),
    read<Item>('TaskCompletions','items?$select='+journey+'Id,'+task+'Id'),
    read<Item>('FreezePeriods','items?$select='+user+'Id,'+start+','+end)
  ]);
  return report(journeys,tasks.map(t=>({
    id:Number(t.Id),title:String(t.Title || ''),isPublished:t[status]==='פורסם',
    clusterName:(t[cluster] as {Title?:string}|null)?.Title || 'ללא אשכול',
    url:readOptionalOnboardingTaskContentUrl(t.ContentUrl,web),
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