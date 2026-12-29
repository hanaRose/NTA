import { calculateOnboardingProgress, IOnboardingFreezePeriod } from '../../services/onboarding/calculateOnboardingProgress';
import { calculateOnboardingTaskMetrics, ITaskMetricCandidate, ICompletedTaskReference } from '../../services/onboarding/calculateOnboardingTaskMetrics';
import { IOnboardingTaskMetrics } from '../../services/onboarding/IOnboardingTaskMetrics';
import {
  IJourneyTaskEligibility,
  readEligibilityFlag,
  readJourneyEmployeeType
} from '../../services/onboarding/employeeTypeEligibility';

export interface IJourney {
  Id: number;
  StartDate: string;
  EndDate?: string | null;
  IsActive?: boolean | number;
  EmployeeType?: unknown;
  HasACar?: unknown;
  SensitiveRole?: unknown;
  extensionAttribute7?: string;
  SPUser?: { Title: string; Department?: string; JobTitle?: string; EMail?: string };
}
export interface IRow extends IOnboardingTaskMetrics {
  email?: string;
  id: number;
  name: string;
  unit: string;
  role: string;
  date: string;
  day: number;
  status: string;
  percent: number;
}
const calendar = new Intl.DateTimeFormat('sv-SE', {timeZone:'Asia/Jerusalem'});
export function report(journeys: IJourney[], tasks: ITaskMetricCandidate[],
  freezes: Map<number,IOnboardingFreezePeriod[]>, done: Map<number,ICompletedTaskReference[]>,
  now: Date = new Date()): IRow[] {
  const rows: IRow[] = [];
  const today = calendar.format(now);
  for (const j of journeys) {
    if (!j.StartDate) continue;
    const date = calendar.format(new Date(j.StartDate));
    if (date > today) continue;
    const p = calculateOnboardingProgress(j.EndDate || undefined, j.StartDate, freezes.get(j.Id) || [], now);
    if (p.isComplete) continue;
    if ((j.IsActive === false || j.IsActive === 0) && !p.isFrozen) continue;
    const journeyEligibility: IJourneyTaskEligibility = {
      employeeType: readJourneyEmployeeType(j.EmployeeType),
      hasACar: readEligibilityFlag(j.HasACar, 'HasACar'),
      sensitiveRole: readEligibilityFlag(j.SensitiveRole, 'SensitiveRole')
    };
    const m = calculateOnboardingTaskMetrics(
      tasks,
      done.get(j.Id) || [],
      p.currentDay,
      journeyEligibility
    );
    rows.push({...m, id:j.Id, email:j.SPUser?.EMail, name:j.SPUser?.Title || j.SPUser?.EMail || 'מסע ' + j.Id,
      unit:j.SPUser?.Department || 'ללא יחידה',
      role:j.extensionAttribute7 || j.SPUser?.JobTitle || '',
      date:date.split('-').reverse().join('.'), day:p.currentDay,
      status:p.isFrozen ? 'מוקפא' : m.overdueTaskCount ? 'באיחור' : 'בזמן',
      percent:m.totalTasks ? 100*m.completedTasks/m.totalTasks : 0});
  }
  return rows;
}
export function summary(rows: IRow[]): number[] {
  return [rows.length, rows.length ? Math.round(rows.reduce((s,r)=>s+r.percent,0)/rows.length) : 0,
    rows.filter(r=>r.overdueTaskCount>0).length, rows.reduce((s,r)=>s+r.overdueTaskCount,0)];
}
export const headers = ['עובד','יחידה','תאריך קליטה','יום במסע','התקדמות','באיחור','לפי אשכול','מצב'];