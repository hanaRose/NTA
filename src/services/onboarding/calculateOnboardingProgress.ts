const ISRAEL_TIME_ZONE: string = 'Asia/Jerusalem';
const DAY_IN_MILLISECONDS: number = 24 * 60 * 60 * 1000;
const ISRAEL_DATE_FORMATTER: Intl.DateTimeFormat = new Intl.DateTimeFormat('sv-SE', {
  timeZone: ISRAEL_TIME_ZONE,
  year: 'numeric',
  month: '2-digit',
  day: '2-digit'
});

export interface IOnboardingFreezePeriod {
  freezeStartDate: string;
  freezeEndDate?: string | null;
}

export interface ICalculatedOnboardingProgress {
  currentDay: number;
  isFrozen: boolean;
}

function getIsraelDateKey(date: Date): string {
  const dateKey: string = ISRAEL_DATE_FORMATTER.format(date);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateKey)) {
    throw new Error('Could not determine the current date in Israel.');
  }
  return dateKey;
}

function getDateKey(value: string, fieldName: string): string {
  const input: string = value.trim();
  const dateOnlyMatch: RegExpMatchArray | null = input.match(/^(\d{4}-\d{2}-\d{2})$/);
  const dateTimeMatch: RegExpMatchArray | null = input.match(/^\d{4}-\d{2}-\d{2}T/);
  if (!dateOnlyMatch && !dateTimeMatch) {
    throw new Error(`The ${fieldName} value is not a valid date.`);
  }

  const dateKey: string = dateOnlyMatch
    ? dateOnlyMatch[1]
    : getIsraelDateKey(new Date(input));
  const parsedDate: Date = new Date(`${dateKey}T00:00:00.000Z`);
  if (
    Number.isNaN(parsedDate.getTime()) ||
    parsedDate.toISOString().slice(0, 10) !== dateKey
  ) {
    throw new Error(`The ${fieldName} value is not a valid date.`);
  }
  return dateKey;
}

function toDayNumber(dateKey: string): number {
  return Date.parse(`${dateKey}T00:00:00.000Z`) / DAY_IN_MILLISECONDS;
}

export function calculateOnboardingProgress(
  startDateValue: string,
  freezePeriods: IOnboardingFreezePeriod[],
  now: Date = new Date()
): ICalculatedOnboardingProgress {
  if (Number.isNaN(now.getTime())) {
    throw new Error('The current date is invalid.');
  }

  const startDateKey: string = getDateKey(startDateValue, 'StartDate');
  const todayKey: string = getIsraelDateKey(now);
  const startDay: number = toDayNumber(startDateKey);
  const todayDay: number = toDayNumber(todayKey);
  const intervals = freezePeriods.map((period: IOnboardingFreezePeriod) => {
    const startKey: string = getDateKey(period.freezeStartDate, 'FreezeStartDate');
    const endKey: string | undefined = period.freezeEndDate
      ? getDateKey(period.freezeEndDate, 'FreezeEndDate')
      : undefined;
    const periodStart: number = toDayNumber(startKey);
    const periodEnd: number = endKey === undefined
      ? Number.MAX_SAFE_INTEGER
      : toDayNumber(endKey);
    if (endKey !== undefined && periodEnd < periodStart) {
      throw new Error('A freeze period ends before it starts.');
    }
    return { start: periodStart, end: periodEnd };
  });

  const isFrozen: boolean = intervals.some((period) =>
    period.start <= todayDay && period.end >= todayDay
  );
  const clippedIntervals = intervals
    .map((period) => ({
      start: Math.max(period.start, startDay),
      end: Math.min(period.end, todayDay)
    }))
    .filter((period) => period.start <= period.end)
    .sort((first, second) => first.start - second.start);

  let frozenDays: number = 0;
  let mergedStart: number | undefined;
  let mergedEnd: number | undefined;
  clippedIntervals.forEach((period) => {
    if (mergedEnd === undefined || mergedStart === undefined) {
      mergedStart = period.start;
      mergedEnd = period.end;
    } else if (period.start <= mergedEnd + 1) {
      mergedEnd = Math.max(mergedEnd, period.end);
    } else {
      frozenDays += mergedEnd - mergedStart + 1;
      mergedStart = period.start;
      mergedEnd = period.end;
    }
  });
  if (mergedStart !== undefined && mergedEnd !== undefined) {
    frozenDays += mergedEnd - mergedStart + 1;
  }

  const elapsedDays: number = Math.max(0, todayDay - startDay);
  return {
    currentDay: Math.max(1, elapsedDays + 1 - frozenDays),
    isFrozen
  };
}
