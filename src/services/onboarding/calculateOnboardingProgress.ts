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
  isComplete: boolean;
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
  endDateValue: string | undefined,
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
    const periodEndExclusive: number | undefined = endKey === undefined
      ? undefined
      : toDayNumber(endKey);
    if (periodEndExclusive !== undefined && periodEndExclusive < periodStart) {
      throw new Error('A freeze period ends before it starts.');
    }
    const periodEnd: number = periodEndExclusive === undefined
      ? Number.MAX_SAFE_INTEGER
      : periodEndExclusive - 1;
    return { start: periodStart, end: periodEnd };
  });

  const clippedIntervals = intervals
    .map((period) => ({
      start: Math.max(period.start, startDay),
      end: Math.min(period.end, todayDay)
    }))
    .filter((period) => period.start <= period.end)
    .sort((first, second) => first.start - second.start);

  const mergedIntervals: Array<{ start: number; end: number }> = [];
  clippedIntervals.forEach((period) => {
    const previousPeriod = mergedIntervals[mergedIntervals.length - 1];
    if (previousPeriod && period.start <= previousPeriod.end + 1) {
      previousPeriod.end = Math.max(previousPeriod.end, period.end);
    } else {
      mergedIntervals.push({ start: period.start, end: period.end });
    }
  });

  let currentDate: number = startDay;
  let countedJourneyDays: number = 0;
  let freezeIndex: number = 0;
  let isFrozen: boolean = false;
  let isComplete: boolean = false;
  while (currentDate <= todayDay && countedJourneyDays < 101) {
    while (
      freezeIndex < mergedIntervals.length &&
      mergedIntervals[freezeIndex].end < currentDate
    ) {
      freezeIndex++;
    }

    const freezePeriod = mergedIntervals[freezeIndex];
    if (freezePeriod && freezePeriod.start <= currentDate) {
      if (freezePeriod.start <= todayDay && freezePeriod.end >= todayDay) {
        isFrozen = true;
      }
      currentDate = freezePeriod.end + 1;
      continue;
    }

    countedJourneyDays++;
    if (countedJourneyDays === 101) {
      isComplete = currentDate < todayDay;
      break;
    }
    currentDate++;
  }

  isComplete = endDateValue !== null && endDateValue !== undefined ? true : false;

  console.log('isComplete', isComplete,'countedJourneyDays',countedJourneyDays, Math.max(1, countedJourneyDays));
  return {
    currentDay: isComplete ? 101 : Math.max(1, countedJourneyDays),
    isFrozen: isFrozen && !isComplete,
    isComplete
  };
}
