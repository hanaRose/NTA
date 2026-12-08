const ISRAEL_TIME_ZONE: string = 'Asia/Jerusalem';
const MAX_TIMEOUT: number = 36 * 60 * 60 * 1000;
const ISRAEL_DATE_FORMATTER: Intl.DateTimeFormat = new Intl.DateTimeFormat('sv-SE', {
  timeZone: ISRAEL_TIME_ZONE,
  year: 'numeric',
  month: '2-digit',
  day: '2-digit'
});

const midnightSubscribers: Set<() => void> = new Set<() => void>();
let midnightTimer: number | undefined;
let scheduledDateKey: string | undefined;

function getIsraelDateKey(date: Date): string {
  const dateKey: string = ISRAEL_DATE_FORMATTER.format(date);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateKey)) {
    throw new Error('Could not determine the current date in Israel.');
  }
  return dateKey;
}

function getNextIsraelMidnightDelay(now: number, dateKey: string): number {
  let low: number = now;
  let high: number = now + MAX_TIMEOUT;
  while (getIsraelDateKey(new Date(high)) === dateKey) {
    high += 12 * 60 * 60 * 1000;
  }
  while (high - low > 1000) {
    const midpoint: number = Math.floor((low + high) / 2);
    if (getIsraelDateKey(new Date(midpoint)) === dateKey) {
      low = midpoint;
    } else {
      high = midpoint;
    }
  }
  return Math.max(1000, high - now + 250);
}

function scheduleNextMidnight(): void {
  if (midnightSubscribers.size === 0) {
    return;
  }
  const now: number = Date.now();
  const currentDateKey: string = getIsraelDateKey(new Date(now));
  if (scheduledDateKey === undefined) {
    scheduledDateKey = currentDateKey;
  }
  midnightTimer = window.setTimeout(() => {
    midnightTimer = undefined;
    const nextDateKey: string = getIsraelDateKey(new Date());
    if (nextDateKey !== scheduledDateKey) {
      scheduledDateKey = nextDateKey;
      scheduleNextMidnight();
      Array.from(midnightSubscribers).forEach((subscriber: () => void) => subscriber());
      return;
    }
    scheduleNextMidnight();
  }, getNextIsraelMidnightDelay(now, currentDateKey));
}

export function subscribeToIsraelMidnight(onMidnight: () => void): () => void {
  midnightSubscribers.add(onMidnight);
  if (midnightTimer === undefined) {
    scheduledDateKey = getIsraelDateKey(new Date());
    scheduleNextMidnight();
  }
  return () => {
    midnightSubscribers.delete(onMidnight);
    if (midnightSubscribers.size === 0 && midnightTimer !== undefined) {
      window.clearTimeout(midnightTimer);
      midnightTimer = undefined;
      scheduledDateKey = undefined;
    }
  };
}
