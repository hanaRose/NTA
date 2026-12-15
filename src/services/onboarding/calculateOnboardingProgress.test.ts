import { calculateOnboardingProgress } from './calculateOnboardingProgress';

describe('calculateOnboardingProgress', () => {
  it('counts calendar days using the Israel midnight boundary', () => {
    const beforeMidnight = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      '2026-12-01T00:00:00Z',
      [],
      new Date('2026-12-01T21:59:59Z')
    );
    const afterMidnight = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      '2026-12-01T00:00:00Z',
      [],
      new Date('2026-12-01T22:00:00Z')
    );

    expect(beforeMidnight).toEqual({ currentDay: 1, isFrozen: false, isComplete: false });
    expect(afterMidnight).toEqual({ currentDay: 2, isFrozen: false, isComplete: false });
  });

  it('does not advance the day during an active freeze', () => {
    const progress = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      '2026-12-01T00:00:00Z',
      [{ freezeStartDate: '2026-12-03T00:00:00Z', freezeEndDate: '2026-12-06T00:00:00Z' }],
      new Date('2026-12-05T12:00:00Z')
    );

    expect(progress).toEqual({ currentDay: 2, isFrozen: true, isComplete: false });
  });

  it('excludes completed freeze dates and merges overlapping periods', () => {
    const progress = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      '2026-12-01T00:00:00Z',
      [
        { freezeStartDate: '2026-12-02T00:00:00Z', freezeEndDate: '2026-12-04T00:00:00Z' },
        { freezeStartDate: '2026-12-04T00:00:00Z', freezeEndDate: '2026-12-05T00:00:00Z' }
      ],
      new Date('2026-12-06T12:00:00Z')
    );

    expect(progress).toEqual({ currentDay: 3, isFrozen: false, isComplete: false });
  });

  it('counts the freeze end date as the first day back', () => {
    const progress = calculateOnboardingProgress(
      '2026-10-01T00:00:00Z',
      '2026-12-01T00:00:00Z',
      [
        { freezeStartDate: '2026-11-22T00:00:00Z', freezeEndDate: '2026-11-24T00:00:00Z' },
        { freezeStartDate: '2026-12-03T00:00:00Z', freezeEndDate: '2026-12-04T00:00:00Z' }
      ],
      new Date('2026-12-14T12:00:00Z')
    );

    expect(progress).toEqual({ currentDay: 72, isFrozen: false, isComplete: false });
  });

  it('treats a freeze with no end date as active', () => {
    const progress = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      '2026-12-01T00:00:00Z',
      [{ freezeStartDate: '2026-12-03T00:00:00Z' }],
      new Date('2026-12-05T12:00:00Z')
    );

    expect(progress).toEqual({ currentDay: 2, isFrozen: true, isComplete: false });
  });

  it('marks the journey complete after the end of day 100', () => {
    const lastDay = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      '2026-12-01T00:00:00Z',
      [],
      new Date('2027-03-10T12:00:00Z')
    );
    const dayAfter = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      '2026-12-01T00:00:00Z',
      [],
      new Date('2027-03-11T12:00:00Z')
    );

    expect(lastDay).toEqual({ currentDay: 100, isFrozen: false, isComplete: false });
    expect(dayAfter).toEqual({ currentDay: 101, isFrozen: false, isComplete: true });
  });

  it('extends the completion date by freeze days and ignores freezes after completion', () => {
    const extendedLastDay = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      '2026-12-01T00:00:00Z',
      [{ freezeStartDate: '2026-12-01T00:00:00Z', freezeEndDate: '2026-12-05T00:00:00Z' }],
      new Date('2027-03-14T12:00:00Z')
    );
    const extendedDayAfter = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      '2026-12-01T00:00:00Z',
      [{ freezeStartDate: '2026-12-01T00:00:00Z', freezeEndDate: '2026-12-05T00:00:00Z' }],
      new Date('2027-03-15T12:00:00Z')
    );
    const laterFreeze = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      '2026-12-01T00:00:00Z',
      [{ freezeStartDate: '2027-03-11T00:00:00Z', freezeEndDate: '2027-03-20T00:00:00Z' }],
      new Date('2027-03-12T12:00:00Z')
    );

    expect(extendedLastDay).toEqual({ currentDay: 100, isFrozen: false, isComplete: false });
    expect(extendedDayAfter).toEqual({ currentDay: 101, isFrozen: false, isComplete: true });
    expect(laterFreeze).toEqual({ currentDay: 101, isFrozen: false, isComplete: true });
  });
});
