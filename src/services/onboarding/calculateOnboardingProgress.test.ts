import { calculateOnboardingProgress } from './calculateOnboardingProgress';

describe('calculateOnboardingProgress', () => {
  it('counts calendar days using the Israel midnight boundary', () => {
    const beforeMidnight = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      [],
      new Date('2026-12-01T21:59:59Z')
    );
    const afterMidnight = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      [],
      new Date('2026-12-01T22:00:00Z')
    );

    expect(beforeMidnight).toEqual({ currentDay: 1, isFrozen: false });
    expect(afterMidnight).toEqual({ currentDay: 2, isFrozen: false });
  });

  it('does not advance the day during an active freeze', () => {
    const progress = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      [{ freezeStartDate: '2026-12-03T00:00:00Z', freezeEndDate: '2026-12-05T00:00:00Z' }],
      new Date('2026-12-05T12:00:00Z')
    );

    expect(progress).toEqual({ currentDay: 2, isFrozen: true });
  });

  it('excludes completed freeze dates and merges overlapping periods', () => {
    const progress = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      [
        { freezeStartDate: '2026-12-02T00:00:00Z', freezeEndDate: '2026-12-04T00:00:00Z' },
        { freezeStartDate: '2026-12-04T00:00:00Z', freezeEndDate: '2026-12-05T00:00:00Z' }
      ],
      new Date('2026-12-06T12:00:00Z')
    );

    expect(progress).toEqual({ currentDay: 2, isFrozen: false });
  });

  it('treats a freeze with no end date as active', () => {
    const progress = calculateOnboardingProgress(
      '2026-12-01T00:00:00Z',
      [{ freezeStartDate: '2026-12-03T00:00:00Z' }],
      new Date('2026-12-05T12:00:00Z')
    );

    expect(progress).toEqual({ currentDay: 2, isFrozen: true });
  });
});
