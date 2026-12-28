import { IJourney, report } from './report';
import { IOnboardingFreezePeriod } from '../../services/onboarding/calculateOnboardingProgress';

describe('manager journey report', () => {
  it('includes inactive journeys only while they are frozen', () => {
    const journeys: IJourney[] = [
      {
        Id: 1,
        StartDate: '2026-12-01',
        IsActive: false,
        SPUser: { Title: 'Frozen employee' }
      },
      {
        Id: 2,
        StartDate: '2026-12-01',
        IsActive: false,
        SPUser: { Title: 'Inactive employee' }
      },
      {
        Id: 3,
        StartDate: '2026-12-01',
        IsActive: true,
        SPUser: { Title: 'Active employee' }
      }
    ];
    const freezes = new Map<number, IOnboardingFreezePeriod[]>([
      [1, [{ freezeStartDate: '2026-12-28' }]]
    ]);

    const rows = report(journeys, [], freezes, new Map(), new Date('2026-12-28T12:00:00Z'));

    expect(rows.map((row) => [row.id, row.status])).toEqual([
      [1, 'מוקפא'],
      [3, 'בזמן']
    ]);
  });
});
