import { IJourney, report } from './report';
import { IOnboardingFreezePeriod } from '../../services/onboarding/calculateOnboardingProgress';

describe('manager journey report', () => {
  it('counts only tasks matching the journey employee type', () => {
    const journeys: IJourney[] = [
      {
        Id: 1,
        StartDate: '2026-12-01',
        EmployeeType: 'Type A',
        extensionAttribute7: 'Role from ExtensionAttribute7',
        SPUser: { Title: 'Employee', JobTitle: 'Legacy role' }
      }
    ];
    const tasks = [
      {
        id: 1,
        title: 'Eligible task',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 1,
        employeeTypeOptions: ['Type A', 'Type B']
      },
      {
        id: 2,
        title: 'Ineligible task',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 1,
        employeeTypeOptions: ['Type B']
      }
    ];

    const rows = report(
      journeys,
      tasks,
      new Map(),
      new Map(),
      new Date('2026-12-28T12:00:00Z')
    );

    expect(rows[0]).toMatchObject({
      totalTasks: 1,
      openTaskCount: 1,
      role: 'Role from ExtensionAttribute7'
    });
  });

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
