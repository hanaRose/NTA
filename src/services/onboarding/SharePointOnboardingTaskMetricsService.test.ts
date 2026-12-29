jest.mock('@microsoft/sp-http', () => ({
  SPHttpClient: {
    configurations: { v1: {} }
  }
}));

import type { SPHttpClient } from '@microsoft/sp-http';
import SharePointOnboardingTaskMetricsService from './SharePointOnboardingTaskMetricsService';

describe('SharePointOnboardingTaskMetricsService completion methods', () => {
  it('reads task days from DayInJourney and filters completions to the current journey', async () => {
    const response = (value: unknown[]): {
      ok: boolean;
      status: number;
      statusText: string;
      json: jest.Mock;
    } => ({
      ok: true,
      status: 200,
      statusText: 'OK',
      json: jest.fn().mockResolvedValue({ value })
    });
    const spHttpClient = {
      get: jest.fn().mockImplementation((url: string) => {
        if (url.indexOf('/fields?') > -1 && url.indexOf('NTA_OB_Tasks') > -1) {
          return Promise.resolve(response([
            { Title: 'מצב פרסום', EntityPropertyName: 'PublicationStatus' },
            { Title: 'משך', EntityPropertyName: 'Duration' },
            { Title: 'אשכול', EntityPropertyName: 'Cluster' },
            { Title: 'סיווג התוכן', EntityPropertyName: 'ContentType' }
          ]));
        }
        if (url.indexOf('/fields?') > -1) {
          return Promise.resolve(response([
            { Title: 'Journey', EntityPropertyName: 'Journey' },
            { Title: 'Task', EntityPropertyName: 'Task' }
          ]));
        }
        if (url.indexOf('GetByTitle(\'NTA_OB_Tasks\')/items?') > -1) {
          return Promise.resolve(response([
            {
              Id: 34,
              Title: 'Task 34',
              DayInJourney: 3,
              PublicationStatus: 'פורסם',
              Duration: 0,
              Cluster: { Title: 'תחנת מוצא' },
              ContentType: 'מסמך אינטראקטיבי',
              EmployeeType: ['Type A'],
              ContentUrl: '/tasks/task-34'
            },
            {
              Id: 35,
              Title: 'Task 35',
              DayInJourney: 3,
              PublicationStatus: 'פורסם',
              Duration: 0,
              Cluster: { Title: 'תחנת מוצא' },
              ContentType: 'מסמך אינטראקטיבי',
              EmployeeType: ['Type A']
            }
          ]));
        }
        if (url.indexOf('GetByTitle(\'NTA_OB_TaskCompletions\')/items?') > -1) {
          return Promise.resolve(response([{ Id: 57, JourneyId: 12, TaskId: 34 }]));
        }
        throw new Error(`Unexpected SharePoint request: ${url}`);
      })
    } as unknown as SPHttpClient;
    const service = new SharePointOnboardingTaskMetricsService(
      spHttpClient,
      'https://contoso.sharepoint.com/sites/onboarding'
    );

    const metrics = await service.getForJourney(12, 3, {
      employeeType: 'Type A',
      hasACar: false,
      sensitiveRole: false
    });

    expect(metrics.clusterProgress.find((cluster) => cluster.name === 'תחנת מוצא')).toEqual({
      name: 'תחנת מוצא',
      totalTasks: 2,
      completedTasks: 1,
      milestones: [
        {
          id: 34,
          title: 'Task 34',
          day: 3,
          amountOfDaysOpen: 0,
          isCompleted: true,
          taskContentType: 'מסמך אינטראקטיבי',
          url: 'https://contoso.sharepoint.com/sites/onboarding/tasks/task-34'
        },
        {
          id: 35,
          title: 'Task 35',
          day: 3,
          amountOfDaysOpen: 0,
          isCompleted: false,
          taskContentType: 'מסמך אינטראקטיבי'
        }
      ]
    });
    const requests = (spHttpClient.get as jest.Mock).mock.calls.map(
      (call: [string]) => call[0]
    );
    expect(requests.some((url: string) => url.indexOf('DayInJourney') > -1)).toBe(true);
    expect(requests.some((url: string) => url.indexOf('JourneyId%20eq%2012') > -1)).toBe(true);
    expect(requests.some((url: string) => url.indexOf('EmployeeType') > -1)).toBe(true);
  });

  it('supports sharing links and direct URLs for incomplete task card icons', async () => {
    const response = (value: unknown[]): {
      ok: boolean;
      status: number;
      statusText: string;
      json: jest.Mock;
    } => ({
      ok: true,
      status: 200,
      statusText: 'OK',
      json: jest.fn().mockResolvedValue({ value })
    });
    const spHttpClient = {
      get: jest.fn().mockImplementation((url: string) => {
        if (url.indexOf('/fields?') > -1 && url.indexOf('NTA_OB_Tasks') > -1) {
          return Promise.resolve(response([
            { Title: 'מצב פרסום', EntityPropertyName: 'PublicationStatus' },
            { Title: 'משך', EntityPropertyName: 'Duration' },
            { Title: 'אשכול', EntityPropertyName: 'Cluster' },
            { Title: 'סיווג התוכן', EntityPropertyName: 'ContentType' }
          ]));
        }
        if (url.indexOf('/fields?') > -1) {
          return Promise.resolve(response([
            { Title: 'Journey', EntityPropertyName: 'Journey' },
            { Title: 'Task', EntityPropertyName: 'Task' }
          ]));
        }
        if (url.indexOf('/_api/v2.0/shares/') > -1) {
          return Promise.resolve({
            ok: true,
            status: 200,
            statusText: 'OK',
            json: jest.fn().mockResolvedValue({
              webUrl: 'https://contoso.sharepoint.com/sites/onboarding/SiteAssets/safety.png'
            })
          });
        }
        if (url.indexOf('GetByTitle(\'NTA_OB_Tasks\')/items?') > -1) {
          return Promise.resolve(response([
            {
              Id: 34,
              Title: 'הדרכת בטיחות',
              Created: '2026-11-30T08:00:00Z',
              Modified: '2026-11-30T08:00:00Z',
              DayInJourney: 3,
              PublicationStatus: 'פורסם',
              Duration: 5,
              Cluster: { Title: 'חוקי הדרך' },
              ContentType: 'מסמך אינטראקטיבי',
              EmployeeType: ['Type A'],
              ContentUrl: '/tasks/safety',
              LongIconUrl: 'https://contoso.sharepoint.com/:i:/r/sites/onboarding/SiteAssets/safety.png?d=abc&web=1'
            },
            {
              Id: 35,
              Title: 'נהיגה בטוחה',
              Created: '2026-11-30T08:00:00Z',
              Modified: '2026-11-30T08:00:00Z',
              DayInJourney: 4,
              PublicationStatus: 'פורסם',
              Duration: 5,
              Cluster: { Title: 'חוקי הדרך' },
              ContentType: 'מסמך אינטראקטיבי',
              EmployeeType: { results: ['Type A'] },
              ContentUrl: '/tasks/driving',
              LongIconUrl: '/icons/driving.png'
            },
            {
              Id: 36,
              Title: 'הכנה להדרכה',
              Created: '2026-11-30T08:00:00Z',
              Modified: '2026-11-30T08:00:00Z',
              DayInJourney: 5,
              PublicationStatus: 'פורסם',
              Duration: 5,
              Cluster: { Title: 'חוקי הדרך' },
              ContentType: 'מסמך אינטראקטיבי',
              EmployeeType: ['Type A'],
              ContentUrl: null,
              LongIconUrl: null
            },
            {
              Id: 37,
              Title: 'משימה לעובד מסוג אחר',
              Created: '2026-11-30T08:00:00Z',
              Modified: '2026-11-30T08:00:00Z',
              DayInJourney: 5,
              PublicationStatus: 'פורסם',
              Duration: 5,
              Cluster: { Title: 'חוקי הדרך' },
              ContentType: 'מסמך אינטראקטיבי',
              EmployeeType: ['Type B'],
              ContentUrl: '/tasks/other-type',
              LongIconUrl: null
            },
            {
              Id: 38,
              Title: 'משימה לבעלי רכב',
              Created: '2026-11-30T08:00:00Z',
              Modified: '2026-11-30T08:00:00Z',
              DayInJourney: 5,
              PublicationStatus: 'פורסם',
              Duration: 5,
              Cluster: { Title: 'חוקי הדרך' },
              ContentType: 'מסמך אינטראקטיבי',
              EmployeeType: ['Type A'],
              HasACar: true,
              SensitiveRoleOnly: false,
              ContentUrl: '/tasks/car',
              LongIconUrl: null
            },
            {
              Id: 39,
              Title: 'משימה לבעלי תפקיד רגיש',
              Created: '2026-11-30T08:00:00Z',
              Modified: '2026-11-30T08:00:00Z',
              DayInJourney: 5,
              PublicationStatus: 'פורסם',
              Duration: 5,
              Cluster: { Title: 'חוקי הדרך' },
              ContentType: 'מסמך אינטראקטיבי',
              EmployeeType: ['Type A'],
              HasACar: false,
              SensitiveRoleOnly: true,
              ContentUrl: '/tasks/sensitive',
              LongIconUrl: null
            }
          ]));
        }
        if (url.indexOf('GetByTitle(\'NTA_OB_TaskCompletions\')/items?') > -1) {
          return Promise.resolve(response([]));
        }
        throw new Error(`Unexpected SharePoint request: ${url}`);
      })
    } as unknown as SPHttpClient;
    const service = new SharePointOnboardingTaskMetricsService(
      spHttpClient,
      'https://contoso.sharepoint.com/sites/onboarding'
    );

    const tasks = await service.getIncompleteForJourney(12, {
      employeeType: 'Type A',
      hasACar: false,
      sensitiveRole: false
    });
    expect(tasks).toMatchObject([
      {
        id: 34,
        title: 'הדרכת בטיחות',
        iconUrl: 'https://contoso.sharepoint.com/sites/onboarding/SiteAssets/safety.png'
      },
      {
        id: 35,
        title: 'נהיגה בטוחה',
        iconUrl: 'https://contoso.sharepoint.com/icons/driving.png'
      },
      {
        id: 36,
        title: 'הכנה להדרכה',
        url: undefined
      }
    ]);
    expect(tasks[2].url).toBeUndefined();
    expect(tasks.map((task) => task.id)).not.toContain(37);
    expect(tasks.map((task) => task.id)).not.toContain(38);
    expect(tasks.map((task) => task.id)).not.toContain(39);

    const requests = (spHttpClient.get as jest.Mock).mock.calls.map(
      (call: [string]) => call[0]
    );
    expect(requests.some((url: string) => url.indexOf('LongIconUrl') > -1)).toBe(true);
    expect(requests.some((url: string) =>
      /\/_api\/v2\.0\/shares\/u![A-Za-z0-9_-]+\/driveItem$/.test(url)
    )).toBe(true);
  });

  it.each([
    [2, true],
    [1, false]
  ])('marks a task new today only when its schedule field changed (%s)', async (
    currentAmount: number,
    expectedChangedToday: boolean
  ) => {
    const now: Date = new Date();
    const previousVersionDate: Date = new Date(now.getTime());
    previousVersionDate.setDate(previousVersionDate.getDate() - 1);
    const response = (value: unknown[]): {
      ok: boolean;
      status: number;
      statusText: string;
      json: jest.Mock;
    } => ({
      ok: true,
      status: 200,
      statusText: 'OK',
      json: jest.fn().mockResolvedValue({ value })
    });
    const spHttpClient = {
      get: jest.fn().mockImplementation((url: string) => {
        if (url.indexOf('/fields?') > -1 && url.indexOf('NTA_OB_Tasks') > -1) {
          return Promise.resolve(response([
            { Title: 'מצב פרסום', EntityPropertyName: 'PublicationStatus' },
            { Title: 'משך', EntityPropertyName: 'Duration' },
            { Title: 'אשכול', EntityPropertyName: 'Cluster' },
            { Title: 'ימים למשימה', EntityPropertyName: 'DaysOpen' },
            { Title: 'סיווג התוכן', EntityPropertyName: 'ContentType' }
          ]));
        }
        if (url.indexOf('/fields?') > -1) {
          return Promise.resolve(response([
            { Title: 'Journey', EntityPropertyName: 'Journey' },
            { Title: 'Task', EntityPropertyName: 'Task' }
          ]));
        }
        if (url.indexOf('/items(44)/versions?') > -1) {
          return Promise.resolve(response([
            {
              Created: previousVersionDate.toISOString(),
              DayInJourney: 3,
              DaysOpen: 1
            },
            {
              Created: now.toISOString(),
              DayInJourney: 3,
              DaysOpen: currentAmount
            }
          ]));
        }
        if (url.indexOf('GetByTitle(\'NTA_OB_Tasks\')/items?') > -1) {
          return Promise.resolve(response([{
            Id: 44,
            Title: 'הדרכת בטיחות',
            Created: '2026-01-01T08:00:00Z',
            Modified: now.toISOString(),
            DayInJourney: 3,
            DaysOpen: currentAmount,
            PublicationStatus: 'פורסם',
            Duration: 5,
            Cluster: { Title: 'חוקי הדרך' },
            ContentType: 'מסמך אינטראקטיבי',
            EmployeeType: ['Type A'],
            ContentUrl: '/tasks/safety',
            LongIconUrl: null
          }]));
        }
        if (url.indexOf('GetByTitle(\'NTA_OB_TaskCompletions\')/items?') > -1) {
          return Promise.resolve(response([]));
        }
        throw new Error(`Unexpected SharePoint request: ${url}`);
      })
    } as unknown as SPHttpClient;
    const service = new SharePointOnboardingTaskMetricsService(
      spHttpClient,
      'https://contoso.sharepoint.com/sites/onboarding'
    );

    const tasks = await service.getIncompleteForJourney(12, {
      employeeType: 'Type A',
      hasACar: false,
      sensitiveRole: false
    });

    expect(tasks[0].scheduleChangedToday).toBe(expectedChangedToday);
  });

  it('creates a completion with journey/task lookup IDs and supports undo', async () => {
    const fieldsResponse = {
      ok: true,
      status: 200,
      statusText: 'OK',
      json: jest.fn().mockResolvedValue({
        value: [
          { Title: 'Journey', EntityPropertyName: 'Journey' },
          { Title: 'Task', EntityPropertyName: 'Task' },
          {
            Title: 'JourneyDayAtComplete',
            EntityPropertyName: 'JourneyDayAtComplete'
          },
          { Title: 'CompletionDate', EntityPropertyName: 'CompletionDate' }
        ]
      })
    };
    const createdResponse = {
      ok: true,
      status: 201,
      statusText: 'Created',
      json: jest.fn().mockResolvedValue({ Id: 57 })
    };
    const deletedResponse = {
      ok: true,
      status: 204,
      statusText: 'No Content'
    };
    const spHttpClient = {
      get: jest.fn().mockResolvedValue(fieldsResponse),
      post: jest.fn()
        .mockResolvedValueOnce(createdResponse)
        .mockResolvedValueOnce(deletedResponse)
    } as unknown as SPHttpClient;
    const service = new SharePointOnboardingTaskMetricsService(
      spHttpClient,
      'https://contoso.sharepoint.com/sites/onboarding'
    );

    const createdAt: number = Date.now();
    await expect(service.createCompletion(12, 34, 'Welcome task', 8)).resolves.toBe(57);
    const createRequest = (spHttpClient.post as jest.Mock).mock.calls[0];
    expect(createRequest[0]).toBe(
      'https://contoso.sharepoint.com/sites/onboarding/_api/web/lists/GetByTitle(\'NTA_OB_TaskCompletions\')/items'
    );
    const payload = JSON.parse(createRequest[2].body);
    expect(payload).toEqual({
      Title: 'Welcome task',
      JourneyId: 12,
      TaskId: 34,
      JourneyDayAtComplete: 8,
      CompletionDate: expect.any(String)
    });
    expect(new Date(payload.CompletionDate).toISOString()).toBe(payload.CompletionDate);
    expect(new Date(payload.CompletionDate).getTime()).toBeGreaterThanOrEqual(createdAt);

    await expect(service.deleteCompletion(57)).resolves.toBeUndefined();
    const deleteRequest = (spHttpClient.post as jest.Mock).mock.calls[1];
    expect(deleteRequest[0]).toBe(
      'https://contoso.sharepoint.com/sites/onboarding/_api/web/lists/GetByTitle(\'NTA_OB_TaskCompletions\')/items(57)'
    );
    expect(deleteRequest[2].headers).toMatchObject({
      'X-HTTP-Method': 'DELETE',
      'IF-MATCH': '*'
    });
  });
});
