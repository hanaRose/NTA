jest.mock('@microsoft/sp-http', () => ({
  SPHttpClient: {
    configurations: { v1: {} }
  }
}));

import type { SPHttpClient } from '@microsoft/sp-http';
import SharePointOnboardingProgressService from './SharePointOnboardingProgressService';

describe('SharePointOnboardingProgressService gender', () => {
  it.each([
    ['male', 'male'],
    ['female', 'female'],
    ['Male', 'male'],
    ['unspecified', undefined],
    [undefined, undefined]
  ])('reads the journey gender %s', async (gender, expectedGender) => {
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
        if (url.indexOf('GetByTitle(\'NTA_OB_Journeys\')/items?') > -1) {
          return Promise.resolve(response([{
            Id: 12,
            StartDate: '2026-01-01T00:00:00Z',
            Gender: gender,
            EmployeeType: 'Type A',
            HasACar: true,
            SensitiveRole: false
          }]));
        }
        if (url.indexOf('GetByTitle(\'NTA_OB_FreezePeriods\')/fields?') > -1) {
          return Promise.resolve(response([
            { Title: 'UserJourney', EntityPropertyName: 'UserJourney' },
            { Title: 'FreezeStartDate', EntityPropertyName: 'FreezeStartDate' },
            { Title: 'FreezeEndDate', EntityPropertyName: 'FreezeEndDate' }
          ]));
        }
        if (url.indexOf('GetByTitle(\'NTA_OB_FreezePeriods\')/items?') > -1) {
          return Promise.resolve(response([]));
        }
        throw new Error(`Unexpected SharePoint request: ${url}`);
      })
    } as unknown as SPHttpClient;
    const service = new SharePointOnboardingProgressService(
      spHttpClient,
      'https://contoso.sharepoint.com/sites/onboarding'
    );

    const progress = await service.getForUser('new.employee@contoso.com');

    expect(progress.gender).toBe(expectedGender);
    expect(progress.employeeType).toBe('Type A');
    expect(progress.hasACar).toBe(true);
    expect(progress.sensitiveRole).toBe(false);
    const journeyRequest = (spHttpClient.get as jest.Mock).mock.calls
      .map((call: [string]) => call[0])
      .find((url: string) => url.indexOf('NTA_OB_Journeys') > -1);
    expect(journeyRequest).toContain('Gender');
    expect(journeyRequest).toContain('EmployeeType');
    expect(journeyRequest).toContain('HasACar');
    expect(journeyRequest).toContain('SensitiveRole');
  });
});
