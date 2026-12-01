jest.mock('@microsoft/sp-http', () => ({
  SPHttpClient: {
    configurations: { v1: {} }
  }
}));

import type { SPHttpClient } from '@microsoft/sp-http';
import SharePointJourneyStreaksService from './SharePointJourneyStreaksService';

describe('SharePointJourneyStreaksService', () => {
  it('reads the provided internal field names, sorts streaks, and parses SharePoint image values', async () => {
    const itemsResponse = {
      ok: true,
      status: 200,
      statusText: 'OK',
      json: jest.fn().mockResolvedValue({
        value: [
          {
            Id: 2,
            Title: 'מרכז בקרה',
            SubTitle: 'מערכות ותהליכי עבודה',
            Color: '#9b4dca',
            ContentArea: 'מרכז בקרה',
            DisplayOrder: 2,
            JournyIcon: {
              serverUrl: 'https://contoso.sharepoint.com',
              serverRelativeUrl: '/sites/onboarding/SiteAssets/control.png'
            }
          },
          {
            Id: 1,
            Title: 'תחנת מוצא',
            SubTitle: 'שער הכניסה',
            Color: '#e84a3c',
            ContentArea: 'תחנת מוצא',
            DisplayOrder: 1,
            JournyIcon: 'https://contoso.sharepoint.com/sites/onboarding/SiteAssets/origin.png'
          }
        ]
      })
    };
    const spHttpClient = {
      get: jest.fn().mockResolvedValueOnce(itemsResponse)
    } as unknown as SPHttpClient;
    const service = new SharePointJourneyStreaksService(
      spHttpClient,
      'https://contoso.sharepoint.com/sites/onboarding'
    );

    await expect(service.getAll()).resolves.toEqual([
      {
        id: 1,
        title: 'תחנת מוצא',
        subTitle: 'שער הכניסה',
        color: '#e84a3c',
        contentArea: 'תחנת מוצא',
        displayOrder: 1,
        journyIcon: 'https://contoso.sharepoint.com/sites/onboarding/SiteAssets/origin.png'
      },
      {
        id: 2,
        title: 'מרכז בקרה',
        subTitle: 'מערכות ותהליכי עבודה',
        color: '#9b4dca',
        contentArea: 'מרכז בקרה',
        displayOrder: 2,
        journyIcon: 'https://contoso.sharepoint.com/sites/onboarding/SiteAssets/control.png'
      }
    ]);

    const itemRequest = (spHttpClient.get as jest.Mock).mock.calls[0][0] as string;
    expect(itemRequest).toContain('SubTitle');
    expect(itemRequest).toContain('ContentArea');
    expect(itemRequest).toContain('JournyIcon');
    expect(itemRequest).toContain('DisplayOrder%20asc');
  });
});
