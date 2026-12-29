jest.mock('@microsoft/sp-http', () => ({
  SPHttpClient: {
    configurations: { v1: {} }
  }
}));

import type { SPHttpClient } from '@microsoft/sp-http';
import SharePointOnboardingTipsService from './SharePointOnboardingTipsService';

describe('SharePointOnboardingTipsService', () => {
  it('loads read tip IDs for the specified journey', async () => {
    const spHttpClient = {
      get: jest.fn().mockResolvedValue({
        ok: true,
        status: 200,
        statusText: 'OK',
        json: jest.fn().mockResolvedValue({
          value: [{ TipId: 34 }, { TipId: 35 }, { TipId: 34 }]
        })
      })
    } as unknown as SPHttpClient;
    const service = new SharePointOnboardingTipsService(
      spHttpClient,
      'https://contoso.sharepoint.com/sites/onboarding'
    );

    await expect(service.getReadTipIds(12)).resolves.toEqual([34, 35]);
    const requestUrl: string = (spHttpClient.get as jest.Mock).mock.calls[0][0];
    expect(decodeURIComponent(requestUrl)).toContain('$select=TipId');
    expect(decodeURIComponent(requestUrl)).toContain('$filter=JourneyId eq 12');
  });

  it('creates a tip-read item with journey, tip, day, and read date', async () => {
    const spHttpClient = {
      post: jest.fn().mockResolvedValue({
        ok: true,
        status: 201,
        statusText: 'Created'
      })
    } as unknown as SPHttpClient;
    const service = new SharePointOnboardingTipsService(
      spHttpClient,
      'https://contoso.sharepoint.com/sites/onboarding'
    );

    await service.recordTipRead(12, 34, 'Welcome tip', 8);

    const [url, , options] = (spHttpClient.post as jest.Mock).mock.calls[0];
    expect(url).toBe(
      "https://contoso.sharepoint.com/sites/onboarding/_api/web/lists/GetByTitle('NTA_OB_TipReads')/items"
    );
    expect(JSON.parse(options.body)).toMatchObject({
      Title: 'Welcome tip',
      JourneyId: 12,
      TipId: 34,
      JourneyDayAtRead: 8
    });
    expect(new Date(JSON.parse(options.body).DateTipRead).toISOString()).toBe(
      JSON.parse(options.body).DateTipRead
    );
  });

  it('returns published tips newest first with lookup, link, and QR values mapped', async () => {
    const fieldsResponse = {
      ok: true,
      status: 200,
      statusText: 'OK',
      json: jest.fn().mockResolvedValue({
        value: [
          { Title: 'אשכול', EntityPropertyName: 'Streak' },
          { Title: 'יום במסע', EntityPropertyName: 'JourneyDay' },
          { Title: 'מצב פרסום', EntityPropertyName: 'PublicationStatus' },
          { Title: 'תוכן הטיפ', EntityPropertyName: 'TipText' },
          { Title: 'קישור', EntityPropertyName: 'TipLink' },
          { Title: 'מלל הכפתור', EntityPropertyName: 'ButtonLabel' },
          { Title: 'הצגת QR', EntityPropertyName: 'ShowQR' },
          { Title: 'קישור לתמונה', EntityPropertyName: 'TipImage' },
          { Title: 'EmployeeType', EntityPropertyName: 'EmployeeType' },
          { Title: 'HasACar', EntityPropertyName: 'HasACar' },
          { Title: 'SensitiveRole', EntityPropertyName: 'SensitiveRoleOnly' }
        ]
      })
    };
    const tipsResponse = {
      ok: true,
      status: 200,
      statusText: 'OK',
      json: jest.fn().mockResolvedValue({
        value: [
          {
            Id: 2,
            Title: 'Newest tip',
            Created: '2026-11-24T10:00:00Z',
            Streak: { Title: 'People' },
            JourneyDay: 4,
            PublicationStatus: 'פורסם',
            TipText: 'Tip body',
            TipLink: { Url: '/sites/onboarding/SitePages/tip.aspx' },
            ButtonLabel: 'לפתיחת המידע',
            ShowQR: true,
            EmployeeType: ['Type A'],
            HasACar: false,
            SensitiveRoleOnly: false,
            TipImage: JSON.stringify({
              type: 'thumbnail',
              nativeFile: {
                serverUrl: 'https://contoso.sharepoint.com',
                serverRelativeUrl: '/sites/onboarding/SiteAssets/tip-qr.png'
              }
            })
          },
          {
            Id: 1,
            Title: 'Older tip',
            Created: '2026-11-23T10:00:00Z',
            Streak: { Title: 'People' },
            JourneyDay: 2,
            PublicationStatus: 'פורסם',
            TipText: 'Older body',
            TipLink: null,
            ButtonLabel: null,
            ShowQR: false,
            EmployeeType: ['Type A'],
            HasACar: false,
            SensitiveRoleOnly: false,
            TipImage: null
          },
          {
            Id: 3,
            Title: 'Thumbnail tip',
            Created: '2026-11-22T10:00:00Z',
            Streak: { Title: 'People' },
            JourneyDay: 1,
            PublicationStatus: 'פורסם',
            TipText: 'Thumbnail body',
            TipLink: null,
            ButtonLabel: null,
            ShowQR: true,
            EmployeeType: { results: ['Type A', 'Type B'] },
            HasACar: false,
            SensitiveRoleOnly: false,
            TipImage: 'https://contoso.sharepoint.com/:i:/r/sites/onboarding/SiteAssets/tip-thumbnail.png?d=abc&web=1'
          },
          {
            Id: 4,
            Title: 'Draft tip',
            Created: '2026-11-25T10:00:00Z',
            Streak: { Title: 'People' },
            JourneyDay: 5,
            PublicationStatus: 'טיוטה',
            TipText: 'Not published',
            TipLink: null,
            ButtonLabel: null,
            ShowQR: false,
            EmployeeType: ['Type A'],
            HasACar: false,
            SensitiveRoleOnly: false,
            TipImage: null
          },
          {
            Id: 5,
            Title: 'Wrong employee type',
            Created: '2026-11-26T10:00:00Z',
            JourneyDay: 2,
            PublicationStatus: 'פורסם',
            TipText: 'Not for Type A',
            TipLink: null,
            ButtonLabel: null,
            ShowQR: false,
            EmployeeType: ['Type B'],
            HasACar: false,
            SensitiveRoleOnly: false,
            TipImage: null
          },
          {
            Id: 6,
            Title: 'Car requirement',
            Created: '2026-11-27T10:00:00Z',
            JourneyDay: 2,
            PublicationStatus: 'פורסם',
            TipText: 'Only for employees with a car',
            TipLink: null,
            ButtonLabel: null,
            ShowQR: false,
            EmployeeType: ['Type A'],
            HasACar: true,
            SensitiveRoleOnly: false,
            TipImage: null
          },
          {
            Id: 7,
            Title: 'Sensitive role requirement',
            Created: '2026-11-28T10:00:00Z',
            JourneyDay: 2,
            PublicationStatus: 'פורסם',
            TipText: 'Only for sensitive roles',
            TipLink: null,
            ButtonLabel: null,
            ShowQR: false,
            EmployeeType: ['Type A'],
            HasACar: false,
            SensitiveRoleOnly: true,
            TipImage: null
          }
        ]
      })
    };
    const resolvedShareResponse = {
      ok: true,
      status: 200,
      statusText: 'OK',
      json: jest.fn().mockResolvedValue({
        webUrl: 'https://contoso.sharepoint.com/sites/onboarding/SiteAssets/tip-thumbnail.png'
      })
    };
    const spHttpClient = {
      get: jest.fn()
        .mockResolvedValueOnce(fieldsResponse)
        .mockResolvedValueOnce(tipsResponse)
        .mockResolvedValueOnce(resolvedShareResponse)
    } as unknown as SPHttpClient;
    const service = new SharePointOnboardingTipsService(
      spHttpClient,
      'https://contoso.sharepoint.com/sites/onboarding'
    );

    const tips = await service.getPublishedTips(3, {
      employeeType: 'Type A',
      hasACar: false,
      sensitiveRole: false
    });

    expect(tips).toHaveLength(2);
    expect(tips.map((tip) => tip.id)).toEqual([1, 3]);
    expect(tips[0].title).toBe('Older tip');
    expect(tips[1].qrImageUrl).toBe(
      'https://contoso.sharepoint.com/sites/onboarding/SiteAssets/tip-thumbnail.png'
    );
    expect(tips[1].qrImageError).toBeUndefined();
    expect(tips.every((tip) => tip.day <= 3)).toBe(true);

    const itemsUrl = (spHttpClient.get as jest.Mock).mock.calls[1][0] as string;
    expect(decodeURIComponent(itemsUrl)).toContain(
      "$filter=PublicationStatus eq 'פורסם' and JourneyDay le 3"
    );
    expect(decodeURIComponent(itemsUrl)).toContain('$orderby=Created desc');
    expect(decodeURIComponent(itemsUrl)).toContain('EmployeeType');
    expect(decodeURIComponent(itemsUrl)).toContain('HasACar');
    expect(decodeURIComponent(itemsUrl)).toContain('SensitiveRoleOnly');
    expect((spHttpClient.get as jest.Mock).mock.calls[2][0]).toMatch(
      /^https:\/\/contoso\.sharepoint\.com\/_api\/v2\.0\/shares\/u![A-Za-z0-9_-]+\/driveItem$/
    );
  });
});
