import { getOnboardingTaskButtonLabel } from './getOnboardingTaskButtonLabel';

describe('getOnboardingTaskButtonLabel', () => {
  it.each([
    ['סרטון', 'לצפייה'],
    ['מסמך אניטרקטיבי', 'לפתיחה'],
    ['לומדה', 'להתחלת הלומדה'],
    ['מפגש', 'לפרטי המפגש'],
    ['מיניסייט', 'לכניסה'],
    ['טופס', 'למילוי הטופס']
  ])('maps %s to its action label', (taskContentType, expectedLabel) => {
    expect(getOnboardingTaskButtonLabel(taskContentType)).toBe(expectedLabel);
  });

  it('uses the document action for the established spelling variant', () => {
    expect(getOnboardingTaskButtonLabel('מסמך אינטרקטיבי')).toBe('לפתיחה');
  });

  it('uses a generic label for an unrecognized content type', () => {
    expect(getOnboardingTaskButtonLabel('סוג חדש')).toBe('לפתיחה');
  });
});
