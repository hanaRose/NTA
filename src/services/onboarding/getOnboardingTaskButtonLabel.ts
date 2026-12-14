const TASK_BUTTON_LABELS: Readonly<Record<string, string>> = {
  // 'סרטון': 'לצפייה בסרטון',
  // 'מסמך אניטרקטיבי': 'לפתיחת המסמך',
  // 'מסמך אינטרקטיבי': 'לפתיחת המסמך',
  // 'מסמך אינטראקטיבי': 'לפתיחת המסמך',
  // 'לומדה': 'להתחלת הלומדה',
  // 'מפגש': 'לפרטי המפגש',
  // 'מיניסייט':'לכניסה למיניסייט',
  // 'טופס': 'למילוי הטופס'
  'סרטון': 'לצפייה',
  'מסמך אניטרקטיבי': 'לפתיחה',
  'מסמך אינטרקטיבי': 'לפתיחה',
  'מסמך אינטראקטיבי': 'לפתיחה',
  'לומדה': 'להתחלת הלומדה',
  'מפגש': 'לפרטי המפגש',
  'מיניסייט':'לכניסה',
  'טופס': 'למילוי הטופס'
};

export function getOnboardingTaskButtonLabel(taskContentType: string): string {
  const normalizedType: string = taskContentType.trim().replace(/\s+/g, ' ');
  return TASK_BUTTON_LABELS[normalizedType] || 'לפתיחת המשימה';
}
