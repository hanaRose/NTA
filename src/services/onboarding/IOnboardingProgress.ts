export interface IOnboardingProgress {
  journeyId: number;
  startDate: Date;
  currentDay: number;
  isFrozen: boolean;
  isComplete: boolean;
}
