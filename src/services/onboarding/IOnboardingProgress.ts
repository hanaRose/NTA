import { IJourneyTaskEligibility } from './employeeTypeEligibility';

export type OnboardingGender = 'male' | 'female';

export interface IOnboardingProgress extends IJourneyTaskEligibility {
  journeyId: number;
  startDate: Date;
  currentDay: number;
  isFrozen: boolean;
  isComplete: boolean;
  gender?: OnboardingGender;
}
