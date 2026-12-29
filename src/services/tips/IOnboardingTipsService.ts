import { IOnboardingTip } from './IOnboardingTip';
import { IJourneyTaskEligibility } from '../onboarding/employeeTypeEligibility';

export interface IOnboardingTipsService {
  getPublishedTips(
    currentDay: number,
    eligibility: IJourneyTaskEligibility
  ): Promise<IOnboardingTip[]>;
  getReadTipIds(journeyId: number): Promise<number[]>;
  recordTipRead(
    journeyId: number,
    tipId: number,
    tipTitle: string,
    journeyDay: number
  ): Promise<void>;
}
