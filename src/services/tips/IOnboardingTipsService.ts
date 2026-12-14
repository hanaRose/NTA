import { IOnboardingTip } from './IOnboardingTip';

export interface IOnboardingTipsService {
  getPublishedTips(currentDay: number): Promise<IOnboardingTip[]>;
  getReadTipIds(journeyId: number): Promise<number[]>;
  recordTipRead(
    journeyId: number,
    tipId: number,
    tipTitle: string,
    journeyDay: number
  ): Promise<void>;
}
