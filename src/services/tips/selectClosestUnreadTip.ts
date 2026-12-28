import { IOnboardingTip } from './IOnboardingTip';

export function selectClosestUnreadTip(
  tips: IOnboardingTip[],
  readTipIds: number[]
): IOnboardingTip | undefined {
  const readIds: Set<number> = new Set<number>(readTipIds);
  let closestUnreadTip: IOnboardingTip | undefined;

  tips.forEach((tip: IOnboardingTip) => {
    if (
      !readIds.has(tip.id) &&
      (!closestUnreadTip || tip.day > closestUnreadTip.day)
    ) {
      closestUnreadTip = tip;
    }
  });

  return closestUnreadTip;
}
