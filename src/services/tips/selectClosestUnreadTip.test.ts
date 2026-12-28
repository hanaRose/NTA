import { IOnboardingTip } from './IOnboardingTip';
import { selectClosestUnreadTip } from './selectClosestUnreadTip';

function tip(id: number, day: number): IOnboardingTip {
  return {
    id,
    title: `Tip ${id}`,
    text: '',
    day,
    showQr: false
  };
}

describe('selectClosestUnreadTip', () => {
  it('chooses the unread tip closest to the current day', () => {
    const tips: IOnboardingTip[] = [
      tip(3, 3),
      tip(2, 2),
      tip(1, 1)
    ];

    expect(selectClosestUnreadTip(tips, [3])).toEqual(tips[1]);
  });

  it('prefers an unread tip on the current day', () => {
    const tips: IOnboardingTip[] = [
      tip(4, 4),
      tip(2, 2)
    ];

    expect(selectClosestUnreadTip(tips, [])).toBe(tips[0]);
  });

  it('returns no tip when every available tip has been read', () => {
    const tips: IOnboardingTip[] = [tip(3, 3), tip(2, 2)];

    expect(selectClosestUnreadTip(tips, [2, 3])).toBeUndefined();
  });
});
