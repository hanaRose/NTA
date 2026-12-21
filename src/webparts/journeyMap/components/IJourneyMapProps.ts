import { IOnboardingClusterMetrics } from '../../../services/onboarding/IOnboardingTaskMetrics';
import { IJourneyStreak } from '../../../services/journeyStreaks/IJourneyStreak';

export interface IJourneyMapProps {
  currentDay: number;
  isMale: boolean;
  streaks: IJourneyStreak[];
  clusterProgress: IOnboardingClusterMetrics[];
  showJourneyCompletePopup: boolean;
  isLoading: boolean;
  error?: string;
  onDismissJourneyCompletePopup: () => void;
}
