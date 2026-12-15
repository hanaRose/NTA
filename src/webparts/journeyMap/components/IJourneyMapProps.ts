import { IOnboardingClusterMetrics } from '../../../services/onboarding/IOnboardingTaskMetrics';
import { IJourneyStreak } from '../../../services/journeyStreaks/IJourneyStreak';

export interface IJourneyMapProps {
  currentDay: number;
  isMale: boolean;
  streaks: IJourneyStreak[];
  clusterProgress: IOnboardingClusterMetrics[];
  isLoading: boolean;
  error?: string;
}
