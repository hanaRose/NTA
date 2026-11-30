import { IOnboardingTip } from '../../../services/tips/IOnboardingTip';
import { IOnboardingTaskMetrics } from '../../../services/onboarding/IOnboardingTaskMetrics';

export interface ITipsBarProps {
  tips: IOnboardingTip[];
  isLoading: boolean;
  loadError?: string;
  taskMetrics?: IOnboardingTaskMetrics;
  isMetricsLoading?: boolean;
  metricsLoadError?: string;
}
