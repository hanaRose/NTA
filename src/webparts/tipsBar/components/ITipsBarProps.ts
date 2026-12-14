import { IOnboardingTip } from '../../../services/tips/IOnboardingTip';
import { IOnboardingTask } from '../../../services/onboarding/IOnboardingTask';
import { IOnboardingTaskMetrics } from '../../../services/onboarding/IOnboardingTaskMetrics';

export interface ITipsBarProps {
  tips: IOnboardingTip[];
  isLoading: boolean;
  loadError?: string;
  readTipIds: number[];
  taskMetrics?: IOnboardingTaskMetrics;
  isMetricsLoading?: boolean;
  metricsLoadError?: string;
  openTasks: IOnboardingTask[];
  nextTaskDay?: number;
  overdueTasks: IOnboardingTask[];
  isOpenTasksLoading: boolean;
  openTasksLoadError?: string;
  onCompleteTask: (task: IOnboardingTask) => Promise<number>;
  onTipRead: (tip: IOnboardingTip) => Promise<void>;
}
