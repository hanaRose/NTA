import { IOnboardingTaskMetrics } from '../../../services/onboarding/IOnboardingTaskMetrics';
import { IOnboardingTask } from '../../../services/onboarding/IOnboardingTask';
import { IOnboardingTip } from '../../../services/tips/IOnboardingTip';

export interface IStoryStation {
  year: string;
  title?: string;
  heading: string;
  //description: string;
  imageUrl: string;
  imageAlt: string;
  
}

export interface IOnboardingTopSectionProps {
  storyTitle: string;
  stations: IStoryStation[];
  stationIntervalSeconds: number;
  panoramaImageUrl?: string;
  displayName: string;
  userRole?: string;
  profilePhotoUrl?: string;
  userDepartment?: string;
  currentDay: number;
  isFrozen: boolean;
  isComplete: boolean;
  isMale: boolean;
  welcomeParagraph1: string;
  welcomeParagraph2: string;
  userName: string;
  taskMetrics?: IOnboardingTaskMetrics;
  isMetricsLoading: boolean;
  metricsLoadError?: string;
  openTasks: IOnboardingTask[];
  nextTaskDay?: number;
  overdueTasks: IOnboardingTask[];
  isOpenTasksLoading: boolean;
  openTasksLoadError?: string;
  onCompleteTask: (task: IOnboardingTask) => Promise<number>;
  tips: IOnboardingTip[];
  readTipIds: number[];
  areTipsLoading: boolean;
  tipsLoadError?: string;
  onTipRead: (tip: IOnboardingTip) => Promise<void>;
}
