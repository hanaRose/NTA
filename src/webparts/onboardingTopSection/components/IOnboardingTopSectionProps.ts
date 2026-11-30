import { IOnboardingTaskMetrics } from '../../../services/onboarding/IOnboardingTaskMetrics';
import { IOnboardingTip } from '../../../services/tips/IOnboardingTip';

export interface IStoryStation {
  year: string;
  heading: string;
  //description: string;
  imageUrl: string;
  imageAlt: string;
  
}

export interface IOnboardingTopSectionProps {
  storyTitle: string;
  stations: IStoryStation[];
  displayName: string;
  userRole?: string;
  profilePhotoUrl?: string;
  userDepartment?: string;
  currentDay: number;
  userName: string;
  taskMetrics?: IOnboardingTaskMetrics;
  isMetricsLoading: boolean;
  metricsLoadError?: string;
  tips: IOnboardingTip[];
  areTipsLoading: boolean;
  tipsLoadError?: string;
}
