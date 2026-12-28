export interface IOnboardingTask {
  id: number;
  title: string;
  taskContentType: string;
  amountOfDaysOpen: number;
  journeyDay: number;
  duration?: number;
  clusterName: string;
  iconUrl?: string;
  createdAt: Date;
  updatedAt: Date;
  scheduleChangedToday: boolean;
  url?: string;
}
