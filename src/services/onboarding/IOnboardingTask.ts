export interface IOnboardingTask {
  id: number;
  title: string;
  taskContentType: string;
  journeyDay: number;
  duration?: number;
  clusterName: string;
  iconUrl?: string;
  createdAt: Date;
  updatedAt: Date;
  url: string;
}
