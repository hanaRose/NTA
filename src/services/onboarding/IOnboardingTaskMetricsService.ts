import { IOnboardingTaskMetrics } from './IOnboardingTaskMetrics';
import { IJourneyTaskEligibility } from './employeeTypeEligibility';

export interface IOnboardingTaskMetricsService {
  getForJourney(
    journeyId: number,
    currentDay: number,
    eligibility: IJourneyTaskEligibility
  ): Promise<IOnboardingTaskMetrics>;
}
