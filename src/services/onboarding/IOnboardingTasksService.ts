import { IOnboardingTask } from './IOnboardingTask';
import { IJourneyTaskEligibility } from './employeeTypeEligibility';

export interface IOnboardingTasksService {
  getIncompleteForJourney(
    journeyId: number,
    eligibility: IJourneyTaskEligibility
  ): Promise<IOnboardingTask[]>;
  createCompletion(
    journeyId: number,
    taskId: number,
    taskTitle: string,
    journeyDay: number
  ): Promise<number>;
  deleteCompletion(completionId: number): Promise<void>;
}
