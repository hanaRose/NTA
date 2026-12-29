import {
  IOnboardingClusterMetrics,
  IOnboardingTaskMetrics,
  IOnboardingTaskMilestone,
  ONBOARDING_CLUSTER_NAMES
} from './IOnboardingTaskMetrics';
import {
  IJourneyTaskEligibility,
  taskMatchesJourneyEligibility
} from './employeeTypeEligibility';

export interface ITaskMetricCandidate {
  id: number;
  title: string;
  isPublished: boolean;
  clusterName: string;
  journeyDay?: number;
  amountOfDaysOpen?: number;
  duration?: number;
  taskContentType?: string;
  url?: string;
  employeeTypeOptions?: string[];
  hasACar?: boolean;
  sensitiveRole?: boolean;
}

export interface ICompletedTaskReference {
  taskId: number;
}

export function calculateOnboardingTaskMetrics(
  tasks: ITaskMetricCandidate[],
  completions: ICompletedTaskReference[],
  currentDay: number,
  journeyEligibility: IJourneyTaskEligibility
): IOnboardingTaskMetrics {
  const publishedTasks: ITaskMetricCandidate[] = tasks.filter(
    (task: ITaskMetricCandidate) => task.isPublished &&
      taskMatchesJourneyEligibility(journeyEligibility, task)
  );
  const publishedTaskIds: Set<number> = new Set<number>(
    publishedTasks.map((task: ITaskMetricCandidate) => task.id)
  );
  const completedTaskIds: Set<number> = new Set<number>(
    completions
      .map((completion: ICompletedTaskReference) => completion.taskId)
      .filter((taskId: number) => publishedTaskIds.has(taskId))
  );
  const openTasks: ITaskMetricCandidate[] = publishedTasks.filter(
    (task: ITaskMetricCandidate) => {
      console.log("task.journeyDay !== undefined", task.journeyDay !== undefined,
         "task.journeyDay <= currentDay", task.journeyDay, currentDay, 
         "!completedTaskIds.has(task.id)", !completedTaskIds.has(task.id),
          "task.journeyDay !== undefined && (task.journeyDay + (task.amountOfDaysOpen || 0)) >= currentDay", task.journeyDay !== undefined && (task.journeyDay + (task.amountOfDaysOpen || 0)) >= currentDay);

      return ((task.journeyDay !== undefined &&
        task.journeyDay <= currentDay &&
        !completedTaskIds.has(task.id))
        || (task.journeyDay !== undefined &&
          (task.journeyDay <= currentDay &&
          (task.journeyDay + (task.amountOfDaysOpen || 0)) >= currentDay) &&
          !completedTaskIds.has(task.id))

      );
});
console.log('openTasks', openTasks);
const overdueTaskCount: number = openTasks.filter(
  (task: ITaskMetricCandidate) => {
    // console.log('task.journeyDay', task.journeyDay, 'currentDay', currentDay, 'task.amountOfDaysOpen', task.amountOfDaysOpen,"task.journeyDay + (task.amountOfDaysOpen || 0", (task.amountOfDaysOpen || 0), task.journeyDay !== undefined && task.journeyDay < currentDay, task.journeyDay !== undefined && (task.journeyDay + (task.amountOfDaysOpen || 0)) < currentDay);
    return Boolean(task.url) &&
      (task.journeyDay !== undefined && task.journeyDay < currentDay) &&
      (task.journeyDay !== undefined && (task.journeyDay + (task.amountOfDaysOpen || 0)) < currentDay);
  }
).length;
console.log('overdueTaskCount', overdueTaskCount);

const extraClusterNames: string[] = [];
publishedTasks.forEach((task: ITaskMetricCandidate) => {
  if (ONBOARDING_CLUSTER_NAMES.indexOf(task.clusterName) === -1 &&
    extraClusterNames.indexOf(task.clusterName) === -1) {
    extraClusterNames.push(task.clusterName);
  }
});
const clusterNames: string[] = [...ONBOARDING_CLUSTER_NAMES, ...extraClusterNames];
const clusterProgress: IOnboardingClusterMetrics[] = clusterNames.map(
  (name: string) => {
    const clusterTasks: ITaskMetricCandidate[] = publishedTasks.filter(
      (task: ITaskMetricCandidate) => task.clusterName === name
    );
    const milestones: IOnboardingTaskMilestone[] = [];
    clusterTasks.forEach((task: ITaskMetricCandidate) => {
      if (task.journeyDay !== undefined) {
        const milestone: IOnboardingTaskMilestone = {
          id: task.id,
          title: task.title,
          day: task.journeyDay,
          amountOfDaysOpen: task.amountOfDaysOpen || 0,
          isCompleted: completedTaskIds.has(task.id)
        };
        if (task.url) {
          milestone.url = task.url;
        }
        if (task.taskContentType) {
          milestone.taskContentType = task.taskContentType;
        }
        milestones.push(milestone);
      }
    });
    return {
      name,
      totalTasks: clusterTasks.length,
      completedTasks: clusterTasks.filter(
        (task: ITaskMetricCandidate) => completedTaskIds.has(task.id)
      ).length,
      milestones
    };
  }
);

openTasks.forEach((task: ITaskMetricCandidate) => {
  if (task.duration !== undefined && task.duration < 0) {
    throw new Error('An open task cannot have a negative duration.');
  }
});

return {
  completedTasks: completedTaskIds.size,
  totalTasks: publishedTasks.length,
  openTaskCount: openTasks.length,
  overdueTaskCount,
  learningMinutes: openTasks.reduce(
    (total: number, task: ITaskMetricCandidate) => total + (task.duration || 0),
    0
  ),
  clusterProgress
};
}
