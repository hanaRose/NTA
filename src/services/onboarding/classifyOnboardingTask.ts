import { IOnboardingTask } from './IOnboardingTask';

export type OnboardingTaskStatus = 'overdue' | 'newToday' | 'dueToday' | 'open' | 'upcoming';

export function classifyOnboardingTask(
  task: IOnboardingTask,
  currentDay: number
): OnboardingTaskStatus {
  console.log('classifyOnboardingTask', task, currentDay);
  if (task.journeyDay > currentDay) {
    console.log("upcoming");
    return 'upcoming';
  }
  if (!task.url) {
    return 'upcoming';
  }
  if (task.scheduleChangedToday) {
    console.log("newToday");
    return 'newToday';
  }
  if (task.journeyDay === currentDay && task.amountOfDaysOpen === 0) {
    console.log("dueToday");
    return 'dueToday';
  }
  const deadlineDay: number = task.journeyDay + task.amountOfDaysOpen;
  if (deadlineDay < currentDay) {
    console.log("overdue");
    return 'overdue';
  }
  console.log("open");
  return 'open';
}
