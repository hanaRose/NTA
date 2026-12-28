import { IOnboardingTask } from './IOnboardingTask';
import { classifyOnboardingTask } from './classifyOnboardingTask';

function createTask(journeyDay: number, createdAt: Date): IOnboardingTask {
  return {
    id: 1,
    title: 'Task',
    taskContentType: 'סרטון',
    url: 'https://contoso.com/task',
    journeyDay,
    amountOfDaysOpen: 1,
    clusterName: 'תחנת מוצא',
    createdAt,
    updatedAt: createdAt,
    scheduleChangedToday: false
  };
}

describe('classifyOnboardingTask', () => {
  it('marks an earlier task created today as new today while its deadline remains open', () => {
    expect(classifyOnboardingTask({
      ...createTask(4, new Date(2026, 10, 24, 8)),
      scheduleChangedToday: true
    }, 5)).toBe('newToday');
  });

  it('does not mark a task new today when only unrelated fields were modified', () => {
    expect(classifyOnboardingTask({
      ...createTask(4, new Date(2026, 10, 20, 8)),
      updatedAt: new Date(2026, 10, 24, 8),
      scheduleChangedToday: false
    }, 5)).toBe('open');
  });

  it('keeps a task open through its deadline day', () => {
    expect(classifyOnboardingTask(
      createTask(4, new Date(2026, 10, 23, 23, 59)),
      5
    )).toBe('open');
  });

  it('marks a task overdue only after its opening offset has elapsed', () => {
    const task = createTask(4, new Date(2026, 10, 23, 23, 59));

    expect(classifyOnboardingTask(task, 6)).toBe('overdue');
    expect(classifyOnboardingTask({ ...task, amountOfDaysOpen: 2 }, 6)).toBe('open');
    expect(classifyOnboardingTask({ ...task, amountOfDaysOpen: 2 }, 7)).toBe('overdue');
  });

  it('treats a zero-day opening duration as due on the opening day and late the next day', () => {
    const task = { ...createTask(1, new Date(2026, 10, 23, 8)), amountOfDaysOpen: 0 };

    expect(classifyOnboardingTask(task, 1)).toBe('dueToday');
    expect(classifyOnboardingTask(task, 2)).toBe('overdue');
  });

  it('leaves a task due today untagged and keeps future tasks upcoming', () => {
    expect(classifyOnboardingTask(
      createTask(5, new Date(2026, 10, 24, 8)),
      5
    )).toBe('dueToday');
    expect(classifyOnboardingTask(
      createTask(6, new Date(2026, 10, 24, 8)),
      5
    )).toBe('upcoming');
  });

  it('does not classify a task without a URL as late', () => {
    const task = {
      ...createTask(1, new Date(2026, 10, 23, 8)),
      url: undefined
    };

    expect(classifyOnboardingTask(task, 5)).toBe('upcoming');
  });
});
