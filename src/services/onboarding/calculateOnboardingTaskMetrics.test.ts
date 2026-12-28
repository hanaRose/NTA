import {
  calculateOnboardingTaskMetrics,
  ICompletedTaskReference,
  ITaskMetricCandidate
} from './calculateOnboardingTaskMetrics';

describe('calculateOnboardingTaskMetrics', () => {
  it('counts published tasks and marks them overdue only after their open duration', () => {
    const tasks: ITaskMetricCandidate[] = [
      { id: 1, title: 'Task 1', isPublished: true, clusterName: 'תחנת מוצא', journeyDay: 1, duration: 12 },
      { id: 2, title: 'Task 2', isPublished: true, clusterName: 'תחנת מוצא', journeyDay: 7, amountOfDaysOpen: 2, duration: 5 },
      { id: 3, title: 'Task 3', isPublished: true, clusterName: 'תחנת מוצא', journeyDay: 8, duration: 9 },
      { id: 4, title: 'Task 4', isPublished: false, clusterName: 'מרכז בקרה', journeyDay: 2, duration: 20 },
      {
        id: 5,
        title: 'Task 5',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 3,
        duration: 4,
        url: 'https://contoso.com/task-5'
      }
    ];
    const completions: ICompletedTaskReference[] = [
      { taskId: 1 },
      { taskId: 1 },
      { taskId: 4 }
    ];

    const metrics = calculateOnboardingTaskMetrics(tasks, completions, 7);

    expect(metrics).toMatchObject({
      completedTasks: 1,
      totalTasks: 4,
      openTaskCount: 2,
      overdueTaskCount: 1,
      learningMinutes: 9
    });
    expect(metrics.clusterProgress.find((cluster) => cluster.name === 'תחנת מוצא')).toEqual({
      name: 'תחנת מוצא',
      totalTasks: 4,
      completedTasks: 1,
      milestones: [
        { id: 1, title: 'Task 1', day: 1, amountOfDaysOpen: 0, isCompleted: true },
        { id: 2, title: 'Task 2', day: 7, amountOfDaysOpen: 2, isCompleted: false },
        { id: 3, title: 'Task 3', day: 8, amountOfDaysOpen: 0, isCompleted: false },
        {
          id: 5,
          title: 'Task 5',
          day: 3,
          amountOfDaysOpen: 0,
          isCompleted: false,
          url: 'https://contoso.com/task-5'
        }
      ]
    });
  });

  it('counts a task as overdue the day after its opening offset expires', () => {
    const tasks: ITaskMetricCandidate[] = [
      {
        id: 8,
        title: 'Task 8',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 4,
        amountOfDaysOpen: 2,
        url: 'https://contoso.com/task-8'
      }
    ];

    expect(calculateOnboardingTaskMetrics(tasks, [], 6).overdueTaskCount).toBe(0);
    expect(calculateOnboardingTaskMetrics(tasks, [], 7).overdueTaskCount).toBe(1);
  });

  it('does not count overdue tasks without a URL as late', () => {
    const tasks: ITaskMetricCandidate[] = [
      {
        id: 10,
        title: 'Task without URL',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 1
      },
      {
        id: 11,
        title: 'Task with URL',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 1,
        url: 'https://contoso.com/task-11'
      }
    ];

    expect(calculateOnboardingTaskMetrics(tasks, [], 5).overdueTaskCount).toBe(1);
  });

  it('preserves task URLs in map milestones', () => {
    const tasks: ITaskMetricCandidate[] = [
      {
        id: 9,
        title: 'Task 9',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 4,
        url: 'https://contoso.com/task-9'
      }
    ];

    expect(
      calculateOnboardingTaskMetrics(tasks, [], 4)
        .clusterProgress.find((cluster) => cluster.name === 'תחנת מוצא')
        ?.milestones?.[0].url
    ).toBe('https://contoso.com/task-9');
  });
});
