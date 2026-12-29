import {
  calculateOnboardingTaskMetrics,
  ICompletedTaskReference,
  ITaskMetricCandidate
} from './calculateOnboardingTaskMetrics';

const typeAWithoutCarOrSensitiveRole = {
  employeeType: 'Type A',
  hasACar: false,
  sensitiveRole: false
};

describe('calculateOnboardingTaskMetrics', () => {
  it('counts published tasks and marks them overdue only after their open duration', () => {
    const tasks: ITaskMetricCandidate[] = [
      { id: 1, title: 'Task 1', isPublished: true, clusterName: 'תחנת מוצא', journeyDay: 1, duration: 12, employeeTypeOptions: ['Type A'] },
      { id: 2, title: 'Task 2', isPublished: true, clusterName: 'תחנת מוצא', journeyDay: 7, amountOfDaysOpen: 2, duration: 5, employeeTypeOptions: ['Type A'] },
      { id: 3, title: 'Task 3', isPublished: true, clusterName: 'תחנת מוצא', journeyDay: 8, duration: 9, employeeTypeOptions: ['Type A'] },
      { id: 4, title: 'Task 4', isPublished: false, clusterName: 'מרכז בקרה', journeyDay: 2, duration: 20, employeeTypeOptions: ['Type A'] },
      {
        id: 5,
        title: 'Task 5',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 3,
        duration: 4,
        employeeTypeOptions: ['Type A'],
        url: 'https://contoso.com/task-5'
      }
    ];
    const completions: ICompletedTaskReference[] = [
      { taskId: 1 },
      { taskId: 1 },
      { taskId: 4 }
    ];

    const metrics = calculateOnboardingTaskMetrics(
      tasks,
      completions,
      7,
      typeAWithoutCarOrSensitiveRole
    );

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
        employeeTypeOptions: ['Type A'],
        url: 'https://contoso.com/task-8'
      }
    ];

    expect(
      calculateOnboardingTaskMetrics(tasks, [], 6, typeAWithoutCarOrSensitiveRole).overdueTaskCount
    ).toBe(0);
    expect(
      calculateOnboardingTaskMetrics(tasks, [], 7, typeAWithoutCarOrSensitiveRole).overdueTaskCount
    ).toBe(1);
  });

  it('does not count overdue tasks without a URL as late', () => {
    const tasks: ITaskMetricCandidate[] = [
      {
        id: 10,
        title: 'Task without URL',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 1,
        employeeTypeOptions: ['Type A']
      },
      {
        id: 11,
        title: 'Task with URL',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 1,
        employeeTypeOptions: ['Type A'],
        url: 'https://contoso.com/task-11'
      }
    ];

    expect(
      calculateOnboardingTaskMetrics(tasks, [], 5, typeAWithoutCarOrSensitiveRole).overdueTaskCount
    ).toBe(1);
  });

  it('only includes tasks whose employee type choices include the journey employee type', () => {
    const tasks: ITaskMetricCandidate[] = [
      {
        id: 12,
        title: 'Eligible task',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 1,
        employeeTypeOptions: ['Type A', 'Type B']
      },
      {
        id: 13,
        title: 'Ineligible task',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 1,
        employeeTypeOptions: ['Type B']
      }
    ];

    expect(
      calculateOnboardingTaskMetrics(tasks, [], 1, {
        ...typeAWithoutCarOrSensitiveRole,
        employeeType: 'type a'
      })
    ).toMatchObject({ totalTasks: 1, openTaskCount: 1 });
  });

  it('only includes tasks requiring a car or sensitive role when the journey has that flag', () => {
    const tasks: ITaskMetricCandidate[] = [
      {
        id: 14,
        title: 'General task',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 1,
        employeeTypeOptions: ['Type A']
      },
      {
        id: 15,
        title: 'Car task',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 1,
        employeeTypeOptions: ['Type A'],
        hasACar: true
      },
      {
        id: 16,
        title: 'Sensitive-role task',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 1,
        employeeTypeOptions: ['Type A'],
        sensitiveRole: true
      }
    ];

    expect(
      calculateOnboardingTaskMetrics(tasks, [], 1, {
        ...typeAWithoutCarOrSensitiveRole,
        hasACar: true
      })
    ).toMatchObject({ totalTasks: 2, openTaskCount: 2 });
  });

  it('preserves task URLs in map milestones', () => {
    const tasks: ITaskMetricCandidate[] = [
      {
        id: 9,
        title: 'Task 9',
        isPublished: true,
        clusterName: 'תחנת מוצא',
        journeyDay: 4,
        employeeTypeOptions: ['Type A'],
        url: 'https://contoso.com/task-9'
      }
    ];

    expect(
      calculateOnboardingTaskMetrics(tasks, [], 4, typeAWithoutCarOrSensitiveRole)
        .clusterProgress.find((cluster) => cluster.name === 'תחנת מוצא')
        ?.milestones?.[0].url
    ).toBe('https://contoso.com/task-9');
  });
});
