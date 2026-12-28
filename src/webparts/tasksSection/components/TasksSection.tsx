import * as React from 'react';
import styles from './TasksSection.module.scss';
import { ONBOARDING_CLUSTER_COLORS } from '../../../services/onboarding/IOnboardingTaskMetrics';
import { IOnboardingTask } from '../../../services/onboarding/IOnboardingTask';
import { classifyOnboardingTask } from '../../../services/onboarding/classifyOnboardingTask';
import { getOnboardingTaskButtonLabel } from '../../../services/onboarding/getOnboardingTaskButtonLabel';
import { ITasksSectionProps } from './ITasksSectionProps';

const taskClusterColors: { [name: string]: string } = {
  ...ONBOARDING_CLUSTER_COLORS,
  'מרכז בקרה': '#8E4FD0',
  'חוקי הדרך': '#FAAF32'
};

interface ITask extends IOnboardingTask {
  color: string;
}

interface ITaskActionToast {
  title: string;
  body: string;
  completionId?: number;
  url?: string;
}

const LockIcon: React.FC = () => (
  <svg viewBox="0 0 24 24" aria-hidden="true">
    <rect x="5" y="11" width="14" height="10" rx="2" />
    <path d="M8 11V8a4 4 0 0 1 8 0v3" />
  </svg>
);

const ExternalIcon: React.FC = () => (
  <svg viewBox="0 0 24 24" aria-hidden="true">
    <path d="M14 4h6v6M20 4l-9 9" />
    <path d="M18 14v5a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1h5" />
  </svg>
);

const UndoIcon: React.FC = () => (
  <svg viewBox="0 0 24 24" aria-hidden="true">
    <path d="M9 14 4 9l5-5" />
    <path d="M4 9h9a7 7 0 0 1 0 14h-2" />
  </svg>
);

const TaskImage: React.FC<{ color: string; iconUrl?: string }> = (
  props: { color: string; iconUrl?: string }
) => {
  const [imageFailed, setImageFailed] = React.useState<boolean>(false);

  React.useEffect(() => {
    setImageFailed(false);
  }, [props.iconUrl]);
  

  return (
    <span className={styles.taskImage} style={{ borderColor: props.color }}>
      {props.iconUrl && !imageFailed ? (
        <img src={props.iconUrl} alt="" onError={() => setImageFailed(true)} />
      ) : (
        <svg className={styles.taskImageFallback} viewBox="0 0 48 48" aria-hidden="true">
          <path d="M13 8h15l8 8v24H13a4 4 0 0 1-4-4V12a4 4 0 0 1 4-4Z" />
          <path d="M28 8v9h8M17 25h15M17 31h15" />
        </svg>
      )}
    </span>
  );
};

const TasksSection: React.FC<ITasksSectionProps> = (props: ITasksSectionProps) => {
  const footerRef = React.useRef<HTMLElement | null>(null);

  React.useLayoutEffect(() => {
    const footer = footerRef.current;
    if (!footer) return;

    // The footer sits inside the centered SharePoint canvas. Anchor the sun to the page.
    const alignSun = (): void => {
      footer.style.setProperty('--footer-page-left', `${footer.getBoundingClientRect().left}px`);
    };
    alignSun();
    window.addEventListener('resize', alignSun);
    const observer = typeof ResizeObserver === 'undefined' ? undefined : new ResizeObserver(alignSun);
    if (observer) {
      observer.observe(footer);
      observer.observe(document.documentElement);
    }
    return () => {
      window.removeEventListener('resize', alignSun);
      if (observer) observer.disconnect();
    };
  }, [props.isLoading, props.loadError]);

  const [pendingTaskIds, setPendingTaskIds] = React.useState<number[]>([]);
  const pendingTaskIdsRef = React.useRef<Set<number>>(new Set<number>());
  const [toast, setToast] = React.useState<ITaskActionToast | undefined>();
  const [isUndoing, setIsUndoing] = React.useState<boolean>(false);
  React.useEffect(() => {
    if (!toast) {
      return undefined;
    }
    const timeout: number = window.setTimeout(() => setToast(undefined), 6500);
    return () => window.clearTimeout(timeout);
  }, [toast]);

  const currentDay: number = Number.isFinite(props.currentDay) && props.currentDay > 0
    ? Math.floor(props.currentDay)
    : 1;
  const allTasks: ITask[] = props.tasks
    .map((task: IOnboardingTask) => ({
      ...task,
      color: taskClusterColors[task.clusterName] || '#64748b'
    }))
    .sort((first: ITask, second: ITask) =>
      first.journeyDay - second.journeyDay || first.title.localeCompare(second.title)
    );
  
    console.log('allTasks', allTasks);
  const openTasks: ITask[] = allTasks.filter(
    (task: ITask) => task.journeyDay <= currentDay
  );
  console.log('openTasks', openTasks);
  const overdueTasks: ITask[] = openTasks.filter(
    (task: ITask) => classifyOnboardingTask(task, currentDay) === 'overdue'
  );
  console.log('overdueTasks', overdueTasks);
  const visibleTasks: ITask[] = props.isComplete ? overdueTasks : openTasks;
  const upcomingTasks: ITask[] = allTasks
    .filter((task: ITask) => task.journeyDay > currentDay)
    .slice(0, 3);
  const lateCount: number = overdueTasks.length;
  const todayCount: number = openTasks.filter(
    (task: ITask) => {
      console.log("task.journeyDay", task.journeyDay,"currentDay",currentDay, "task.journeyDay > currentDay", task.journeyDay > currentDay, "task.journeyDay + task.amountOfDaysOpen <= currentDay", (task.journeyDay + task.amountOfDaysOpen) <= currentDay);
      return task.journeyDay === currentDay || (task.journeyDay < currentDay && (task.journeyDay + task.amountOfDaysOpen) >= currentDay);
    }
  ).length;

  const getSystemLocation = (url: string): string => {
    const lowerCaseUrl: string = url.toLowerCase();
    if (lowerCaseUrl.indexOf('luma') > -1) {
      return 'בלומה';
    }
    if (lowerCaseUrl.indexOf('sharepoint') > -1) {
      return 'ב-SharePoint';
    }
    if (lowerCaseUrl.indexOf('outlook') > -1) {
      return 'ביומן Outlook';
    }
    if (lowerCaseUrl.indexOf('whatsapp') > -1) {
      return 'בוואטסאפ';
    }
    return `ב-${new URL(url).hostname}`;
  };

  // const handleTaskClick = async (task: ITask): Promise<void> => {
  //   if (pendingTaskIdsRef.current.has(task.id)) {
  //     return;
  //   }

  //   pendingTaskIdsRef.current.add(task.id);
  //   const reservedTab: Window | null = window.open('about:blank', '_blank');
  //   if (reservedTab) {
  //     reservedTab.opener = null;
  //   }
  //   setPendingTaskIds((currentIds: number[]) => currentIds.concat(task.id));

  //   try {
  //     const completionId: number = await props.onCompleteTask(task);
  //     setToast({
  //       title: task.taskContentType === 'מפגש'
  //         ? `פרטי המפגש והזימון נמצאים ${getSystemLocation(task.url)}`
  //         : `המשימה נפתחת ${getSystemLocation(task.url)} בלשונית חדשה`,
  //       body: 'המשימה סומנה כ״הסתיימה״.',
  //       completionId,
  //       url: reservedTab ? undefined : task.url
  //     });
  //     console.log("reserved tab", reservedTab, reservedTab?.closed);
  //     if (reservedTab && !reservedTab.closed) {
  //       reservedTab.location.replace(task.url);
  //     }
  //   } catch (error) {
  //     if (reservedTab && !reservedTab.closed) {
  //       reservedTab.close();
  //     }
  //     const message: string = error instanceof Error ? error.message : String(error);
  //     console.error('Could not complete the onboarding task.', error);
  //     setToast({
  //       title: 'לא ניתן לסמן את המשימה כהסתיימה',
  //       body: message
  //     });
  //   } finally {
  //     pendingTaskIdsRef.current.delete(task.id);
  //     setPendingTaskIds((currentIds: number[]) =>
  //       currentIds.filter((taskId: number) => taskId !== task.id)
  //     );
  //   }
  // };


const handleTaskClick = async (task: ITask): Promise<void> => {
  const taskUrl: string | undefined = task.url;
  if (!taskUrl || pendingTaskIdsRef.current.has(task.id)) {
    return;
  }

  pendingTaskIdsRef.current.add(task.id);

  const reservedTab: Window | null = window.open('about:blank', '_blank');

  if (reservedTab) {
    reservedTab.opener = null;
  }

  setPendingTaskIds((currentIds: number[]) =>
    currentIds.concat(task.id)
  );

  try {
    const completionId: number = await props.onCompleteTask(task);

    if (reservedTab && !reservedTab.closed) {
      reservedTab.location.replace(taskUrl);
    }

    const showToast = (): void => {
      setToast({
        title: task.taskContentType === 'מפגש'
          ? `פרטי המפגש והזימון נמצאים ${getSystemLocation(taskUrl)}`
          : `המשימה נפתחת ${getSystemLocation(taskUrl)} בלשונית חדשה`,
        body: 'המשימה סומנה כ״הסתיימה״.',
        completionId,
        url: reservedTab ? undefined : taskUrl
      });
    };

    if (document.visibilityState === 'visible') {
      showToast();
    } else {
      const handleVisibilityChange = (): void => {
        if (document.visibilityState === 'visible') {
          document.removeEventListener(
            'visibilitychange',
            handleVisibilityChange
          );
          showToast();
        }
      };

      document.addEventListener(
        'visibilitychange',
        handleVisibilityChange
      );
    }

  } catch (error) {
    if (reservedTab && !reservedTab.closed) {
      reservedTab.close();
    }

    const message: string =
      error instanceof Error ? error.message : String(error);

    console.error('Could not complete the onboarding task.', error);

    setToast({
      title: 'לא ניתן לסמן את המשימה כהסתיימה',
      body: message
    });

  } finally {
    pendingTaskIdsRef.current.delete(task.id);

    setPendingTaskIds((currentIds: number[]) =>
      currentIds.filter((taskId: number) => taskId !== task.id)
    );
  }
};




  const undoCompletion = async (): Promise<void> => {
    if (!toast || toast.completionId === undefined || isUndoing) {
      return;
    }
    setIsUndoing(true);
    try {
      await props.onUndoCompletion(toast.completionId);
      setToast({
        title: 'הפעולה בוטלה',
        body: 'המשימה חזרה לרשימת המשימות הפתוחות.'
      });
    } catch (error) {
      const message: string = error instanceof Error ? error.message : String(error);
      console.error('Could not undo the onboarding task completion.', error);
      setToast({
        title: 'לא ניתן לבטל את השלמת המשימה',
        body: message
      });
    } finally {
      setIsUndoing(false);
    }
  };

  const renderTask = (task: ITask, locked: boolean): React.ReactElement => {
    const status: string = classifyOnboardingTask(task, currentDay);
    const isComingSoon: boolean = !task.url;
    const isUnavailable: boolean = locked || isComingSoon;
    const isLate: boolean = !isUnavailable && status === 'overdue';
    const isNewToday: boolean = !isUnavailable && status === 'newToday';
    const daysUntil: number = task.journeyDay - currentDay;
    const statusClass: string = isUnavailable ? 'locked' : (isLate ? 'late' : 'today');
    const statusLabel: React.ReactNode = isComingSoon
      ? 'יעלה למסע בקרוב'
      : (isLate
        ? <span>באיחור<span className={styles.latePunctuation}>!</span></span>
        : (isNewToday ? 'חדש היום' : ''));
    const durationLabel: string = task.duration === undefined
      ? ` · יום ${task.journeyDay}`
      : ` · ${task.duration} דק׳ · יום ${task.journeyDay}`;
    const actionLabel: string = getOnboardingTaskButtonLabel(task.taskContentType);
    const isPending: boolean = pendingTaskIds.indexOf(task.id) > -1;

    return (
      <article
        id={`onboarding-task-card-${task.id}`}
        className={styles.taskCard}
        data-status={statusClass}
        key={task.id}
      >
        <button
          type="button"
          className={styles.taskCardButton}
          onClick={() => handleTaskClick(task)}
          disabled={isUnavailable || isPending}
          aria-label={locked
            ? `${task.title}, ${daysUntil === 1 ? 'נפתחת מחר' : `נפתחת בעוד ${daysUntil} ימים`}`
            : (isComingSoon ? `${task.title}, יעלה למסע בקרוב` : `${actionLabel}: ${task.title}`)}
        >
          <span className={styles.taskIconWrap}>
            <TaskImage color={task.color} iconUrl={task.iconUrl} />
            {isUnavailable && (
              <span className={styles.lockBadge} aria-hidden="true">
                <LockIcon />
              </span>
            )}
          </span>
          <span className={styles.taskInfo}>
            <span className={styles.category}>
              <i style={{ backgroundColor: task.color }} />
              {task.clusterName}
            </span>
            <div className={styles.taskTitleWrap}>
              <span className={styles.taskTitle} role="heading" aria-level={4}>
                {task.title}
              </span>
              {locked && !isComingSoon && (
                <span className={styles.unlockText}>
                  {daysUntil === 1 && <span>נפתחת מחר</span>}

                  {daysUntil > 1 && (
                    <>
                      <span>בעוד</span>
                      <span className={styles.unlockTextUntil}>{daysUntil} ימים</span>
                    </>
                  )}
                </span>
              )}
            </div>
            <span className={styles.taskMeta}>
              {statusLabel && (
                <span className={styles.statusPill}>{statusLabel}</span>
              )}
              <span>{task.taskContentType}</span>
              <span>{durationLabel}</span>


              {isPending && <span className={styles.statusPill}>שומר...</span>}
            </span>
          </span>
        </button>
      </article>
    );
  };

  return (
    <section
      className={styles.tasksSection}
      dir="rtl"
      aria-label="המשימות שלך"
    >
      <div className={styles.railWidthAnchor} data-nta-rail="work-wrap" aria-hidden="true" />
      <header className={styles.sectionHeader}>
        <div>
          <h2 data-nta-rail-station="tasks">המשימות שלך</h2>
          <span className={styles.eyebrow}>
            {props.isComplete
              ? 'המסע הסתיים'
              : `${props.currentDay < 101 ? `יום ${currentDay} · ` : ''}${props.isFrozen ? 'המסע מוקפא' : 'פתוח לביצוע'}`}
          </span>
        </div>
        <div className={styles.summary} aria-label="סיכום המשימות">
          {!props.isComplete && <span><b>{todayCount}</b>של היום</span>}
          <span><b>{lateCount}</b>באיחור</span>
        </div>
      </header>

      {props.isLoading ? (
        <div className={styles.dataState}>טוען את המשימות שלך...</div>
      ) : props.loadError ? (
        <div className={`${styles.dataState} ${styles.dataError}`} role="alert">
          לא ניתן לטעון את המשימות: {props.loadError}
        </div>
      ) : (
        <div id="tasksSection" className={styles.taskGroups}>
          <section
            className={styles.taskGroup}
            aria-label={props.isComplete ? 'משימות שנותרו באיחור' : 'פתוח עכשיו'}
          >
            <div className={`${styles.taskGrid} ${styles.openTasksGrid}`}>
              {visibleTasks.length > 0
                ? visibleTasks.map((task: ITask) => renderTask(task, false))
                : <div className={styles.emptyState}>
                  <div>{props.isComplete ? 'סיימת את כל המשימות במסע.' : 'אין כרגע משימות פתוחות.'}</div>
                  {!props.isComplete && props.nextTaskDay !== undefined && (
                    <div>המשימה הבאה תפתח ביום {props.nextTaskDay}</div>
                  )}
                </div>}

            </div>
          </section>

          {!props.isComplete && (
            <section
              className={styles.taskGroup}
              aria-label="בקרוב במסע"
              data-nta-rail="soon-end"
            >
              <header className={styles.upcomingHeader}>
                <h3 data-nta-rail-station="soon">בקרוב במסע</h3>
                <p>גלויות אך נעולות, וייפתחו כשיגיע המועד</p>
              </header>
              <div className={styles.taskGrid}>
                {upcomingTasks.length > 0
                  ? upcomingTasks.map((task: ITask) => renderTask(task, true))
                  : <div className={styles.emptyState}>אין משימות נוספות בקרוב.</div>}
              </div>
            </section>
          )}
          <footer
            ref={footerRef}
            className={styles.pageFooter}
            data-nta-rail={props.isComplete ? 'soon-end' : undefined}
          >
            <p className={styles.brandLine}>
              נת״ע.{' '}<span>לאנשים שלא עומדים במקום.</span>
            </p>

            <div className={styles.footerSun} data-nta-rail="sun" aria-hidden="true">
              <svg viewBox="2725 1052 170 98" aria-hidden="true"><path fill="#FAAF32" d="M2777.46 1140.37 C2777.46 1140.37 2745.76 1126.11 2746.39 1104.23 C2747.03 1082.35 2761.93 1061.74 2780.00 1059.52 C2798.07 1057.30 2812.02 1060.79 2822.80 1072.84 C2833.58 1084.89 2832.31 1097.89 2832.31 1097.89 L2801.88 1099.79 L2781.58 1118.18 L2778.10 1132.45 L2779.68 1140.06 L2777.46 1140.37"></path><path fill="#0F1E41" d="M2749.76 1100.67 C2749.76 1078.68 2767.90 1060.79 2790.20 1060.79 C2811.27 1060.79 2828.62 1076.58 2830.48 1097.06 L2808.97 1097.06 C2807.39 1096.92 2797.53 1096.65 2785.96 1110.87 C2785.35 1111.62 2784.73 1112.36 2784.12 1113.10 C2778.06 1120.38 2771.80 1127.91 2776.77 1138.26 C2776.77 1138.28 2776.78 1138.30 2776.79 1138.31 C2760.84 1132.79 2749.76 1117.77 2749.76 1100.67 M2745.36 1100.67 C2745.36 1119.19 2757.06 1135.52 2774.08 1141.99 L2731.23 1141.99 C2730.02 1141.99 2729.03 1142.97 2729.03 1144.18 C2729.03 1145.39 2730.02 1146.37 2731.23 1146.37 L2792.79 1146.37 C2794.01 1146.37 2794.98 1145.39 2794.98 1144.18 C2794.98 1142.97 2794.01 1141.99 2792.79 1141.99 L2792.77 1141.99 C2788.25 1141.99 2782.72 1140.52 2780.73 1136.37 C2777.16 1128.92 2780.98 1123.74 2787.50 1115.89 C2788.13 1115.14 2788.76 1114.39 2789.37 1113.63 C2800.01 1100.57 2808.48 1101.41 2808.57 1101.42 C2808.65 1101.43 2808.77 1101.44 2808.86 1101.44 L2888.19 1101.44 C2889.40 1101.44 2890.39 1100.46 2890.39 1099.25 C2890.39 1098.04 2889.40 1097.06 2888.19 1097.06 L2834.89 1097.06 C2833.02 1074.14 2813.69 1056.41 2790.20 1056.41 C2765.48 1056.41 2745.36 1076.26 2745.36 1100.67"></path></svg>
            </div>
          </footer>
        </div>
      )}

      {toast && (
        <div className={styles.toastContainer} aria-live="polite">
          <div className={styles.toast} role="status">
            <span className={styles.toastIcon} aria-hidden="true">
              <ExternalIcon />
            </span>
            <div className={styles.toastText}>
              <strong>{toast.title}</strong>
              <span>{toast.body}</span>
            </div>
            {toast.url && (
              <a
                className={styles.toastOpenLink}
                href={toast.url}
                target="_blank"
                rel="noopener noreferrer"
              >
                פתיחת המשימה
              </a>
            )}
            {toast.completionId !== undefined && (
              <button
                type="button"
                className={styles.toastUndo}
                onClick={undoCompletion}
                disabled={isUndoing}
              >
                <UndoIcon />
                {isUndoing ? 'מבטל...' : 'ביטול'}
              </button>
            )}
          </div>
        </div>
      )}
    </section>
  );
};

export default TasksSection;
