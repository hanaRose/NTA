import * as React from 'react';
import * as ReactDom from 'react-dom';
import styles from './TipsBar.module.scss';
import { IOnboardingTip } from '../../../services/tips/IOnboardingTip';
import { IOnboardingTask } from '../../../services/onboarding/IOnboardingTask';
import { IOnboardingTaskMetrics } from '../../../services/onboarding/IOnboardingTaskMetrics';
import { getOnboardingTaskButtonLabel } from '../../../services/onboarding/getOnboardingTaskButtonLabel';
import { selectClosestUnreadTip } from '../../../services/tips/selectClosestUnreadTip';
import { ITipsBarProps } from './ITipsBarProps';

const LightbulbIcon: React.FC = () => (
  <svg viewBox="0 0 24 24" aria-hidden="true" style={{ strokeWidth: 1.4 }}>
    <path d="M9.3 17v-.9c0-1.1-.5-1.9-1.3-2.8a5.3 5.3 0 1 1 8 0c-.8.9-1.3 1.7-1.3 2.8v.9z" />
    <path d="M9.6 19.4h4.8M10.6 21.6h2.8" />
    <path d="M12 1.6v1.2M5.5 3.9l.9.9M18.5 3.9l-.9.9" />
    <path d="M12 13.2v-2.4M10.6 9.6l1.4 1.2 1.4-1.2" />
  </svg>
);

const CloseIcon: React.FC = () => (
  <svg viewBox="0 0 24 24" aria-hidden="true">
    <path d="m6 6 12 12M18 6 6 18" />
  </svg>
);

const ExternalLinkIcon: React.FC = () => (
  <svg viewBox="0 0 24 24" aria-hidden="true">
    <path d="M14 4h6v6m0-6-9 9" />
    <path d="M18 13v5a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h5" />
  </svg>
);

const CheckIcon: React.FC = () => (
  <svg viewBox="0 0 24 24" aria-hidden="true">
    <path d="m5 12 4 4L19 6" />
  </svg>
);

const ClipboardIcon: React.FC = () => (
  <svg viewBox="0 0 24 24" aria-hidden="true">
    <path d="M9 4.5h6M9 3h6v3H9zM7 5H5.5v16h13V5H17" />
    <path d="M8.5 10h7M8.5 13.5h7M8.5 17h4" />
  </svg>
);

const TimerIcon: React.FC = () => (
  <svg viewBox="0 0 24 24" aria-hidden="true">
    <circle cx="12" cy="13" r="8" />
    <path d="M12 9v4l2.5 1.5M9 2h6M12 2v3" />
  </svg>
);

const PROGRESS_RING_CIRCUMFERENCE: number = 2 * Math.PI * 24;

const ProgressRingTrack: React.FC<{ arcStyle: React.CSSProperties }> = (
  props: { arcStyle: React.CSSProperties }
) => (
  <svg viewBox="0 0 52 52" aria-hidden="true">
    <circle cx="26" cy="26" r="24" />
    <circle cx="26" cy="26" r="24" style={props.arcStyle} />
  </svg>
);

function getCompletedRingStyle(completed: number, total: number): React.CSSProperties {
  const progress: number = total > 0
    ? Math.max(0, Math.min(1, completed / total))
    : 0;
  return {
    strokeDasharray: PROGRESS_RING_CIRCUMFERENCE,
    strokeDashoffset: PROGRESS_RING_CIRCUMFERENCE * (1 - progress)
  };
}

function getSegmentRingStyle(count: number): React.CSSProperties {
  const segmentCount: number = Math.max(0, Math.floor(count));
  if (segmentCount === 0) {
    return {
      strokeDasharray: `0 ${PROGRESS_RING_CIRCUMFERENCE}`,
      strokeDashoffset: 0
    };
  }

  const gap: number = Math.min(8, PROGRESS_RING_CIRCUMFERENCE / (segmentCount * 3));
  const segmentLength: number = PROGRESS_RING_CIRCUMFERENCE / segmentCount - gap;
  return {
    strokeDasharray: `${segmentLength} ${gap}`,
    strokeDashoffset: -gap / 2
  };
}

interface ITaskDialogProps {
  isOpen: boolean;
  title: string;
  subtitle: string;
  tasks: IOnboardingTask[];
  overdueTasks: IOnboardingTask[];
  nextTaskDay?: number;
  isLoading: boolean;
  loadError?: string;
  emptyMessage: string;
  onClose: () => void;
  onTaskAction: (task: IOnboardingTask) => void;
  pendingTaskIds: number[];
  actionMessage?: ITaskActionMessage;
  icon: React.ReactNode;
}

interface ITaskActionMessage {
  text: string;
  url?: string;
  isError: boolean;
}

const TaskDialog: React.FC<ITaskDialogProps> = (props: ITaskDialogProps) => {
  if (!props.isOpen) {
    return null;
  }

  const overdueIds = new Set<number>(props.overdueTasks.map(task => task.id));

  return ReactDom.createPortal(
    <div className={styles.backdrop} dir="rtl" onClick={props.onClose}>
      <section
        className={`${styles.dialog} ${styles.openTasksDialog}`}
        role="dialog"
        aria-modal="true"
        aria-label={props.title}
        onClick={(event: React.MouseEvent<HTMLElement>) => event.stopPropagation()}
      >
        <div className={styles.tipDialogHeader}>
          <button
            type="button"
            className={styles.closeButton}
            onClick={props.onClose}
            aria-label="סגירה"
          >
            <CloseIcon />
          </button>
          <div className={styles.listHeaderContent}>
            <span className={styles.dialogTipIcon} aria-hidden="true">{props.icon}</span>
            <div className={styles.listHeaderText}>
              <h2 className={styles.listDialogTitle}>{props.title}</h2>
              <p className={styles.listDialogSubtitle}>{props.subtitle}</p>
            </div>
          </div>
        </div>
        <div className={styles.listDialogContent}>
          {props.actionMessage && (
            <div
              className={props.actionMessage.isError ? styles.dialogError : styles.dialogMessage}
              role={props.actionMessage.isError ? 'alert' : 'status'}
            >
              {props.actionMessage.text}
              {props.actionMessage.url && (
                <a
                  className={styles.taskActionFallback}
                  href={props.actionMessage.url}
                  target="_blank"
                  rel="noopener noreferrer"
                >
                  פתיחת המשימה
                </a>
              )}
            </div>
          )}
          {props.isLoading ? (
            <div className={styles.dialogMessage}>טוען את המשימות...</div>
          ) : props.loadError ? (
            <div className={styles.dialogError} role="alert">
              לא ניתן לטעון את המשימות: {props.loadError}
            </div>
          ) : props.tasks.length === 0 ? (
            <div className={styles.dialogMessage}>
              <div>{props.emptyMessage}</div>
              {props.nextTaskDay !== undefined && (
                <div>המשימה הבאה תפתח ביום {props.nextTaskDay}</div>
              )}
            </div>
          ) : (
            <ul className={styles.openTaskList}>
              {props.tasks.map((task: IOnboardingTask) => {
                const taskDetails: string[] = [task.taskContentType];
                if (task.duration !== undefined) {
                  taskDetails.push(`${task.duration} דק׳`);
                }
                taskDetails.push(`יום ${task.journeyDay}`);
                const isPending: boolean = props.pendingTaskIds.indexOf(task.id) >= 0;
                const isOverdue = overdueIds.has(task.id);
                const isComingSoon: boolean = !task.url;
                return (
                  <li key={task.id}>
                    <span className={`${styles.openTaskIcon} ${isOverdue ? '' : styles.todayIcon}`} aria-hidden="true">
                      {isOverdue ? <TimerIcon /> : <ClipboardIcon />}
                    </span>
                    <span className={styles.listText}>
                      <strong>{task.title}</strong>
                      <span>{taskDetails.join(' · ')}</span>
                    </span>
                    <button
                      type="button"
                      className={styles.openTaskAction}
                      onClick={() => props.onTaskAction(task)}
                      disabled={isPending || isComingSoon}
                      aria-label={isComingSoon
                        ? `${task.title}, יעלה למסע בקרוב`
                        : `${getOnboardingTaskButtonLabel(task.taskContentType)}: ${task.title}`}
                    >
                      {isPending
                        ? 'שומר...'
                        : (isComingSoon ? 'יעלה למסע בקרוב' : getOnboardingTaskButtonLabel(task.taskContentType))}
                    </button>
                  </li>
                );
              })}
            </ul>
          )}
        </div>
      </section>
    </div>,
    document.body
  );
};

function formatJourneyDay(day: number): string {
  return day === 0 ? 'טרום קליטה' : `יום ${day}`;
}

const TipsBar: React.FC<ITipsBarProps> = (props: ITipsBarProps) => {
  const [readTipIds, setReadTipIds] = React.useState<number[]>([]);
  const [hasInitializedAutomaticTip, setHasInitializedAutomaticTip] = React.useState<boolean>(false);
  const [isListOpen, setIsListOpen] = React.useState<boolean>(false);
  const [isReadTipsExpanded, setIsReadTipsExpanded] = React.useState<boolean>(false);
  const [isOpenTasksOpen, setIsOpenTasksOpen] = React.useState<boolean>(false);
  const [isOverdueTasksOpen, setIsOverdueTasksOpen] = React.useState<boolean>(false);
  const [pendingTaskIds, setPendingTaskIds] = React.useState<number[]>([]);
  const [taskActionMessage, setTaskActionMessage] = React.useState<ITaskActionMessage | undefined>();
  const pendingTaskIdsRef = React.useRef<Set<number>>(new Set<number>());
  const [activeTip, setActiveTip] = React.useState<IOnboardingTip | undefined>();
  const [failedQrTipIds, setFailedQrTipIds] = React.useState<number[]>([]);
  const [isRecordingTipRead, setIsRecordingTipRead] = React.useState<boolean>(false);
  const [tipReadError, setTipReadError] = React.useState<string | undefined>();
  const [tipLinkError, setTipLinkError] = React.useState<string | undefined>();
  const isRecordingTipReadRef = React.useRef<boolean>(false);
  const tips: IOnboardingTip[] = props.tips;
  const effectiveReadTipIds: number[] = hasInitializedAutomaticTip
    ? readTipIds
    : props.readTipIds;
  const closestUnreadTip: IOnboardingTip | undefined =
    selectClosestUnreadTip(tips, effectiveReadTipIds);
  const featuredTip: IOnboardingTip | undefined = closestUnreadTip ||
    (tips.length > 0 ? tips[0] : undefined);
  const readIds: Set<number> = new Set<number>(effectiveReadTipIds);
  const sortByJourneyDay = (first: IOnboardingTip, second: IOnboardingTip): number =>
    second.day - first.day;
  const unreadTips: IOnboardingTip[] = tips
    .filter((tip: IOnboardingTip) => !readIds.has(tip.id))
    .sort(sortByJourneyDay);
  const readTips: IOnboardingTip[] = tips
    .filter((tip: IOnboardingTip) => readIds.has(tip.id))
    .sort(sortByJourneyDay);
  const taskMetrics: IOnboardingTaskMetrics | undefined = props.taskMetrics;
  const actionableOpenTasks: IOnboardingTask[] = props.openTasks.filter(
    (task: IOnboardingTask) => Boolean(task.url)
  );
  const actionableOverdueTasks: IOnboardingTask[] = props.overdueTasks.filter(
    (task: IOnboardingTask) => Boolean(task.url)
  );
  const actionableTaskTotals = taskMetrics?.clusterProgress.reduce(
    (totals: { completed: number; total: number }, cluster) => {
      (cluster.milestones || []).forEach((milestone) => {
        if (!milestone.url) {
          return;
        }
        totals.total++;
        if (milestone.isCompleted) {
          totals.completed++;
        }
      });
      return totals;
    },
    { completed: 0, total: 0 }
  ) || { completed: 0, total: 0 };
  const openTaskCount: number = props.isOpenTasksLoading || props.openTasksLoadError
    ? taskMetrics?.openTaskCount || 0
    : actionableOpenTasks.length;
  const overdueTaskCount: number = props.isOpenTasksLoading || props.openTasksLoadError
    ? taskMetrics?.overdueTaskCount || 0
    : actionableOverdueTasks.length;
  console.log("taskMetrics", taskMetrics);
  const isFeaturedRead: boolean = featuredTip !== undefined &&
    effectiveReadTipIds.indexOf(featuredTip.id) >= 0;
  const isActiveTipRead: boolean = activeTip !== undefined &&
    readTipIds.indexOf(activeTip.id) >= 0;
  const listLabel: string = props.isLoading
    ? 'טוען טיפים'
    : (featuredTip
      ? (isFeaturedRead ? 'הטיפ האחרון' : 'טיפ חדש')
      : (props.loadError ? 'שגיאה בטעינת הטיפים' : 'אין טיפים חדשים'));

  React.useEffect(() => {
    if (!isListOpen && !isOpenTasksOpen && !isOverdueTasksOpen && !activeTip) {
      return undefined;
    }

    const handleKeyDown = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') {
        setIsListOpen(false);
        setIsOpenTasksOpen(false);
        setIsOverdueTasksOpen(false);
        setActiveTip(undefined);
      }
    };

    document.addEventListener('keydown', handleKeyDown);
    return () => document.removeEventListener('keydown', handleKeyDown);
  }, [activeTip, isListOpen, isOpenTasksOpen, isOverdueTasksOpen]);

  React.useEffect(() => {
    if (props.isLoading || hasInitializedAutomaticTip) {
      return;
    }

    const closestUnreadTip: IOnboardingTip | undefined =
      selectClosestUnreadTip(props.tips, props.readTipIds);
    setReadTipIds(props.readTipIds);
    if (closestUnreadTip) {
      const tipToOpen: IOnboardingTip = closestUnreadTip;
      setActiveTip((currentTip: IOnboardingTip | undefined) =>
        currentTip || tipToOpen
      );
    }
    setHasInitializedAutomaticTip(true);
  }, [hasInitializedAutomaticTip, props.isLoading, props.readTipIds, props.tips]);

  const openTip = (tip: IOnboardingTip): void => {
    setTipReadError(undefined);
    setTipLinkError(undefined);
    setIsListOpen(false);
    setActiveTip(tip);
  };

  const renderTipList = (tipsToRender: IOnboardingTip[]): React.ReactElement => (
    <ul className={styles.tipList}>
      {tipsToRender.map((tip: IOnboardingTip) => {
        const isRead: boolean = readIds.has(tip.id);
        return (
          <li key={tip.id}>
            <span
              className={`${styles.listIcon} ${isRead ? '' : styles.featuredListIcon}`}
              aria-hidden="true"
            >
              <LightbulbIcon />
            </span>
            <span className={styles.listText}>
              <b>{tip.title}</b>
              <span>
                {formatJourneyDay(tip.day)} · {isRead ? 'נקרא' : 'עוד לא נקרא'}
              </span>
            </span>
            <button
              type="button"
              className={`${styles.listReadButton} ${isRead ? '' : styles.featuredListReadButton}`}
              onClick={() => openTip(tip)}
            >
              לקריאה
            </button>
          </li>
        );
      })}
    </ul>
  );

  const renderReadTipsToggle = (): React.ReactElement => (
    <button
      type="button"
      className={styles.readTipsToggle}
      aria-expanded={isReadTipsExpanded}
      aria-controls="read-tips-list"
      onClick={() => setIsReadTipsExpanded((isExpanded: boolean) => !isExpanded)}
    >
      <span>
        {isReadTipsExpanded
          ? 'הסתרת טיפים שנקראו'
          : `הצגת טיפים שנקראו (${readTips.length})`}
      </span>
      <span aria-hidden="true">{isReadTipsExpanded ? '−' : '+'}</span>
    </button>
  );

  const handleTaskAction = async (task: IOnboardingTask): Promise<void> => {
    const taskUrl: string | undefined = task.url;
    if (!taskUrl || pendingTaskIdsRef.current.has(task.id)) {
      return;
    }

    pendingTaskIdsRef.current.add(task.id);
    setPendingTaskIds((currentIds: number[]) => currentIds.concat(task.id));
    setTaskActionMessage(undefined);
    const reservedTab: Window | null = window.open('about:blank', '_blank');
    if (reservedTab) {
      reservedTab.opener = null;
    }

    try {
      await props.onCompleteTask(task);
      if (reservedTab && !reservedTab.closed) {
        reservedTab.location.replace(taskUrl);
      } else {
        setTaskActionMessage({
          text: `המשימה "${task.title}" סומנה כהסתיימה.`,
          url: taskUrl,
          isError: false
        });
      }
    } catch (error) {
      if (reservedTab && !reservedTab.closed) {
        reservedTab.close();
      }
      const message: string = error instanceof Error ? error.message : String(error);
      console.error('Could not complete the onboarding task from the task dialog.', error);
      setTaskActionMessage({
        text: `לא ניתן לסמן את המשימה "${task.title}" כהסתיימה: ${message}`,
        isError: true
      });
    } finally {
      pendingTaskIdsRef.current.delete(task.id);
      setPendingTaskIds((currentIds: number[]) =>
        currentIds.filter((taskId: number) => taskId !== task.id)
      );
    }
  };

  const markTipRead = async (): Promise<void> => {
    if (!activeTip || isRecordingTipReadRef.current) {
      return;
    }

    if (isActiveTipRead) {
      setActiveTip(undefined);
      return;
    }

    const tipToRead: IOnboardingTip = activeTip;
    isRecordingTipReadRef.current = true;
    setIsRecordingTipRead(true);
    setTipReadError(undefined);
    await Promise.resolve()
      .then(() => props.onTipRead(tipToRead))
      .then(() => {
        setReadTipIds((currentIds: number[]) =>
          currentIds.indexOf(tipToRead.id) < 0 ? currentIds.concat(tipToRead.id) : currentIds
        );
        setActiveTip(undefined);
      })
      .catch((error: unknown) => {
        const message: string = error instanceof Error ? error.message : String(error);
        console.error('Could not record the onboarding tip read.', error);
        setTipReadError(message);
      })
      .then(() => {
        isRecordingTipReadRef.current = false;
        setIsRecordingTipRead(false);
      });
  };

  const handleTipLinkClick = (event: React.MouseEvent<HTMLAnchorElement>): void => {
    event.preventDefault();
    setTipLinkError(undefined);
    const url: string = event.currentTarget.href;
    const newTab: Window | null = window.open('about:blank', '_blank');
    if (!newTab) {
      setTipLinkError('הדפדפן חסם פתיחת לשונית חדשה. אפשר חלונות קופצים ונסו שוב.');
      return;
    }
    newTab.opener = null;
    newTab.location.replace(url);

    if (!isActiveTipRead) {
      void markTipRead();
    }
  };

  return (
    <div className={`${styles.tipBar} ${isFeaturedRead ? styles.read : ''}`} dir="rtl">
      <div className={styles.featuredTip}>
        <div className={styles.tipHeader}>
          <span className={styles.tipIcon} aria-hidden="true"><LightbulbIcon /></span>
          <div className={styles.tipText}>
            <div className={styles.tipLabel}>
              {listLabel}
              {featuredTip && <span>· {formatJourneyDay(featuredTip.day)}</span>}
              {/* {isFeaturedRead && <span className={styles.readLabel}>נקרא</span>} */}
            </div>
            <div className={styles.tipTitle}>
              {featuredTip
                ? featuredTip.title
                : (props.isLoading
                  ? 'טוען את הטיפים...'
                  : (props.loadError ? 'לא ניתן לטעון את הטיפים' : 'אין כרגע טיפים שפורסמו.'))}
            </div>
            {props.loadError && (
              <div className={styles.tipError} role="alert">
                לא ניתן לטעון את הטיפים: {props.loadError}
              </div>
            )}
          </div>
        </div>
        <div className={styles.actions}>
          <button
            type="button"
            className={`${styles.readButton} ${isFeaturedRead ? styles.readButtonRead : ''}`}
            onClick={() => featuredTip && openTip(featuredTip)}
            disabled={!featuredTip || props.isLoading}
          >
            {isFeaturedRead ? 'לקריאה שוב' : 'לקריאת הטיפ'}
          </button>
          <button
            type="button"
            className={styles.allTipsButton}
            onClick={() => {
              setIsReadTipsExpanded(false);
              setIsListOpen(true);
            }}
          >
            <span>כל הטיפים ({tips.length})</span>
          </button>
        </div>
      </div>
      <div className={styles.separator} />
      {taskMetrics && (
        <div className={styles.progressRows} role="group" aria-label="התקדמות במשימות">
          <a
            href="#journeyMap"
            className={styles.progressRow}
            aria-label={`${actionableTaskTotals.completed} מתוך ${actionableTaskTotals.total} משימות הסתיימו`}
          >
            <span className={`${styles.progressRing} ${styles.completedRing}`} aria-hidden="true">
              <ProgressRingTrack
                arcStyle={getCompletedRingStyle(
                  actionableTaskTotals.completed,
                  actionableTaskTotals.total
                )}
              />
              <CheckIcon />
            </span>

            <div className={styles.metricText}>
              <div className={styles.metricCountLine}>
                <strong>{actionableTaskTotals.completed}</strong>
                <span>מתוך {actionableTaskTotals.total}</span>
              </div>
              <span>משימות הסתיימו</span>
            </div>
          </a>

          <button
            type="button"
            className={`${styles.progressRow} ${styles.openTasksTrigger}`}
            onClick={() => {
              setTaskActionMessage(undefined);
              setIsOpenTasksOpen(true);
            }}
            aria-haspopup="dialog"
            aria-expanded={isOpenTasksOpen}
            aria-label={`הצגת ${openTaskCount} משימות פתוחות`}
          >
            <span className={`${styles.progressRing} ${styles.openRing}`} aria-hidden="true">
              <ProgressRingTrack arcStyle={getSegmentRingStyle(openTaskCount)} />
              <ClipboardIcon />
            </span>
            <div className={styles.metricText}>
              <strong>{openTaskCount}</strong>
              <span>משימות פתוחות</span>
            </div>
          </button>
          <button
            type="button"
            className={`${styles.progressRow} ${styles.openTasksTrigger}`}
            onClick={() => {
              setTaskActionMessage(undefined);
              setIsOverdueTasksOpen(true);
            }}
            aria-haspopup="dialog"
            aria-expanded={isOverdueTasksOpen}
            aria-label={`הצגת ${overdueTaskCount} משימות באיחור`}
          >
            <span className={`${styles.progressRing} ${styles.overdueRing}`} aria-hidden="true">
              <ProgressRingTrack arcStyle={getSegmentRingStyle(overdueTaskCount)} />
              <TimerIcon />
            </span>
            <div className={styles.metricText}>
              <strong>{overdueTaskCount}</strong>
              <span>משימות באיחור</span>
            </div>
          </button>
        </div>
      )
      }
      {
        !taskMetrics && props.isMetricsLoading && (
          <p className={styles.metricsMessage} role="status">טוען נתוני התקדמות...</p>
        )
      }
      {
        !taskMetrics && props.metricsLoadError && (
          <p className={styles.metricsError} role="alert">
            לא ניתן לטעון נתוני התקדמות: {props.metricsLoadError}
          </p>
        )
      }

      {
        isListOpen && ReactDom.createPortal(
          <div className={styles.backdrop} dir="rtl" onClick={() => setIsListOpen(false)}>
            <section
              className={`${styles.dialog} ${styles.listDialog}`}
              role="dialog"
              aria-modal="true"
              aria-label="הטיפים שלי"
              onClick={(event: React.MouseEvent<HTMLElement>) => event.stopPropagation()}
            >
              <div className={styles.tipDialogHeader}>
                <button
                  type="button"
                  className={styles.closeButton}
                  onClick={() => setIsListOpen(false)}
                  aria-label="סגירה"
                >
                  <CloseIcon />
                </button>
                <div className={styles.listHeaderContent}>
                  <span className={styles.dialogTipIcon} aria-hidden="true"><LightbulbIcon /></span>
                  <div className={styles.listHeaderText}>
                    <h2 className={styles.listDialogTitle}>הטיפים שלי</h2>
                    <p className={styles.listDialogSubtitle}>כל הטיפים שקיבלת במסע עד עכשיו.</p>
                  </div>
                </div>
              </div>
              <div className={styles.listDialogContent}>
                {props.isLoading ? (
                  <div className={styles.dialogMessage}>טוען את הטיפים...</div>
                ) : props.loadError ? (
                  <div className={styles.dialogError} role="alert">
                    לא ניתן לטעון את הטיפים: {props.loadError}
                  </div>
                ) : tips.length === 0 ? (
                  <div className={styles.dialogMessage}>אין כרגע טיפים שפורסמו.</div>
                ) : (
                  <div className={styles.tipSections}>
                    <section className={styles.tipSections} aria-labelledby="unread-tips-heading">
                      <h3 className={styles.tipSectionHeading} id="unread-tips-heading">
                        טיפים שלא נקראו ({unreadTips.length})
                      </h3>
                      {unreadTips.length > 0
                        ? renderTipList(unreadTips)
                        : <div className={styles.dialogMessage}>אין טיפים שלא נקראו.</div>}
                    </section>
                    {readTips.length > 0 && (
                      <section className={styles.readTipsSection}>
                        {renderReadTipsToggle()}
                        <div id="read-tips-list" hidden={!isReadTipsExpanded}>
                          {isReadTipsExpanded && renderTipList(readTips)}
                        </div>
                      </section>
                    )}
                  </div>
                )}
              </div>
            </section>
          </div>,
          document.body
        )
      }

      <TaskDialog
        isOpen={isOpenTasksOpen}
        title="משימות פתוחות"
        subtitle="כל מה שפתוח לביצוע עכשיו."
        overdueTasks={actionableOverdueTasks}
        nextTaskDay={props.nextTaskDay}
        tasks={actionableOpenTasks}
        isLoading={props.isOpenTasksLoading}
        loadError={props.openTasksLoadError}
        emptyMessage="אין כרגע משימות פתוחות."
        onClose={() => setIsOpenTasksOpen(false)}
        onTaskAction={handleTaskAction}
        pendingTaskIds={pendingTaskIds}
        actionMessage={taskActionMessage}
        icon={<ClipboardIcon />}
      />

      <TaskDialog
        isOpen={isOverdueTasksOpen}
        title="משימות באיחור"
        subtitle="כדאי להשלים אותן ראשונות."
        overdueTasks={actionableOverdueTasks}
        tasks={actionableOverdueTasks}
        isLoading={props.isOpenTasksLoading}
        loadError={props.openTasksLoadError}
        emptyMessage="אין כרגע משימות באיחור."
        onClose={() => setIsOverdueTasksOpen(false)}
        onTaskAction={handleTaskAction}
        pendingTaskIds={pendingTaskIds}
        actionMessage={taskActionMessage}
        icon={<TimerIcon />}
      />

      {
        activeTip && ReactDom.createPortal(
          <div className={styles.backdrop} dir="rtl" onClick={() => setActiveTip(undefined)}>
            <section
              className={`${styles.dialog} ${activeTip.showQr ? styles.qrTipDialog : ''}`}
              role="dialog"
              aria-modal="true"
              aria-label={activeTip.title}
              onClick={(event: React.MouseEvent<HTMLElement>) => event.stopPropagation()}
            >
              <div className={styles.tipDialogHeader}>
                <button
                  type="button"
                  className={styles.closeButton}
                  onClick={() => setActiveTip(undefined)}
                  aria-label="סגירה"
                >
                  <CloseIcon />
                </button>
                <div className={styles.dialogHeaderContent}>
                  <span className={styles.dialogTipIcon} aria-hidden="true"><LightbulbIcon /></span>

                  <div className={styles.dialogTipMeta}>
                    <span>טיפ · {formatJourneyDay(activeTip.day)}
                       {/* · {activeTip.category} */}
                       </span>
                    <h2 className={styles.dialogTipTitle}>{activeTip.title}</h2>
                  </div>
                </div>
              </div>
              <div className={styles.tipDialogBody}>
                <p className={styles.dialogTipText}>{activeTip.text}</p>
                {activeTip.showQr ? (
                  <div className={styles.tipQr}>
                    {activeTip.qrImageUrl && failedQrTipIds.indexOf(activeTip.id) < 0 ? (
                      <img
                        className={styles.tipQrImage}
                        src={activeTip.qrImageUrl}
                        alt="קוד QR לפתיחת הקישור"
                        onError={() => setFailedQrTipIds((tipIds: number[]) =>
                          tipIds.indexOf(activeTip.id) >= 0 ? tipIds : [...tipIds, activeTip.id]
                        )}
                      />
                    ) : (
                      <div className={styles.tipQrMissing} role="alert">
                        {activeTip.qrImageError ||
                          (activeTip.qrImageUrl
                            ? 'לא ניתן לטעון את תמונת ה-QR.'
                            : 'לא הוגדרה תמונת QR לטיפ הזה.')}
                      </div>
                    )}
                    <div className={styles.tipQrText}>
                      <strong>סורקים את הקוד בטלפון</strong>
                      <span>הקוד פותח את הקישור ישירות בנייד.</span>
                      {activeTip.link && (
                        <a
                          className={styles.tipLink}
                          href={activeTip.link}
                          target="_blank"
                          rel="noopener noreferrer"
                          data-interception="off"
                          onClick={handleTipLinkClick}
                        >
                          <ExternalLinkIcon />
                          {activeTip.linkLabel || 'לפתיחת הקישור'}
                        </a>
                      )}
                    </div>
                  </div>
                ) : activeTip.link ? (
                  <a
                    className={styles.tipLink}
                    href={activeTip.link}
                    target="_blank"
                    rel="noopener noreferrer"
                    data-interception="off"
                    onClick={handleTipLinkClick}
                  >
                    <ExternalLinkIcon />
                    {activeTip.linkLabel || 'לפתיחת הקישור'}
                  </a>
                ) : null}
                {tipLinkError && (
                  <p className={styles.tipError} role="alert">{tipLinkError}</p>
                )}
                {tipReadError && (
                  <p className={styles.tipError} role="alert">
                    לא ניתן לשמור שקראת את הטיפ: {tipReadError}
                  </p>
                )}
                <div className={styles.dialogFooter}>
                  <button
                    type="button"
                    className={styles.ackButton}
                    onClick={markTipRead}
                    disabled={isRecordingTipRead}
                  >
                    {isRecordingTipRead ? 'שומר...' : <><CheckIcon />קיבלתי</>}
                  </button>
                  <small>הטיפ יישאר בדף הבית עד הטיפ הבא.</small>
                </div>
              </div>
            </section>
          </div>,
          document.body
        )
      }
    </div >
  );
};

export default TipsBar;

