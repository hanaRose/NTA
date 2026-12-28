import * as React from 'react';
import * as ReactDom from 'react-dom';
import styles from './JourneyMap.module.scss';
import { IJourneyMapProps } from './IJourneyMapProps';
import { IOnboardingClusterMetrics, IOnboardingTaskMilestone } from '../../../services/onboarding/IOnboardingTaskMetrics';
import { IJourneyStreak } from '../../../services/journeyStreaks/IJourneyStreak';

type MilestoneStatus = 'done' | 'open' | 'late' | 'locked';

interface IMilestone {
  id: number;
  title: string;
  day: number;
  amountOfDaysOpen: number;
  isCompleted: boolean;
  taskContentType?: string;
  url?: string;
}

interface IStation {
  id: number;
  name: string;
  description: string;
  color: string;
  iconUrl?: string;
  totalTasks: number;
  completedTasks: number;
  milestones: IMilestone[];
}

interface IMilestoneGroup {
  day: number;
  x: number;
  milestones: IMilestone[];
}

interface IConfettiPiece {
  x: number;
  y: number;
  vx: number;
  vy: number;
  rotation: number;
  rotationVelocity: number;
  size: number;
  color: string;
  shape: 'dot' | 'ring' | 'rect';
  wave: number;
}

interface ITaskActionNotice {
  title: string;
  body: string;
  url?: string;
  completionId?: number;
}

// The wide mockup has a 360-unit label column within a 1150-unit drawing area.
const WIDE_MAP = { width: 1150, right: 790, left: 0, firstRowY: 114, axisY: 30 };
const COMPACT_MAP = { width: 1050, right: 690, left: 40, firstRowY: 132, axisY: 48 };
type MapLayout = typeof WIDE_MAP;
const PHONE_MAP = { width: 720, right: 690, left: 20, firstRowY: 164, axisY: 24 };

function readDay(value: number): number {
  const parsedValue: number = Math.floor(Number(value));
  return Number.isFinite(parsedValue)
    ? Math.max(1, Math.min(100, parsedValue))
    : 1;
}

function getX(day: number, layout: MapLayout): number {
  const clampedDay: number = Math.max(0, Math.min(100, day));
  return layout.right - (layout.right - layout.left) * clampedDay / 100;
}

function getStatus(milestone: IMilestone, currentDay: number): MilestoneStatus {
  if (milestone.isCompleted) {
    return 'done';
  }
  if (milestone.day > currentDay) {
    return 'locked';
  }
  if (milestone.day + milestone.amountOfDaysOpen < currentDay) {
    return 'late';
  }
  return 'open';
}

function isAvailableMilestone(milestone: IMilestone, currentDay: number): boolean {
  const status: MilestoneStatus = getStatus(milestone, currentDay);
  return status === 'open' || status === 'late';
}

function getStatusLabel(status: MilestoneStatus): string {
  switch (status) {
    case 'done':
      return 'הסתיימה';
    case 'open':
      return 'פתוחה';
    case 'late':
      return 'באיחור';
    default:
      return 'נעולה';
  }
}

function getGroups(station: IStation, layout: MapLayout): IMilestoneGroup[] {
  const groups: IMilestoneGroup[] = [];
  const visibleMilestones: IMilestone[] = station.milestones
    .filter((milestone: IMilestone) =>
      Number.isInteger(milestone.day) && milestone.day >= 1 && milestone.day <= 100
    )
    .sort((a: IMilestone, b: IMilestone) => a.day - b.day || a.id - b.id);
  visibleMilestones.forEach((milestone: IMilestone) => {
    const x: number = getX(milestone.day, layout);
    const previousGroup: IMilestoneGroup | undefined = groups[groups.length - 1];
    if (previousGroup && previousGroup.day === milestone.day) {
      previousGroup.milestones.push(milestone);
    } else {
      groups.push({ day: milestone.day, x, milestones: [milestone] });
    }
  });

  return groups;
}

function isStationComplete(station: IStation): boolean {
  return station.totalTasks > 0 && station.completedTasks >= station.totalTasks;
}

function getActionMilestone(
  milestones: IMilestone[],
  currentDay: number
): IMilestone | undefined {
  return milestones.find((milestone: IMilestone) =>
    isAvailableMilestone(milestone, currentDay)
  ) || milestones.find((milestone: IMilestone) =>
    getStatus(milestone, currentDay) === 'done'
  );
}

function getFinishStationX(lastX: number): number {
  const stationOffset: number = 95;
  return lastX >= stationOffset * 2
    ? lastX - stationOffset
    : lastX + stationOffset;
}

function getSystemLocation(url: string): string {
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
}

function mixColors(foreground: string, background: string, weight: number): string {
  const normalize = (color: string): number[] => {
    const hex: string = color.slice(1);
    const normalized: string = hex.length === 3
      ? hex.split('').map((digit: string) => `${digit}${digit}`).join('')
      : hex;
    return [
      parseInt(normalized.slice(0, 2), 16),
      parseInt(normalized.slice(2, 4), 16),
      parseInt(normalized.slice(4, 6), 16)
    ];
  };
  const front: number[] = normalize(foreground);
  const back: number[] = normalize(background);
  const mixed: number[] = front.map((value: number, index: number) =>
    Math.round(value * weight + back[index] * (1 - weight))
  );
  return `rgb(${mixed[0]}, ${mixed[1]}, ${mixed[2]})`;
}

function getTintColor(color: string): string {
  return `color-mix(in srgb, ${color} 15%, white)`;
}

function getCountColor(color: string): string {
  return mixColors(color, '#0f1e41', 0.78);
}

function getMilestoneColor(status: MilestoneStatus, color: string): string {
  if (status === 'done' || status === 'late') {
    return color;
  }
  return status === 'open'
    ? mixColors('#0f1e41', '#ffffff', 0.4)
    : mixColors(color, '#ffffff', 0.28);
}

function getPiePath(index: number, count: number): string {
  const startAngle: number = index * 360 / count - 90;
  const endAngle: number = (index + 1) * 360 / count - 90;
  const startX: number = 20 * Math.cos(startAngle * Math.PI / 180);
  const startY: number = 20 * Math.sin(startAngle * Math.PI / 180);
  const endX: number = 20 * Math.cos(endAngle * Math.PI / 180);
  const endY: number = 20 * Math.sin(endAngle * Math.PI / 180);
  const largeArc: number = endAngle - startAngle > 180 ? 1 : 0;
  return `M0 0L${startX} ${startY}A20 20 0 ${largeArc} 1 ${endX} ${endY}Z`;
}

function getPieSeparator(index: number, count: number): { x: number; y: number } {
  const angle: number = index * 360 / count - 90;
  return {
    x: 20 * Math.cos(angle * Math.PI / 180),
    y: 20 * Math.sin(angle * Math.PI / 180)
  };
}

const laneColors = new Map<string, string>([
  ['תחנת מוצא', '#E2412F'],
  ['מרכז בקרה', '#8E4FD0'],
  ['תנאי הנסיעה', '#4FA83D'],
  ['חוקי הדרך', '#FAAF32'],
  ['מרכז לוגיסטי', '#F07A22'],
  ['המסלול האישי', '#2D7DC3']
]);

function toStations(
  streaks: IJourneyStreak[],
  clusterProgress: IOnboardingClusterMetrics[]
): IStation[] {
  console.info(
    '[JourneyMap] Mapping lanes to task clusters.',
    streaks.map((streak: IJourneyStreak) => {
      const progress: IOnboardingClusterMetrics | undefined = clusterProgress.find(
        (cluster: IOnboardingClusterMetrics) => cluster.name.trim() === streak.title.trim()
      );
      return {
        title: streak.title,
        contentArea: streak.contentArea,
        matchedCluster: progress ? progress.name : 'none',
        totalTasks: progress ? progress.totalTasks : 0,
        milestoneCount: progress && progress.milestones ? progress.milestones.length : 0
      };
    })
  );
  return streaks.map((streak: IJourneyStreak) => {
    const progress: IOnboardingClusterMetrics | undefined = clusterProgress.find(
      (cluster: IOnboardingClusterMetrics) => cluster.name.trim() === streak.title.trim()
    );
    const milestones: IMilestone[] = (progress && progress.milestones ? progress.milestones : [])
      .map((milestone: IOnboardingTaskMilestone) => ({
        id: milestone.id,
        title: milestone.title,
        day: milestone.day,
        amountOfDaysOpen: milestone.amountOfDaysOpen,
        isCompleted: milestone.isCompleted,
        taskContentType: milestone.taskContentType,
        url: milestone.url
      }));
    return {
      id: streak.id,
      name: streak.title,
      description: streak.subTitle,
      color: laneColors.get(streak.title.trim()) || streak.color,
      iconUrl: streak.journyIcon,
      totalTasks: progress ? progress.totalTasks : 0,
      completedTasks: progress ? progress.completedTasks : 0,
      milestones
    };
  });
}

const Legend: React.FC = () => (
  <div className={styles.legend} aria-label="מקרא">
    <span><i aria-hidden="true"><i className={styles.legendDone} /></i>הסתיימה</span>
    <span><i aria-hidden="true"><i className={styles.legendOpen} /></i>פתוחה היום</span>
    <span><i aria-hidden="true"><i className={styles.legendLate} /></i>באיחור</span>
    <span><i aria-hidden="true"><i className={styles.legendLocked} /></i>נעולה, תיפתח במועדה</span>
    <span><i aria-hidden="true"><i className={styles.multiLegendDot} /></i>כמה משימות באותה תחנה</span>
  </div>
);

const TrainIcon: React.FC = () => (
  <svg className={styles.trainIcon} viewBox="0 0 24 24" fill="none" stroke="currentColor"
    strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
    <rect x="4.5" y="4.5" width="15" height="13.5" rx="2.5" />
    <path d="M4.5 11h15M9 2.5h6M8.5 18l-2 3.5M15.5 18l2 3.5" />
    <circle cx="8.5" cy="14.5" r=".6" fill="currentColor" />
    <circle cx="15.5" cy="14.5" r=".6" fill="currentColor" />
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

const JourneyCompleteDialog: React.FC<{ onClose: () => void }> = (
  props: { onClose: () => void }
) => {
  const canvasRef: React.RefObject<HTMLCanvasElement> = React.useRef<HTMLCanvasElement>(null);
  const closeButtonRef: React.RefObject<HTMLButtonElement> = React.useRef<HTMLButtonElement>(null);

  React.useEffect(() => {
    closeButtonRef.current?.focus();
    const dismissOnEscape = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') {
        props.onClose();
      }
    };
    document.addEventListener('keydown', dismissOnEscape);
    return () => document.removeEventListener('keydown', dismissOnEscape);
  }, [props.onClose]);

  React.useEffect(() => {
    const canvas: HTMLCanvasElement | null = canvasRef.current;
    if (!canvas || window.matchMedia('(prefers-reduced-motion: reduce)').matches) {
      return undefined;
    }

    const context: CanvasRenderingContext2D | null = canvas.getContext('2d');
    if (!context) {
      return undefined;
    }

    const colors: string[] = [
      '#FAAF32', '#FAAF32', '#ffffff', '#E2412F',
      '#8A4FD3', '#4CAF3F', '#F07A22', '#2D7DC3'
    ];
    const pieces: IConfettiPiece[] = [];
    const pixelRatio: number = Math.min(2, window.devicePixelRatio || 1);
    let frameId: number = 0;
    let live: boolean = true;
    let rainRemaining: number = 150;
    let lastRainAt: number = 0;
    const startTime: number = window.performance.now();

    const resizeCanvas = (): void => {
      canvas.width = canvas.clientWidth * pixelRatio;
      canvas.height = canvas.clientHeight * pixelRatio;
    };
    const width = (): number => canvas.width / pixelRatio;
    const height = (): number => canvas.height / pixelRatio;
    const addPieces = (count: number, burst: boolean): void => {
      for (let index: number = 0; index < count; index += 1) {
        const angle: number = burst
          ? -Math.PI / 2 + (Math.random() - .5) * Math.PI * 1.5
          : Math.PI / 2;
        const speed: number = burst
          ? 6 + Math.random() * 9
          : .6 + Math.random() * 1.2;
        const shapeRoll: number = Math.random();
        pieces.push({
          x: burst ? width() * .5 : Math.random() * width(),
          y: burst ? height() * .42 : -20 - Math.random() * height() * .6,
          vx: Math.cos(angle) * speed,
          vy: Math.sin(angle) * speed,
          rotation: Math.random() * 6.28,
          rotationVelocity: (Math.random() - .5) * .3,
          size: 5 + Math.random() * 7,
          color: colors[Math.floor(Math.random() * colors.length)],
          shape: shapeRoll < .22 ? 'dot' : shapeRoll < .34 ? 'ring' : 'rect',
          wave: Math.random() * 6.28
        });
      }
    };
    const animate = (now: number): void => {
      if (!live) {
        return;
      }
      const elapsed: number = now - startTime;
      if (elapsed - lastRainAt > 40 && rainRemaining > 0 && elapsed < 2600) {
        addPieces(3, false);
        rainRemaining -= 3;
        lastRainAt = elapsed;
      }

      context.setTransform(pixelRatio, 0, 0, pixelRatio, 0, 0);
      context.clearRect(0, 0, width(), height());
      for (let index: number = pieces.length - 1; index >= 0; index -= 1) {
        const piece: IConfettiPiece = pieces[index];
        piece.vy += .16;
        piece.vx *= .985;
        piece.vy = Math.min(piece.vy, 4.4);
        piece.wave += .08;
        piece.x += piece.vx + Math.sin(piece.wave) * .6;
        piece.y += piece.vy;
        piece.rotation += piece.rotationVelocity;
        if (piece.y > height() + 30) {
          pieces.splice(index, 1);
          continue;
        }

        context.save();
        context.translate(piece.x, piece.y);
        context.rotate(piece.rotation);
        context.fillStyle = piece.color;
        context.strokeStyle = piece.color;
        if (piece.shape === 'dot') {
          context.beginPath();
          context.arc(0, 0, piece.size * .45, 0, 6.28);
          context.fill();
        } else if (piece.shape === 'ring') {
          context.lineWidth = 2;
          context.beginPath();
          context.arc(0, 0, piece.size * .5, 0, 6.28);
          context.stroke();
        } else {
          context.scale(1, Math.cos(piece.wave * 1.7));
          context.fillRect(-piece.size / 2, -piece.size * .3, piece.size, piece.size * .6);
        }
        context.restore();
      }

      if (elapsed < 9000) {
        frameId = window.requestAnimationFrame(animate);
      }
    };
    resizeCanvas();
    window.addEventListener('resize', resizeCanvas);
    addPieces(170, true);
    frameId = window.requestAnimationFrame(animate);

    return () => {
      live = false;
      window.cancelAnimationFrame(frameId);
      window.removeEventListener('resize', resizeCanvas);
    };
  }, []);

  const dialog: React.ReactElement = (
    <div
      className={styles.journeyCompleteOverlay}
      onMouseDown={(event: React.MouseEvent<HTMLDivElement>) => {
        if (event.target === event.currentTarget) {
          props.onClose();
        }
      }}
    >
      <canvas ref={canvasRef} className={styles.journeyCompleteConfetti} aria-hidden="true" />
      <div
        className={styles.journeyCompleteDialog}
        role="dialog"
        aria-modal="true"
        aria-labelledby="journey-complete-title"
        aria-describedby="journey-complete-message"
        dir="rtl"
      >
        <button type="button" className={styles.closeBtn} onClick={props.onClose} data-close="" aria-label="סגירה"><svg viewBox="0 0 24 24" className={styles.ic} style={{ strokeWidth: 1.8 }}><path d="M6 6l12 12M18 6 6 18"></path></svg></button>
        {/* <div className={styles.journeyCompleteTop}>
          <svg
            className={styles.journeyCompleteTrophy}
            viewBox="0 0 96 96"
            role="img"
            aria-label="גביע"
          >
            <path d="M27 14h42v22c0 16-9 27-21 27S27 52 27 36V14Z" fill="#FAAF32" stroke="#0F1E41" strokeWidth="4" />
            <path d="M27 23H14v12c0 12 7 19 18 19M69 23h13v12c0 12-7 19-18 19" fill="none" stroke="#0F1E41" strokeWidth="5" strokeLinecap="round" />
            <path d="M48 63v13M34 82h28M39 76h18" fill="none" stroke="#0F1E41" strokeWidth="5" strokeLinecap="round" />
            <path d="m48 23 3 6 7 1-5 5 1 7-6-3-6 3 1-7-5-5 7-1 3-6Z" fill="#fff" />
          </svg>
        </div> */}
        <div className={styles.ftop}><canvas width="750" height="330"></canvas>
          <img src="../NTA_OB_Images/TaskIcons/trophy.webp" alt="גביע" />
        </div>
        <div className={styles.journeyCompleteBody}>
          <h2 id="journey-complete-title">עשית את זה!!</h2>
          <p id="journey-complete-message">
            השלמת את מסע הקליטה שלך,<br />
            מכאן מתחיל הפרק שלך בנת&quot;ע.
          </p>
          <p className={styles.journeyCompleteWish}>
            מאחלים לך להרגיש בבית,<br />
            למצוא את המקום שלך ולהיות שותף לעשייה משמעותית.
          </p>
        </div>
      </div>
    </div>
  );

  return ReactDom.createPortal(dialog, document.body);
};

const JourneyMap: React.FC<IJourneyMapProps> = (props: IJourneyMapProps) => {
  const [hoveredMilestoneId, setHoveredMilestoneId] = React.useState<string | undefined>();
  const [isMapRevealed, setIsMapRevealed] = React.useState<boolean>(false);
  const [pendingMilestoneIds, setPendingMilestoneIds] = React.useState<number[]>([]);
  const pendingMilestoneIdsRef: React.MutableRefObject<Set<number>> =
    React.useRef<Set<number>>(new Set<number>());
  const [taskActionNotice, setTaskActionNotice] = React.useState<ITaskActionNotice | undefined>();
  const [isUndoing, setIsUndoing] = React.useState<boolean>(false);
  React.useEffect(() => {
    if (!taskActionNotice) {
      return undefined;
    }
    const timeout: number = window.setTimeout(() => setTaskActionNotice(undefined), 6500);
    return () => window.clearTimeout(timeout);
  }, [taskActionNotice]);
  React.useEffect(() => {
    if (!hoveredMilestoneId) return;
    const dismiss = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') setHoveredMilestoneId(undefined);
    };
    document.addEventListener('keydown', dismiss);
    return () => document.removeEventListener('keydown', dismiss);
  }, [hoveredMilestoneId]);

  const [queries] = React.useState(() => ({
    desktop: window.matchMedia('(min-width: 1101px)'),
    phone: window.matchMedia('(max-width: 760px)')
  }));
  const readLayout = React.useCallback((): MapLayout => {
    if (queries.phone.matches) return PHONE_MAP;
    return queries.desktop.matches ? WIDE_MAP : COMPACT_MAP;
  }, [queries]);
  const [viewportLayout, setLayout] = React.useState(readLayout);
  React.useEffect(() => {
    const update = (): void => setLayout(readLayout());
    queries.desktop.addEventListener('change', update);
    queries.phone.addEventListener('change', update);
    update();
    return () => {
      queries.desktop.removeEventListener('change', update);
      queries.phone.removeEventListener('change', update);
    };
  }, [queries, readLayout]);
  const wide = viewportLayout === WIDE_MAP;
  const phone = viewportLayout === PHONE_MAP;
  const tablet = viewportLayout === COMPACT_MAP;
  const [mapHost, setMapHost] = React.useState<HTMLDivElement | null>(null);
  const [hostWidth, setHostWidth] = React.useState(0);
  React.useLayoutEffect(() => {
    if (!tablet || !mapHost) return;
    const measure = (): void => setHostWidth(mapHost.clientWidth);
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(mapHost);
    return () => observer.disconnect();
  }, [tablet, mapHost]);

  // Tablet labels occupy 360 CSS pixels. Use the same coordinates for the SVG
  // and the HTML hit targets so markers stay circular when the host resizes.
  const layout: MapLayout = tablet && hostWidth > 0
    ? { width: hostWidth, right: hostWidth - Math.min(360, hostWidth * .64), left: 26, firstRowY: 114, axisY: 30 }
    : viewportLayout;
  const rowGap = phone ? 138 : 98;
  const currentDay: number = readDay(props.currentDay);
  const currentX: number = getX(currentDay, layout);
  // The map reads the configured lanes from highest to lowest DisplayOrder.
  const stations: IStation[] = toStations(props.streaks, props.clusterProgress).reverse();
  const mapHeight: number = layout.firstRowY + Math.max(0, stations.length - 1) * rowGap + (phone ? 34 : 44);
  const todayPosition: string = `${(layout.width - currentX) / layout.width * 100}%`;

  const activateMilestone = async (milestone: IMilestone): Promise<void> => {
    if (pendingMilestoneIdsRef.current.has(milestone.id)) {
      return;
    }
    const status: MilestoneStatus = getStatus(milestone, currentDay);
    if (status !== 'done' && status !== 'open' && status !== 'late') {
      return;
    }

    const reservedTab: Window | null = milestone.url
      ? window.open('about:blank', '_blank')
      : null;
    if (reservedTab) {
      reservedTab.opener = null;
    }
    pendingMilestoneIdsRef.current.add(milestone.id);
    setTaskActionNotice(undefined);
    setPendingMilestoneIds((ids: number[]) => ids.concat(milestone.id));

    try {
      const completionId: number | undefined = status === 'done'
        ? undefined
        : await props.onCompleteTask(milestone);
      if (milestone.url && reservedTab && !reservedTab.closed) {
        reservedTab.location.replace(milestone.url);
      }

      if (status === 'done') {
        if (!milestone.url) {
          setTaskActionNotice({
            title: 'לא ניתן לפתוח את המשימה',
            body: 'לא הוגדר קישור למשימה זו.'
          });
        }
        return;
      }

      const location: string | undefined = milestone.url
        ? getSystemLocation(milestone.url)
        : undefined;
      setTaskActionNotice({
        title: milestone.taskContentType === 'מפגש' && location
          ? `פרטי המפגש והזימון נמצאים ${location}`
          : location
            ? `המשימה נפתחת ${location} בלשונית חדשה`
            : 'המשימה סומנה כהסתיימה',
        body: milestone.url
          ? 'המשימה סומנה כ״הסתיימה״.'
          : 'המשימה סומנה כהסתיימה, אך לא הוגדר לה קישור.',
        url: milestone.url && (!reservedTab || reservedTab.closed)
          ? milestone.url
          : undefined,
        completionId
      });
    } catch (error) {
      if (reservedTab && !reservedTab.closed) {
        reservedTab.close();
      }
      const message: string = error instanceof Error ? error.message : String(error);
      console.error('Could not complete the onboarding task from the journey map.', error);
      setTaskActionNotice({
        title: 'לא ניתן לסמן את המשימה כהסתיימה',
        body: message
      });
    } finally {
      pendingMilestoneIdsRef.current.delete(milestone.id);
      setPendingMilestoneIds((ids: number[]) =>
        ids.filter((id: number) => id !== milestone.id)
      );
    }
  };

  const undoTaskCompletion = async (completionId: number): Promise<void> => {
    if (isUndoing) {
      return;
    }
    setIsUndoing(true);
    try {
      await props.onUndoCompletion(completionId);
      setTaskActionNotice({
        title: 'הפעולה בוטלה',
        body: 'המשימה חזרה לרשימת המשימות הפתוחות.'
      });
    } catch (error) {
      const message: string = error instanceof Error ? error.message : String(error);
      console.error('Could not undo the journey map task completion.', error);
      setTaskActionNotice({
        title: 'לא ניתן לבטל את השלמת המשימה',
        body: message
      });
    } finally {
      setIsUndoing(false);
    }
  };

  React.useEffect(() => {
    if (isMapRevealed || props.isLoading || props.error || stations.length === 0 || !mapHost) {
      return undefined;
    }

    if (typeof IntersectionObserver === 'undefined') {
      setIsMapRevealed(true);
      return undefined;
    }

    const observer = new IntersectionObserver((entries: IntersectionObserverEntry[]) => {
      if (entries.some((entry: IntersectionObserverEntry) => entry.isIntersecting)) {
        setIsMapRevealed(true);
        observer.disconnect();
      }
    });
    observer.observe(mapHost);
    return () => observer.disconnect();
  }, [isMapRevealed, mapHost, props.isLoading, props.error, stations.length]);

  return (
    <section
      id="journeyMap"
      className={styles.journeyMap}
      dir="rtl"
      aria-label="מפת מסע הקליטה"
      data-nta-rail="map"
      data-nta-map-revision="5"
    >
      <header className={styles.header}>
        <div className={styles.heading}>
          <h2 data-nta-rail-station="map">מפת המסע</h2>
          <span>הסיפור שלך · 100 ימי קליטה</span>
        </div>
      </header>
      <Legend />

      <div className={styles.mapCard} data-nta-rail="map-box">
        {props.isLoading ? (
          <div className={styles.message}>טוען את נתוני המסע...</div>
        ) : props.error ? (
          <div className={styles.message} role="alert">לא ניתן לטעון את נתוני המסע: {props.error}</div>
        ) : stations.length === 0 ? (
          <div className={styles.message}>לא נמצאו מסלולים ברשימת NTA_OB_JourneyStreaks.</div>
        ) : (
          <div className={styles.mapScroll}>
            <div
              ref={setMapHost}
              className={`${styles.mapHost} ${isMapRevealed ? styles.mapRevealed : ''}`}
              style={{ height: mapHeight }}
            >
              {stations.map((station: IStation, index: number) => {
                const y: number = layout.firstRowY + index * rowGap;
                return (
                  <div
                    aria-hidden="true"
                    className={styles.laneBackground}
                    key={`background-${station.id}`}
                    style={{ top: y - (phone ? 94 : 44), backgroundColor: getTintColor(station.color) }}
                  />
                );
              })}
              <svg
                className={styles.mapSvg}
                width="100%"
                height={mapHeight}
                viewBox={`0 0 ${layout.width} ${mapHeight}`}
                preserveAspectRatio="none"
                role="img"
                aria-labelledby="journey-map-title journey-map-description"
              >
                <title id="journey-map-title">מפת מסע הקליטה</title>
                <desc id="journey-map-description">
                  {stations.length} מסלולים לאורך מאה ימי קליטה. היום הנוכחי הוא יום {currentDay}.
                </desc>
                <path
                  d={`M${currentX} ${phone ? layout.axisY + 14 : (wide ? -36 : -30)}V${phone ? mapHeight : mapHeight + (wide ? 34 : 26)}`}
                  className={styles.currentGuide}
                />
                <path d={`M${layout.right} ${layout.axisY}H${tablet ? 0 : layout.left}`} className={styles.axisLine} />
                <path d={`M${layout.right} ${layout.axisY}H${currentX}`} className={styles.axisProgress} />
                <circle cx={layout.right} cy={layout.axisY} r="6.5" className={styles.axisEnd} />
                <circle cx={layout.left} cy={layout.axisY} r="6.5" className={styles.axisStart} />


                {stations.map((station: IStation, index: number) => {
                  const y: number = layout.firstRowY + index * rowGap;
                  const groups: IMilestoneGroup[] = getGroups(station, layout);
                  const firstX: number = groups.length ? groups[0].x : 0;
                  const lastX: number = groups.length ? groups[groups.length - 1].x : 0;
                  const hasFinishStation: boolean = isStationComplete(station) && groups.length > 0;
                  const finishStationX: number = hasFinishStation
                    ? getFinishStationX(lastX)
                    : lastX;

                  return (
                    <g key={station.id}>
                      {groups.length > 0 && firstX > currentX && (
                        <path
                          d={`M${firstX} ${y}H${Math.max(lastX, currentX)}`}
                          className={`${styles.activeTrack} ${styles.trackReveal}`}
                          style={{
                            stroke: station.color,
                            transitionDelay: `${0.15 + index * 0.1}s`
                          }}
                        />
                      )}
                      {groups.length > 0 && lastX < currentX && (
                        <path
                          d={`M${Math.min(firstX, currentX)} ${y}H${lastX}`}
                          className={`${styles.futureTrack} ${styles.trackReveal}`}
                          style={{
                            stroke: station.color,
                            transitionDelay: `${0.35 + index * 0.1}s`
                          }}
                        />
                      )}
                      {hasFinishStation && (
                        <path
                          d={`M${lastX} ${y}H${finishStationX}`}
                          className={`${styles.activeTrack} ${styles.trackReveal}`}
                          style={{
                            stroke: station.color,
                            transitionDelay: `${0.65 + index * 0.1}s`
                          }}
                        />
                      )}

                      {groups.map((group: IMilestoneGroup, groupIndex: number) => {
                        const statuses: MilestoneStatus[] = group.milestones.map(
                          (milestone: IMilestone) => getStatus(milestone, currentDay)
                        );
                        const status: MilestoneStatus = statuses.indexOf('late') >= 0
                          ? 'late'
                          : (statuses.indexOf('open') >= 0
                            ? 'open'
                            : (statuses.every((value: MilestoneStatus) => value === 'done') ? 'done' : 'locked'));
                        const label: string = group.milestones.length === 1
                          ? `יום ${group.milestones[0].day}`
                          : `${group.milestones.length} משימות בתחנה`;

                        return (
                          <g
                            key={`${station.id}-${groupIndex}`}
                            aria-label={`${station.name}, ${label}`}
                            className={`${styles.markerReveal} ${hoveredMilestoneId === `milestone-tooltip-${station.id}-${group.day}`
                              ? styles.markerActive : ''}`}
                            style={{ transitionDelay: `${0.5 + index * 0.1 + groupIndex * 0.05}s` }}
                          >
                            <title>{`${station.name} · ${label}`}</title>
                            {group.milestones.length > 1 && (
                              <g transform={`translate(${group.x} ${y})`} className={styles.multiMarker}>
                                {group.milestones.map((milestone: IMilestone, milestoneIndex: number) => {
                                  const milestoneStatus: MilestoneStatus = getStatus(milestone, currentDay);
                                  return (
                                    <path
                                      d={getPiePath(milestoneIndex, group.milestones.length)}
                                      fill={getMilestoneColor(milestoneStatus, station.color)}
                                      key={milestone.id}
                                    />
                                  );
                                })}
                                {group.milestones.map((_milestone: IMilestone, milestoneIndex: number) => {
                                  const separator = getPieSeparator(
                                    milestoneIndex,
                                    group.milestones.length
                                  );
                                  return (
                                    <line
                                      key={`separator-${milestoneIndex}`}
                                      x1="0"
                                      y1="0"
                                      x2={separator.x}
                                      y2={separator.y}
                                    />
                                  );
                                })}
                              </g>
                            )}


                            {/* ⬇️ ADD FROM HERE */}
                            {/* {group.milestones.length > 1 && status === 'late' && (
                              <React.Fragment>
                                <circle
                                  cx={group.x}
                                  cy={y}
                                  r="10"
                                  className={styles.lateNode}
                                  style={{ fill: station.color }}
                                />
                                <path
                                  d={`M${group.x} ${y - 4.5}V${y + 1.5}`}
                                  className={styles.lateMark}
                                />
                                <circle cx={group.x} cy={y + 5} r="1.3" className={styles.lateDot} />
                              </React.Fragment>
                            )} */}
                            {group.milestones.length > 1 && status === 'late' && (
  <g transform={`translate(${group.x} ${y})`}>
    <circle r="13" fill="#fff" />
    <path d="M-2 -5.5H2L1.3 1.8H-1.3Z" fill={station.color} />
    <circle cy="5.2" r="1.9" fill={station.color} />
  </g>
)}
                            {/* ⬆️ TO HERE */}




                            {group.milestones.length === 1 && status === 'done' && (
                              <circle
                                cx={group.x}
                                cy={y}
                                r="12"
                                className={styles.doneNode}
                                style={{ fill: station.color }}
                              />
                            )}
                            {group.milestones.length === 1 && status === 'open' && (
                              <React.Fragment>
                                <circle
                                  cx={group.x}
                                  cy={y}
                                  r="23"
                                  className={styles.openHalo}
                                  style={{ fill: station.color }}
                                />
                                <circle
                                  cx={group.x}
                                  cy={y}
                                  r="13.5"
                                  className={styles.openNode}
                                  style={{ stroke: station.color }}
                                />
                              </React.Fragment>
                            )}
                            {group.milestones.length === 1 && status === 'late' && (
                              <React.Fragment>
                                <circle
                                  cx={group.x}
                                  cy={y}
                                  r="18"
                                  style={{ fill: station.color }}
                                />
                                <circle
                                  cx={group.x}
                                  cy={y}
                                  r={wide ? 14.5 : 13}
                                  className={styles.lateNode}
                                  style={{ fill: station.color }}
                                />
                                <path
                                  d={`M${group.x} ${y - 4.5}V${y + 1.5}`}
                                  className={styles.lateMark}
                                />
                                <circle cx={group.x} cy={y + 5} r="1.3" className={styles.lateDot} />
                              </React.Fragment>
                            )}
                            {group.milestones.length === 1 && status === 'locked' && (
                              <circle
                                cx={group.x}
                                cy={y}
                                r={wide ? 9.5 : 12}
                                className={styles.lockedNode}
                                style={{ stroke: `color-mix(in srgb, ${station.color} 45%, white)` }}
                              />
                            )}
                          </g>
                        );
                      })}
                    </g>
                  );
                })}
              </svg>

              <div className={styles.axisLabel} style={{ right: phone ? 15 : `${(layout.width - layout.right) / layout.width * 100}%` }}>טרום קליטה</div>
              <div className={styles.axisLabel} style={{ left: phone ? 15 : 0 }}>יום 100</div>
              {stations.map((station: IStation, index: number) => {
                const groups: IMilestoneGroup[] = getGroups(station, layout);
                if (!isStationComplete(station) || groups.length === 0) {
                  return null;
                }
                const y: number = layout.firstRowY + index * rowGap;
                const finishStationX: number = getFinishStationX(groups[groups.length - 1].x);
                // return (
                //   <div
                //     key={`finish-${station.id}`}
                //     className={styles.finishStation}
                //     style={{ left: `${finishStationX / layout.width * 100}%`, top: y }}
                //     role="img"
                //     aria-label={`${station.name}: תחנת סיום, כל המשימות הושלמו`}
                //   >
                //     <span className={styles.finishStationIcon} aria-hidden="true">
                //       <span />
                //     </span>
                //     <span>תחנת סיום</span>
                //   </div>
                // );
                return (
                  <div
                    key={`finish-${station.id}`}
                    className={styles.finishStation}
                    style={{ left: `${(finishStationX / layout.width) * 100}%`, top: y }}
                    dir="rtl"
                    role="img"
                    aria-label={`${station.name}: תחנת סיום, כל המשימות הושלמו`}
                  >
                    <span className={styles.finishStationHangers} aria-hidden="true" >
                      <span />
                      <span />
                    </span>
                    {/* <span className={styles.finishStationPlate} style={{::after: { backgroundColor: station.color } }} aria-hidden="true" />
                      <span className={styles.finishStationIcon} aria-hidden="true" >
                        <span style={{ backgroundColor: station.color }}/>
                      </span>
                      <span>תחנת סיום</span>
                    </span> */}
                    <span
                      className={styles.finishStationPlate}
                      style={{ '--station-color': station.color } as React.CSSProperties}
                    >
                      <span className={styles.finishStationIcon} aria-hidden="true">
                        <span style={{ backgroundColor: station.color }} />
                      </span>
                      <span>תחנת סיום</span>
                    </span>
                  </div>
                );
              })}
              <div className={styles.todayTag} style={{ right: todayPosition }}>
                <TrainIcon />
                <span>{props.isMale ? 'אתה כאן' : 'את כאן'} · יום {currentDay}</span>
              </div>

              {stations.map((station: IStation, index: number) => {
                const y: number = layout.firstRowY + index * rowGap;
                return getGroups(station, layout).map((group: IMilestoneGroup) => {
                  const tooltipId: string = `milestone-tooltip-${station.id}-${group.day}`;
                  const isHovered: boolean = hoveredMilestoneId === tooltipId;
                  const tooltipClasses: string[] = [styles.milestoneTooltip];
                  if (phone && index === 0) {
                    tooltipClasses.push(styles.milestoneTooltipBelow);
                  }
                  if (group.x < 170) {
                    tooltipClasses.push(styles.milestoneTooltipNearLeft);
                  } else if (group.x > layout.width - 170) {
                    tooltipClasses.push(styles.milestoneTooltipNearRight);
                  }
                  const actionMilestone: IMilestone | undefined = getActionMilestone(
                    group.milestones,
                    currentDay
                  );
                  return (
                    <div
                      key={tooltipId}
                      data-marker={group.milestones.length > 1 ? 'group' : getStatus(group.milestones[0], currentDay)}
                      data-actionable={actionMilestone ? 'true' : undefined}
                      data-pending={group.milestones.some((milestone: IMilestone) =>
                        pendingMilestoneIds.indexOf(milestone.id) >= 0
                      ) ? 'true' : undefined}
                      className={`${styles.milestoneTrigger} ${isHovered ? styles.milestoneTriggerActive : ''}`}
                      style={{
                        left: `${group.x / layout.width * 100}%`,
                        top: y
                      }}
                      tabIndex={actionMilestone ? 0 : undefined}
                      role="group"
                      aria-label={`${station.name}, יום ${group.day}, ${group.milestones.length} משימות${
                        actionMilestone ? ', לחיצה תפתח את המשימה או תסמן אותה כהסתיימה' : ''
                      }`}
                      aria-describedby={isHovered ? tooltipId : undefined}
                      onMouseEnter={() => setHoveredMilestoneId(tooltipId)}
                      onMouseLeave={() => setHoveredMilestoneId((currentId: string | undefined) =>
                        currentId === tooltipId ? undefined : currentId
                      )}
                      onFocus={() => setHoveredMilestoneId(tooltipId)}
                      onBlur={(event: React.FocusEvent<HTMLDivElement>) => {
                        if (
                          event.relatedTarget instanceof Node &&
                          event.currentTarget.contains(event.relatedTarget)
                        ) {
                          return;
                        }
                        setHoveredMilestoneId((currentId: string | undefined) =>
                          currentId === tooltipId ? undefined : currentId
                        );
                      }}
                      onClick={(event: React.MouseEvent<HTMLDivElement>) => {
                        if (event.target === event.currentTarget && actionMilestone) {
                          void activateMilestone(actionMilestone);
                        }
                      }}
                      onKeyDown={(event: React.KeyboardEvent<HTMLDivElement>) => {
                        if (
                          event.target !== event.currentTarget ||
                          (event.key !== 'Enter' && event.key !== ' ')
                        ) {
                          return;
                        }
                        if (actionMilestone) {
                          event.preventDefault();
                          void activateMilestone(actionMilestone);
                        }
                      }}
                    >
                      {isHovered && (
                        <div
                          id={tooltipId}
                          className={tooltipClasses.join(' ')}
                          role="group"
                          aria-label={`${station.name}, משימות ליום ${group.day}`}
                        >
                          <div className={styles.stationTooltipHeading}>
                            <span
                              className={styles.stationTooltipAccent}
                              style={{ backgroundColor: station.color }}
                              aria-hidden="true"
                            />
                            <strong className={styles.stationTooltipTitle}>{station.name}</strong>

                          </div>
                          <ul className={styles.stationTaskList}>
                            {group.milestones.map((milestone: IMilestone) => {
                              const status: MilestoneStatus = getStatus(milestone, currentDay);
                              const canActivate: boolean = status === 'done' ||
                                status === 'open' || status === 'late';
                              const isPending: boolean = pendingMilestoneIds.indexOf(milestone.id) >= 0;
                              return (
                                <li
                                  key={milestone.id}
                                  data-status={status}
                                  data-pending={isPending ? 'true' : undefined}
                                  role={canActivate ? 'button' : undefined}
                                  tabIndex={canActivate ? 0 : undefined}
                                  aria-disabled={isPending ? true : undefined}
                                  aria-label={canActivate
                                    ? `${milestone.title}: ${getStatusLabel(status)}. פתיחה ופעולה על המשימה`
                                    : undefined}
                                  style={{
                                    '--task-hover-color': getTintColor(station.color)
                                  } as React.CSSProperties & { '--task-hover-color': string }}
                                  onClick={(event: React.MouseEvent<HTMLLIElement>) => {
                                    event.stopPropagation();
                                    if (canActivate) {
                                      void activateMilestone(milestone);
                                    }
                                  }}
                                  onKeyDown={(event: React.KeyboardEvent<HTMLLIElement>) => {
                                    if (event.key !== 'Enter' && event.key !== ' ') {
                                      return;
                                    }
                                    event.preventDefault();
                                    event.stopPropagation();
                                    if (canActivate) {
                                      void activateMilestone(milestone);
                                    }
                                  }}
                                >
                                  <span
                                    className={styles.stationTaskStatus}
                                    data-status={status}
                                    style={{ color: station.color }}
                                    aria-hidden="true"
                                  />
                                  <span className={styles.stationTaskTitle}>{milestone.title}</span>
                                  <span className={styles.stationTaskStatusText}>
                                    {getStatusLabel(status)}
                                  </span>
                                </li>
                              );
                            })}
                          </ul>
                        </div>
                      )}
                    </div>
                  );
                });
              })}

              {stations.map((station: IStation, index: number) => {
                const y: number = layout.firstRowY + index * rowGap;
                const countColor = !wide
                  ? `color-mix(in srgb, ${station.color} 78%, #0f1e41)`
                  : getCountColor(station.color);
                const label = (
                  <div className={styles.lane} style={phone ? undefined : { top: y - 44 }} key={station.id}>
                    <div
                      className={styles.laneIcon}
                      style={{ borderColor: station.color, boxShadow: `0 8px 18px -10px ${station.color}` }}
                    >
                      {station.iconUrl && <img src={station.iconUrl} alt="" />}
                    </div>
                    <div className={styles.laneText}>
                      <b className={styles.laneTitle}>{station.name}</b>
                      <span className={styles.laneDescription}>{station.description}</span>
                    </div>
                    <em className={styles.laneCount} style={{ color: countColor }}>
                      {station.completedTasks}/{station.totalTasks}
                    </em>
                  </div>
                );
                return phone ? (
                  <div className={styles.mobileLaneRow} style={{ top: y - 82 }} key={station.id}>
                    {label}
                  </div>
                ) : label;
              })}
            </div>
          </div>
        )}
      </div>
      {taskActionNotice && (
        <div className={styles.taskToastContainer} aria-live="polite">
          <div className={styles.taskToast} role="status" dir="rtl">
            <span className={styles.taskToastIcon} aria-hidden="true">
              <ExternalIcon />
            </span>
            <div className={styles.taskToastText}>
              <strong>{taskActionNotice.title}</strong>
              <span>{taskActionNotice.body}</span>
            </div>
            {taskActionNotice.url && (
              <a
                className={styles.taskToastOpenLink}
                href={taskActionNotice.url}
                target="_blank"
                rel="noopener noreferrer"
              >
                פתיחת המשימה
              </a>
            )}
            {taskActionNotice.completionId !== undefined && (
              <button
                type="button"
                className={styles.taskToastUndo}
                onClick={() => {
                  const completionId: number | undefined = taskActionNotice.completionId;
                  if (completionId !== undefined) {
                    void undoTaskCompletion(completionId);
                  }
                }}
                disabled={isUndoing}
              >
                <UndoIcon />
                {isUndoing ? 'מבטל...' : 'ביטול'}
              </button>
            )}
          </div>
        </div>
      )}
      {props.showJourneyCompletePopup && (
        <JourneyCompleteDialog onClose={props.onDismissJourneyCompletePopup} />
      )}
    </section>
  );
};

export default JourneyMap;
