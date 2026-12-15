import * as React from 'react';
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

function scrollToTaskCard(taskId: number): void {
  const taskCard: HTMLElement | null = document.getElementById(`onboarding-task-card-${taskId}`);
  const taskSection: HTMLElement | null = document.getElementById('tasksSection');
  const target: HTMLElement | null = taskCard || taskSection;
  if (target) {
    target.scrollIntoView();
  }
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

function getFinishStationX(lastX: number): number {
  const stationOffset: number = 95;
  return lastX >= stationOffset * 2
    ? lastX - stationOffset
    : lastX + stationOffset;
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
        isCompleted: milestone.isCompleted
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

const JourneyMap: React.FC<IJourneyMapProps> = (props: IJourneyMapProps) => {
  const [hoveredMilestoneId, setHoveredMilestoneId] = React.useState<string | undefined>();
  const [isMapRevealed, setIsMapRevealed] = React.useState<boolean>(false);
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
                // const finishStationX: number = getFinishStationX(groups[groups.length - 1].x);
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
                  const availableMilestone: IMilestone | undefined = group.milestones.find(
                    (milestone: IMilestone) => isAvailableMilestone(milestone, currentDay)
                  );
                  return (
                    <div
                      key={tooltipId}
                      data-marker={group.milestones.length > 1 ? 'group' : getStatus(group.milestones[0], currentDay)}
                      data-actionable={availableMilestone ? 'true' : undefined}
                      className={`${styles.milestoneTrigger} ${isHovered ? styles.milestoneTriggerActive : ''}`}
                      style={{
                        left: `${group.x / layout.width * 100}%`,
                        top: y
                      }}
                      tabIndex={0}
                      role={availableMilestone ? 'button' : 'group'}
                      aria-label={`${station.name}, יום ${group.day}, ${group.milestones.length} משימות${
                        availableMilestone ? ', לחיצה תגלול למשימה הפתוחה או שבאיחור' : ''
                      }`}
                      aria-describedby={isHovered ? tooltipId : undefined}
                      onMouseEnter={() => setHoveredMilestoneId(tooltipId)}
                      onMouseLeave={() => setHoveredMilestoneId((currentId: string | undefined) =>
                        currentId === tooltipId ? undefined : currentId
                      )}
                      onFocus={() => setHoveredMilestoneId(tooltipId)}
                      onBlur={() => setHoveredMilestoneId((currentId: string | undefined) =>
                        currentId === tooltipId ? undefined : currentId
                      )}
                      onClick={() => {
                        if (availableMilestone) {
                          scrollToTaskCard(availableMilestone.id);
                        }
                      }}
                      onKeyDown={(event: React.KeyboardEvent<HTMLDivElement>) => {
                        if (event.key !== 'Enter' && event.key !== ' ') {
                          return;
                        }
                        if (availableMilestone) {
                          event.preventDefault();
                          scrollToTaskCard(availableMilestone.id);
                        }
                      }}
                    >
                      {isHovered && (
                        <div
                          id={tooltipId}
                          className={tooltipClasses.join(' ')}
                          role="tooltip"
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
                              return (
                                <li
                                  key={milestone.id}
                                  data-status={status}
                                  style={{
                                    '--task-hover-color': getTintColor(station.color)
                                  } as React.CSSProperties & { '--task-hover-color': string }}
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
    </section>
  );
};

export default JourneyMap;
