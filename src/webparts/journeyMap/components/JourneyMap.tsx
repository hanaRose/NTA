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

const MAP_WIDTH: number = 1050;
const AXIS_RIGHT: number = 690;
const AXIS_LEFT: number = 40;
const FIRST_ROW_Y: number = 132;
const ROW_GAP: number = 98;

function readDay(value: number): number {
  const parsedValue: number = Math.floor(Number(value));
  return Number.isFinite(parsedValue)
    ? Math.max(1, Math.min(100, parsedValue))
    : 1;
}

function getX(day: number): number {
  const clampedDay: number = Math.max(0, Math.min(100, day));
  return AXIS_RIGHT - (AXIS_RIGHT - AXIS_LEFT) * clampedDay / 100;
}

function getStatus(milestone: IMilestone, currentDay: number): MilestoneStatus {
  if (milestone.isCompleted) {
    return 'done';
  }
  if (milestone.day < currentDay) {
    return 'late';
  }
  if (milestone.day > currentDay) {
    return 'locked';
  }
  return 'open';
}

function getStatusLabel(status: MilestoneStatus): string {
  switch (status) {
    case 'done':
      return 'הסתיימה';
    case 'open':
      return 'פתוחה היום';
    case 'late':
      return 'באיחור';
    default:
      return 'נעולה';
  }
}

function getGroups(station: IStation): IMilestoneGroup[] {
  const groups: IMilestoneGroup[] = [];
  const visibleMilestones: IMilestone[] = station.milestones
    .filter((milestone: IMilestone) =>
      Number.isInteger(milestone.day) && milestone.day >= 1 && milestone.day <= 100
    )
    .sort((a: IMilestone, b: IMilestone) => a.day - b.day || a.id - b.id);
  visibleMilestones.forEach((milestone: IMilestone) => {
    const x: number = getX(milestone.day);
    const previousGroup: IMilestoneGroup | undefined = groups[groups.length - 1];
    if (previousGroup && previousGroup.day === milestone.day) {
      previousGroup.milestones.push(milestone);
    } else {
      groups.push({ day: milestone.day, x, milestones: [milestone] });
    }
  });

  return groups;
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
  return mixColors(color, '#ffffff', 0.15);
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
        isCompleted: milestone.isCompleted
      }));
    return {
      id: streak.id,
      name: streak.title,
      description: streak.subTitle,
      color: streak.color,
      iconUrl: streak.journyIcon,
      totalTasks: progress ? progress.totalTasks : 0,
      completedTasks: progress ? progress.completedTasks : 0,
      milestones
    };
  });
}

const Legend: React.FC = () => (
  <div className={styles.legend} aria-label="מקרא">
    <span>
      <svg viewBox="0 0 16 16" aria-hidden="true">
        <circle cx="8" cy="8" r="5" fill="#0F1E41" />
        {/* <path d="m5.2 8.2 1.9 1.9 3.8-4" /> */}
      </svg>
      הסתיימה
    </span>
    <span className={styles.statusToday}>
      <svg viewBox="0 0 16 16" aria-hidden="true">
        <circle cx="8" cy="8" r="5.5" />
      </svg>
      פתוחה היום
    </span>
    <span>
      <svg viewBox="0 0 16 16" aria-hidden="true">
        <circle cx="8" cy="8" r="6.5" fill="#0F1E41" />
        <path d="M8 4.8v3.8" />
        <circle cx="8" cy="11.1" r="1" fill="#fff" stroke="none" />
      </svg>
      באיחור
    </span>
    <span>
      <svg viewBox="0 0 34 12" aria-hidden="true">
        <circle cx="28.5" cy="6" r="5" />
      </svg>
      נעולה, תיפתח במועדה
    </span>
    <span>
      <i className={styles.multiLegendDot} aria-hidden="true" />
      כמה משימות באותה תחנה
    </span>
  </div>
);

const TrainIcon: React.FC = () => (
  <svg className={styles.trainIcon} viewBox="-32 -31 64 35" aria-hidden="true">
    <path d="M-20 -23H24Q30 -23 30 -17V-5Q30 -1 26 -1H-27Q-31 -1 -30.4 -4.5L-27 -17Q-25.5 -23 -20 -23Z" fill="#fff" />
    <path d="M-21 -19h8v7h-8zM-10 -19h8v7h-8zM1 -19h8v7h-8zM12 -19h8v7h-8zM-27.5 -10.5L-25 -18.5H-23V-10.5Z" fill="#232A5C" />
    <rect x="-29.5" y="-8.5" width="59" height="3" fill="#F2B33D" />
    <path d="M-2 -23L-6 -30H6" fill="none" stroke="#fff" strokeWidth="2.4" strokeLinecap="round" />
  </svg>
);

const JourneyMap: React.FC<IJourneyMapProps> = (props: IJourneyMapProps) => {
  const [hoveredMilestoneId, setHoveredMilestoneId] = React.useState<string | undefined>();
  const currentDay: number = readDay(props.currentDay);
  const currentX: number = getX(currentDay);
  const stations: IStation[] = toStations(props.streaks, props.clusterProgress);
  const mapHeight: number = FIRST_ROW_Y + Math.max(0, stations.length - 1) * ROW_GAP + 44;
  const todayPosition: string = `${(MAP_WIDTH - currentX) / MAP_WIDTH * 100}%`;

  return (
    <section
      id="journeyMap"
      className={styles.journeyMap}
      dir="rtl"
      aria-label="מפת מסע הקליטה"
      data-nta-rail="map"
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
            <div className={styles.mapHost} style={{ width: '100%', height: mapHeight }}>
              {stations.map((station: IStation, index: number) => {
                const y: number = FIRST_ROW_Y + index * ROW_GAP;
                return (
                  <div
                    aria-hidden="true"
                    className={styles.laneBackground}
                    key={`background-${station.id}`}
                    style={{ top: y - 44, backgroundColor: getTintColor(station.color) }}
                  />
                );
              })}
              <svg
                className={styles.mapSvg}
                width="100%"
                height={mapHeight}
                viewBox={`0 0 ${MAP_WIDTH} ${mapHeight}`}
                preserveAspectRatio="none"
                role="img"
                aria-labelledby="journey-map-title journey-map-description"
              >
                <title id="journey-map-title">מפת מסע הקליטה</title>
                <desc id="journey-map-description">
                  {stations.length} מסלולים לאורך מאה ימי קליטה. היום הנוכחי הוא יום {currentDay}.
                </desc>
                <path d={`M${AXIS_RIGHT} 48H${AXIS_LEFT}`} className={styles.axisLine} />
                <path d={`M${AXIS_RIGHT} 48H${currentX}`} className={styles.axisProgress} />
                <circle cx={AXIS_RIGHT} cy="48" r="6.5" className={styles.axisEnd} />
                <circle cx={AXIS_LEFT} cy="48" r="6.5" className={styles.axisStart} />
                <path
                  d={`M${currentX} 62V${mapHeight}`}
                  className={styles.currentGuide}
                />

                {stations.map((station: IStation, index: number) => {
                  const y: number = FIRST_ROW_Y + index * ROW_GAP;
                  const groups: IMilestoneGroup[] = getGroups(station);
                  const firstX: number = groups.length ? groups[0].x : 0;
                  const lastX: number = groups.length ? groups[groups.length - 1].x : 0;

                  return (
                    <g key={station.id}>
                      {groups.length > 0 && firstX > currentX && (
                        <path
                          d={`M${firstX} ${y}H${Math.max(lastX, currentX)}`}
                          className={styles.activeTrack}
                          style={{ stroke: station.color }}
                        />
                      )}
                      {groups.length > 0 && lastX < currentX && (
                        <path
                          d={`M${Math.min(firstX, currentX)} ${y}H${lastX}`}
                          className={styles.futureTrack}
                          style={{ stroke: station.color }}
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
                          <g key={`${station.id}-${groupIndex}`} aria-label={`${station.name}, ${label}`}>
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
                                  r="20"
                                  className={styles.openHalo}
                                  style={{ fill: station.color }}
                                />
                                <circle
                                  cx={group.x}
                                  cy={y}
                                  r="12"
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
                                  r="15"
                                  className={styles.lateHalo}
                                  style={{ fill: station.color }}
                                />
                                <circle
                                  cx={group.x}
                                  cy={y}
                                  r="12"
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
                                r="12"
                                className={styles.lockedNode}
                                style={{ stroke: station.color }}
                              />
                            )}
                          </g>
                        );
                      })}
                    </g>
                  );
                })}
              </svg>

              <div className={styles.axisLabel} style={{ right: `${(MAP_WIDTH - AXIS_RIGHT) / MAP_WIDTH * 100}%` }}>טרום קליטה</div>
              <div className={styles.axisLabel} style={{ right: `${(MAP_WIDTH - AXIS_LEFT) / MAP_WIDTH * 100}%` }}>יום 100</div>
              <div className={styles.todayTag} style={{ right: todayPosition }}>
                <TrainIcon />
                <span>את כאן · יום {currentDay}</span>
              </div>

              {stations.map((station: IStation, index: number) => {
                const y: number = FIRST_ROW_Y + index * ROW_GAP;
                return getGroups(station).map((group: IMilestoneGroup) => {
                  const tooltipId: string = `milestone-tooltip-${station.id}-${group.day}`;
                  const isHovered: boolean = hoveredMilestoneId === tooltipId;
                  const tooltipClasses: string[] = [styles.milestoneTooltip];
                  if (index === 0) {
                    tooltipClasses.push(styles.milestoneTooltipBelow);
                  }
                  if (group.x < 170) {
                    tooltipClasses.push(styles.milestoneTooltipNearLeft);
                  } else if (group.x > MAP_WIDTH - 170) {
                    tooltipClasses.push(styles.milestoneTooltipNearRight);
                  }
                  return (
                    <div
                      key={tooltipId}
                      className={`${styles.milestoneTrigger} ${isHovered ? styles.milestoneTriggerActive : ''}`}
                      style={{
                        left: `${group.x / MAP_WIDTH * 100}%`,
                        top: y
                      }}
                      tabIndex={0}
                      role="group"
                      aria-label={`${station.name}, יום ${group.day}, ${group.milestones.length} משימות`}
                      aria-describedby={isHovered ? tooltipId : undefined}
                      onMouseEnter={() => setHoveredMilestoneId(tooltipId)}
                      onMouseLeave={() => setHoveredMilestoneId((currentId: string | undefined) =>
                        currentId === tooltipId ? undefined : currentId
                      )}
                      onFocus={() => setHoveredMilestoneId(tooltipId)}
                      onBlur={() => setHoveredMilestoneId((currentId: string | undefined) =>
                        currentId === tooltipId ? undefined : currentId
                      )}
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
                                <li key={milestone.id}>
                                  <span
                                    className={styles.stationTaskStatus}
                                    data-status={status}
                                    style={{ backgroundColor: station.color }}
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
                const y: number = FIRST_ROW_Y + index * ROW_GAP;
                return (
                  <div className={styles.lane} style={{ top: y - 44 }} key={station.id}>
                    <div
                      className={styles.laneIcon}
                      style={{ borderColor: station.color }}
                    >
                      {station.iconUrl && <img src={station.iconUrl} alt="" />}
                    </div>
                    <div className={styles.laneText}>
                      <b className={styles.laneTitle}>{station.name}</b>
                      <span className={styles.laneDescription}>{station.description}</span>
                    </div>
                    <em className={styles.laneCount} style={{ color: getCountColor(station.color) }}>
                      {station.completedTasks}/{station.totalTasks}
                    </em>
                  </div>
                );
              })}
            </div>
          </div>
        )}
      </div>
    </section>
  );
};

export default JourneyMap;
