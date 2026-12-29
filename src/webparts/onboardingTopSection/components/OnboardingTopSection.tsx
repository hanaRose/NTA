import * as React from 'react';
import styles from './OnboardingTopSection.module.scss';
import type { IOnboardingTopSectionProps, IStoryStation } from './IOnboardingTopSectionProps';
import TipsBar from '../../tipsBar/components/TipsBar';
import ntaLogo from '../../../images/nta-logo-dark.svg';

const MOBILE_PANORAMA_STOPS: readonly number[] = [100, 64, 44, 0];

const IMMERSIVE_MODE_CLASS: string = 'nta-onboarding-immersive';
const DEFAULT_STATION_INTERVAL_SECONDS: number = 8;

const OnboardingTopSection: React.FC<IOnboardingTopSectionProps> = (props: IOnboardingTopSectionProps) => {
  const [position, setPosition] = React.useState(0);
  const [dragging, setDragging] = React.useState(false);
  const [isStationAutoPlayPaused, setIsStationAutoPlayPaused] = React.useState<boolean>(false);
  const [stationTimerRevision, setStationTimerRevision] = React.useState<number>(0);
  const gesture = React.useRef<{ id: number; startX: number; moved: boolean } | null>(null);
  const [hasInteracted, setHasInteracted] = React.useState<boolean>(false);
  const [failedPhotoUrl, setFailedPhotoUrl] = React.useState<string | undefined>();
  const [isImmersive, setIsImmersive] = React.useState<boolean>(true);
  const stations: IStoryStation[] = props.stations;
  const lastIndex = Math.max(0, stations.length - 1);
  const boundedPosition = Math.min(position, lastIndex);
  const activeIndex = Math.round(boundedPosition);
  const activeStation: IStoryStation | undefined = stations[activeIndex];
  // The stops are centered in equal-width RTL columns.
  const activePosition = stations.length ? 100 * (boundedPosition + 0.5) / stations.length : 50;
  let panoramaPosition = lastIndex ? 100 * (1 - boundedPosition / lastIndex) : 50;
  if (stations.length === MOBILE_PANORAMA_STOPS.length) {
    const from = Math.min(Math.floor(boundedPosition), lastIndex - 1);
    const fraction = boundedPosition - from;
    panoramaPosition = MOBILE_PANORAMA_STOPS[from] +
      fraction * (MOBILE_PANORAMA_STOPS[from + 1] - MOBILE_PANORAMA_STOPS[from]);
  }
  const panoramaStyle: React.CSSProperties & { '--nta-panorama-x': string } = {
    '--nta-panorama-x': `${panoramaPosition}%`
  };
  const panoramaImageUrl: string = (props.panoramaImageUrl || '').trim();
  const currentDay: number = readInteger(props.currentDay, 1, 1, 101);
  const userName: string = (props.userName || '').trim() || 'עובד/ת';

  const selectStation = (index: number): void => {
    setPosition(index);
    setHasInteracted(true);
    setStationTimerRevision((revision: number) => revision + 1);
  };

  const positionAtPointer = (event: React.PointerEvent<HTMLDivElement>): number => {
    const bounds = event.currentTarget.getBoundingClientRect();
    if (!bounds.width) return activeIndex;
    const index = (bounds.right - event.clientX) * stations.length / bounds.width - 0.5;
    return Math.max(0, Math.min(lastIndex, index));
  };

  const startPointer = (event: React.PointerEvent<HTMLDivElement>): void => {
    if (!event.isPrimary || event.button !== 0 || !lastIndex) return;
    if (gesture.current && event.currentTarget.hasPointerCapture(gesture.current.id)) return;
    event.currentTarget.setPointerCapture(event.pointerId);
    gesture.current = { id: event.pointerId, startX: event.clientX, moved: false };
    setHasInteracted(true);
    setStationTimerRevision((revision: number) => revision + 1);
  };

  const movePointer = (event: React.PointerEvent<HTMLDivElement>): void => {
    const current = gesture.current;
    if (!current || current.id !== event.pointerId) return;
    if (!current.moved && Math.abs(event.clientX - current.startX) <= 4) return;
    current.moved = true;
    setDragging(true);
    setPosition(positionAtPointer(event));
  };

  const finishPointer = (event: React.PointerEvent<HTMLDivElement>): void => {
    if (gesture.current?.id !== event.pointerId) return;
    // A touch target can lose implicit capture when the rail takes capture.
    if (event.type === 'lostpointercapture' && event.target !== event.currentTarget) return;
    gesture.current = null;
    setDragging(false);
    if (event.type === 'pointerup') {
      selectStation(Math.round(positionAtPointer(event)));
    } else {
      setPosition(current => Math.min(lastIndex, Math.round(current)));
    }
    if (event.currentTarget.hasPointerCapture(event.pointerId)) {
      event.currentTarget.releasePointerCapture(event.pointerId);
    }
  };

  const onMarkerKey = (event: React.KeyboardEvent<HTMLSpanElement>): void => {
    if (gesture.current) return;
    let next: number;
    switch (event.key) {
      case 'ArrowLeft':
      case 'ArrowUp': next = Math.min(lastIndex, activeIndex + 1); break;
      case 'ArrowRight':
      case 'ArrowDown': next = Math.max(0, activeIndex - 1); break;
      case 'Home': next = 0; break;
      case 'End': next = lastIndex; break;
      default: return;
    }
    event.preventDefault();
    selectStation(next);
  };

  React.useEffect(() => {
    const toggleDisplayModeOnShortcut = (event: KeyboardEvent): void => {
      const target: EventTarget | null = event.target;
      const isEditingText: boolean = target instanceof HTMLElement &&
        (target.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(target.tagName));
      if (
        event.ctrlKey &&
        event.shiftKey &&
        event.key.toLowerCase() === 'f' &&
        !event.repeat &&
        !isEditingText
      ) {
        event.preventDefault();
        event.stopPropagation();
        setIsImmersive((current: boolean) => !current);
      }
    };

    document.addEventListener('keydown', toggleDisplayModeOnShortcut);
    return () => {
      document.removeEventListener('keydown', toggleDisplayModeOnShortcut);
    };
  }, []);

  React.useLayoutEffect(() => {
    const root: HTMLElement = document.documentElement;
    root.classList.toggle(IMMERSIVE_MODE_CLASS, isImmersive);
    return () => root.classList.remove(IMMERSIVE_MODE_CLASS);
  }, [isImmersive]);

  React.useEffect(() => {
    if (stations.length < 2 || isStationAutoPlayPaused || dragging) {
      return undefined;
    }

    const intervalSeconds: number = Number.isFinite(props.stationIntervalSeconds)
      ? Math.max(1, props.stationIntervalSeconds)
      : DEFAULT_STATION_INTERVAL_SECONDS;
    const timer: number = window.setTimeout(() => {
      setHasInteracted(true);
      setPosition(activeIndex >= lastIndex ? 0 : activeIndex + 1);
    }, intervalSeconds * 1000);
    return () => window.clearTimeout(timer);
  }, [
    activeIndex,
    dragging,
    isStationAutoPlayPaused,
    lastIndex,
    props.stationIntervalSeconds,
    stationTimerRevision,
    stations.length
  ]);

  if (!activeStation) {
    return null;
  }
  const displayName: string = (props.displayName || '').trim() || 'עובד/ת';
  const userRole: string = (props.userRole || '').trim() || '';
  const userDepartment: string = (props.userDepartment || '').trim() || '';
  const profileDetails: string = [userRole, userDepartment].filter(Boolean).join(' · ');

  function getInitials(name: string): string {
    const words: string[] = name.trim().split(/\s+/).filter(Boolean);
    if (words.length === 0) {
      return '?';
    }

    return words.length > 1
      ? `${words[0].charAt(0)}${words[words.length - 1].charAt(0)}`
      : words[0].slice(0, 2);
  }

  function readInteger(value: number, fallback: number, minimum: number, maximum?: number): number {
    const parsedValue: number = Math.floor(Number(value));
    if (!Number.isFinite(parsedValue)) {
      return fallback;
    }

    return Math.max(minimum, Math.min(maximum === undefined ? parsedValue : maximum, parsedValue));
  }

  return (
    <section
      className={styles.storySection}
      dir="rtl"
      aria-label={props.storyTitle}
      data-nta-rail="hero"
      data-story-dragging={dragging || undefined}
    >
      <div className={styles.heroImage}>
        {panoramaImageUrl ? (
          <img
            key={panoramaImageUrl}
            className={`${styles.heroPhoto} ${styles.panoramaPhoto}`}
            src={panoramaImageUrl}
            alt={activeStation.imageAlt || activeStation.heading}
            style={panoramaStyle}
          />
        ) : activeStation.imageUrl ? (
          <img
            key={`${activeIndex}-${activeStation.imageUrl}`}
            className={styles.heroPhoto}
            src={activeStation.imageUrl}
            alt={activeStation.imageAlt || activeStation.heading}
          />
        ) : (
          <div className={styles.imagePlaceholder} aria-label="יש להגדיר תמונה לתחנה זו" role="img">
            <span>{activeStation.year}</span>
          </div>
        )}
        <div className={styles.heroHeader}>
          <div className={styles.topbar}>
            <div className={styles.profile}>
              <span className={styles.avatar} aria-hidden="true">
                {props.profilePhotoUrl && failedPhotoUrl !== props.profilePhotoUrl ? (
                  <img
                    className={styles.avatarPhoto}
                    src={props.profilePhotoUrl}
                    alt=""
                    onError={() => setFailedPhotoUrl(props.profilePhotoUrl)}
                  />
                ) : getInitials(displayName)}
                <svg className={styles.avatarBorder} viewBox="0 0 54 54" aria-hidden="true">
                  <circle cx="27" cy="27" r="25.5" fill="none" />
                </svg>
              </span>
              <div className={styles.profileText}>
                <div className={styles.profileGreeting}>
                  <strong>מסע הקליטה</strong>{' '}
                  <span>של {displayName}</span>
                </div>
                {profileDetails && <small className={styles.profileDetails}>{profileDetails}</small>}
              </div>
            </div>
            <div className={styles.brand}>
              <img className={styles.logo} src={ntaLogo} alt="נת״ע" />
            </div>
          </div>

          <h1 className={styles.pageTitle} aria-label="100 שנים של חזון, 100 ימים של קליטה">
            <span className={styles.titleLine}>
              <span className={styles.titleWords}>שנים של חזון</span>
              <svg className={styles.titleMark} viewBox="-1 -1 311.5 102" aria-hidden="true">
                <rect x="0" y="0" width="17" height="100" rx="4.2" className={styles.markBar} />
                <path d="M17 50H41M141 50H165" className={styles.markStroke} strokeWidth="9" />
                <path d="M265 50H305" className={styles.markStroke} strokeWidth="9" strokeLinecap="round" />
                <circle cx="91" cy="50" r="41.5" className={styles.markCircle} strokeWidth="17" />
                <circle cx="215" cy="50" r="41.5" className={styles.markCircle} strokeWidth="17" />
                <circle cx="215" cy="50" r="13" className={styles.markDot} />
              </svg>
            </span>
            <span className={styles.subtitleLine}>
              <span className={styles.subtitleWords}><strong>ימים</strong> של קליטה</span>
              <svg className={`${styles.titleMark} ${styles.subtitleMark}`} viewBox="-1 -1 300.5 102" aria-hidden="true">
                <rect x="0" y="0" width="8" height="100" rx="2" className={styles.markBar} />
                <path d="M8 50H28M128 50H148" className={styles.markStroke} strokeWidth="5" />
                <path d="M248 50H296" className={styles.markStroke} strokeWidth="5" strokeDasharray="9 8" />
                <circle cx="78" cy="50" r="46" className={styles.markCircle} strokeWidth="8" />
                <circle cx="198" cy="50" r="46" className={styles.markCircle} strokeWidth="8" />
                <circle cx="198" cy="50" r="13" className={styles.markDot} />
              </svg>
            </span>
          </h1>
        </div>
      </div>

      <div className={styles.mainContent}>

        <div className={styles.intro}>
          <div className={styles.hello}><b>היי {userName},</b>
            {props.isComplete ? (
              <div className={styles.completionNotice} role="status">
                <strong>סיימת את 100 ימי הקליטה</strong>
                <span>כל הכבוד על השלמת 100 ימי המסע!</span>
              </div>
            ) : (
              <>
                {currentDay <= 100 && (
                  console.log('currentDay 1234:', currentDay),
                  <div>היום יום {currentDay} מתוך 100</div>
                )}

                {props.isFrozen && (
                  <p className={styles.freezeNotice} role="status">
                    מסע הקליטה מוקפא כרגע. ספירת הימים נעצרה, אך ניתן להמשיך לבצע משימות פתוחות.
                  </p>
                )}
              </>
            )}
          </div>
          <p>
            {props.isComplete
              ? 'החלום על רכבת קלה בתל אביב נולד ב-1925.'
              : props.welcomeParagraph1}
            {props.isComplete && (
              <>
                {' '}ב-2023 נפתח הקו האדום, הקווים הירוק והסגול בבנייה, והמטרו בדרך.{' '}
                {props.isMale ? 'אתה חלק מהדור שיבנה את ההמשך.' : 'את חלק מהדור שיבנה את ההמשך.'}
              </>
            )}
          </p>
          <p>{props.isComplete
            ? 'מסע הקליטה שלך הושלם. מאחלים לך הצלחה בהמשך הדרך בנת״ע.'
            : props.welcomeParagraph2}</p>
        </div>


        <div className={styles.storyContent}>
          <h2 className={styles.storyTitle}>{props.storyTitle}</h2>
          <button
            type="button"
            className={styles.stationAutoPlayToggle}
            aria-pressed={isStationAutoPlayPaused}
            disabled={stations.length < 2}
            onClick={() => setIsStationAutoPlayPaused((paused: boolean) => !paused)}
          >
            {isStationAutoPlayPaused ? 'הפעלת מעבר אוטומטי' : 'השהיית מעבר אוטומטי'}
          </button>
          <div className={styles.timeline} aria-label="תחנות הסיפור">
            <div
              className={styles.rail}
              onPointerDown={startPointer}
              onPointerMove={movePointer}
              onPointerUp={finishPointer}
              onPointerCancel={finishPointer}
              onLostPointerCapture={finishPointer}
            >
              <span className={styles.railLine} />
              <span
                className={styles.railFill}
                style={{ width: `${activePosition}%` }}
                aria-hidden="true"
              />
              <span
                className={styles.activeMarker}
                style={{ right: `${activePosition}%` }}
                data-idle={!hasInteracted ? 'true' : undefined}
                role="slider"
                tabIndex={0}
                aria-label="תחנות הסיפור"
                aria-valuemin={0}
                aria-valuemax={lastIndex}
                aria-valuenow={activeIndex}
                aria-valuetext={activeStation.year}
                onKeyDown={onMarkerKey}
              >
                <svg viewBox="0 0 24 14" aria-hidden="true">
                  <path d="M8 2.5 3.5 7 8 11.5M16 2.5 20.5 7 16 11.5" />
                </svg>
              </span>
              <div className={styles.stationButtons}>
                {stations.map((station: IStoryStation, index: number) => (
                  <button
                    className={`${styles.stationButton} ${index < activeIndex ? styles.pastStation : ''} ${index === activeIndex ? styles.selectedStation : ''}`}
                    key={`${station.year}-${index}`}
                    type="button"
                    aria-label={`${station.year}: ${station.heading}`}
                    aria-pressed={index === activeIndex}
                    onClick={event => { if (event.detail === 0) selectStation(index); }}
                  >
                    <span className={styles.stationDot} />
                  </button>
                ))}
              </div>
            </div>
            <div className={styles.stationLabels}>
              {stations.map((station: IStoryStation, index: number) => (
                <button
                  className={`${styles.stationLabel} ${index === activeIndex ? styles.selectedLabel : ''}`}
                  key={`${station.year}-label-${index}`}
                  type="button"
                  aria-pressed={index === activeIndex}
                  onClick={() => selectStation(index)}
                >
                  {station.year}
                </button>
              ))}
            </div>
          </div>

          <div
            className={styles.stationDetails}
            key={activeIndex}
            aria-live="polite"
            aria-atomic="true"
          >
            <span
              className={styles.captionPointer}
              style={{ right: `${activePosition}%` }}
              aria-hidden="true"
            />
            {activeStation.title && (
              <p className={styles.stationTitle}>{activeStation.title}</p>
            )}
            <p className={styles.stationHeading}>{activeStation.heading}</p>
          </div>
          <p className={styles.storySign}>
            כי היסטוריה עושים עם <strong>אנשים כמוך.</strong>
          </p>
        </div>

        <aside className={styles.tips} aria-label="טיפים והתקדמות במסע" data-nta-rail="side">
          <TipsBar
            tips={props.tips}
            readTipIds={props.readTipIds}
            isLoading={props.areTipsLoading}
            loadError={props.tipsLoadError}
            taskMetrics={props.taskMetrics}
            isMetricsLoading={props.isMetricsLoading}
            metricsLoadError={props.metricsLoadError}
            openTasks={props.openTasks}
            nextTaskDay={props.nextTaskDay}
            overdueTasks={props.overdueTasks}
            isOpenTasksLoading={props.isOpenTasksLoading}
            openTasksLoadError={props.openTasksLoadError}
            onCompleteTask={props.onCompleteTask}
            onTipRead={props.onTipRead}
          />

        </aside>


      </div>
    </section>
  );
};

export default OnboardingTopSection;
