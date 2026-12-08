import * as React from 'react';
import styles from './OnboardingTopSection.module.scss';
import type { IOnboardingTopSectionProps, IStoryStation } from './IOnboardingTopSectionProps';
import TipsBar from '../../tipsBar/components/TipsBar';
import ntaLogo from '../../../images/nta-logo-dark.svg';

const IMMERSIVE_MODE_CLASS: string = 'nta-onboarding-immersive';

const OnboardingTopSection: React.FC<IOnboardingTopSectionProps> = (props: IOnboardingTopSectionProps) => {
  const [selectedIndex, setSelectedIndex] = React.useState<number>(0);
  const [hasInteracted, setHasInteracted] = React.useState<boolean>(false);
  const [failedPhotoUrl, setFailedPhotoUrl] = React.useState<string | undefined>();
  const [isImmersive, setIsImmersive] = React.useState<boolean>(true);
  const stations: IStoryStation[] = props.stations;
  const activeIndex: number = Math.min(selectedIndex, Math.max(0, stations.length - 1));
  const activeStation: IStoryStation | undefined = stations[activeIndex];
  const activePosition: number = stations.length > 1
    ? 12.5 + (activeIndex / (stations.length - 1)) * 75
    : 50;
  const panoramaPosition: number = stations.length > 1
    ? 100 - (activeIndex / (stations.length - 1)) * 100
    : 50;
  const panoramaImageUrl: string = (props.panoramaImageUrl || '').trim();
  const currentDay: number = readInteger(props.currentDay, 1, 1, 100);
  const userName: string = (props.userName || '').trim() || 'עובד/ת';

  const selectStation = (index: number): void => {
    setSelectedIndex(index);
    setHasInteracted(true);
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
    >
      <div className={styles.heroImage}>
        {panoramaImageUrl ? (
          <img
            key={panoramaImageUrl}
            className={styles.heroPhoto}
            src={panoramaImageUrl}
            alt={activeStation.imageAlt || activeStation.heading}
            style={{ objectPosition: `${panoramaPosition}% bottom` }}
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
                <div>היום יום {currentDay} מתוך 100</div>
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
              : 'ברוכה הבאה לנת״ע. החלום על רכבת קלה בתל אביב נולד ב-1925.'}
            {' '}ב-2023 נפתח הקו האדום, הקווים הירוק והסגול בבנייה, והמטרו בדרך. {props.isComplete
              ? 'את חלק מהדור שיבנה את ההמשך.'
              : 'את מצטרפת בדיוק עכשיו, לדור שיבנה את ההמשך.'}
          </p>
          <p>{props.isComplete
            ? 'מסע הקליטה שלך הושלם. מאחלים לך הצלחה בהמשך הדרך בנת״ע.'
            : 'גם המסע שלך מתחיל: 100 ימי קליטה בשישה אשכולות תוכן. בכל יום ייפתחו לך רק המשימות שמתאימות לשלב שלך, כך שתדעי תמיד איפה את ומה מחכה לך.'}</p>
        </div>


        <div className={styles.storyContent}>
          <h2 className={styles.storyTitle}>{props.storyTitle}</h2>
          <div className={styles.timeline} aria-label="תחנות הסיפור">
            <div className={styles.rail}>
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
                aria-hidden="true"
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
                    onClick={() => selectStation(index)}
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
