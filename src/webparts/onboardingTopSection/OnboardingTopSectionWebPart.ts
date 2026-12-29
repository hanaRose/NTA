// import * as React from 'react';
// import { createRoot, type Root } from 'react-dom/client';
// import { Version } from '@microsoft/sp-core-library';
// import {
//   type IPropertyPaneConfiguration,
//   type IPropertyPaneCustomFieldProps,
//   PropertyPaneFieldType,
//   PropertyPaneTextField
// } from '@microsoft/sp-property-pane';
// import { SPHttpClient } from '@microsoft/sp-http';
// import { SPComponentLoader } from '@microsoft/sp-loader';
// import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

// import OnboardingTopSection from './components/OnboardingTopSection';
// import { IOnboardingTopSectionProps, IStoryStation } from './components/IOnboardingTopSectionProps';
// import { IOnboardingProgress } from '../../services/onboarding/IOnboardingProgress';
// import { IOnboardingProgressService } from '../../services/onboarding/IOnboardingProgressService';
// import SharePointOnboardingProgressService from '../../services/onboarding/SharePointOnboardingProgressService';
// import { IOnboardingTask } from '../../services/onboarding/IOnboardingTask';
// import { IOnboardingTasksService } from '../../services/onboarding/IOnboardingTasksService';
// import { IOnboardingTaskMetrics } from '../../services/onboarding/IOnboardingTaskMetrics';
// import { IOnboardingTaskMetricsService } from '../../services/onboarding/IOnboardingTaskMetricsService';
// import SharePointOnboardingTaskMetricsService from '../../services/onboarding/SharePointOnboardingTaskMetricsService';
// import { subscribeToIsraelMidnight } from '../../services/onboarding/onboardingIsraelDay';
// import {
//   ONBOARDING_TASK_COMPLETIONS_CHANGED,
//   notifyOnboardingTaskCompletionsChanged
// } from '../../services/onboarding/onboardingTaskEvents';
// import { IOnboardingTip } from '../../services/tips/IOnboardingTip';
// import { IOnboardingTipsService } from '../../services/tips/IOnboardingTipsService';
// import SharePointOnboardingTipsService from '../../services/tips/SharePointOnboardingTipsService';

// export interface IOnboardingTopSectionWebPartProps {
//   storyTitle: string;
//   storyStations: string;
//   panoramaImageUrl?: string;
//   userRole?: string;
//   welcomeParagraph1Female?: string;
//   welcomeParagraph1Male?: string;
//   welcomeParagraph2Female?: string;
//   welcomeParagraph2Male?: string;
// }

// interface IUserProfileProperty {
//   Key?: string;
//   Value?: unknown;
// }

// interface ICurrentUserProfile {
//   PictureUrl?: unknown;
//   UserProfileProperties?: IUserProfileProperty[] | {
//     results?: IUserProfileProperty[];
//   };
//   d?: ICurrentUserProfile;
// }

// const TODAY_HEADING: string = 'הקווים הירוק והסגול בבנייה, ואת מצטרפת';
// const DEFAULT_WELCOME_PARAGRAPH_1_FEMALE: string = 'ברוכה הבאה לנת״ע. החלום על רכבת קלה בתל אביב נולד ב-1925. ב-2023 נפתח הקו האדום, הקווים הירוק והסגול בבנייה, והמטרו בדרך. את מצטרפת בדיוק עכשיו, לדור שיבנה את ההמשך.';
// const DEFAULT_WELCOME_PARAGRAPH_1_MALE: string = 'ברוך הבא לנת״ע. החלום על רכבת קלה בתל אביב נולד ב-1925. ב-2023 נפתח הקו האדום, הקווים הירוק והסגול בבנייה, והמטרו בדרך. אתה מצטרף בדיוק עכשיו, לדור שיבנה את ההמשך.';
// const DEFAULT_WELCOME_PARAGRAPH_2_FEMALE: string = 'גם המסע שלך מתחיל: 100 ימי קליטה בשישה אשכולות תוכן. בכל יום ייפתחו לך רק המשימות שמתאימות לשלב שלך, כך שתדעי תמיד איפה את ומה מחכה לך.';
// const DEFAULT_WELCOME_PARAGRAPH_2_MALE: string = 'גם המסע שלך מתחיל: 100 ימי קליטה בשישה אשכולות תוכן. בכל יום ייפתחו לך רק המשימות שמתאימות לשלב שלך, כך שתדע תמיד איפה אתה ומה מחכה לך.';

// const DEFAULT_STATIONS: IStoryStation[] = [
//   {
//     year: '1925',
//     heading: 'נולד החלום על רכבת קלה בתל אביב',
//     //description: 'החזון שהתחיל לפני מאה שנה ממשיך להיבנות גם היום.',
//     imageUrl: '',
//     imageAlt: ''
//   },
//   {
//     year: '2023',
//     heading: 'נפתח הקו האדום',
//     //description: 'החלום הופך למציאות ומשנה את הדרך שבה העיר נעה.',
//     imageUrl: '',
//     imageAlt: ''
//   },
//   {
//     year: 'היום',
//     heading: TODAY_HEADING,
//     //description: 'את מצטרפת בדיוק עכשיו, לדור שיבנה את ההמשך.',
//     imageUrl: '',
//     imageAlt: ''
//   },
//   {
//     year: 'הפרק הבא',
//     heading: 'המטרו',
//     //description: 'הסיפור שלנו ממשיך עם האנשים שבונים אותו.',
//     imageUrl: '',
//     imageAlt: ''
//   }
// ];

// function isStoryStation(value: unknown): value is IStoryStation {
//   if (!value || typeof value !== 'object') {
//     return false;
//   }

//   const station: { [key: string]: unknown } = value as { [key: string]: unknown };
//   return typeof station.year === 'string'
//     && (station.title === undefined || typeof station.title === 'string')
//     && typeof station.heading === 'string'
//     //&& typeof station.description === 'string'
//     && typeof station.imageUrl === 'string'
//     && typeof station.imageAlt === 'string';
// }

// export default class OnboardingTopSectionWebPart extends BaseClientSideWebPart<IOnboardingTopSectionWebPartProps> {
//   private _root: Root | undefined;
//   private _stationEditorItems: IStoryStation[] = [];
//   private _profilePhotoUrl: string | undefined;
//   private _profileRole: string | undefined;
//   private _isTopSectionDisposed: boolean = false;
//   private _progress: IOnboardingProgress | undefined;
//   private _profileDepartment: string | undefined;
//   private _progressService: IOnboardingProgressService | undefined;
//   private _taskMetricsService: IOnboardingTaskMetricsService | undefined;
//   private _tasksService: IOnboardingTasksService | undefined;
//   private _taskMetrics: IOnboardingTaskMetrics | undefined;
//   private _metricsError: string | undefined;
//   private _isMetricsLoading: boolean = true;
//   private _openTasks: IOnboardingTask[] = [];
//   private _nextTaskDay: number | undefined;
//   private _overdueTasks: IOnboardingTask[] = [];
//   private _openTasksError: string | undefined;
//   private _isOpenTasksLoading: boolean = true;
//   private _progressError: string | undefined;
//   private _isProgressLoading: boolean = true;
//   private _tipsService: IOnboardingTipsService | undefined;
//   private _tips: IOnboardingTip[] = [];
//   private _readTipIds: number[] = [];
//   private _tipsError: string | undefined;
//   private _areTipsLoading: boolean = true;
//   private _progressPromise: Promise<IOnboardingProgress> | undefined;
//   private _unsubscribeFromIsraelMidnight: (() => void) | undefined;

//   protected async onInit(): Promise<void> {
//     await super.onInit();
//     SPComponentLoader.loadCss('https://fonts.googleapis.com/css2?family=Open+Sans:wght@400;500;600;700&display=swap');
//     SPComponentLoader.loadCss('https://fonts.googleapis.com');
//     SPComponentLoader.loadCss('https://fonts.gstatic.com');
//     SPComponentLoader.loadCss('https://fonts.googleapis.com/css2?family=Open+Sans:wght@300;400;600;700;800&display=swap');
//     this._loadCurrentUserProfile().catch((error: unknown) => {
//       console.error('Unexpected error while loading the current user profile.', error);
//     });
//     this._progressService = new SharePointOnboardingProgressService(
//       this.context.spHttpClient,
//       this.context.pageContext.web.absoluteUrl
//     );
//     const taskService: SharePointOnboardingTaskMetricsService =
//       new SharePointOnboardingTaskMetricsService(
//         this.context.spHttpClient,
//         this.context.pageContext.web.absoluteUrl
//       );
//     this._taskMetricsService = taskService;
//     this._tasksService = taskService;
//     this._tipsService = new SharePointOnboardingTipsService(
//       this.context.spHttpClient,
//       this.context.pageContext.web.absoluteUrl
//     );
//     window.addEventListener(
//       ONBOARDING_TASK_COMPLETIONS_CHANGED,
//       this._onTaskCompletionsChanged
//     );
//     this._unsubscribeFromIsraelMidnight = subscribeToIsraelMidnight(this._onIsraelMidnight);
//     this.loadProgress().catch((error: unknown) => {
//       console.error('Unexpected error while loading onboarding progress.', error);
//     });
//     this.loadOpenTasks().catch((error: unknown) => {
//       console.error('Unexpected error while loading open onboarding tasks.', error);
//     });
//     this.loadTips().catch((error: unknown) => {
//       console.error('Unexpected error while loading onboarding tips.', error);
//     });
//   }

//   private async loadProgress(): Promise<void> {
//     console.log('Loading onboarding progress...');
//     this._progressError = undefined;
//     try {
//       if (!this._progressService) {
//         throw new Error('The onboarding progress service is not available.');
//       }
//       this._progress = await this.getProgress();
//     } catch (error) {
//       this._progressError = error instanceof Error ? error.message : String(error);
//       this._metricsError = this._progressError;
//     } finally {
//       this._isProgressLoading = false;
//     }

//     if (this._progress) {
//       try {
//         if (!this._taskMetricsService) {
//           throw new Error('The onboarding task metrics service is not available.');
//         }
//         this._taskMetrics = await this._taskMetricsService.getForJourney(
//           this._progress.journeyId,
//           this._progress.currentDay
//         );
//       } catch (error) {
//         this._metricsError = error instanceof Error ? error.message : String(error);
//         console.error('Could not load onboarding task metrics.', error);
//       }
//     }

//     this._isMetricsLoading = false;
//     if (!this._isTopSectionDisposed) {
//       this.render();
//     }
//   }

//   private async loadTips(): Promise<void> {
//     try {
//       if (!this._tipsService) {
//         throw new Error('The onboarding tips service is not available.');
//       }
//       const progress: IOnboardingProgress = this._progress || await this.getProgress();
//       const tips: IOnboardingTip[] = await this._tipsService.getPublishedTips(progress.currentDay);
//       this._progress = progress;
//       this._readTipIds = await this._tipsService.getReadTipIds(progress.journeyId);
//       this._tips = tips;
//     } catch (error) {
//       this._tipsError = error instanceof Error ? error.message : String(error);
//       console.error('Could not load onboarding tips.', error);
//     } finally {
//       this._areTipsLoading = false;
//       if (!this._isTopSectionDisposed) {
//         this.render();
//       }
//     }
//   }

//   private async loadOpenTasks(): Promise<void> {
//     this._openTasksError = undefined;
//     this._nextTaskDay = undefined;
//     try {
//       if (!this._tasksService) {
//         throw new Error('The onboarding task service is not available.');
//       }
//       const progress: IOnboardingProgress = this._progress || await this.getProgress();
//       this._progress = progress;
//       const incompleteTasks: IOnboardingTask[] =
//         await this._tasksService.getIncompleteForJourney(progress.journeyId);
//       const futureTaskDays: number[] = incompleteTasks
//         .filter((task: IOnboardingTask) => task.journeyDay > progress.currentDay)
//         .map((task: IOnboardingTask) => task.journeyDay);
//       this._nextTaskDay = futureTaskDays.length > 0 ? Math.min(...futureTaskDays) : undefined;
//       this._openTasks = incompleteTasks
//         .filter((task: IOnboardingTask) => task.journeyDay <= progress.currentDay)
//         .sort((first: IOnboardingTask, second: IOnboardingTask) =>
//           first.journeyDay - second.journeyDay || first.title.localeCompare(second.title)
//         );
//       this._overdueTasks = this._openTasks.filter(
//         (task: IOnboardingTask) => task.journeyDay < progress.currentDay
//       );
//     } catch (error) {
//       this._openTasksError = error instanceof Error ? error.message : String(error);
//       console.error('Could not load open onboarding tasks.', error);
//     } finally {
//       this._isOpenTasksLoading = false;
//       if (!this._isTopSectionDisposed) {
//         this.render();
//       }
//     }
//   }

//   private _onTaskCompletionsChanged = (): void => {
//     if (this._isTopSectionDisposed) {
//       return;
//     }
//     this.loadProgress().catch((error: unknown) => {
//       console.error('Unexpected error while refreshing onboarding progress.', error);
//     });
//     this.loadOpenTasks().catch((error: unknown) => {
//       console.error('Unexpected error while refreshing open onboarding tasks.', error);
//     });
//   };

//   private _onIsraelMidnight = (): void => {
//     if (this._isTopSectionDisposed) {
//       return;
//     }
//     this._progressPromise = undefined;
//     this._progress = undefined;
//     this.loadProgress().catch((error: unknown) => {
//       console.error('Unexpected error while refreshing onboarding progress for the new day.', error);
//     });
//     this.loadOpenTasks().catch((error: unknown) => {
//       console.error('Unexpected error while refreshing open onboarding tasks for the new day.', error);
//     });
//   };

//   private completeTask = async (task: IOnboardingTask): Promise<number> => {
//     if (!this._tasksService) {
//       throw new Error('The onboarding task service is not available.');
//     }
//     const progress: IOnboardingProgress = this._progress || await this.getProgress();
//     const completionId: number = await this._tasksService.createCompletion(
//       progress.journeyId,
//       task.id,
//       task.title,
//       progress.currentDay
//     );
//     notifyOnboardingTaskCompletionsChanged();
//     return completionId;
//   };

//   private getProgress(): Promise<IOnboardingProgress> {
//     if (!this._progressService) {
//       throw new Error('The onboarding progress service is not available.');
//     }
//     if (!this._progressPromise) {
//       const request: Promise<IOnboardingProgress> = this._progressService.getForUser(
//         this.context.pageContext.user.email
//       );
//       console.log("request", request);
//       this._progressPromise = request.catch((error: unknown) => {
//         this._progressPromise = undefined;
//         throw error;
//       });
//     }
//     return this._progressPromise;
//   }

//   private recordTipRead = async (tip: IOnboardingTip): Promise<void> => {
//     if (!this._tipsService) {
//       throw new Error('The onboarding tips service is not available.');
//     }
//     const progress: IOnboardingProgress = this._progress || await this.getProgress();
//     await this._tipsService.recordTipRead(
//       progress.journeyId,
//       tip.id,
//       tip.title,
//       progress.currentDay
//     );
//   };

//   public render(): void {
//     const element: React.ReactElement<IOnboardingTopSectionProps> = React.createElement(
//       OnboardingTopSection,
//       {
//         storyTitle: this.properties.storyTitle || 'הסיפור שלנו',
//         stations: this._getStations(),
//         panoramaImageUrl: this.properties.panoramaImageUrl,
//         displayName: this.context.pageContext.user.displayName,
//         userRole: this._profileRole || this.properties.userRole || 'עובד/ת חדשה',
//         profilePhotoUrl: this._profilePhotoUrl,
//         userDepartment: this._profileDepartment || '',
//         currentDay: this._progress ? this._progress.currentDay : 1,
//         isFrozen: this._progress ? this._progress.isFrozen : false,
//         isComplete: this._progress ? this._progress.isComplete : false,
//         isMale: this._progress?.gender === 'male',
//         welcomeParagraph1: this._progress?.gender === 'male'
//           ? this.properties.welcomeParagraph1Male || DEFAULT_WELCOME_PARAGRAPH_1_MALE
//           : this.properties.welcomeParagraph1Female || DEFAULT_WELCOME_PARAGRAPH_1_FEMALE,
//         welcomeParagraph2: this._progress?.gender === 'male'
//           ? this.properties.welcomeParagraph2Male || DEFAULT_WELCOME_PARAGRAPH_2_MALE
//           : this.properties.welcomeParagraph2Female || DEFAULT_WELCOME_PARAGRAPH_2_FEMALE,
//         userName: this.context.pageContext.user.displayName,
//         taskMetrics: this._taskMetrics,
//         isMetricsLoading: this._isMetricsLoading,
//         metricsLoadError: this._metricsError,
//         openTasks: this._openTasks,
//         nextTaskDay: this._nextTaskDay,
//         overdueTasks: this._overdueTasks,
//         isOpenTasksLoading: this._isOpenTasksLoading,
//         openTasksLoadError: this._openTasksError,
//         onCompleteTask: this.completeTask,
//         tips: this._tips,
//         readTipIds: this._readTipIds,
//         areTipsLoading: this._areTipsLoading,
//         tipsLoadError: this._tipsError,
//         onTipRead: this.recordTipRead
//       }
//     );

//     if (!this._root) {
//       this._root = createRoot(this.domElement);
//     }
//     this._root.render(element);
//   }

//   protected onDispose(): void {
//     this._isTopSectionDisposed = true;
//     window.removeEventListener(
//       ONBOARDING_TASK_COMPLETIONS_CHANGED,
//       this._onTaskCompletionsChanged
//     );
//     this._unsubscribeFromIsraelMidnight?.();
//     this._root?.unmount();
//     this._root = undefined;
//   }

//   protected get dataVersion(): Version {
//     return Version.parse('1.2');
//   }

//   protected onAfterDeserialize(properties: IOnboardingTopSectionWebPartProps, dataVersion: Version): IOnboardingTopSectionWebPartProps {
//     const restored = super.onAfterDeserialize(properties, dataVersion);
//     const restoredWithWelcomeCopy: IOnboardingTopSectionWebPartProps = {
//       ...restored,
//       welcomeParagraph1Female: restored.welcomeParagraph1Female || DEFAULT_WELCOME_PARAGRAPH_1_FEMALE,
//       welcomeParagraph1Male: restored.welcomeParagraph1Male || DEFAULT_WELCOME_PARAGRAPH_1_MALE,
//       welcomeParagraph2Female: restored.welcomeParagraph2Female || DEFAULT_WELCOME_PARAGRAPH_2_FEMALE,
//       welcomeParagraph2Male: restored.welcomeParagraph2Male || DEFAULT_WELCOME_PARAGRAPH_2_MALE
//     };
//     if (!restoredWithWelcomeCopy.storyStations || (dataVersion && !dataVersion.lessThan(this.dataVersion))) {
//       return restoredWithWelcomeCopy;
//     }

//     try {
//       const stations: unknown = JSON.parse(restoredWithWelcomeCopy.storyStations);
//       if (Array.isArray(stations) && stations.every(isStoryStation)) {
//         const previousHeading = stations.find((station: IStoryStation) =>
//           station.year === 'היום' && station.heading === 'הקווים הירוק והסגול בבנייה'
//         );
//         if (previousHeading) {
//           previousHeading.heading = TODAY_HEADING;
//           return { ...restoredWithWelcomeCopy, storyStations: JSON.stringify(stations) };
//         }
//       }
//     } catch {
//       // Keep the original setting for the existing fallback in _getStations.
//     }
//     return restoredWithWelcomeCopy;
//   }

//   protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
//     this._stationEditorItems = this._getStations().map((station: IStoryStation) => ({ ...station }));

//     return {
//       pages: [
//         {
//           header: {
//             description: 'עריכת הכותרת ותחנות הסיפור'
//           },
//           groups: [
//             {
//               groupName: 'תוכן הסיפור',
//               groupFields: [
//                 PropertyPaneTextField('storyTitle', {
//                   label: 'כותרת'
//                 }),
//                 PropertyPaneTextField('userRole', {
//                   label: 'תפקיד ברירת מחדל (אם לא מוגדר בפרופיל)'
//                 }),
//                 PropertyPaneTextField('panoramaImageUrl', {
//                   label: 'כתובת תמונת הפנורמה',
//                   description: 'תמונה רחבה אחת שתוצג בחיתוך שונה בכל תחנת סיפור'
//                 }),
//                 PropertyPaneTextField('welcomeParagraph1Female', {
//                   label: 'טקסט פתיחה — נקבה',
//                   multiline: true
//                 }),
//                 PropertyPaneTextField('welcomeParagraph1Male', {
//                   label: 'טקסט פתיחה — זכר',
//                   multiline: true
//                 }),
//                 PropertyPaneTextField('welcomeParagraph2Female', {
//                   label: 'טקסט המסע — נקבה',
//                   multiline: true
//                 }),
//                 PropertyPaneTextField('welcomeParagraph2Male', {
//                   label: 'טקסט המסע — זכר',
//                   multiline: true
//                 }),
//                 {
//                   type: PropertyPaneFieldType.Custom,
//                   targetProperty: 'storyStations',
//                   properties: {
//                     key: 'story-stations-editor',
//                     isInternal: false,
//                     onRender: this._renderStationEditor
//                   }
//                 }
//               ]
//             }
//           ]
//         }
//       ]
//     };
//   }

//   private _getStations(): IStoryStation[] {
//     const value: string = this.properties.storyStations;
//     if (!value) {
//       return DEFAULT_STATIONS;
//     }

//     try {
//       const parsed: unknown = JSON.parse(value);
//       if (!Array.isArray(parsed) || parsed.length === 0 || !parsed.every(isStoryStation)) {
//         throw new Error('Station configuration must be a non-empty list of complete stations.');
//       }
//       return parsed;
//     } catch (error) {
//       console.error('Unable to read the story stations property. Using the default stations.', error);
//       return DEFAULT_STATIONS;
//     }
//   }

//   private async _loadCurrentUserProfile(): Promise<void> {
//     try {
//       const webUrl: string = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
//       const response = await this.context.spHttpClient.get(
//         `${webUrl}/_api/SP.UserProfiles.PeopleManager/GetMyProperties`,
//         SPHttpClient.configurations.v1,
//         { headers: { Accept: 'application/json;odata=nometadata' } }
//       );
//       if (!response.ok) {
//         throw new Error(`Could not read the current user's SharePoint profile (${response.status} ${response.statusText}).`);
//       }

//       const profileResponse: ICurrentUserProfile = await response.json() as ICurrentUserProfile;
//       const profile: ICurrentUserProfile = profileResponse.d || profileResponse;
//       const photoUrl: string = typeof profile.PictureUrl === 'string' ? profile.PictureUrl.trim() : '';
//       this._profilePhotoUrl = photoUrl
//         ? new URL(photoUrl, webUrl).toString()
//         : undefined;

//       const title: string = this._getProfileProperty(profile, 'Title');
//       const department: string = this._getProfileProperty(profile, 'Department');
//       this._profileDepartment = department || undefined;
//       this._profileRole = title || undefined;

//       if (!this._isTopSectionDisposed) {
//         this.render();
//       }
//     } catch (error) {
//       console.warn('Unable to load the current user profile; showing initials and the configured role instead.', error);
//     }
//   }

//   private _getProfileProperty(profile: ICurrentUserProfile, propertyName: string): string {
//     const rawProperties = profile.UserProfileProperties;
//     const properties: IUserProfileProperty[] = Array.isArray(rawProperties)
//       ? rawProperties
//       : rawProperties?.results || [];
//     const property: IUserProfileProperty | undefined = properties.find(
//       (item: IUserProfileProperty) => item.Key === propertyName
//     );
//     return typeof property?.Value === 'string' ? property.Value.trim() : '';
//   }

//   private _renderStationEditor: IPropertyPaneCustomFieldProps['onRender'] = (
//     domElement: HTMLElement,
//     _context?: unknown,
//     changeCallback?: (targetProperty?: string, newValue?: unknown, isValidEntry?: boolean) => void
//   ): void => {
//     domElement.textContent = '';
//     const editor: HTMLDivElement = document.createElement('div');
//     editor.style.cssText = 'display:flex;flex-direction:column;gap:12px;';
//     domElement.appendChild(editor);

//     const publishStations = (): void => {
//       changeCallback?.('storyStations', JSON.stringify(this._stationEditorItems));
//     };

//     this._stationEditorItems.forEach((station: IStoryStation, index: number) => {
//       const card: HTMLDivElement = document.createElement('div');
//       card.style.cssText = 'border:1px solid #d1d1d1;border-radius:4px;padding:12px;display:flex;flex-direction:column;gap:8px;';

//       const heading: HTMLDivElement = document.createElement('div');
//       heading.style.cssText = 'display:flex;align-items:center;justify-content:space-between;font-weight:600;';
//       heading.textContent = `תחנה ${index + 1}`;

//       const removeButton: HTMLButtonElement = document.createElement('button');
//       removeButton.type = 'button';
//       removeButton.textContent = 'הסרת תחנה';
//       removeButton.disabled = this._stationEditorItems.length <= 1;
//       removeButton.style.cssText = 'border:0;background:transparent;color:#a4262c;cursor:pointer;font:inherit;';
//       removeButton.setAttribute('aria-label', `הסרת תחנה ${index + 1}`);
//       removeButton.addEventListener('click', () => {
//         this._stationEditorItems.splice(index, 1);
//         publishStations();
//         this._renderStationEditor(domElement, undefined, changeCallback);
//       });
//       heading.appendChild(removeButton);
//       card.appendChild(heading);

//       const addTextField = (labelText: string, property: keyof IStoryStation, multiline: boolean = false): void => {
//         const label: HTMLLabelElement = document.createElement('label');
//         label.style.cssText = 'display:flex;flex-direction:column;gap:4px;font-weight:400;';
//         label.appendChild(document.createTextNode(labelText));

//         const input: HTMLInputElement | HTMLTextAreaElement = multiline
//           ? document.createElement('textarea')
//           : document.createElement('input');
//         if (input instanceof HTMLInputElement) {
//           input.type = 'text';
//         } else {
//           input.rows = 3;
//         }
//         input.value = station[property] || '';
//         input.style.cssText = 'box-sizing:border-box;width:100%;padding:6px;border:1px solid #8a8886;border-radius:2px;font:inherit;';
//         input.addEventListener('input', () => {
//           station[property] = input.value;
//           publishStations();
//         });
//         label.appendChild(input);
//         card.appendChild(label);
//       };

//       addTextField('שנה או שם התחנה', 'year');
//       addTextField('כותרת נוספת לתחנה', 'title');
//       addTextField('כותרת התחנה', 'heading');
//       //addTextField('טקסט מתחת לציר', 'description', true);
//       addTextField('כתובת תמונה (URL)', 'imageUrl');
//       addTextField('טקסט חלופי לתמונה', 'imageAlt');
//       editor.appendChild(card);
//     });

//     const addButton: HTMLButtonElement = document.createElement('button');
//     addButton.type = 'button';
//     addButton.textContent = '+ הוספת תחנה';
//     addButton.style.cssText = 'padding:8px 12px;border:1px solid #0078d4;border-radius:3px;background:#fff;color:#005a9e;cursor:pointer;font:inherit;';
//     addButton.addEventListener('click', () => {
//       this._stationEditorItems.push({
//         year: '',
//         title: '',
//         heading: '',
//         //description: '',
//         imageUrl: '',
//         imageAlt: ''
//       });
//       publishStations();
//       this._renderStationEditor(domElement, undefined, changeCallback);
//     });
//     editor.appendChild(addButton);
//   };
// }


import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  type IPropertyPaneCustomFieldProps,
  PropertyPaneFieldType,
  PropertyPaneSlider,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { MSGraphClientV3, SPHttpClient } from '@microsoft/sp-http';
import { SPComponentLoader } from '@microsoft/sp-loader';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import OnboardingTopSection from './components/OnboardingTopSection';
import { IOnboardingTopSectionProps, IStoryStation } from './components/IOnboardingTopSectionProps';
import { IOnboardingProgress } from '../../services/onboarding/IOnboardingProgress';
import { IOnboardingProgressService } from '../../services/onboarding/IOnboardingProgressService';
import SharePointOnboardingProgressService from '../../services/onboarding/SharePointOnboardingProgressService';
import { IOnboardingTask } from '../../services/onboarding/IOnboardingTask';
import { IOnboardingTasksService } from '../../services/onboarding/IOnboardingTasksService';
import { classifyOnboardingTask } from '../../services/onboarding/classifyOnboardingTask';
import { IOnboardingTaskMetrics } from '../../services/onboarding/IOnboardingTaskMetrics';
import { IOnboardingTaskMetricsService } from '../../services/onboarding/IOnboardingTaskMetricsService';
import SharePointOnboardingTaskMetricsService from '../../services/onboarding/SharePointOnboardingTaskMetricsService';
import { subscribeToIsraelMidnight } from '../../services/onboarding/onboardingIsraelDay';
import {
  ONBOARDING_TASK_COMPLETIONS_CHANGED,
  notifyOnboardingTaskCompletionsChanged
} from '../../services/onboarding/onboardingTaskEvents';
import { IOnboardingTip } from '../../services/tips/IOnboardingTip';
import { IOnboardingTipsService } from '../../services/tips/IOnboardingTipsService';
import SharePointOnboardingTipsService from '../../services/tips/SharePointOnboardingTipsService';

export interface IOnboardingTopSectionWebPartProps {
  storyTitle: string;
  storyStations: string;
  stationIntervalSeconds?: number;
  panoramaImageUrl?: string;
  userRole?: string;
  welcomeParagraph1Female?: string;
  welcomeParagraph1Male?: string;
  welcomeParagraph2Female?: string;
  welcomeParagraph2Male?: string;
}

interface IUserProfileProperty {
  Key?: string;
  Value?: unknown;
}

interface ICurrentUserProfile {
  PictureUrl?: unknown;
  UserProfileProperties?: IUserProfileProperty[] | {
    results?: IUserProfileProperty[];
  };
  d?: ICurrentUserProfile;
}

interface IEntraUserProfile {
  onPremisesExtensionAttributes?: {
    extensionAttribute7?: unknown;
  };
}

const TODAY_HEADING: string = 'הקווים הירוק והסגול בבנייה, ואת מצטרפת';
const DEFAULT_WELCOME_PARAGRAPH_1_FEMALE: string = 'ברוכה הבאה לנת״ע. החלום על רכבת קלה בתל אביב נולד ב-1925. ב-2023 נפתח הקו האדום, הקווים הירוק והסגול בבנייה, והמטרו בדרך. את מצטרפת בדיוק עכשיו, לדור שיבנה את ההמשך.';
const DEFAULT_WELCOME_PARAGRAPH_1_MALE: string = 'ברוך הבא לנת״ע. החלום על רכבת קלה בתל אביב נולד ב-1925. ב-2023 נפתח הקו האדום, הקווים הירוק והסגול בבנייה, והמטרו בדרך. אתה מצטרף בדיוק עכשיו, לדור שיבנה את ההמשך.';
const DEFAULT_WELCOME_PARAGRAPH_2_FEMALE: string = 'גם המסע שלך מתחיל: 100 ימי קליטה בשישה אשכולות תוכן. בכל יום ייפתחו לך רק המשימות שמתאימות לשלב שלך, כך שתדעי תמיד איפה את ומה מחכה לך.';
const DEFAULT_WELCOME_PARAGRAPH_2_MALE: string = 'גם המסע שלך מתחיל: 100 ימי קליטה בשישה אשכולות תוכן. בכל יום ייפתחו לך רק המשימות שמתאימות לשלב שלך, כך שתדע תמיד איפה אתה ומה מחכה לך.';
const DEFAULT_STATION_INTERVAL_SECONDS: number = 8;
const MIN_STATION_INTERVAL_SECONDS: number = 1;
const MAX_STATION_INTERVAL_SECONDS: number = 60;

function normalizeStationIntervalSeconds(value: number | undefined): number {
  if (typeof value !== 'number' || !Number.isFinite(value)) {
    return DEFAULT_STATION_INTERVAL_SECONDS;
  }
  return Math.max(
    MIN_STATION_INTERVAL_SECONDS,
    Math.min(MAX_STATION_INTERVAL_SECONDS, Math.floor(value))
  );
}

const DEFAULT_STATIONS: IStoryStation[] = [
  {
    year: '1925',
    heading: 'נולד החלום על רכבת קלה בתל אביב',
    //description: 'החזון שהתחיל לפני מאה שנה ממשיך להיבנות גם היום.',
    imageUrl: '',
    imageAlt: ''
  },
  {
    year: '2023',
    heading: 'נפתח הקו האדום',
    //description: 'החלום הופך למציאות ומשנה את הדרך שבה העיר נעה.',
    imageUrl: '',
    imageAlt: ''
  },
  {
    year: 'היום',
    heading: TODAY_HEADING,
    //description: 'את מצטרפת בדיוק עכשיו, לדור שיבנה את ההמשך.',
    imageUrl: '',
    imageAlt: ''
  },
  {
    year: 'הפרק הבא',
    heading: 'המטרו',
    //description: 'הסיפור שלנו ממשיך עם האנשים שבונים אותו.',
    imageUrl: '',
    imageAlt: ''
  }
];

function isStoryStation(value: unknown): value is IStoryStation {
  if (!value || typeof value !== 'object') {
    return false;
  }

  const station: { [key: string]: unknown } = value as { [key: string]: unknown };
  return typeof station.year === 'string'
    && (station.title === undefined || typeof station.title === 'string')
    && typeof station.heading === 'string'
    //&& typeof station.description === 'string'
    && typeof station.imageUrl === 'string'
    && typeof station.imageAlt === 'string';
}

export default class OnboardingTopSectionWebPart extends BaseClientSideWebPart<IOnboardingTopSectionWebPartProps> {
  private _root: Root | undefined;
  private _stationEditorItems: IStoryStation[] = [];
  private _profilePhotoUrl: string | undefined;
  private _profileHebrewName: string | undefined;
  private _profileRole: string | undefined;
  private _isTopSectionDisposed: boolean = false;
  private _progress: IOnboardingProgress | undefined;
  private _profileDepartment: string | undefined;
  private _progressService: IOnboardingProgressService | undefined;
  private _taskMetricsService: IOnboardingTaskMetricsService | undefined;
  private _tasksService: IOnboardingTasksService | undefined;
  private _taskMetrics: IOnboardingTaskMetrics | undefined;
  private _metricsError: string | undefined;
  private _isMetricsLoading: boolean = true;
  private _openTasks: IOnboardingTask[] = [];
  private _nextTaskDay: number | undefined;
  private _overdueTasks: IOnboardingTask[] = [];
  private _openTasksError: string | undefined;
  private _isOpenTasksLoading: boolean = true;
  private _progressError: string | undefined;
  private _isProgressLoading: boolean = true;
  private _tipsService: IOnboardingTipsService | undefined;
  private _tips: IOnboardingTip[] = [];
  private _readTipIds: number[] = [];
  private _tipsError: string | undefined;
  private _areTipsLoading: boolean = true;
  private _progressPromise: Promise<IOnboardingProgress> | undefined;
  private _unsubscribeFromIsraelMidnight: (() => void) | undefined;

  protected async onInit(): Promise<void> {
    await super.onInit();
    SPComponentLoader.loadCss('https://fonts.googleapis.com/css2?family=Open+Sans:wght@400;500;600;700&display=swap');
    SPComponentLoader.loadCss('https://fonts.googleapis.com');
    SPComponentLoader.loadCss('https://fonts.gstatic.com');
    SPComponentLoader.loadCss('https://fonts.googleapis.com/css2?family=Open+Sans:wght@300;400;600;700;800&display=swap');
    this._loadCurrentUserProfile().catch((error: unknown) => {
      console.error('Unexpected error while loading the current user profile.', error);
    });
    this._progressService = new SharePointOnboardingProgressService(
      this.context.spHttpClient,
      this.context.pageContext.web.absoluteUrl
    );
    const taskService: SharePointOnboardingTaskMetricsService =
      new SharePointOnboardingTaskMetricsService(
        this.context.spHttpClient,
        this.context.pageContext.web.absoluteUrl
      );
    this._taskMetricsService = taskService;
    this._tasksService = taskService;
    this._tipsService = new SharePointOnboardingTipsService(
      this.context.spHttpClient,
      this.context.pageContext.web.absoluteUrl
    );
    window.addEventListener(
      ONBOARDING_TASK_COMPLETIONS_CHANGED,
      this._onTaskCompletionsChanged
    );
    this._unsubscribeFromIsraelMidnight = subscribeToIsraelMidnight(this._onIsraelMidnight);
    this.loadProgress().catch((error: unknown) => {
      console.error('Unexpected error while loading onboarding progress.', error);
    });
    this.loadOpenTasks().catch((error: unknown) => {
      console.error('Unexpected error while loading open onboarding tasks.', error);
    });
    this.loadTips().catch((error: unknown) => {
      console.error('Unexpected error while loading onboarding tips.', error);
    });
  }

  private async loadProgress(): Promise<void> {
    console.log('Loading onboarding progress...');
    this._progressError = undefined;
    try {
      if (!this._progressService) {
        throw new Error('The onboarding progress service is not available.');
      }
      this._progress = await this.getProgress();
    } catch (error) {
      this._progressError = error instanceof Error ? error.message : String(error);
      this._metricsError = this._progressError;
    } finally {
      this._isProgressLoading = false;
    }

    if (this._progress) {
      try {
        if (!this._taskMetricsService) {
          throw new Error('The onboarding task metrics service is not available.');
        }
        this._taskMetrics = await this._taskMetricsService.getForJourney(
          this._progress.journeyId,
          this._progress.currentDay,
          this._progress
        );
      } catch (error) {
        this._metricsError = error instanceof Error ? error.message : String(error);
        console.error('Could not load onboarding task metrics.', error);
      }
    }

    this._isMetricsLoading = false;
    if (!this._isTopSectionDisposed) {
      this.render();
    }
  }

  private async loadTips(): Promise<void> {
    try {
      if (!this._tipsService) {
        throw new Error('The onboarding tips service is not available.');
      }
      const progress: IOnboardingProgress = this._progress || await this.getProgress();
      const tips: IOnboardingTip[] = await this._tipsService.getPublishedTips(
        progress.currentDay,
        progress
      );
      this._progress = progress;
      this._readTipIds = await this._tipsService.getReadTipIds(progress.journeyId);
      this._tips = tips;
    } catch (error) {
      this._tipsError = error instanceof Error ? error.message : String(error);
      console.error('Could not load onboarding tips.', error);
    } finally {
      this._areTipsLoading = false;
      if (!this._isTopSectionDisposed) {
        this.render();
      }
    }
  }

  private async loadOpenTasks(): Promise<void> {
    this._openTasksError = undefined;
    this._nextTaskDay = undefined;
    try {
      if (!this._tasksService) {
        throw new Error('The onboarding task service is not available.');
      }
      const progress: IOnboardingProgress = this._progress || await this.getProgress();
      this._progress = progress;
      const incompleteTasks: IOnboardingTask[] =
        await this._tasksService.getIncompleteForJourney(
          progress.journeyId,
          progress
        );
      const futureTaskDays: number[] = incompleteTasks
        .filter((task: IOnboardingTask) => task.journeyDay > progress.currentDay)
        .map((task: IOnboardingTask) => task.journeyDay);
      this._nextTaskDay = futureTaskDays.length > 0 ? Math.min(...futureTaskDays) : undefined;
      this._openTasks = incompleteTasks
        .filter((task: IOnboardingTask) => task.journeyDay <= progress.currentDay)
        .sort((first: IOnboardingTask, second: IOnboardingTask) =>
          first.journeyDay - second.journeyDay || first.title.localeCompare(second.title)
        );
      this._overdueTasks = this._openTasks.filter(
        (task: IOnboardingTask) =>
          classifyOnboardingTask(task, progress.currentDay) === 'overdue'
      );
    } catch (error) {
      this._openTasksError = error instanceof Error ? error.message : String(error);
      console.error('Could not load open onboarding tasks.', error);
    } finally {
      this._isOpenTasksLoading = false;
      if (!this._isTopSectionDisposed) {
        this.render();
      }
    }
  }

  private _onTaskCompletionsChanged = (): void => {
    if (this._isTopSectionDisposed) {
      return;
    }
    this.loadProgress().catch((error: unknown) => {
      console.error('Unexpected error while refreshing onboarding progress.', error);
    });
    this.loadOpenTasks().catch((error: unknown) => {
      console.error('Unexpected error while refreshing open onboarding tasks.', error);
    });
  };

  private _onIsraelMidnight = (): void => {
    if (this._isTopSectionDisposed) {
      return;
    }
    this._progressPromise = undefined;
    this._progress = undefined;
    this.loadProgress().catch((error: unknown) => {
      console.error('Unexpected error while refreshing onboarding progress for the new day.', error);
    });
    this.loadOpenTasks().catch((error: unknown) => {
      console.error('Unexpected error while refreshing open onboarding tasks for the new day.', error);
    });
  };

  private completeTask = async (task: IOnboardingTask): Promise<number> => {
    if (!this._tasksService) {
      throw new Error('The onboarding task service is not available.');
    }
    const progress: IOnboardingProgress = this._progress || await this.getProgress();
    const completionId: number = await this._tasksService.createCompletion(
      progress.journeyId,
      task.id,
      task.title,
      progress.currentDay
    );
    notifyOnboardingTaskCompletionsChanged();
    return completionId;
  };

  private getProgress(): Promise<IOnboardingProgress> {
    if (!this._progressService) {
      throw new Error('The onboarding progress service is not available.');
    }
    if (!this._progressPromise) {
      const request: Promise<IOnboardingProgress> = this._progressService.getForUser(
        this.context.pageContext.user.email
      );
      console.log("request", request);
      this._progressPromise = request.catch((error: unknown) => {
        this._progressPromise = undefined;
        throw error;
      });
    }
    return this._progressPromise;
  }

  private recordTipRead = async (tip: IOnboardingTip): Promise<void> => {
    if (!this._tipsService) {
      throw new Error('The onboarding tips service is not available.');
    }
    const progress: IOnboardingProgress = this._progress || await this.getProgress();
    await this._tipsService.recordTipRead(
      progress.journeyId,
      tip.id,
      tip.title,
      progress.currentDay
    );
  };

  public render(): void {
    const element: React.ReactElement<IOnboardingTopSectionProps> = React.createElement(
      OnboardingTopSection,
      {
        storyTitle: this.properties.storyTitle || 'הסיפור שלנו',
        stations: this._getStations(),
        stationIntervalSeconds: normalizeStationIntervalSeconds(
          this.properties.stationIntervalSeconds
        ),
        panoramaImageUrl: this.properties.panoramaImageUrl,
        displayName: this._profileHebrewName || this.context.pageContext.user.displayName,
        userRole: this._profileRole || this.properties.userRole || 'עובד/ת חדשה',
        profilePhotoUrl: this._profilePhotoUrl,
        userDepartment: this._profileDepartment || '',
        currentDay: this._progress ? this._progress.currentDay : 1,
        isFrozen: this._progress ? this._progress.isFrozen : false,
        isComplete: this._progress ? this._progress.isComplete : false,
        isMale: this._progress?.gender === 'male',
        welcomeParagraph1: this._progress?.gender === 'male'
          ? this.properties.welcomeParagraph1Male || DEFAULT_WELCOME_PARAGRAPH_1_MALE
          : this.properties.welcomeParagraph1Female || DEFAULT_WELCOME_PARAGRAPH_1_FEMALE,
        welcomeParagraph2: this._progress?.gender === 'male'
          ? this.properties.welcomeParagraph2Male || DEFAULT_WELCOME_PARAGRAPH_2_MALE
          : this.properties.welcomeParagraph2Female || DEFAULT_WELCOME_PARAGRAPH_2_FEMALE,
        userName: this._profileHebrewName || this.context.pageContext.user.displayName,
        taskMetrics: this._taskMetrics,
        isMetricsLoading: this._isMetricsLoading,
        metricsLoadError: this._metricsError,
        openTasks: this._openTasks,
        nextTaskDay: this._nextTaskDay,
        overdueTasks: this._overdueTasks,
        isOpenTasksLoading: this._isOpenTasksLoading,
        openTasksLoadError: this._openTasksError,
        onCompleteTask: this.completeTask,
        tips: this._tips,
        readTipIds: this._readTipIds,
        areTipsLoading: this._areTipsLoading,
        tipsLoadError: this._tipsError,
        onTipRead: this.recordTipRead
      }
    );

    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(element);
  }

  protected onDispose(): void {
    this._isTopSectionDisposed = true;
    window.removeEventListener(
      ONBOARDING_TASK_COMPLETIONS_CHANGED,
      this._onTaskCompletionsChanged
    );
    this._unsubscribeFromIsraelMidnight?.();
    this._root?.unmount();
    this._root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.2');
  }

  protected onAfterDeserialize(properties: IOnboardingTopSectionWebPartProps, dataVersion: Version): IOnboardingTopSectionWebPartProps {
    const restored = super.onAfterDeserialize(properties, dataVersion);
    const restoredWithWelcomeCopy: IOnboardingTopSectionWebPartProps = {
      ...restored,
      welcomeParagraph1Female: restored.welcomeParagraph1Female || DEFAULT_WELCOME_PARAGRAPH_1_FEMALE,
      welcomeParagraph1Male: restored.welcomeParagraph1Male || DEFAULT_WELCOME_PARAGRAPH_1_MALE,
      welcomeParagraph2Female: restored.welcomeParagraph2Female || DEFAULT_WELCOME_PARAGRAPH_2_FEMALE,
      welcomeParagraph2Male: restored.welcomeParagraph2Male || DEFAULT_WELCOME_PARAGRAPH_2_MALE
    };
    if (!restoredWithWelcomeCopy.storyStations || (dataVersion && !dataVersion.lessThan(this.dataVersion))) {
      return restoredWithWelcomeCopy;
    }

    try {
      const stations: unknown = JSON.parse(restoredWithWelcomeCopy.storyStations);
      if (Array.isArray(stations) && stations.every(isStoryStation)) {
        const previousHeading = stations.find((station: IStoryStation) =>
          station.year === 'היום' && station.heading === 'הקווים הירוק והסגול בבנייה'
        );
        if (previousHeading) {
          previousHeading.heading = TODAY_HEADING;
          return { ...restoredWithWelcomeCopy, storyStations: JSON.stringify(stations) };
        }
      }
    } catch {
      // Keep the original setting for the existing fallback in _getStations.
    }
    return restoredWithWelcomeCopy;
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    this._stationEditorItems = this._getStations().map((station: IStoryStation) => ({ ...station }));

    return {
      pages: [
        {
          header: {
            description: 'עריכת הכותרת ותחנות הסיפור'
          },
          groups: [
            {
              groupName: 'תוכן הסיפור',
              groupFields: [
                PropertyPaneTextField('storyTitle', {
                  label: 'כותרת'
                }),
                PropertyPaneSlider('stationIntervalSeconds', {
                  label: 'זמן בין תחנות (בשניות)',
                  min: MIN_STATION_INTERVAL_SECONDS,
                  max: MAX_STATION_INTERVAL_SECONDS,
                  step: 1,
                  value: normalizeStationIntervalSeconds(this.properties.stationIntervalSeconds),
                  showValue: true
                }),
                PropertyPaneTextField('userRole', {
                  label: 'תפקיד ברירת מחדל (אם לא מוגדר בפרופיל)'
                }),
                PropertyPaneTextField('panoramaImageUrl', {
                  label: 'כתובת תמונת הפנורמה',
                  description: 'תמונה רחבה אחת שתוצג בחיתוך שונה בכל תחנת סיפור'
                }),
                PropertyPaneTextField('welcomeParagraph1Female', {
                  label: 'טקסט פתיחה — נקבה',
                  multiline: true
                }),
                PropertyPaneTextField('welcomeParagraph1Male', {
                  label: 'טקסט פתיחה — זכר',
                  multiline: true
                }),
                PropertyPaneTextField('welcomeParagraph2Female', {
                  label: 'טקסט המסע — נקבה',
                  multiline: true
                }),
                PropertyPaneTextField('welcomeParagraph2Male', {
                  label: 'טקסט המסע — זכר',
                  multiline: true
                }),
                {
                  type: PropertyPaneFieldType.Custom,
                  targetProperty: 'storyStations',
                  properties: {
                    key: 'story-stations-editor',
                    isInternal: false,
                    onRender: this._renderStationEditor
                  }
                }
              ]
            }
          ]
        }
      ]
    };
  }

  private _getStations(): IStoryStation[] {
    const value: string = this.properties.storyStations;
    if (!value) {
      return DEFAULT_STATIONS;
    }

    try {
      const parsed: unknown = JSON.parse(value);
      if (!Array.isArray(parsed) || parsed.length === 0 || !parsed.every(isStoryStation)) {
        throw new Error('Station configuration must be a non-empty list of complete stations.');
      }
      return parsed;
    } catch (error) {
      console.error('Unable to read the story stations property. Using the default stations.', error);
      return DEFAULT_STATIONS;
    }
  }

  private async _loadCurrentUserProfile(): Promise<void> {
    try {
      const webUrl: string = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
      const response = await this.context.spHttpClient.get(
        `${webUrl}/_api/SP.UserProfiles.PeopleManager/GetMyProperties`,
        SPHttpClient.configurations.v1,
        { headers: { Accept: 'application/json;odata=nometadata' } }
      );
      if (!response.ok) {
        throw new Error(`Could not read the current user's SharePoint profile (${response.status} ${response.statusText}).`);
      }

      const profileResponse: ICurrentUserProfile = await response.json() as ICurrentUserProfile;
      const profile: ICurrentUserProfile = profileResponse.d || profileResponse;
      const photoUrl: string = typeof profile.PictureUrl === 'string' ? profile.PictureUrl.trim() : '';
      this._profilePhotoUrl = photoUrl
        ? new URL(photoUrl, webUrl).toString()
        : undefined;

      const title: string = this._getProfileProperty(profile, 'Title');
      const department: string = this._getProfileProperty(profile, 'Department')
        .replace(/\s*\([^)]*\)/g, '')
        .replace(/\s{2,}/g, ' ')
        .trim();
      const hebrewName: string = this._getProfileProperty(profile, 'NTAHebrewName');
      let extensionAttribute7: string = '';
      try {
        const graphClient: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');
        const entraProfile: IEntraUserProfile = await graphClient
          .api('/me')
          .select('onPremisesExtensionAttributes')
          .get() as IEntraUserProfile;
        const value: unknown = entraProfile.onPremisesExtensionAttributes?.extensionAttribute7;
        extensionAttribute7 = typeof value === 'string' ? value.trim() : '';
      } catch (error) {
        console.warn(
          'Unable to read extensionAttribute7 from Microsoft Graph; using the SharePoint profile title instead.',
          error
        );
      }
      console.log('title', title, 'department', department, 'hebrewName', hebrewName, 'extensionAttribute7', extensionAttribute7);
      this._profileDepartment = department || undefined;
      this._profileHebrewName = hebrewName || undefined;
      this._profileRole = extensionAttribute7 || title || undefined;

      if (!this._isTopSectionDisposed) {
        this.render();
      }
    } catch (error) {
      console.warn('Unable to load the current user profile; showing initials and the configured role instead.', error);
    }
  }

  private _getProfileProperty(profile: ICurrentUserProfile, propertyName: string): string {
    const rawProperties = profile.UserProfileProperties;
    console.log('rawProperties', rawProperties);
    const properties: IUserProfileProperty[] = Array.isArray(rawProperties)
      ? rawProperties
      : rawProperties?.results || [];
    const property: IUserProfileProperty | undefined = properties.find(
      (item: IUserProfileProperty) => item.Key === propertyName
    );
    return typeof property?.Value === 'string' ? property.Value.trim() : '';
  }

  private _renderStationEditor: IPropertyPaneCustomFieldProps['onRender'] = (
    domElement: HTMLElement,
    _context?: unknown,
    changeCallback?: (targetProperty?: string, newValue?: unknown, isValidEntry?: boolean) => void
  ): void => {
    // SPFx calls onRender again after every property change. Keep the existing
    // inputs so that the scroll position, focus and cursor are not lost.
    if (domElement.querySelector('[data-station-editor]')) {
      return;
    }
    this._buildStationEditor(domElement, changeCallback);
  };

  private _buildStationEditor(
    domElement: HTMLElement,
    changeCallback?: (targetProperty?: string, newValue?: unknown, isValidEntry?: boolean) => void
  ): void {
    const editor: HTMLDivElement = document.createElement('div');
    editor.setAttribute('data-station-editor', 'true');
    editor.style.cssText = 'display:flex;flex-direction:column;gap:12px;';

    const publishStations = (): void => {
      changeCallback?.('storyStations', JSON.stringify(this._stationEditorItems));
    };

    this._stationEditorItems.forEach((station: IStoryStation, index: number) => {
      const card: HTMLDivElement = document.createElement('div');
      card.style.cssText = 'border:1px solid #d1d1d1;border-radius:4px;padding:12px;display:flex;flex-direction:column;gap:8px;';

      const heading: HTMLDivElement = document.createElement('div');
      heading.style.cssText = 'display:flex;align-items:center;justify-content:space-between;font-weight:600;';
      heading.textContent = `תחנה ${index + 1}`;

      const removeButton: HTMLButtonElement = document.createElement('button');
      removeButton.type = 'button';
      removeButton.textContent = 'הסרת תחנה';
      removeButton.disabled = this._stationEditorItems.length <= 1;
      removeButton.style.cssText = 'border:0;background:transparent;color:#a4262c;cursor:pointer;font:inherit;';
      removeButton.setAttribute('aria-label', `הסרת תחנה ${index + 1}`);
      removeButton.addEventListener('click', () => {
        this._stationEditorItems.splice(index, 1);
        publishStations();
        this._buildStationEditor(domElement, changeCallback);
      });
      heading.appendChild(removeButton);
      card.appendChild(heading);

      const addTextField = (labelText: string, property: keyof IStoryStation, multiline: boolean = false): void => {
        const label: HTMLLabelElement = document.createElement('label');
        label.style.cssText = 'display:flex;flex-direction:column;gap:4px;font-weight:400;';
        label.appendChild(document.createTextNode(labelText));

        const input: HTMLInputElement | HTMLTextAreaElement = multiline
          ? document.createElement('textarea')
          : document.createElement('input');
        if (input instanceof HTMLInputElement) {
          input.type = 'text';
        } else {
          input.rows = 3;
        }
        input.value = station[property] || '';
        input.style.cssText = 'box-sizing:border-box;width:100%;padding:6px;border:1px solid #8a8886;border-radius:2px;font:inherit;';
        input.addEventListener('input', () => {
          // Look up by index: getPropertyPaneConfiguration replaces the array items.
          this._stationEditorItems[index][property] = input.value;
          publishStations();
        });
        label.appendChild(input);
        card.appendChild(label);
      };

      addTextField('שנה או שם התחנה', 'year');
      addTextField('כותרת נוספת לתחנה', 'title');
      addTextField('כותרת התחנה', 'heading');
      //addTextField('טקסט מתחת לציר', 'description', true);
      addTextField('כתובת תמונה (URL)', 'imageUrl');
      addTextField('טקסט חלופי לתמונה', 'imageAlt');
      editor.appendChild(card);
    });

    const addButton: HTMLButtonElement = document.createElement('button');
    addButton.type = 'button';
    addButton.textContent = '+ הוספת תחנה';
    addButton.style.cssText = 'padding:8px 12px;border:1px solid #0078d4;border-radius:3px;background:#fff;color:#005a9e;cursor:pointer;font:inherit;';
    addButton.addEventListener('click', () => {
      this._stationEditorItems.push({
        year: '',
        title: '',
        heading: '',
        //description: '',
        imageUrl: '',
        imageAlt: ''
      });
      publishStations();
      this._buildStationEditor(domElement, changeCallback);
    });
    editor.appendChild(addButton);

    // Swap in the finished editor in one step, so the pane never goes empty.
    if (domElement.firstChild) {
      domElement.replaceChild(editor, domElement.firstChild);
    } else {
      domElement.appendChild(editor);
    }
  }
}