import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPComponentLoader } from '@microsoft/sp-loader';

import { IOnboardingProgress } from '../../services/onboarding/IOnboardingProgress';
import { IOnboardingProgressService } from '../../services/onboarding/IOnboardingProgressService';
import SharePointOnboardingProgressService from '../../services/onboarding/SharePointOnboardingProgressService';
import {
  IOnboardingClusterMetrics,
  IOnboardingTaskMetrics,
  IOnboardingTaskMilestone
} from '../../services/onboarding/IOnboardingTaskMetrics';
import { IOnboardingTaskMetricsService } from '../../services/onboarding/IOnboardingTaskMetricsService';
import { IOnboardingTasksService } from '../../services/onboarding/IOnboardingTasksService';
import SharePointOnboardingTaskMetricsService from '../../services/onboarding/SharePointOnboardingTaskMetricsService';
import {
  ONBOARDING_TASK_COMPLETIONS_CHANGED,
  notifyOnboardingTaskCompletionsChanged
} from '../../services/onboarding/onboardingTaskEvents';
import { subscribeToIsraelMidnight } from '../../services/onboarding/onboardingIsraelDay';
import { IJourneyStreak } from '../../services/journeyStreaks/IJourneyStreak';
import { IJourneyStreaksService } from '../../services/journeyStreaks/IJourneyStreaksService';
import SharePointJourneyStreaksService from '../../services/journeyStreaks/SharePointJourneyStreaksService';
import JourneyMap from './components/JourneyMap';
import { IJourneyMapProps } from './components/IJourneyMapProps';

export interface IJourneyMapWebPartProps {
  currentDay: number;
}

export default class JourneyMapWebPart extends BaseClientSideWebPart<IJourneyMapWebPartProps> {
  private _streaks: IJourneyStreak[] = [];
  private _clusterProgress: IOnboardingClusterMetrics[] = [];
  private _currentDay: number = 1;
  private _isMale: boolean = false;
  private _journeyId: number | undefined;
  private _isLoading: boolean = true;
  private _error: string | undefined;
  private _showJourneyCompletePopup: boolean = false;
  private _taskCompletionRefreshPending: boolean = false;
  private _isJourneyMapDisposed: boolean = false;
  private _unsubscribeFromIsraelMidnight: (() => void) | undefined;
  private _taskMetricsService: IOnboardingTaskMetricsService | undefined;
  private _tasksService: IOnboardingTasksService | undefined;

  public render(): void {
    const element: React.ReactElement<IJourneyMapProps> = React.createElement(
      JourneyMap,
      {
        currentDay: this._currentDay,
        isMale: this._isMale,
        streaks: this._streaks,
        clusterProgress: this._clusterProgress,
        showJourneyCompletePopup: this._showJourneyCompletePopup,
        isLoading: this._isLoading,
        error: this._error,
        onDismissJourneyCompletePopup: this._dismissJourneyCompletePopup,
        onCompleteTask: this._completeTask,
        onUndoCompletion: this._undoCompletion
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected async onInit(): Promise<void> {
    await super.onInit();
    SPComponentLoader.loadCss(
      'https://fonts.googleapis.com/css2?family=Open+Sans:wght@300;400;600;700;800&display=swap'
    );
    window.addEventListener(
      ONBOARDING_TASK_COMPLETIONS_CHANGED,
      this._onTaskCompletionsChanged
    );
    const taskService: SharePointOnboardingTaskMetricsService =
      new SharePointOnboardingTaskMetricsService(
        this.context.spHttpClient,
        this.context.pageContext.web.absoluteUrl
      );
    this._taskMetricsService = taskService;
    this._tasksService = taskService;
    this._loadJourneyMapData().catch((error: unknown) => {
      if (this._isJourneyMapDisposed) {
        return;
      }
      this._error = error instanceof Error ? error.message : String(error);
      this._isLoading = false;
      console.error('[JourneyMap] Data load failed.', {
        message: this._error,
        error
      });
      this.render();
    });
    this._unsubscribeFromIsraelMidnight = subscribeToIsraelMidnight(this._onIsraelMidnight);
  

    //this._showJourneyCompletePopup = true;
  
  }

  protected onDispose(): void {
    this._isJourneyMapDisposed = true;
    window.removeEventListener(
      ONBOARDING_TASK_COMPLETIONS_CHANGED,
      this._onTaskCompletionsChanged
    );
    this._unsubscribeFromIsraelMidnight?.();
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  private _onTaskCompletionsChanged = (): void => {
    if (this._isJourneyMapDisposed) {
      return;
    }
    this._taskCompletionRefreshPending = true;
    this._loadJourneyMapData().catch((error: unknown) => {
      if (this._isJourneyMapDisposed) {
        return;
      }
      this._taskCompletionRefreshPending = false;
      this._error = error instanceof Error ? error.message : String(error);
      this._isLoading = false;
      console.error('[JourneyMap] Refresh after task completion failed.', error);
      this.render();
    });
  };

  private _onIsraelMidnight = (): void => {
    if (this._isJourneyMapDisposed) {
      return;
    }
    this._loadJourneyMapData().catch((error: unknown) => {
      if (this._isJourneyMapDisposed) {
        return;
      }
      this._error = error instanceof Error ? error.message : String(error);
      this._isLoading = false;
      console.error('[JourneyMap] Refresh for the new Israel day failed.', error);
      this.render();
    });
  };

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  private async _loadJourneyMapData(): Promise<void> {
    const webUrl: string = this.context.pageContext.web.absoluteUrl;
    console.info('[JourneyMap] Loading journey, streak, and task data.', {
      lists: ['NTA_OB_Journeys', 'NTA_OB_JourneyStreaks', 'NTA_OB_Tasks', 'NTA_OB_TaskCompletions']
    });
    const progressService: IOnboardingProgressService = new SharePointOnboardingProgressService(
      this.context.spHttpClient,
      webUrl
    );
    const streaksService: IJourneyStreaksService = new SharePointJourneyStreaksService(
      this.context.spHttpClient,
      webUrl
    );
    if (!this._taskMetricsService) {
      throw new Error('The onboarding task metrics service is not available.');
    }
    const [progress, streaks]: [IOnboardingProgress, IJourneyStreak[]] = await Promise.all([
      progressService.getForUser(this.context.pageContext.user.email),
      streaksService.getAll()
    ]);
    console.info('[JourneyMap] Journey and streak data loaded.', {
      journeyId: progress.journeyId,
      currentDay: progress.currentDay,
      streakCount: streaks.length,
      streaks: streaks.map((streak: IJourneyStreak) => ({
        id: streak.id,
        title: streak.title,
        contentArea: streak.contentArea
      }))
    });
    this._currentDay = Math.max(1, Math.min(100, Math.floor(progress.currentDay)));
    this._journeyId = progress.journeyId;
    this._isMale = progress.gender === 'male';
    const metrics: IOnboardingTaskMetrics = await this._taskMetricsService.getForJourney(
      progress.journeyId,
      this._currentDay,
      progress
    );
    console.info('[JourneyMap] Task metrics loaded.', {
      clusterCount: metrics.clusterProgress.length,
      clusters: metrics.clusterProgress.map((cluster: IOnboardingClusterMetrics) => ({
        name: cluster.name,
        totalTasks: cluster.totalTasks,
        completedTasks: cluster.completedTasks,
        milestoneCount: cluster.milestones ? cluster.milestones.length : 0
      }))
    });

    if (this._taskCompletionRefreshPending) {
      this._showJourneyCompletePopup =
        metrics.totalTasks > 0 && metrics.completedTasks >= metrics.totalTasks;
      this._taskCompletionRefreshPending = false;
    }
    this._streaks = streaks;
    this._clusterProgress = metrics.clusterProgress;
    this._error = undefined;
    this._isLoading = false;
    if (!this._isJourneyMapDisposed) {
      this.render();
    }
  }

  private _dismissJourneyCompletePopup = (): void => {
    this._showJourneyCompletePopup = false;
    if (!this._isJourneyMapDisposed) {
      this.render();
    }
  };

  private _completeTask = async (
    milestone: IOnboardingTaskMilestone
  ): Promise<number> => {
    if (!this._tasksService || this._journeyId === undefined) {
      throw new Error('The current onboarding journey is not available.');
    }
    const completionId: number = await this._tasksService.createCompletion(
      this._journeyId,
      milestone.id,
      milestone.title,
      this._currentDay
    );
    notifyOnboardingTaskCompletionsChanged();
    return completionId;
  };

  private _undoCompletion = async (completionId: number): Promise<void> => {
    if (!this._tasksService) {
      throw new Error('The onboarding task service is not available.');
    }
    await this._tasksService.deleteCompletion(completionId);
    notifyOnboardingTaskCompletionsChanged();
  };
}
