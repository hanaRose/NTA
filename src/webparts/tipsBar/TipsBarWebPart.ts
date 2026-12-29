import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import { IOnboardingTip } from '../../services/tips/IOnboardingTip';
import { IOnboardingTipsService } from '../../services/tips/IOnboardingTipsService';
import SharePointOnboardingTipsService from '../../services/tips/SharePointOnboardingTipsService';
import { IOnboardingProgressService } from '../../services/onboarding/IOnboardingProgressService';
import { IOnboardingProgress } from '../../services/onboarding/IOnboardingProgress';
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
import TipsBar from './components/TipsBar';
import { ITipsBarProps } from './components/ITipsBarProps';

export default class TipsBarWebPart extends BaseClientSideWebPart<Record<string, never>> {
  private _tipsService: IOnboardingTipsService | undefined;
  private _progressService: IOnboardingProgressService | undefined;
  private _taskMetricsService: IOnboardingTaskMetricsService | undefined;
  private _tasksService: IOnboardingTasksService | undefined;
  private _tips: IOnboardingTip[] = [];
  private _readTipIds: number[] = [];
  private _isLoading: boolean = true;
  private _loadError: string | undefined;
  private _taskMetrics: IOnboardingTaskMetrics | undefined;
  private _isMetricsLoading: boolean = true;
  private _metricsLoadError: string | undefined;
  private _openTasks: IOnboardingTask[] = [];
  private _nextTaskDay: number | undefined;
  private _overdueTasks: IOnboardingTask[] = [];
  private _isOpenTasksLoading: boolean = true;
  private _openTasksLoadError: string | undefined;
  private _isTipsBarDisposed: boolean = false;
  private _progressPromise: Promise<IOnboardingProgress> | undefined;
  private _unsubscribeFromIsraelMidnight: (() => void) | undefined;

  protected async onInit(): Promise<void> {
    await super.onInit();
    this._tipsService = new SharePointOnboardingTipsService(
      this.context.spHttpClient,
      this.context.pageContext.web.absoluteUrl
    );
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
    window.addEventListener(
      ONBOARDING_TASK_COMPLETIONS_CHANGED,
      this._onTaskCompletionsChanged
    );
    this._unsubscribeFromIsraelMidnight = subscribeToIsraelMidnight(this._onIsraelMidnight);
    this.loadTips().catch((error: unknown) => {
      console.error('Unexpected error while loading onboarding tips.', error);
    });
    this.loadTaskMetrics().catch((error: unknown) => {
      console.error('Unexpected error while loading onboarding task metrics.', error);
    });
    this.loadOpenTasks().catch((error: unknown) => {
      console.error('Unexpected error while loading open onboarding tasks.', error);
    });
  }

  public render(): void {
    const element: React.ReactElement<ITipsBarProps> = React.createElement(
      TipsBar,
      {
        tips: this._tips,
        readTipIds: this._readTipIds,
        isLoading: this._isLoading,
        loadError: this._loadError,
        taskMetrics: this._taskMetrics,
        isMetricsLoading: this._isMetricsLoading,
        metricsLoadError: this._metricsLoadError,
        openTasks: this._openTasks,
        nextTaskDay: this._nextTaskDay,
        overdueTasks: this._overdueTasks,
        isOpenTasksLoading: this._isOpenTasksLoading,
        openTasksLoadError: this._openTasksLoadError,
        onCompleteTask: this.completeTask,
        onTipRead: this.recordTipRead
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    this._isTipsBarDisposed = true;
    window.removeEventListener(
      ONBOARDING_TASK_COMPLETIONS_CHANGED,
      this._onTaskCompletionsChanged
    );
    this._unsubscribeFromIsraelMidnight?.();
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  private async loadTips(): Promise<void> {
    this._loadError = undefined;
    try {
      if (!this._tipsService) {
        throw new Error('The onboarding tips service is not available.');
      }
      const progress: IOnboardingProgress = await this.getProgress();
      const tips: IOnboardingTip[] = await this._tipsService.getPublishedTips(
        progress.currentDay,
        progress
      );
      this._readTipIds = await this._tipsService.getReadTipIds(progress.journeyId);
      this._tips = tips;
    } catch (error) {
      this._loadError = error instanceof Error ? error.message : String(error);
      console.error('Could not load onboarding tips.', error);
    } finally {
      this._isLoading = false;
      if (!this._isTipsBarDisposed) {
        this.render();
      }
    }
  }

  private async loadTaskMetrics(): Promise<void> {
    console.log('loadTaskMetrics called');
    try {
      if (!this._taskMetricsService) {
        throw new Error('The onboarding progress services are not available.');
      }
      const progress: IOnboardingProgress = await this.getProgress();
      this._taskMetrics = await this._taskMetricsService.getForJourney(
        progress.journeyId,
        progress.currentDay,
        progress
      );
      console.log('taskMetrics', this._taskMetrics);
    } catch (error) {
      this._metricsLoadError = error instanceof Error ? error.message : String(error);
      console.error('Could not load onboarding task metrics.', error);
    } finally {
      this._isMetricsLoading = false;
      if (!this._isTipsBarDisposed) {
        this.render();
      }
    }
  }

  private async loadOpenTasks(): Promise<void> {
    this._openTasksLoadError = undefined;
    this._nextTaskDay = undefined;
    try {
      if (!this._tasksService) {
        throw new Error('The onboarding task service is not available.');
      }
      const progress: IOnboardingProgress = await this.getProgress();
      const incompleteTasks: IOnboardingTask[] =
        await this._tasksService.getIncompleteForJourney(
          progress.journeyId,
          progress
        );
        console.log('incompleteTasks', incompleteTasks);
      const futureTaskDays: number[] = incompleteTasks
        .filter((task: IOnboardingTask) => task.journeyDay > progress.currentDay)
        .map((task: IOnboardingTask) => task.journeyDay);

        console.log('futureTaskDays', futureTaskDays);
      this._nextTaskDay = futureTaskDays.length > 0 ? Math.min(...futureTaskDays) : undefined;
      this._openTasks = incompleteTasks
        .filter((task: IOnboardingTask) => task.journeyDay <= progress.currentDay || (task.journeyDay < progress.currentDay && (task.journeyDay + task.amountOfDaysOpen) >= progress.currentDay))
        .sort((first: IOnboardingTask, second: IOnboardingTask) =>
          first.journeyDay - second.journeyDay || first.title.localeCompare(second.title)
        );
        console.log('openTasks', this._openTasks);
      this._overdueTasks = this._openTasks.filter(
        (task: IOnboardingTask) =>
          classifyOnboardingTask(task, progress.currentDay) === 'overdue'
      );
      console.log('overdueTasks', this._overdueTasks);
    } catch (error) {
      this._openTasksLoadError = error instanceof Error ? error.message : String(error);
      console.error('Could not load open onboarding tasks.', error);
    } finally {
      this._isOpenTasksLoading = false;
      if (!this._isTipsBarDisposed) {
        this.render();
      }
    }
  }

  private _onTaskCompletionsChanged = (): void => {
    if (this._isTipsBarDisposed) {
      return;
    }
    this.loadTaskMetrics().catch((error: unknown) => {
      console.error('Unexpected error while refreshing onboarding task metrics.', error);
    });
    this.loadOpenTasks().catch((error: unknown) => {
      console.error('Unexpected error while refreshing open onboarding tasks.', error);
    });
  };

  private _onIsraelMidnight = (): void => {
    if (this._isTipsBarDisposed) {
      return;
    }
    this._progressPromise = undefined;
    this._onTaskCompletionsChanged();
  };

  private completeTask = async (task: IOnboardingTask): Promise<number> => {
    if (!this._tasksService) {
      throw new Error('The onboarding task service is not available.');
    }
    const progress: IOnboardingProgress = await this.getProgress();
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
    const progress: IOnboardingProgress = await this.getProgress();
    await this._tipsService.recordTipRead(
      progress.journeyId,
      tip.id,
      tip.title,
      progress.currentDay
    );
  };
}
