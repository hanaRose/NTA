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
import { IOnboardingTaskMetrics } from '../../services/onboarding/IOnboardingTaskMetrics';
import { IOnboardingTaskMetricsService } from '../../services/onboarding/IOnboardingTaskMetricsService';
import SharePointOnboardingTaskMetricsService from '../../services/onboarding/SharePointOnboardingTaskMetricsService';
import TipsBar from './components/TipsBar';
import { ITipsBarProps } from './components/ITipsBarProps';

export default class TipsBarWebPart extends BaseClientSideWebPart<Record<string, never>> {
  private _tipsService: IOnboardingTipsService | undefined;
  private _progressService: IOnboardingProgressService | undefined;
  private _taskMetricsService: IOnboardingTaskMetricsService | undefined;
  private _tips: IOnboardingTip[] = [];
  private _readTipIds: number[] = [];
  private _isLoading: boolean = true;
  private _loadError: string | undefined;
  private _taskMetrics: IOnboardingTaskMetrics | undefined;
  private _isMetricsLoading: boolean = true;
  private _metricsLoadError: string | undefined;
  private _isTipsBarDisposed: boolean = false;
  private _progressPromise: Promise<IOnboardingProgress> | undefined;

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
    this._taskMetricsService = new SharePointOnboardingTaskMetricsService(
      this.context.spHttpClient,
      this.context.pageContext.web.absoluteUrl
    );
    this.loadTips().catch((error: unknown) => {
      console.error('Unexpected error while loading onboarding tips.', error);
    });
    this.loadTaskMetrics().catch((error: unknown) => {
      console.error('Unexpected error while loading onboarding task metrics.', error);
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
        onTipRead: this.recordTipRead
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    this._isTipsBarDisposed = true;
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
      const tips: IOnboardingTip[] = await this._tipsService.getPublishedTips();
      const progress: IOnboardingProgress = await this.getProgress();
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
    try {
      if (!this._taskMetricsService) {
        throw new Error('The onboarding progress services are not available.');
      }
      const progress: IOnboardingProgress = await this.getProgress();
      this._taskMetrics = await this._taskMetricsService.getForJourney(
        progress.journeyId,
        progress.currentDay
      );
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
