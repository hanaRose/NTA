import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import { IOnboardingTip } from '../../services/tips/IOnboardingTip';
import { IOnboardingTipsService } from '../../services/tips/IOnboardingTipsService';
import SharePointOnboardingTipsService from '../../services/tips/SharePointOnboardingTipsService';
import { IOnboardingProgressService } from '../../services/onboarding/IOnboardingProgressService';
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
  private _isLoading: boolean = true;
  private _loadError: string | undefined;
  private _taskMetrics: IOnboardingTaskMetrics | undefined;
  private _isMetricsLoading: boolean = true;
  private _metricsLoadError: string | undefined;
  private _isTipsBarDisposed: boolean = false;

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
        isLoading: this._isLoading,
        loadError: this._loadError,
        taskMetrics: this._taskMetrics,
        isMetricsLoading: this._isMetricsLoading,
        metricsLoadError: this._metricsLoadError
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
      this._tips = await this._tipsService.getPublishedTips();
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
      if (!this._progressService || !this._taskMetricsService) {
        throw new Error('The onboarding progress services are not available.');
      }
      const progress = await this._progressService.getForUser(this.context.pageContext.user.email);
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
}
