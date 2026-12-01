import { IJourneyStreak } from './IJourneyStreak';

export interface IJourneyStreaksService {
  getAll(): Promise<IJourneyStreak[]>;
}
