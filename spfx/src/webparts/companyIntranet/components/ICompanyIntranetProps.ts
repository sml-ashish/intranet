import type { WebPartContext } from '@microsoft/sp-webpart-base';
import type { IQuickLink } from './IntranetModels';

export interface ICompanyIntranetProps {
  title: string;
  subtitle: string;
  logoUrl: string;
  newsListTitle: string;
  eventsListTitle: string;
  eventSource: 'calendar' | 'company' | 'both';
  quickLinksJson: string;
  youtubeUrl: string;
  youtubeTitle: string;
  videoUrl: string;
  videoPosterUrl: string;
  videoSubtitle: string;
  heroImagesListTitle: string;
  heroLinks: IQuickLink[];
  /** One quote per line; the hero shows a different one each day. */
  motivationQuotes: string;
  whoWeAreText: string;
  whoStats: Array<{ value: string; label: string }>;
  cricket: {
    tournament: string;
    matchInfo: string;
    teamA: string;
    teamB: string;
    votesA: number;
    votesB: number;
  };
  statsListTitle: string;
  featuredAppsListTitle: string;
  departmentsListTitle: string;
  clientLogosListTitle: string;
  leadersListTitle: string;
  celebrationsListTitle: string;
  recognitionListTitle: string;
  policiesListTitle: string;
  ctaHeading: string;
  ctaText: string;
  ctaButtonText: string;
  ctaUrl: string;
  hrContact: string;
  itContact: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  userDisplayName: string;
  context: WebPartContext;
}
