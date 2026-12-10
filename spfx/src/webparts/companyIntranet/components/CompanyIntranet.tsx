import * as React from 'react';
import styles from './CompanyIntranet.module.scss';
import type { ICompanyIntranetProps } from './ICompanyIntranetProps';
import type {
  IClientLogo,
  IDepartment,
  IEventItem,
  IFeaturedApp,
  IGraphCalendarEvent,
  IGraphCalendarResponse,
  IIntranetEvent,
  INewsItem,
  IQuickLink,
  IStatItem
} from './IntranetModels';
import BrandLogo from './BrandLogo';
import LeadershipSection from './LeadershipSection';
import BentoSection from './BentoSection';
import { CricketCard, heroStep } from './HeroCricket';
import {
  MSGraphClientV3,
  SPHttpClient,
  SPHttpClientResponse
} from '@microsoft/sp-http';
import { Icon } from '@fluentui/react/lib/Icon';
import { initializeIcons } from '@fluentui/react/lib/Icons';

initializeIcons();

interface INewsResponse {
  value: INewsItem[];
}

interface ICompanyEventsResponse {
  value: IEventItem[];
}

interface ICompanyIntranetState {
  news: INewsItem[];
  companyEvents: IEventItem[];
  calendarEvents: IIntranetEvent[];
  quickLinks: IQuickLink[];
  stats: IStatItem[];
  featuredApps: IFeaturedApp[];
  departments: IDepartment[];
  clientLogos: IClientLogo[];
  isNewsLoading: boolean;
  isCompanyLoading: boolean;
  isCalendarLoading: boolean;
  isStatsLoading: boolean;
  newsError: string | undefined;
  companyError: string | undefined;
  calendarError: string | undefined;
  heroImages: string[];
  heroIndex: number;
  /** Only filled when the page address has ?heroDebug=1 */
  heroDebug?: string;
  isVideoPlaying: boolean;
  /** Browsers only autoplay muted video; a click on the poster plays with sound. */
  isVideoMuted: boolean;
  isOrgChartOpen: boolean;
}

/** Default shortcut tiles — used when no JSON override and no list rows exist. */
const DEFAULT_QUICK_LINKS: IQuickLink[] = [
  { label: 'HR & Payroll', url: '/sitepages/hr', icon: 'People' },
  { label: 'IT Support', url: '/Lists/QuickLinks', icon: 'Settings' },
  { label: 'Safety', url: '/Lists/QuickLinks', icon: 'Shield' },
  { label: 'Policies', url: '/Shared Documents/Policies', icon: 'DocumentSet' },
  { label: 'Documents', url: '/Shared Documents', icon: 'FolderOpen' },
  { label: 'Fleet', url: '/Lists/QuickLinks', icon: 'DeliveryTruck' }
];

/** Org chart picture: upload it to the "Brand" folder in Site Assets (siteAssets/Brand). Change the name here if yours differs. */
const ORG_CHART_FILE_NAME = 'org-chart';
const ORG_CHART_EXTENSIONS: string[] = ['png', 'jpg', 'jpeg', 'webp'];

/** Built-in daily quotes, used when none are typed in the property pane. */
const DEFAULT_QUOTES: string[] = [
  'Every big lift starts with one safe, well-planned step.',
  'Safety is not a slogan. It is how we bring everyone home.',
  'Great teams do not wait for perfect conditions. They plan for the real ones.',
  'Small habits, done every day, build the biggest results.',
  'Measure twice, lift once.',
  'Strong foundations make the tallest structures possible.',
  'Progress is built one careful decision at a time.',
  'Lead with care, finish with pride.',
  'The best way to predict the day is to prepare for it.',
  'Teamwork turns heavy lifts into shared wins.'
];

const DEFAULT_WHO_WE_ARE: string =
  'Crane rental & heavy-lift solutions for wind, power, refinery, metro and infrastructure projects across India.';

/** One quote per calendar day: the same all day for everyone, a new one tomorrow. */
function getDailyQuote(raw: string, now: Date): string {
  const custom: string[] = (raw || '')
    .split(/\r?\n/)
    .map((line: string): string => line.trim())
    .filter((line: string): boolean => line.length > 0);
  const list: string[] = custom.length > 0 ? custom : DEFAULT_QUOTES;
  const dayNumber: number = Math.floor(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) / 86400000);
  return list[dayNumber % list.length];
}

/** Works out what a hero link is from its text, so it keeps the right icon and behaviour whatever order the links are typed in. */
function heroLinkKind(link: IQuickLink): string {
  const t: string = (link.label || '').toLowerCase();
  if (t.indexOf('org') !== -1) { return 'OrgChart'; }
  if (t.indexOf('linkedin') !== -1) { return 'LinkedIn'; }
  if (t.indexOf('youtube') !== -1) { return 'YouTube'; }
  if (t.indexOf('instagram') !== -1) { return 'Instagram'; }
  if (t.indexOf('facebook') !== -1) { return 'Facebook'; }
  if (t.indexOf('twitter') !== -1 || t === 'x') { return 'Twitter'; }
  if (t.indexOf('help') !== -1) { return 'Helpdesk'; }
  if (t.indexOf('website') !== -1 || t.indexOf('.com') !== -1 || t.indexOf('.in') !== -1) { return 'Website'; }
  return link.icon || 'Link';
}

/** Brand logos for the hero links (Fluent's icon font has no logos for most of these). */
function BrandIcon({ name }: { name: string }): React.ReactElement | undefined {
  const common = { width: 20, height: 20, viewBox: '0 0 24 24', fill: 'currentColor', 'aria-hidden': true, focusable: false } as const;
  switch (name) {
    case 'LinkedIn':
      return <svg {...common}><path d="M20.45 20.45h-3.56v-5.57c0-1.33-.03-3.04-1.85-3.04-1.86 0-2.14 1.45-2.14 2.94v5.67H9.34V9h3.41v1.56h.05c.48-.9 1.64-1.85 3.37-1.85 3.6 0 4.27 2.37 4.27 5.45v6.29zM5.34 7.43a2.06 2.06 0 1 1 0-4.12 2.06 2.06 0 0 1 0 4.12zM7.12 20.45H3.56V9h3.56v11.45zM22.22 0H1.77C.79 0 0 .77 0 1.73v20.54C0 23.23.79 24 1.77 24h20.45c.98 0 1.78-.77 1.78-1.73V1.73C24 .77 23.2 0 22.22 0z" /></svg>;
    case 'YouTube':
      return <svg {...common}><path d="M23.5 6.2a3 3 0 0 0-2.1-2.1C19.5 3.6 12 3.6 12 3.6s-7.5 0-9.4.5A3 3 0 0 0 .5 6.2C0 8.1 0 12 0 12s0 3.9.5 5.8a3 3 0 0 0 2.1 2.1c1.9.5 9.4.5 9.4.5s7.5 0 9.4-.5a3 3 0 0 0 2.1-2.1c.5-1.9.5-5.8.5-5.8s0-3.9-.5-5.8zM9.6 15.6V8.4l6.2 3.6-6.2 3.6z" /></svg>;
    case 'Twitter':
      return <svg {...common}><path d="M18.9 1.15h3.68l-8.04 9.19L24 22.85h-7.4l-5.8-7.58-6.63 7.58H.49l8.6-9.83L0 1.15h7.6l5.24 6.93 6.06-6.93zm-1.29 19.5h2.04L6.48 3.24H4.3l13.31 17.41z" /></svg>;
    case 'Facebook':
      return <svg {...common}><path d="M24 12.07C24 5.4 18.63 0 12 0S0 5.4 0 12.07C0 18.1 4.39 23.1 10.13 24v-8.44H7.08v-3.49h3.05V9.41c0-3.02 1.79-4.7 4.53-4.7 1.31 0 2.68.24 2.68.24v2.97h-1.5c-1.5 0-1.96.93-1.96 1.89v2.26h3.33l-.53 3.49h-2.8V24C19.61 23.1 24 18.1 24 12.07z" /></svg>;
    case 'Instagram':
      return <svg {...common}><path d="M12 2.16c3.2 0 3.58.01 4.85.07 3.25.15 4.77 1.69 4.92 4.92.06 1.27.07 1.65.07 4.85s-.01 3.58-.07 4.85c-.15 3.23-1.66 4.77-4.92 4.92-1.27.06-1.64.07-4.85.07s-3.58-.01-4.85-.07c-3.26-.15-4.77-1.7-4.92-4.92-.06-1.27-.07-1.64-.07-4.85s.01-3.58.07-4.85C2.38 3.92 3.9 2.38 7.15 2.23 8.42 2.17 8.8 2.16 12 2.16zM12 0C8.74 0 8.33.01 7.05.07 2.7.27.27 2.69.07 7.05.01 8.33 0 8.74 0 12s.01 3.67.07 4.95c.2 4.36 2.62 6.78 6.98 6.98C8.33 23.99 8.74 24 12 24s3.67-.01 4.95-.07c4.35-.2 6.78-2.62 6.98-6.98.06-1.28.07-1.69.07-4.95s-.01-3.67-.07-4.95c-.2-4.35-2.62-6.78-6.98-6.98C15.67.01 15.26 0 12 0zm0 5.84a6.16 6.16 0 1 0 0 12.32 6.16 6.16 0 0 0 0-12.32zM12 16a4 4 0 1 1 0-8 4 4 0 0 1 0 8zm6.4-11.85a1.44 1.44 0 1 0 0 2.88 1.44 1.44 0 0 0 0-2.88z" /></svg>;
    default:
      return undefined;
  }
}

/** Footer picture: upload a wide crane photo to the "Brand" folder in Site Assets (siteAssets/Brand). Tries .jpg, .png, .jpeg and .webp. */
const FOOTER_IMAGE_FILE_NAME = 'footer-crane';
const FOOTER_IMAGE_EXTENSIONS: string[] = ['jpg', 'png', 'jpeg', 'webp'];

/** The crane picture behind the footer. If no file is found the layer is simply left out and the dark footer still looks right. */
function FooterCrane({ baseUrl }: { baseUrl: string }): React.ReactElement {
  const [attempt, setAttempt] = React.useState<number>(0);
  if (attempt >= FOOTER_IMAGE_EXTENSIONS.length) {
    return <></>;
  }
  return (
    <img
      className={styles.footerImage}
      src={`${baseUrl}.${FOOTER_IMAGE_EXTENSIONS[attempt]}`}
      alt=""
      aria-hidden="true"
      draggable={false}
      onError={(): void => setAttempt((a: number): number => a + 1)}
    />
  );
}

/** Full-screen viewer for the org chart picture. Tries .png, .jpg, .jpeg and .webp in turn. */
function OrgChartModal({ baseUrl, onClose }: { baseUrl: string; onClose: () => void }): React.ReactElement {
  const [attempt, setAttempt] = React.useState<number>(0);
  const failed: boolean = attempt >= ORG_CHART_EXTENSIONS.length;
  const src: string = `${baseUrl}.${ORG_CHART_EXTENSIONS[Math.min(attempt, ORG_CHART_EXTENSIONS.length - 1)]}`;

  React.useEffect((): (() => void) => {
    const onKey = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') {
        onClose();
      }
    };
    window.addEventListener('keydown', onKey);
    return (): void => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  return (
    <div className={styles.orgModal} role="dialog" aria-modal="true" aria-label="Org chart" onClick={onClose}>
      <button type="button" className={styles.orgModalClose} aria-label="Close org chart" onClick={onClose}>
        <Icon iconName="Cancel" />
      </button>
      <div className={styles.orgModalBody} onClick={(e: React.MouseEvent): void => e.stopPropagation()}>
        {failed ? (
          <p className={styles.orgModalMissing}>
            The org chart picture was not found. Upload it to Site Assets &gt; siteAssets &gt; Brand and name it
            {` "${ORG_CHART_FILE_NAME}.png"`}.
          </p>
        ) : (
          <img
            className={styles.orgModalImg}
            src={src}
            alt="Organisation chart"
            onError={(): void => setAttempt((a: number): number => a + 1)}
          />
        )}
      </div>
    </div>
  );
}

/** List read with no property-pane override — staff manage these in SharePoint. */
const QUICK_LINKS_LIST_TITLE = 'Quick Links';
const CALENDAR_LOOKAHEAD_DAYS = 30;

/** Demo content used only when the web part runs outside a real SharePoint page. */

/** ISO string for a local time `dayOffset` days from today at `hour`:`minute`. */
function demoDate(dayOffset: number, hour: number, minute: number = 0): string {
  const d: Date = new Date();
  d.setDate(d.getDate() + dayOffset);
  d.setHours(hour, minute, 0, 0);
  return d.toISOString();
}

const DEMO_NEWS: INewsItem[] = [
  {
    Id: 1,
    Title: 'SML Cosmos opens its new digital workplace',
    NewsSummary:
      'The new intranet brings news, events, documents and your calendar together on one home page.',
    Modified: new Date(Date.now() - 86400000).toISOString()
  },
  {
    Id: 2,
    Title: 'Constellation Day — everyone is invited',
    NewsSummary:
      'Join us for an afternoon of awards, food and fun as we celebrate another year of moving the world forward.',
    Modified: new Date(Date.now() - 3 * 86400000).toISOString()
  },
  {
    Id: 3,
    Title: 'Safety first: quarterly fleet inspection begins',
    NewsSummary:
      'All vehicles will be inspected this month. Schedule your slot with the safety team to avoid delays.',
    Modified: new Date(Date.now() - 6 * 86400000).toISOString()
  }
];

const DEMO_COMPANY_EVENTS: IEventItem[] = [
  {
    Id: 1,
    Title: 'Company Town Hall',
    EventDate: demoDate(1, 15, 0),
    EventEndDate: demoDate(1, 16, 0),
    EventLocation: 'Main Auditorium',
    EventDescription: 'Quarterly results, new projects and open Q&A with the leadership team.'
  },
  {
    Id: 2,
    Title: 'Constellation Day Celebration',
    EventDate: demoDate(5, 17, 0),
    EventEndDate: demoDate(5, 20, 0),
    EventLocation: 'Rooftop Lawn',
    EventDescription: 'Awards, food, music and the annual team photograph.'
  },
  {
    Id: 3,
    Title: 'Quarterly Business Review',
    EventDate: demoDate(9, 11, 0),
    EventEndDate: demoDate(9, 12, 30),
    EventLocation: 'Meeting Room 2',
    EventDescription: 'Review of delivery, safety and customer satisfaction for the quarter.'
  }
];

const DEMO_CALENDAR_EVENTS: IIntranetEvent[] = [
  {
    id: 'cal-demo-1',
    title: 'Sprint planning — Project Cosmos',
    start: demoDate(1, 10, 0),
    end: demoDate(1, 11, 0),
    location: 'Microsoft Teams',
    description: 'Plan the next sprint with the design and platform teams.',
    source: 'calendar',
    isAllDay: false
  },
  {
    id: 'cal-demo-2',
    title: '1:1 with manager',
    start: demoDate(2, 16, 0),
    end: demoDate(2, 16, 30),
    location: 'Cabin 12',
    source: 'calendar',
    isAllDay: false
  },
  {
    id: 'cal-demo-3',
    title: 'Design review: intranet homepage',
    start: demoDate(4, 14, 0),
    end: demoDate(4, 15, 0),
    location: 'Microsoft Teams',
    description: 'Walk through the new landing page animations and content blocks.',
    source: 'calendar',
    isAllDay: false
  }
];

const DEMO_QUICK_LINKS: IQuickLink[] = DEFAULT_QUICK_LINKS;

const DEMO_STATS: IStatItem[] = [
  { Id: 1, Title: 'Fleet utilisation', Value: '92%', Icon: 'DeliveryTruck', InHero: true },
  { Id: 2, Title: 'Active sites', Value: '14', Icon: 'Location', InHero: true },
  { Id: 3, Title: 'Days without incident', Value: '213', Icon: 'Shield', InHero: true },
  { Id: 4, Title: 'Fleet size', Value: '250+', Icon: 'DeliveryTruck' },
  { Id: 5, Title: 'Years of operation', Value: '38', Icon: 'Clock' },
  { Id: 6, Title: 'People', Value: '1,200+', Icon: 'People' },
  { Id: 7, Title: 'Projects delivered', Value: '5,400', Icon: 'FavoriteStar' }
];

const DEMO_APPS: IFeaturedApp[] = [
  { Id: 1, Title: 'Safety Portal', Description: 'Report hazards, near-misses and toolbox talks.', Icon: 'Shield', Url: { Url: '/Lists/QuickLinks' } },
  { Id: 2, Title: 'Crane Booking', Description: 'Reserve cranes and operators for your site.', Icon: 'Calendar', Url: { Url: '/Lists/QuickLinks' } },
  { Id: 3, Title: 'HR Self-Service', Description: 'Leave, payslips and personal details in one place.', Icon: 'People', Url: { Url: '/Lists/QuickLinks' } },
  { Id: 4, Title: 'IT Support', Description: 'Raise a ticket and track progress.', Icon: 'Phone', Url: { Url: '/Lists/QuickLinks' } }
];

/** An application shown in the carousel below the hero. */
interface IAppCarouselItem {
  name: string;
  description: string;
  url: string;
  /** Optional image URL (e.g. /SiteAssets/logos/nxss.png). Falls back to the built-in mark. */
  logoUrl?: string;
  /** Built-in mark used when no logoUrl is set. */
  mark: 'pulse' | 'nxss' | 'weather' | 'setu' | 'policy';
  color: string;
}

/**
 * Applications in the carousel. Replace each `url` with the real site address
 * and, optionally, set `logoUrl` to use your own logo image.
 */
const APP_CAROUSEL_ITEMS: IAppCarouselItem[] = [
  {
    name: 'Customer Pulse',
    description: 'Customer feedback and satisfaction insights.',
    url: 'https://customerpulse.sanghvimovers.com',
    mark: 'pulse',
    color: '#dc2626'
  },
  {
    name: 'NXSS',
    description: 'Next-generation service and support suite.',
    url: 'https://teams.microsoft.com/l/message/19:028fef2c-ac19-43c3-afed-d9fde5188e76_bc92dae7-b3a8-44a2-aa99-53a92cf25974@unq.gbl.spaces/1793988063758?context=%7B%22contextType%22%3A%22chat%22%7D',
    mark: 'nxss',
    color: '#166534'
  },
  {
    name: 'Weather App',
    description: 'Live site weather and lift-readiness forecasts.',
    url: 'https://weatherapp.sanghvimovers.com',
    mark: 'weather',
    color: '#0369a1'
  },
  {
    name: 'Setu',
    description: 'Raise and track service requests and tickets.',
    url: 'https://servicedesk.sanghviglobal.com',
    mark: 'setu',
    color: '#0ea5e9'
  },
  {
    name: 'Policy Portal',
    description: 'Company policies, procedures and acknowledgements.',
    url: 'https://policyconsent.sanghvimovers.com',
    mark: 'policy',
    color: '#b45309'
  }
];

function AppMark({ mark }: { mark: IAppCarouselItem['mark'] }): React.ReactElement {
  const common = { viewBox: '0 0 32 32', fill: 'none', stroke: '#fff', strokeWidth: 2.4, strokeLinecap: 'round' as const, strokeLinejoin: 'round' as const, 'aria-hidden': true };
  if (mark === 'pulse') {
    return (<svg {...common}><polyline points="3,17 9,17 12,8 17,24 21,13 24,17 29,17" /></svg>);
  }
  if (mark === 'weather') {
    return (
      <svg {...common}>
        <circle cx="12" cy="12" r="4" />
        <path d="M12 3v2M3 12h2M5.6 5.6l1.4 1.4M18.4 5.6L17 7" />
        <path d="M11 25h12a5 5 0 0 0 .6-9.96A7 7 0 0 0 10.2 16.4 4.3 4.3 0 0 0 11 25z" />
      </svg>
    );
  }
  if (mark === 'setu') {
    return (
      <svg {...common}>
        <path d="M3 24h26" />
        <path d="M6 24c0-8 4-12 10-12s10 4 10 12" />
        <path d="M11 24v-6M16 24v-9M21 24v-6" />
      </svg>
    );
  }
  if (mark === 'policy') {
    return (
      <svg {...common}>
        <path d="M16 3l10 4v8c0 6-4 10-10 14C10 25 6 21 6 15V7z" />
        <path d="M11.5 15.5l3 3 6-6" />
      </svg>
    );
  }
  return (
    <svg {...common}>
      <path d="M7 24V8l18 16V8" />
    </svg>
  );
}

function AppCarousel(): React.ReactElement {
  // Each group is repeated so it is wider than the screen; two identical groups
  // scroll as one seamless, endless loop.
  const group: IAppCarouselItem[] = [...APP_CAROUSEL_ITEMS, ...APP_CAROUSEL_ITEMS, ...APP_CAROUSEL_ITEMS];

  const renderGroup = (suffix: string, hidden: boolean): React.ReactElement => (
    <ul className={styles.appGroup} aria-hidden={hidden ? 'true' : undefined}>
      {group.map((app: IAppCarouselItem, index: number): React.ReactElement => (
        <li key={`${app.name}-${suffix}-${index}`} className={styles.appItem}>
          <a
            className={styles.appLink}
            href={app.url}
            target="_blank"
            rel="noopener noreferrer"
            aria-label={`Open ${app.name}`}
            tabIndex={hidden ? -1 : undefined}
            title={app.name}
          >
            {app.logoUrl ? (
              <img className={styles.appLogoImg} src={app.logoUrl} alt="" />
            ) : (
              <>
                <span className={styles.appLogo} style={{ background: app.color }}>
                  <AppMark mark={app.mark} />
                </span>
                <span className={styles.appWordmark}>{app.name}</span>
              </>
            )}
          </a>
        </li>
      ))}
    </ul>
  );

  return (
    <section className={`${styles.section} ${styles.appMarqueeSection}`} id="applications" data-reveal="1">
      <div className={styles.appMarquee} aria-label="Our applications">
        <div className={styles.appMarqueeTrack}>
          {renderGroup('a', false)}
          {renderGroup('b', true)}
        </div>
      </div>
    </section>
  );
}

const MY_LINKS_KEY = 'smCosmosMyLinks';

interface IMyLink {
  label: string;
  url: string;
}

function readMyLinks(): IMyLink[] {
  try {
    const parsed: unknown = JSON.parse(window.localStorage.getItem(MY_LINKS_KEY) || '[]');
    return Array.isArray(parsed)
      ? parsed.filter((l: IMyLink): boolean => !!l && typeof l.label === 'string' && typeof l.url === 'string')
      : [];
  } catch {
    return [];
  }
}

/** Hero quick links: the applications from the strip below the hero, plus links each user adds for themselves (kept in this browser). */
function HeroQuickLinks(): React.ReactElement {
  const [mine, setMine] = React.useState<IMyLink[]>(readMyLinks);
  const [adding, setAdding] = React.useState<boolean>(false);
  const [label, setLabel] = React.useState<string>('');
  const [url, setUrl] = React.useState<string>('');

  const save = (next: IMyLink[]): void => {
    setMine(next);
    try {
      window.localStorage.setItem(MY_LINKS_KEY, JSON.stringify(next));
    } catch {
      // storage blocked: the link still shows for this visit
    }
  };

  const normalisedUrl: string = /^https?:\/\//i.test(url.trim()) ? url.trim() : `https://${url.trim()}`;
  const canSave: boolean = label.trim().length > 0 && /^https?:\/\/[^\s.]+\.[^\s]+$/i.test(normalisedUrl);

  const onAdd = (event: React.FormEvent): void => {
    event.preventDefault();
    if (!canSave) {
      return;
    }
    save([...mine, { label: label.trim(), url: normalisedUrl }]);
    setLabel('');
    setUrl('');
    setAdding(false);
  };

  return (
    <section className={`${styles.heroQuick} ${styles.heroItem}`} style={heroStep(6)} aria-label="Quick links">
      <div className={styles.heroQuickHead}>
        <span className={styles.heroKickerPlain}>Quick links</span>
        <button
          type="button"
          className={styles.heroAddBtn}
          aria-expanded={adding}
          onClick={(): void => setAdding(!adding)}
        >
          {adding ? 'Cancel' : '+ Add link'}
        </button>
      </div>

      {adding && (
        <form className={styles.heroAddForm} onSubmit={onAdd}>
          <input
            className={styles.heroAddInput}
            placeholder="Name"
            aria-label="Link name"
            maxLength={40}
            value={label}
            onChange={(e: React.ChangeEvent<HTMLInputElement>): void => setLabel(e.target.value)}
          />
          <input
            className={styles.heroAddInput}
            placeholder="https://…"
            aria-label="Link address"
            value={url}
            onChange={(e: React.ChangeEvent<HTMLInputElement>): void => setUrl(e.target.value)}
          />
          <button type="submit" className={styles.heroAddSave} disabled={!canSave}>Save</button>
        </form>
      )}

      <ul className={styles.heroLinks}>
        {APP_CAROUSEL_ITEMS.map((app: IAppCarouselItem): React.ReactElement => (
          <li key={app.name}>
            <a className={styles.heroLink} href={app.url} target="_blank" rel="noopener noreferrer">
              <span className={styles.heroLinkIcon} style={{ background: app.color }} aria-hidden="true">
                {app.logoUrl ? <img src={app.logoUrl} alt="" /> : <AppMark mark={app.mark} />}
              </span>
              <span className={styles.heroLinkText}>{app.name}</span>
            </a>
          </li>
        ))}
        {mine.map((link: IMyLink, index: number): React.ReactElement => (
          <li key={`${link.url}-${index}`} className={styles.heroMyLink}>
            <a className={styles.heroLink} href={link.url} target="_blank" rel="noopener noreferrer">
              <span className={`${styles.heroLinkIcon} ${styles.heroLinkIconPlain}`} aria-hidden="true">
                <Icon iconName="Link" />
              </span>
              <span className={styles.heroLinkText}>{link.label}</span>
            </a>
            <button
              type="button"
              className={styles.heroRemoveBtn}
              aria-label={`Remove ${link.label}`}
              onClick={(): void => save(mine.filter((_: IMyLink, i: number): boolean => i !== index))}
            >
              <Icon iconName="Cancel" />
            </button>
          </li>
        ))}
      </ul>
    </section>
  );
}

const DEMO_DEPARTMENTS: IDepartment[] = [
  { Id: 1, Title: 'Operations', Description: 'Fleet, logistics and day-to-day site delivery.', Icon: 'DeliveryTruck', Head: 'ops@smlcosmos.com', Url: { Url: '/Lists/QuickLinks' } },
  { Id: 2, Title: 'Projects & Engineering', Description: 'Project planning, lifts and engineering studies.', Icon: 'Globe', Head: 'projects@smlcosmos.com', Url: { Url: '/Lists/QuickLinks' } },
  { Id: 3, Title: 'Safety & Compliance', Description: 'Training, audits and incident follow-up.', Icon: 'Shield', Head: 'safety@smlcosmos.com', Url: { Url: '/Lists/QuickLinks' } }
];

const DEMO_LOGOS: IClientLogo[] = [
  { Id: 1, Title: 'Acme Logistics' },
  { Id: 2, Title: 'Northwind Steel' },
  { Id: 3, Title: 'Contoso Shipping' }
];

export default class CompanyIntranet extends React.Component<ICompanyIntranetProps, ICompanyIntranetState> {

  private _rootRef = React.createRef<HTMLElement>();
  private _observer: IntersectionObserver | undefined;
  private _countObserver: IntersectionObserver | undefined;
  private _observedReveals = new Set<Element>();
  private _observedCounts = new Set<HTMLElement>();
  private _fallbackTimer: number | undefined;
  private _slideTimer: number | undefined;

  constructor(props: ICompanyIntranetProps) {
    super(props);

    this.state = {
      news: [],
      companyEvents: [],
      calendarEvents: [],
      quickLinks: [],
      stats: [],
      featuredApps: [],
      departments: [],
      clientLogos: [],
      isNewsLoading: false,
      isCompanyLoading: false,
      isCalendarLoading: false,
      isStatsLoading: false,
      newsError: undefined,
      companyError: undefined,
      calendarError: undefined,
      heroImages: [],
      heroIndex: 0,
      isVideoPlaying: this._shouldAutoplay(props),
      isVideoMuted: true,
      isOrgChartOpen: false
    };
  }

  /** The featured video starts by itself (muted) when the page opens, unless the visitor prefers reduced motion. */
  private _shouldAutoplay(props: ICompanyIntranetProps): boolean {
    const hasVideo: boolean = !!(props.videoUrl && props.videoUrl.trim()) || !!this._getYouTubeId(props.youtubeUrl);
    const reduced: boolean = typeof window !== 'undefined' && typeof window.matchMedia === 'function'
      ? window.matchMedia('(prefers-reduced-motion: reduce)').matches
      : false;
    return hasVideo && !reduced;
  }

  public componentDidMount(): void {
    this._ensureFonts();
    this._loadNews().then(() => undefined).catch(() => undefined);
    this._loadCompanyEvents().then(() => undefined).catch(() => undefined);
    this._loadCalendarEvents().then(() => undefined).catch(() => undefined);
    this._loadQuickLinks().then(() => undefined).catch(() => undefined);
    this._loadStats().then(() => undefined).catch(() => undefined);
    this._loadFeaturedApps().then(() => undefined).catch(() => undefined);
    this._loadDepartments().then(() => undefined).catch(() => undefined);
    this._loadClientLogos().then(() => undefined).catch(() => undefined);
    this._loadHeroImages().then(() => undefined).catch(() => undefined);
    this._setupReveal();
  }

  public componentDidUpdate(prevProps: ICompanyIntranetProps): void {
    if (prevProps.newsListTitle !== this.props.newsListTitle) {
      this._loadNews().then(() => undefined).catch(() => undefined);
    }

    if (prevProps.eventSource !== this.props.eventSource) {
      this._loadCompanyEvents().then(() => undefined).catch(() => undefined);
      this._loadCalendarEvents().then(() => undefined).catch(() => undefined);
    }

    if (prevProps.eventSource === this.props.eventSource
      && prevProps.eventsListTitle !== this.props.eventsListTitle) {
      this._loadCompanyEvents().then(() => undefined).catch(() => undefined);
    }

    if (prevProps.quickLinksJson !== this.props.quickLinksJson) {
      this._loadQuickLinks().then(() => undefined).catch(() => undefined);
    }

    if (prevProps.statsListTitle !== this.props.statsListTitle) {
      this._loadStats().then(() => undefined).catch(() => undefined);
    }

    if (prevProps.featuredAppsListTitle !== this.props.featuredAppsListTitle) {
      this._loadFeaturedApps().then(() => undefined).catch(() => undefined);
    }

    if (prevProps.departmentsListTitle !== this.props.departmentsListTitle) {
      this._loadDepartments().then(() => undefined).catch(() => undefined);
    }

    if (prevProps.clientLogosListTitle !== this.props.clientLogosListTitle) {
      this._loadClientLogos().then(() => undefined).catch(() => undefined);
    }

    if (prevProps.heroImagesListTitle !== this.props.heroImagesListTitle) {
      this._loadHeroImages().then(() => undefined).catch(() => undefined);
    }

    if (prevProps.youtubeUrl !== this.props.youtubeUrl || prevProps.videoUrl !== this.props.videoUrl) {
      this.setState({ isVideoPlaying: this._shouldAutoplay(this.props), isVideoMuted: true });
    }

    // Sections rendered late (after a list loads) need observing too.
    this._setupReveal();
  }

  public componentWillUnmount(): void {
    if (this._observer) {
      this._observer.disconnect();
      this._observer = undefined;
    }
    if (this._countObserver) {
      this._countObserver.disconnect();
      this._countObserver = undefined;
    }
    if (this._fallbackTimer !== undefined) {
      window.clearTimeout(this._fallbackTimer);
      this._fallbackTimer = undefined;
    }
    this._stopSlideshow();
  }

  /** Loads Poppins + Open Sans once; falls back to Segoe UI if the CDN is blocked. */
  private _ensureFonts(): void {
    if (typeof document === 'undefined' || document.getElementById('smlCosmosFonts')) {
      return;
    }
    const link: HTMLLinkElement = document.createElement('link');
    link.id = 'smlCosmosFonts';
    link.rel = 'stylesheet';
    link.href =
      'https://fonts.googleapis.com/css2?family=Open+Sans:wght@400;500;600;700&family=Poppins:wght@500;600;700&display=swap';
    document.head.appendChild(link);
  }

  /**
   * Staggered reveal-on-scroll for each section, plus count-up for stat
   * numbers. Safe to call repeatedly — sections that appear after data loads
   * are picked up on the next call. Falls back to showing everything
   * immediately when Intersection Observer is unavailable or the user
   * prefers reduced motion.
   */
  private _setupReveal(): void {
    const root: HTMLElement | null = this._rootRef.current;
    if (!root) {
      return;
    }

    const prefersReducedMotion: boolean =
      typeof window.matchMedia === 'function'
        ? window.matchMedia('(prefers-reduced-motion: reduce)').matches
        : false;

    if (prefersReducedMotion || typeof IntersectionObserver === 'undefined') {
      this._revealAllNow();
      return;
    }

    if (!this._observer) {
      this._observer = new IntersectionObserver(
        (entries: IntersectionObserverEntry[]) => {
          entries.forEach((entry: IntersectionObserverEntry) => {
            if (entry.isIntersecting) {
              entry.target.classList.add(styles.revealed);
              if (this._observer) {
                this._observer.unobserve(entry.target);
              }
            }
          });
        },
        { threshold: 0.12, rootMargin: '0px 0px -40px 0px' }
      );

      this._countObserver = new IntersectionObserver(
        (entries: IntersectionObserverEntry[]) => {
          entries.forEach((entry: IntersectionObserverEntry) => {
            if (entry.isIntersecting) {
              this._animateCount(entry.target as HTMLElement);
              if (this._countObserver) {
                this._countObserver.unobserve(entry.target);
              }
            }
          });
        },
        { threshold: 0.4 }
      );
    }

    const nodes: NodeListOf<Element> = root.querySelectorAll('[data-reveal]');
    for (let i: number = 0; i < nodes.length; i++) {
      const node: Element = nodes.item(i);
      if (!this._observedReveals.has(node)) {
        this._observedReveals.add(node);
        this._observer.observe(node);
      }
    }

    const counters: NodeListOf<HTMLElement> = root.querySelectorAll('[data-count]');
    for (let i: number = 0; i < counters.length; i++) {
      const counter: HTMLElement = counters.item(i);
      if (!this._observedCounts.has(counter)) {
        this._observedCounts.add(counter);
        if (this._countObserver) {
          this._countObserver.observe(counter);
        }
      }
    }

    // Safety net so content is never stuck invisible. Re-armed on every call
    // so sections rendered late (after a list loads) are also covered.
    if (this._fallbackTimer !== undefined) {
      window.clearTimeout(this._fallbackTimer);
    }
    this._fallbackTimer = window.setTimeout(() => this._revealAllNow(), 2500);
  }

  /** Reveal/animate everything currently in the DOM (fallback path). */
  private _revealAllNow(): void {
    const root: HTMLElement | null = this._rootRef.current;
    if (!root) {
      return;
    }

    const nodes: NodeListOf<Element> = root.querySelectorAll('[data-reveal]');
    for (let i: number = 0; i < nodes.length; i++) {
      nodes.item(i).classList.add(styles.revealed);
    }

    const counters: NodeListOf<HTMLElement> = root.querySelectorAll('[data-count]');
    for (let i: number = 0; i < counters.length; i++) {
      this._animateCount(counters.item(i));
    }
  }


  /**
   * Animates "92%" / "1,200+" style values from 0 when the stat scrolls in.
   * The element already renders its final value, so this only ever enhances.
   */
  private _animateCount(el: HTMLElement): void {
    // Skip if this element is already animating (observer + fallback can overlap).
    if (el.getAttribute('data-count-animating') === '1') {
      return;
    }

    const raw: string = el.getAttribute('data-count') || el.textContent || '';
    const cleaned: string = raw.replace(/,/g, '');
    const match: RegExpExecArray | null = /^(\d+(?:\.\d+)?)(.*)$/.exec(cleaned);

    if (!match || typeof window.requestAnimationFrame !== 'function') {
      return;
    }

    const prefersReducedMotion: boolean =
      typeof window.matchMedia === 'function'
        ? window.matchMedia('(prefers-reduced-motion: reduce)').matches
        : false;

    if (prefersReducedMotion) {
      return;
    }

    const target: number = parseFloat(match[1]);
    const suffix: string = match[2];
    const decimals: number = (match[1].split('.')[1] || '').length;
    const useComma: boolean = raw.indexOf(',') !== -1;
    const duration: number = 1100;
    const startTime: number = performance.now();

    const format = (value: number): string => {
      const fixed: string = value.toFixed(decimals);
      if (!useComma) {
        return fixed;
      }
      return Number(fixed).toLocaleString('en-US', {
        minimumFractionDigits: decimals,
        maximumFractionDigits: decimals
      });
    };

    el.setAttribute('data-count-animating', '1');
    el.textContent = format(0) + suffix;

    const tick = (now: number): void => {
      const progress: number = Math.max(0, Math.min(1, (now - startTime) / duration));
      if (progress < 1) {
        const eased: number = 1 - Math.pow(1 - progress, 3);
        el.textContent = format(target * eased) + suffix;
        window.requestAnimationFrame(tick);
      } else {
        el.textContent = raw;
        el.removeAttribute('data-count-animating');
      }
    };

    window.requestAnimationFrame(tick);
  }

  /**
   * True when the web part is running outside a real, deployed SharePoint page:
   * the local debug workbench (gulp serve) or the standalone preview harness.
   * In that case live lists/Graph are unavailable, so demo content is shown.
   */
  private _isPreviewMode(): boolean {
    if (typeof window === 'undefined') {
      return false;
    }

    const { hostname, protocol, search } = window.location;
    return (
      protocol === 'file:' ||
      hostname === 'localhost' ||
      hostname === '127.0.0.1' ||
      search.indexOf('debugManifestsFile') !== -1
    );
  }

  // ------------------------------------------------------------------
  // Data loading
  // ------------------------------------------------------------------

  /** Shared REST read used by every optional list section. */
  private _getListItems<T>(listTitle: string, query: string): Promise<T[]> {
    const { context } = this.props;
    const url: string =
      `${context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listTitle)}')/items${query}`;

    return context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        if (!response.ok) {
          throw new Error(`Unable to load the list "${listTitle}" (${response.status}).`);
        }
        return response.json() as Promise<{ value: T[] }>;
      })
      .then((data: { value: T[] }) => data.value || []);
  }

  private _loadNews(): Promise<void> {
    const { context, newsListTitle } = this.props;

    if (this._isPreviewMode()) {
      this.setState({ news: DEMO_NEWS, isNewsLoading: false, newsError: undefined });
      return Promise.resolve();
    }

    if (!newsListTitle) {
      this.setState({ news: [], isNewsLoading: false, newsError: undefined });
      return Promise.resolve();
    }

    const query: string =
      '?$select=Id,Title,NewsSummary,NewsLink,NewsImage,Modified&$orderby=Modified desc&$top=6';

    this.setState({ isNewsLoading: true, newsError: undefined });

    return context.spHttpClient.get(
      `${context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(newsListTitle)}')/items${query}`,
      SPHttpClient.configurations.v1
    )
      .then((response: SPHttpClientResponse) => {
        if (!response.ok) {
          throw new Error(`Unable to load the news list "${newsListTitle}" (${response.status}).`);
        }
        return response.json() as Promise<INewsResponse>;
      })
      .then((data: INewsResponse) => {
        this.setState({ news: data.value || [], isNewsLoading: false, newsError: undefined });
      })
      .catch((error: Error) => {
        this.setState({ news: [], isNewsLoading: false, newsError: error.message });
      });
  }

  private _loadCompanyEvents(): Promise<void> {
    const { context, eventsListTitle, eventSource } = this.props;

    if (this._isPreviewMode()) {
      this.setState({
        companyEvents: DEMO_COMPANY_EVENTS,
        isCompanyLoading: false,
        companyError: undefined
      });
      return Promise.resolve();
    }

    if (eventSource === 'calendar' || !eventsListTitle) {
      this.setState({ companyEvents: [], isCompanyLoading: false, companyError: undefined });
      return Promise.resolve();
    }

    const query: string =
      '?$select=Id,Title,EventDate,EventEndDate,EventLocation,EventDescription,RegistrationLink' +
      '&$orderby=EventDate asc&$top=20';

    this.setState({ isCompanyLoading: true, companyError: undefined });

    return context.spHttpClient.get(
      `${context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(eventsListTitle)}')/items${query}`,
      SPHttpClient.configurations.v1
    )
      .then((response: SPHttpClientResponse) => {
        if (!response.ok) {
          throw new Error(`Unable to load the events list "${eventsListTitle}" (${response.status}).`);
        }
        return response.json() as Promise<ICompanyEventsResponse>;
      })
      .then((data: ICompanyEventsResponse) => {
        this.setState({
          companyEvents: data.value || [],
          isCompanyLoading: false,
          companyError: undefined
        });
      })
      .catch((error: Error) => {
        this.setState({ companyEvents: [], isCompanyLoading: false, companyError: error.message });
      });
  }

  /**
   * Reads the signed-in user's Outlook calendar via Microsoft Graph.
   * Requires the "Calendars.Read" delegated permission to be approved in the
   * SharePoint admin center (API access).
   */
  private _loadCalendarEvents(): Promise<void> {
    const { context, eventSource } = this.props;

    if (this._isPreviewMode()) {
      this.setState({
        calendarEvents: DEMO_CALENDAR_EVENTS,
        isCalendarLoading: false,
        calendarError: undefined
      });
      return Promise.resolve();
    }

    if (eventSource === 'company') {
      this.setState({ calendarEvents: [], isCalendarLoading: false, calendarError: undefined });
      return Promise.resolve();
    }

    const start: Date = new Date();
    const end: Date = new Date();
    end.setDate(end.getDate() + CALENDAR_LOOKAHEAD_DAYS);

    this.setState({ isCalendarLoading: true, calendarError: undefined });

    return context.msGraphClientFactory.getClient('3')
      .then((client: MSGraphClientV3) => {
        const request = client
          .api('/me/calendarView')
          .query({
            startDateTime: start.toISOString(),
            endDateTime: end.toISOString(),
            $select: 'id,subject,start,end,location,bodyPreview,webLink,isAllDay,organizer',
            $top: `${CALENDAR_LOOKAHEAD_DAYS * 2}`
          })
          .header('Prefer', 'outlook.timezone="UTC"');

        return request.get() as Promise<IGraphCalendarResponse>;
      })
      .then((response: IGraphCalendarResponse) => {
        const items: IGraphCalendarEvent[] = response && response.value ? response.value : [];
        this.setState({
          calendarEvents: items.map((item: IGraphCalendarEvent): IIntranetEvent =>
            this._calendarToIntranet(item)),
          isCalendarLoading: false,
          calendarError: undefined
        });
      })
      .catch(() => {
        this.setState({
          calendarEvents: [],
          isCalendarLoading: false,
          calendarError:
            'Calendar access is not approved yet. Ask a SharePoint admin to approve the '
            + '"Calendars.Read" permission, or switch the event source to Company events.'
        });
      });
  }

  /** Quick links: JSON override → Quick Links list → defaults. */
  private _loadQuickLinks(): Promise<void> {
    if (this.props.quickLinksJson || this._isPreviewMode()) {
      this.setState({ quickLinks: this._isPreviewMode() && !this.props.quickLinksJson ? DEMO_QUICK_LINKS : [] });
      return Promise.resolve();
    }

    return this._getListItems<{ Title: string; LinkUrl?: { Url: string }; LinkIcon?: string }>(
      QUICK_LINKS_LIST_TITLE,
      '?$select=Id,Title,LinkUrl,LinkIcon&$top=12'
    )
      .then((rows) => {
        const links: IQuickLink[] = rows
          .filter((row) => !!row && typeof row.Title === 'string' && !!(row.LinkUrl && row.LinkUrl.Url))
          .map((row) => ({
            label: row.Title,
            url: row.LinkUrl ? row.LinkUrl.Url : '',
            icon: row.LinkIcon || undefined
          }));
        this.setState({ quickLinks: links });
      })
      .catch(() => {
        // Missing list → fall back to defaults in _getQuickLinks().
        this.setState({ quickLinks: [] });
      });
  }

  private _loadStats(): Promise<void> {
    const { statsListTitle } = this.props;

    if (this._isPreviewMode()) {
      this.setState({ stats: DEMO_STATS, isStatsLoading: false });
      return Promise.resolve();
    }

    if (!statsListTitle) {
      this.setState({ stats: [], isStatsLoading: false });
      return Promise.resolve();
    }

    this.setState({ isStatsLoading: true });

    return this._getListItems<IStatItem>(
      statsListTitle,
      '?$select=Id,Title,Value,Icon,InHero&$top=20'
    )
      .then((items: IStatItem[]) => {
        this.setState({ stats: items, isStatsLoading: false });
      })
      .catch(() => {
        this.setState({ stats: [], isStatsLoading: false });
      });
  }

  private _loadFeaturedApps(): Promise<void> {
    const { featuredAppsListTitle } = this.props;

    if (this._isPreviewMode()) {
      this.setState({ featuredApps: DEMO_APPS });
      return Promise.resolve();
    }

    if (!featuredAppsListTitle) {
      this.setState({ featuredApps: [] });
      return Promise.resolve();
    }

    return this._getListItems<IFeaturedApp>(
      featuredAppsListTitle,
      '?$select=Id,Title,Description,Icon,Url&$top=8'
    )
      .then((items: IFeaturedApp[]) => {
        this.setState({ featuredApps: items });
      })
      .catch(() => {
        this.setState({ featuredApps: [] });
      });
  }

  private _loadDepartments(): Promise<void> {
    const { departmentsListTitle } = this.props;

    if (this._isPreviewMode()) {
      this.setState({ departments: DEMO_DEPARTMENTS });
      return Promise.resolve();
    }

    if (!departmentsListTitle) {
      this.setState({ departments: [] });
      return Promise.resolve();
    }

    return this._getListItems<IDepartment>(
      departmentsListTitle,
      '?$select=Id,Title,Description,Icon,Head,Url&$top=8'
    )
      .then((items: IDepartment[]) => {
        this.setState({ departments: items });
      })
      .catch(() => {
        this.setState({ departments: [] });
      });
  }

  private _loadClientLogos(): Promise<void> {
    const { clientLogosListTitle } = this.props;

    if (this._isPreviewMode()) {
      this.setState({ clientLogos: DEMO_LOGOS });
      return Promise.resolve();
    }

    if (!clientLogosListTitle) {
      this.setState({ clientLogos: [] });
      return Promise.resolve();
    }

    return this._getListItems<IClientLogo>(
      clientLogosListTitle,
      '?$select=Id,Title,File/ServerRelativeUrl&$expand=File&$top=12'
    )
      .then((items: IClientLogo[]) => {
        this.setState({ clientLogos: items });
      })
      .catch(() => {
        this.setState({ clientLogos: [] });
      });
  }

  /** Reads the crane photos from the Hero Images library and starts the slideshow. */
  private _loadHeroImages(): Promise<void> {
    const { heroImagesListTitle } = this.props;

    this._stopSlideshow();

    if (this._isPreviewMode() || !heroImagesListTitle) {
      this.setState({ heroImages: [], heroIndex: 0 });
      return Promise.resolve();
    }

    // Where to look, in order: the web part setting, then the usual names, then the Site Assets hero folders.
    // An entry containing "/" is a folder ("Site Assets/siteAssets/hero"); anything else is a whole library.
    const siteRoot: string = (this.props.context.pageContext.web.serverRelativeUrl || '').replace(/\/+$/, '');
    const sources: string[] = [
      heroImagesListTitle,
      `${siteRoot}/SiteAssets/siteAssets/hero`,
      'Hero Images',
      'HeroImages',
      'Hero images',
      'Site Assets/siteAssets/hero',
      'Site Assets/hero',
      'Site Assets/Hero'
    ].filter((t: string, i: number, all: string[]): boolean => !!t && all.indexOf(t) === i);

    const fromLibrary = (title: string): Promise<string[]> =>
      this._getListItems<IClientLogo>(
        title,
        '?$select=Id,Title,File/ServerRelativeUrl&$expand=File&$top=100'
      ).then((items: IClientLogo[]): string[] =>
        items
          .map((item: IClientLogo): string => (item.File && item.File.ServerRelativeUrl) || '')
          .filter((url: string): boolean => /\.(jpe?g|png|webp|gif)$/i.test(url))
          .sort((a: string, b: string): number => (a.toLowerCase() < b.toLowerCase() ? -1 : a.toLowerCase() > b.toLowerCase() ? 1 : 0))
          .slice(0, 12)
          .map((url: string): string => encodeURI(this._safeUrl(url)))
      );

    const log: string[] = [];

    const attempt = (i: number): Promise<string[]> => {
      if (i >= sources.length) {
        return Promise.resolve([]);
      }
      const source: string = sources[i];
      const load: Promise<string[]> = source.indexOf('/') !== -1 ? this._loadHeroFolderImages(source) : fromLibrary(source);
      return load
        .then((urls: string[]): string[] | Promise<string[]> => {
          if (urls.length === 0) {
            // eslint-disable-next-line no-console
            console.warn(`[SML Cosmos] Hero images: "${source}" has no .jpg/.png/.webp photos.`);
            log.push(`${source}: no photos`);
            return attempt(i + 1);
          }
          // eslint-disable-next-line no-console
          console.info(`[SML Cosmos] Hero images: using ${urls.length} photo(s) from "${source}".`);
          log.push(`using ${urls.length} photo(s) from ${source}: ${urls[0]}`);
          return urls;
        })
        .catch((error: Error): Promise<string[]> => {
          // eslint-disable-next-line no-console
          console.warn(`[SML Cosmos] Hero images: "${source}" - ${error && error.message ? error.message : 'could not read'}.`);
          log.push(`${source}: ${error && error.message ? error.message : 'could not read'}`);
          return attempt(i + 1);
        });
    };

    const debug: boolean = typeof window !== 'undefined' && window.location.search.indexOf('heroDebug') !== -1;

    return attempt(0).then((urls: string[]) => {
      // No photos found anywhere -> the red gradient stays as the hero background.
      this.setState(
        { heroImages: urls, heroIndex: 0, heroDebug: debug ? log.join('  |  ') : undefined },
        () => this._startSlideshow()
      );

      if (debug && urls.length > 0) {
        const probe: HTMLImageElement = new Image();
        probe.onload = (): void => {
          this.setState((prev: ICompanyIntranetState) => ({ heroDebug: `${prev.heroDebug || ''}  |  photo loads OK` }));
        };
        probe.onerror = (): void => {
          this.setState((prev: ICompanyIntranetState) => ({ heroDebug: `${prev.heroDebug || ''}  |  PHOTO FAILED TO LOAD (check the file address / permissions)` }));
        };
        probe.src = urls[0];
      }
    });
  }

  /** Photos (.jpg/.png/.webp) directly inside one folder, e.g. "Site Assets/siteAssets/hero". */
  private _loadHeroFolderImages(setting: string): Promise<string[]> {
    const { context } = this.props;
    const web: string = context.pageContext.web.absoluteUrl;
    const trimmed: string = setting.trim();

    const folderUrl: Promise<string> = trimmed.charAt(0) === '/'
      ? Promise.resolve(trimmed.replace(/\/+$/, ''))
      : ((): Promise<string> => {
        const parts: string[] = trimmed.replace(/^\/+|\/+$/g, '').split('/');
        const lib: string = parts[0].toLowerCase().replace(/\s/g, '') === 'siteassets' ? 'Site Assets' : parts[0];
        const rest: string = parts.slice(1).join('/');
        return context.spHttpClient
          .get(
            `${web}/_api/web/lists/getbytitle('${encodeURIComponent(lib.replace(/'/g, "''"))}')/rootFolder?$select=ServerRelativeUrl`,
            SPHttpClient.configurations.v1
          )
          .then((response: SPHttpClientResponse) => {
            if (!response.ok) {
              throw new Error(`Library "${lib}" not found (${response.status})`);
            }
            return response.json() as Promise<{ ServerRelativeUrl: string }>;
          })
          .then((root: { ServerRelativeUrl: string }): string => (rest ? `${root.ServerRelativeUrl}/${rest}` : root.ServerRelativeUrl));
      })();

    return folderUrl
      .then((folder: string) =>
        context.spHttpClient.get(
          `${web}/_api/web/GetFolderByServerRelativeUrl('${encodeURIComponent(folder.replace(/'/g, "''"))}')/Files?$select=Name,ServerRelativeUrl&$top=100`,
          SPHttpClient.configurations.v1
        )
      )
      .then((response: SPHttpClientResponse) => {
        if (!response.ok) {
          throw new Error(`Folder not found (${response.status})`);
        }
        return response.json() as Promise<{ value: Array<{ Name: string; ServerRelativeUrl: string }> }>;
      })
      .then((data: { value: Array<{ Name: string; ServerRelativeUrl: string }> }): string[] =>
        (data.value || [])
          .map((f: { Name: string; ServerRelativeUrl: string }): string => f.ServerRelativeUrl || '')
          .filter((url: string): boolean => /\.(jpe?g|png|webp|gif)$/i.test(url))
          .sort((a: string, b: string): number => (a.toLowerCase() < b.toLowerCase() ? -1 : a.toLowerCase() > b.toLowerCase() ? 1 : 0))
          .slice(0, 12)
          .map((url: string): string => encodeURI(this._safeUrl(url)))
      );
  }

  private _startSlideshow(): void {
    this._stopSlideshow();

    const reduced: boolean =
      typeof window.matchMedia === 'function' &&
      window.matchMedia('(prefers-reduced-motion: reduce)').matches;

    if (reduced || this.state.heroImages.length < 2) {
      return;
    }

    this._slideTimer = window.setInterval(() => {
      this.setState((prev: ICompanyIntranetState) => ({
        heroIndex: prev.heroImages.length > 0 ? (prev.heroIndex + 1) % prev.heroImages.length : 0
      }));
    }, 6000);
  }

  private _stopSlideshow(): void {
    if (this._slideTimer !== undefined) {
      window.clearInterval(this._slideTimer);
      this._slideTimer = undefined;
    }
  }

  // ------------------------------------------------------------------
  // Mapping helpers
  // ------------------------------------------------------------------

  /** Graph returns 7-digit fractional seconds and no offset; normalise both. */
  private _graphDate(value: string | undefined): string {
    if (!value) {
      return '';
    }

    let normalized: string = value.replace(/(\.\d{3})\d+/, '$1');

    if (!/[zZ]|[+-]\d{2}:\d{2}$/.test(normalized)) {
      normalized += 'Z';
    }

    return normalized;
  }

  private _calendarToIntranet(event: IGraphCalendarEvent): IIntranetEvent {
    return {
      id: `cal-${event.id}`,
      title: event.subject || 'Untitled meeting',
      start: this._graphDate(event.start && event.start.dateTime),
      end: this._graphDate(event.end && event.end.dateTime),
      location: event.location ? event.location.displayName : undefined,
      description: event.bodyPreview,
      link: event.webLink,
      source: 'calendar',
      organizer: event.organizer && event.organizer.emailAddress
        ? event.organizer.emailAddress.name
        : undefined,
      isAllDay: !!event.isAllDay
    };
  }

  // ------------------------------------------------------------------
  // Derived data
  // ------------------------------------------------------------------

  private _getYouTubeId(url: string): string | undefined {
    if (!url) {
      return undefined;
    }

    const patterns: RegExp[] = [
      /(?:youtube\.com\/watch\?v=|youtube\.com\/embed\/|youtu\.be\/|youtube\.com\/shorts\/)([A-Za-z0-9_-]{11})/,
      /^([A-Za-z0-9_-]{11})$/
    ];

    for (const pattern of patterns) {
      const match: RegExpExecArray | null = pattern.exec(url);
      if (match) {
        return match[1];
      }
    }

    return undefined;
  }

  /** "Andrew Smith" → "Andrew"; "Smith, Andrew" → "Andrew". */
  private _getFirstName(name: string): string {
    const clean: string = (name || '').trim();
    if (!clean) {
      return '';
    }
    const given: string = clean.indexOf(',') >= 0 ? clean.split(',')[1].trim() : clean;
    return given.split(/\s+/)[0] || '';
  }

  private _getInitials(name: string): string {
    const parts: string[] = (name || '').trim().split(/\s+/).filter((part: string) => part.length > 0);
    if (parts.length === 0) {
      return '?';
    }
    if (parts.length === 1) {
      return parts[0].substring(0, 2).toUpperCase();
    }
    return (parts[0].charAt(0) + parts[parts.length - 1].charAt(0)).toUpperCase();
  }

  // ------------------------------------------------------------------
  // Formatting
  // ------------------------------------------------------------------

  private _safeUrl(url: string | undefined): string {
    if (!url) {
      return '#';
    }

    if (/^(https?:)?\/\//i.test(url) || /^(mailto|tel):/i.test(url)) {
      return url;
    }

    if (url.charAt(0) === '/') {
      const webUrl: string =
        this.props.context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');

      if (!webUrl || url === webUrl || url.indexOf(`${webUrl}/`) === 0) {
        return url;
      }

      return `${webUrl}${url}`;
    }

    return '#';
  }


  // ------------------------------------------------------------------
  // Render
  // ------------------------------------------------------------------

  public render(): React.ReactElement<ICompanyIntranetProps> {
    const {
      title,
      subtitle,
      logoUrl,
      youtubeUrl,
      youtubeTitle,
      videoUrl,
      videoPosterUrl,
      videoSubtitle,
      heroLinks,
      motivationQuotes,
      whoWeAreText,
      whoStats,
      cricket,
      userDisplayName,
      environmentMessage,
      ctaHeading,
      ctaText,
      ctaButtonText,
      ctaUrl,
      hrContact,
      itContact
    } = this.props;

    const SOCIAL_KINDS: string[] = ['Website', 'LinkedIn', 'YouTube', 'Twitter', 'Facebook', 'Instagram'];
    const socialLinks: Array<{ link: IQuickLink; kind: string }> = heroLinks
      .map((link: IQuickLink): { link: IQuickLink; kind: string } => ({ link, kind: heroLinkKind(link) }))
      .filter((entry: { link: IQuickLink; kind: string }): boolean =>
        SOCIAL_KINDS.indexOf(entry.kind) !== -1 && this._safeUrl(entry.link.url) !== '#');
    const youtubeId: string | undefined = this._getYouTubeId(youtubeUrl);
    const videoFile: string = videoUrl && this._safeUrl(videoUrl) !== '#' ? this._safeUrl(videoUrl) : '';
    const hasHeroVideo: boolean = !!(videoFile || youtubeId);
    const posterSafe: string = videoPosterUrl ? this._safeUrl(videoPosterUrl) : '';
    const posterUrl: string = posterSafe && posterSafe !== '#'
      ? encodeURI(posterSafe)
      : (youtubeId ? `https://i.ytimg.com/vi/${youtubeId}/hqdefault.jpg` : '');
    const firstName: string = this._getFirstName(userDisplayName);
    const now: Date = new Date();
    const dailyQuote: string = getDailyQuote(motivationQuotes, now);
    const todayLabel: string = now.toLocaleDateString('en-GB', { weekday: 'long', day: 'numeric', month: 'long' });

    const {
      stats,
      departments,
      clientLogos,
      isStatsLoading,
      heroImages,
      heroIndex,
      isVideoPlaying,
      isVideoMuted,
      isOrgChartOpen
    } = this.state;

    const stripStats: IStatItem[] = stats;

    const showStatsSection: boolean = isStatsLoading || stats.length > 0 || clientLogos.length > 0;
    const navLinks: Array<{ label: string; href: string }> = [
      { label: 'Home', href: '#home' },
      { label: 'Celebrations', href: '#highlights' },
      { label: 'Leadership', href: '#leadership' }
    ];

    return (
      <section className={styles.companyIntranet} ref={this._rootRef}>
        {this._isPreviewMode() && (
          <div className={styles.previewBadge} role="status">
            <Icon iconName="Preview" />
            Preview mode — demo content is shown. Deploy the web part to connect
            live SharePoint lists, your Outlook calendar and the featured video.
          </div>
        )}

        <header className={styles.hero} id="home">
          {heroImages.length > 0 && (
            <div className={styles.heroSlides} aria-hidden="true">
              {heroImages.map((src: string, index: number): React.ReactElement => (
                <div
                  key={src}
                  className={`${styles.heroSlide} ${index === heroIndex ? styles.heroSlideActive : ''}`}
                  style={{ backgroundImage: `url("${src}")` }}
                />
              ))}
            </div>
          )}
          <div className={styles.heroShade} aria-hidden="true" />
          {this.state.heroDebug !== undefined && (
            <div
              style={{
                position: 'absolute', left: 16, bottom: 10, zIndex: 6, maxWidth: '92%',
                padding: '6px 10px', borderRadius: 8, background: 'rgba(0,0,0,0.75)',
                color: '#fff', fontSize: 12, lineHeight: 1.4, wordBreak: 'break-all'
              }}
            >
              Hero images: {this.state.heroDebug || 'nothing found'}
            </div>
          )}

          <nav className={`${styles.navbar} ${styles.heroNav}`} aria-label="Intranet sections">
            <a className={styles.navBrand} href="#home">
              {logoUrl ? (
                <img className={styles.navLogoImg} src={this._safeUrl(logoUrl)} alt={title} />
              ) : (
                <>
                  <BrandLogo className={styles.navLogo} />
                  <span className={styles.navName}>{(title)}</span>
                </>
              )}
            </a>

            <div className={styles.navLinks}>
              {navLinks.map((link: { label: string; href: string }): React.ReactElement => (
                <a key={link.href} className={styles.navLink} href={link.href}>
                  {link.label}
                </a>
              ))}
            </div>

            <div className={styles.userChip} title={(userDisplayName)}>
              <span className={styles.userAvatar} aria-hidden="true">
                {this._getInitials(userDisplayName)}
              </span>
              <span className={styles.userName}>{(userDisplayName)}</span>
            </div>
          </nav>

          <div className={styles.heroStage}>
            <div className={styles.heroTop}>
              <h1 className={`${styles.heroWelcome} ${styles.heroItem}`} style={heroStep(0)}>
                {firstName ? `Welcome, ${firstName}!` : 'Welcome!'}
              </h1>

              <section className={`${styles.heroMotivation} ${styles.heroItem}`} style={heroStep(1)} aria-label="Motivation for the day">
                <span className={styles.heroKicker}>
                  <Icon iconName="Sunny" />
                  Motivation for the day
                </span>
                <blockquote className={styles.heroQuote}>&ldquo;{dailyQuote}&rdquo;</blockquote>
                <span className={styles.heroDateLine}>
                  {todayLabel}{firstName ? ` · Have a great day, ${firstName}` : ''}
                </span>
              </section>
            </div>

            <section className={`${styles.heroWho} ${styles.heroItem}`} style={heroStep(2)} aria-label="Who we are">
              <span className={styles.heroKickerPlain}>Who we are</span>
              <p className={styles.heroWhoText}>{whoWeAreText || DEFAULT_WHO_WE_ARE}</p>
              <div className={styles.heroWhoStats}>
                {whoStats.map((stat: { value: string; label: string }, index: number): React.ReactElement => (
                  <div key={index} className={styles.heroWhoStat}>
                    <strong data-count={stat.value}>{stat.value}</strong>
                    <span>{stat.label}</span>
                  </div>
                ))}
              </div>
            </section>

            <div className={styles.heroMedia}>
              <div className={`${styles.heroVideo} ${styles.heroItem}`} style={heroStep(3)}>
                {hasHeroVideo && isVideoPlaying && videoFile && (
                  <video
                    className={styles.heroVideoEl}
                    src={videoFile}
                    poster={posterUrl || undefined}
                    controls
                    autoPlay
                    muted={isVideoMuted}
                    playsInline
                  />
                )}
                {hasHeroVideo && isVideoPlaying && !videoFile && youtubeId && (
                  <iframe
                    className={styles.heroVideoEl}
                    src={`https://www.youtube-nocookie.com/embed/${youtubeId}?autoplay=1&rel=0&playsinline=1${isVideoMuted ? '&mute=1' : ''}`}
                    title={youtubeTitle || 'Featured video'}
                    allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; web-share"
                    allowFullScreen
                  />
                )}
                {!(hasHeroVideo && isVideoPlaying) && (
                  <button
                    type="button"
                    className={styles.heroVideoPoster}
                    style={posterUrl ? { backgroundImage: `url("${posterUrl}")` } : undefined}
                    disabled={!hasHeroVideo}
                    aria-label={`Play video${youtubeTitle ? `: ${youtubeTitle}` : ''}`}
                    onClick={(): void => this.setState({ isVideoPlaying: true, isVideoMuted: false })}
                  >
                    <span className={styles.heroPlay}>
                      <Icon iconName="Play" />
                    </span>
                    <span className={styles.heroVideoCaption}>
                      <strong>{youtubeTitle || (hasHeroVideo ? 'Featured video' : 'Add your featured video')}</strong>
                      {(videoSubtitle || !hasHeroVideo) && (
                        <span>{videoSubtitle || 'Edit the web part and add a YouTube link or video file.'}</span>
                      )}
                    </span>
                  </button>
                )}
              </div>

              <CricketCard poll={cricket} />
            </div>

            <HeroQuickLinks />
          </div>
        </header>

        {isOrgChartOpen && (
          <OrgChartModal
            baseUrl={`${(this.props.context.pageContext.web.serverRelativeUrl || '').replace(/\/+$/, '')}/SiteAssets/siteAssets/Brand/${ORG_CHART_FILE_NAME}`}
            onClose={(): void => this.setState({ isOrgChartOpen: false })}
          />
        )}

        <AppCarousel />

        {showStatsSection && (
          <section className={styles.section} data-reveal="1">
            <div className={styles.sectionHeader}>
              <h2 className={styles.sectionTitle}>{(title)} at a glance</h2>
              <span className={styles.sectionHint}>Numbers our teams create together</span>
            </div>

            {isStatsLoading && (
              <div className={styles.statsStrip} aria-hidden="true">
                {[0, 1, 2, 3].map((index: number): React.ReactElement => (
                  <div key={index} className={`${styles.skeleton} ${styles.statSkeleton}`} />
                ))}
              </div>
            )}

            {!isStatsLoading && stripStats.length > 0 && (
              <div className={styles.statsStrip}>
                {stripStats.slice(0, 5).map((stat: IStatItem): React.ReactElement => (
                  <div key={stat.Id} className={styles.statCard}>
                    <span className={styles.statIcon}>
                      <Icon iconName={stat.Icon || 'FavoriteStar'} />
                    </span>
                    <span className={styles.statValue} data-count={stat.Value}>
                      {(stat.Value)}
                    </span>
                    <span className={styles.statLabel}>{(stat.Title)}</span>
                  </div>
                ))}
              </div>
            )}

            {clientLogos.length > 0 && (
              <div className={styles.logoStrip}>
                <span className={styles.logoStripLabel}>Trusted by</span>
                <div className={styles.logosRow}>
                  {clientLogos.map((logo: IClientLogo): React.ReactElement => {
                    const fileUrl: string = logo.File ? logo.File.ServerRelativeUrl : '';
                    if (fileUrl) {
                      return (
                        <img
                          key={logo.Id}
                          className={styles.logoImg}
                          src={this._safeUrl(fileUrl)}
                          alt={(logo.Title || 'Client logo')}
                        />
                      );
                    }
                    return (
                      <span key={logo.Id} className={styles.logoChip}>
                        <Icon iconName="FavoriteStar" />
                        {(logo.Title || 'Client')}
                      </span>
                    );
                  })}
                </div>
              </div>
            )}
          </section>
        )}

        <BentoSection
          context={this.props.context}
          celebrationsListTitle={this.props.celebrationsListTitle}
          recognitionListTitle={this.props.recognitionListTitle}
          policiesListTitle={this.props.policiesListTitle}
          isPreview={this._isPreviewMode()}
        />

        <LeadershipSection
          context={this.props.context}
          listTitle={this.props.leadersListTitle}
          isPreview={this._isPreviewMode()}
        />

        {departments.length > 0 && (
          <section className={styles.section} id="departments" data-reveal="1">
            <div className={styles.sectionHeader}>
              <h2 className={styles.sectionTitle}>Departments</h2>
              <span className={styles.sectionHint}>Who to reach, and how</span>
            </div>
            <div className={styles.deptGrid}>
              {departments.slice(0, 3).map((dept: IDepartment): React.ReactElement => {
                const deptUrl: string = this._safeUrl(dept.Url && dept.Url.Url);
                const cardContent: React.ReactElement = (
                  <>
                    <span className={styles.deptIcon}>
                      <Icon iconName={dept.Icon || 'People'} />
                    </span>
                    <h3 className={styles.deptTitle}>{(dept.Title)}</h3>
                    {dept.Description && (
                      <p className={styles.deptDesc}>{(dept.Description)}</p>
                    )}
                    {dept.Head && (
                      <span className={styles.deptHead}>
                        <Icon iconName="Contact" />
                        {(dept.Head)}
                      </span>
                    )}
                  </>
                );

                return deptUrl !== '#' ? (
                  <a key={dept.Id} className={styles.deptCard} href={deptUrl} target="_blank" rel="noreferrer">
                    {cardContent}
                  </a>
                ) : (
                  <div key={dept.Id} className={styles.deptCard}>
                    {cardContent}
                  </div>
                );
              })}
            </div>
          </section>
        )}

        {ctaHeading && (
          <section className={styles.ctaSection} data-reveal="1">
            <div className={styles.ctaBanner}>
              <div className={styles.heroClouds} aria-hidden="true">
                <span className={`${styles.cloud} ${styles.cloud1}`} />
                <span className={`${styles.cloud} ${styles.cloud3}`} />
              </div>
              <div className={styles.ctaContent}>
                <div>
                  <h2 className={styles.ctaHeading}>{(ctaHeading)}</h2>
                  {ctaText && <p className={styles.ctaText}>{(ctaText)}</p>}
                </div>
                {ctaUrl && ctaButtonText && (
                  <a className={styles.ctaButton} href={this._safeUrl(ctaUrl)}>
                    {(ctaButtonText)}
                    <Icon iconName="ChevronRight" />
                  </a>
                )}
              </div>
            </div>
          </section>
        )}

        <footer className={styles.footer} data-reveal="1">
          <FooterCrane
            baseUrl={`${(this.props.context.pageContext.web.serverRelativeUrl || '').replace(/\/+$/, '')}/SiteAssets/siteAssets/Brand/${FOOTER_IMAGE_FILE_NAME}`}
          />
          <div className={styles.footerFade} aria-hidden="true" />

          <div className={styles.footerInner}>
            <div className={styles.footerTop}>
              <div className={styles.footerBrandCol}>
                <div className={styles.footerBrand}>
                  {logoUrl ? (
                    <span className={styles.footerLogoChip}>
                      <img className={styles.footerLogoImg} src={this._safeUrl(logoUrl)} alt="" />
                    </span>
                  ) : (
                    <BrandLogo className={styles.navLogo} />
                  )}
                  <div className={styles.footerBrandText}>
                    <span className={styles.footerBrandName}>{(title)}</span>
                    <span className={styles.footerBrandTag}>{(subtitle)}</span>
                  </div>
                </div>

                {(hrContact || itContact) && (
                  <div className={styles.footerContacts}>
                    {hrContact && (
                      <span className={styles.footerContact}>
                        <Icon iconName="Mail" />
                        {(hrContact)}
                      </span>
                    )}
                    {itContact && (
                      <span className={styles.footerContact}>
                        <Icon iconName="Phone" />
                        {(itContact)}
                      </span>
                    )}
                  </div>
                )}
              </div>

              {socialLinks.length > 0 && (
                <div className={styles.footerCol}>
                  <h3 className={styles.footerHeading}>Follow us</h3>
                  <div className={styles.footerSocials}>
                    {socialLinks.map((entry: { link: IQuickLink; kind: string }): React.ReactElement => {
                      const brand: React.ReactElement | undefined = BrandIcon({ name: entry.kind });
                      return (
                        <a
                          key={entry.kind}
                          className={styles.footerSocial}
                          href={this._safeUrl(entry.link.url)}
                          target="_blank"
                          rel="noopener noreferrer"
                          aria-label={entry.link.label}
                          title={entry.link.label}
                        >
                          {brand || <Icon iconName="Globe" />}
                        </a>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>

            <div className={styles.footerBottom}>
              <span>© {new Date().getFullYear()} {(title)}</span>
              <span>{(environmentMessage)}</span>
            </div>

          </div>
        </footer>
      </section>
    );
  }
}
