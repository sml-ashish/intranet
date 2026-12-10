import * as React from 'react';
import shared from './CompanyIntranet.module.scss';
import styles from './BentoSection.module.scss';
import type { ICompanyIntranetProps } from './ICompanyIntranetProps';
import { asString, pickValue, toDirectImageUrl } from './ListHelpers';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { Icon } from '@fluentui/react/lib/Icon';

const MS_PER_DAY = 86400000;
const LOOK_AHEAD_DAYS = 30;
const NEW_JOINER_DAYS = 90;
const MAX_SLIDES = 10;
const POLICY_ROWS = 4;
const POLICY_FRESH_DAYS = 30;

type IRow = Record<string, unknown>;
type Accent = 'red' | 'green' | 'gold';

/** One card in a looping tile. */
interface ISlide {
  key: string;
  chip: string;
  title: string;
  sub: string;
  foot?: string;
  photoUrl?: string;
  email?: string;
  mailSubject?: string;
  accent: Accent;
  /** The photo is a finished poster/announcement: show it whole, with no crop, shade or caption. */
  poster?: boolean;
}

interface IDocItem {
  key: string;
  name: string;
  url: string;
  ext: string;
  modified?: string;
}

interface IPolicyItem {
  key: string;
  name: string;
  url: string;
  ext: string;
  /** "new" = added in the last 30 days, "updated" = edited in the last 30 days. */
  status: 'new' | 'updated' | '';
}

interface IBentoData {
  policies: IPolicyItem[];
  policiesCount: number;
  policiesViewAll?: string;
  celebrations: ISlide[];
  joiners: ISlide[];
  recognition: ISlide[];
  docs: IDocItem[];
  docsViewAll?: string;
}

interface IBentoSectionProps {
  context: ICompanyIntranetProps['context'];
  celebrationsListTitle: string;
  recognitionListTitle: string;
  /** Document library holding the HR policy files. Default: HR Policies */
  policiesListTitle?: string;
  /** Document library shown in the small Documents card. Default: Documents */
  documentsListTitle?: string;
  isPreview: boolean;
}

/** Reads Y-M-D from the first 10 characters so a date-only column never shifts a day with the time zone. */
function parseDay(value: string): Date | undefined {
  const m: RegExpMatchArray | null = (value || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) {
    return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  }
  const t: number = Date.parse(value || '');
  if (isNaN(t)) {
    return undefined;
  }
  const d: Date = new Date(t);
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function initialsOf(name: string): string {
  return name.split(/\s+/).filter(Boolean).slice(0, 2).map((w: string): string => w.charAt(0).toUpperCase()).join('');
}

function shortDate(d: Date): string {
  return d.toLocaleDateString(undefined, { day: 'numeric', month: 'short' });
}

function nextOccurrence(day: Date, today: Date): { daysAway: number; year: number; date: Date } {
  let year: number = today.getFullYear();
  let date: Date = new Date(year, day.getMonth(), day.getDate());
  if (date.getTime() < today.getTime()) {
    year += 1;
    date = new Date(year, day.getMonth(), day.getDate());
  }
  return { date, year, daysAway: Math.round((date.getTime() - today.getTime()) / MS_PER_DAY) };
}

function whenText(daysAway: number, date: Date): string {
  if (daysAway === 0) { return 'today'; }
  if (daysAway === 1) { return 'tomorrow'; }
  return `on ${shortDate(date)}`;
}

/** Sharing links become direct image links; spaces and brackets are encoded once. */
function imageUrl(raw: string): string | undefined {
  if (!raw) {
    return undefined;
  }
  const direct: string = toDirectImageUrl(raw);
  try {
    return encodeURI(decodeURI(direct));
  } catch {
    return direct;
  }
}

function getRows(context: ICompanyIntranetProps['context'], listTitle: string, query: string): Promise<IRow[]> {
  const url: string =
    `${context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listTitle)}')/items${query}`;
  return context.spHttpClient.get(url, SPHttpClient.configurations.v1)
    .then((response: SPHttpClientResponse) => {
      if (!response.ok) {
        throw new Error(String(response.status));
      }
      return response.json() as Promise<{ value: IRow[] }>;
    })
    .then((data: { value: IRow[] }): IRow[] => data.value || []);
}

function getJson<T>(context: ICompanyIntranetProps['context'], path: string): Promise<T> {
  return context.spHttpClient.get(`${context.pageContext.web.absoluteUrl}${path}`, SPHttpClient.configurations.v1)
    .then((response: SPHttpClientResponse) => {
      if (!response.ok) {
        throw new Error(String(response.status));
      }
      return response.json() as Promise<T>;
    });
}

function extOf(fileName: string): string {
  const i: number = fileName.lastIndexOf('.');
  return i > 0 ? fileName.substring(i + 1).toLowerCase() : '';
}

function docIcon(ext: string): string {
  if (ext === 'pdf') { return 'PDF'; }
  if (ext === 'doc' || ext === 'docx') { return 'WordDocument'; }
  if (ext === 'xls' || ext === 'xlsx' || ext === 'csv') { return 'ExcelDocument'; }
  if (ext === 'ppt' || ext === 'pptx') { return 'PowerPointDocument'; }
  return 'Page';
}

function docTone(ext: string): string {
  if (ext === 'pdf') { return styles.docPdf; }
  if (ext === 'doc' || ext === 'docx') { return styles.docWord; }
  if (ext === 'xls' || ext === 'xlsx' || ext === 'csv') { return styles.docExcel; }
  if (ext === 'ppt' || ext === 'pptx') { return styles.docPpt; }
  return '';
}

function demoData(today: Date): IBentoData {
  const day = (n: number): Date => new Date(today.getFullYear(), today.getMonth(), today.getDate() + n);
  return {
    celebrations: [
      { key: 'c1', chip: 'Birthday tomorrow', title: 'Asha Verma', sub: 'Operations', accent: 'red' },
      { key: 'c2', chip: '5 years with us · on ' + shortDate(day(5)), title: 'Meera Shah', sub: 'Finance', accent: 'green' }
    ],
    joiners: [
      { key: 'j1', chip: 'Welcome aboard', title: 'Karan Patel', sub: 'Safety & Compliance', foot: 'Joined ' + shortDate(day(-6)), accent: 'green', poster: true },
      { key: 'j2', chip: 'Welcome aboard', title: 'Neha Iyer', sub: 'People & Culture', foot: 'Joined ' + shortDate(day(-14)), accent: 'green', poster: true }
    ],
    recognition: [
      { key: 'r1', chip: 'Team Award', title: 'Site Team Alpha', sub: 'Zero-incident month on the Pune project', foot: shortDate(day(-3)), accent: 'gold' },
      { key: 'r2', chip: 'Spot Award', title: 'Ravi Menon', sub: 'Quick thinking during a critical lift', foot: shortDate(day(-9)), accent: 'gold' }
    ],
    docs: [
      { key: 'd1', name: 'Leave Policy 2026', url: '#', ext: 'pdf', modified: shortDate(day(-2)) },
      { key: 'd2', name: 'Safety Handbook', url: '#', ext: 'docx', modified: shortDate(day(-5)) },
      { key: 'd3', name: 'Holiday Calendar', url: '#', ext: 'xlsx', modified: shortDate(day(-8)) },
      { key: 'd4', name: 'Town Hall Deck', url: '#', ext: 'pptx', modified: shortDate(day(-12)) }
    ],
    docsViewAll: '#',
    policies: [
      { key: 'p1', name: 'Hybrid Working Policy', url: '#', ext: 'pdf', status: 'new' },
      { key: 'p2', name: 'Travel & Expense Policy', url: '#', ext: 'pdf', status: 'updated' },
      { key: 'p3', name: 'Leave & Attendance Policy', url: '#', ext: 'pdf', status: '' },
      { key: 'p4', name: 'Code of Conduct', url: '#', ext: 'pdf', status: '' },
      { key: 'p5', name: 'POSH Policy', url: '#', ext: 'pdf', status: '' },
      { key: 'p6', name: 'Grievance Redressal Policy', url: '#', ext: 'docx', status: '' }
    ],
    policiesCount: 12,
    policiesViewAll: '#'
  };
}

interface ILoopTileProps {
  className: string;
  icon: string;
  label: string;
  slides: ISlide[];
  emptyText: string;
  intervalMs: number;
}

/** A bento tile that cycles through its slides forever (wraps from last back to first). */
function LoopTile({ className, icon, label, slides, emptyText, intervalMs }: ILoopTileProps): React.ReactElement {
  const [active, setActive] = React.useState<number>(0);
  const [paused, setPaused] = React.useState<boolean>(false);
  const [reduced, setReduced] = React.useState<boolean>(false);
  const [broken, setBroken] = React.useState<Record<string, boolean>>({});
  const count: number = slides.length;

  React.useEffect((): (() => void) | undefined => {
    if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') {
      return undefined;
    }
    const query: MediaQueryList = window.matchMedia('(prefers-reduced-motion: reduce)');
    setReduced(query.matches);
    const onChange = (e: MediaQueryListEvent): void => setReduced(e.matches);
    if (query.addEventListener) {
      query.addEventListener('change', onChange);
      return (): void => query.removeEventListener('change', onChange);
    }
    return undefined;
  }, []);

  // Endless loop: after the last slide the timer wraps back to the first.
  React.useEffect((): (() => void) | undefined => {
    if (count < 2 || paused || reduced) {
      return undefined;
    }
    const timer: number = window.setTimeout((): void => {
      setActive((a: number): number => (a + 1) % count);
    }, intervalMs);
    return (): void => window.clearTimeout(timer);
  }, [active, count, paused, reduced, intervalMs]);

  React.useEffect((): void => {
    if (active >= count && count > 0) {
      setActive(0);
    }
  }, [count, active]);

  const activeSlide: ISlide | undefined = slides[active];
  const fullActive: boolean = !!activeSlide && !!activeSlide.poster && !!activeSlide.photoUrl && !broken[activeSlide.key];

  return (
    <article
      className={`${styles.tile} ${className} ${fullActive ? styles.tileFull : ''}`}
      aria-roledescription="carousel"
      aria-label={label}
      onMouseEnter={(): void => setPaused(true)}
      onMouseLeave={(): void => setPaused(false)}
      onFocus={(): void => setPaused(true)}
      onBlur={(e: React.FocusEvent<HTMLElement>): void => {
        if (!e.currentTarget.contains(e.relatedTarget as Node)) {
          setPaused(false);
        }
      }}
    >
      <div className={styles.tileLabel}>
        <Icon iconName={icon} />
        {label}
      </div>

      {count === 0 && (
        <div className={styles.emptyTile}>
          <span className={styles.emptyIcon} aria-hidden="true"><Icon iconName={icon} /></span>
          <p>{emptyText}</p>
        </div>
      )}

      {slides.map((s: ISlide, i: number): React.ReactElement => {
        const on: boolean = i === active;
        const showPhoto: boolean = !!s.photoUrl && !broken[s.key];
        const fullPhoto: boolean = !!s.poster && showPhoto;
        return (
          <div
            key={s.key}
            className={`${styles.slide} ${on ? styles.slideOn : ''} ${s.accent === 'green' ? styles.accentGreen : s.accent === 'gold' ? styles.accentGold : ''}`}
            aria-hidden={!on}
          >
            {fullPhoto ? (
              <>
                <img className={styles.coverBlur} src={s.photoUrl} alt="" aria-hidden="true" draggable={false} />
                <img
                  className={styles.coverFull}
                  src={s.photoUrl}
                  alt={on ? s.title : ''}
                  draggable={false}
                  onError={(): void => setBroken((p: Record<string, boolean>) => ({ ...p, [s.key]: true }))}
                />
                {s.email && (
                  <a
                    className={styles.wishFloat}
                    href={`mailto:${s.email}?subject=${encodeURIComponent(s.mailSubject || 'Congratulations!')}`}
                    tabIndex={on ? undefined : -1}
                    title="Send wishes"
                    aria-label={`Send wishes to ${s.title}`}
                  >
                    <Icon iconName="Mail" />
                  </a>
                )}
              </>
            ) : showPhoto ? (
              <img
                className={styles.cover}
                src={s.photoUrl}
                alt={on ? s.title : ''}
                draggable={false}
                onError={(): void => setBroken((p: Record<string, boolean>) => ({ ...p, [s.key]: true }))}
              />
            ) : (
              <div className={styles.fallback}>
                <span className={styles.initials} aria-hidden="true">{initialsOf(s.title)}</span>
              </div>
            )}
            {!fullPhoto && <div className={styles.shade} />}
            {!fullPhoto && <div className={styles.caption}>
              <span className={styles.chip}>{s.chip}</span>
              <h3 className={styles.slideTitle}>{s.title}</h3>
              {s.sub && <p className={styles.slideSub}>{s.sub}</p>}
              {s.foot && <p className={styles.slideFoot}>{s.foot}</p>}
              {s.email && (
                <a
                  className={styles.wish}
                  href={`mailto:${s.email}?subject=${encodeURIComponent(s.mailSubject || 'Congratulations!')}`}
                  tabIndex={on ? undefined : -1}
                >
                  <Icon iconName="Mail" />
                  Send wishes
                </a>
              )}
            </div>}
          </div>
        );
      })}

      {count > 1 && (
        <div className={styles.dots} role="group" aria-label={`${label} slides`}>
          {slides.map((s: ISlide, i: number): React.ReactElement => (
            <button
              key={s.key}
              type="button"
              className={`${styles.dot} ${i === active ? styles.dotOn : ''}`}
              aria-label={`Show ${s.title}`}
              aria-current={i === active}
              onClick={(): void => setActive(i)}
            />
          ))}
        </div>
      )}
    </article>
  );
}

/** Small tile listing the latest files from a document library. */
function DocsTile({ className, docs, viewAll }: { className: string; docs: IDocItem[]; viewAll?: string }): React.ReactElement {
  return (
    <article className={`${styles.tile} ${className}`} aria-label="Documents">
      <div className={styles.tileLabel}>
        <Icon iconName="DocumentSet" />
        Documents
      </div>
      {viewAll && docs.length > 0 && (
        <a className={styles.viewAll} href={viewAll} target="_blank" rel="noopener noreferrer">
          View all
          <Icon iconName="ChevronRight" />
        </a>
      )}

      {docs.length === 0 ? (
        <div className={styles.emptyTile}>
          <p>No documents to show yet.</p>
        </div>
      ) : (
        <ul className={styles.docList}>
          {docs.map((d: IDocItem): React.ReactElement => (
            <li key={d.key}>
              <a className={styles.docRow} href={d.url} target="_blank" rel="noopener noreferrer">
                <span className={`${styles.docBadge} ${docTone(d.ext)}`} aria-hidden="true">
                  <Icon iconName={docIcon(d.ext)} />
                </span>
                <span className={styles.docText}>
                  <span className={styles.docName}>{d.name}</span>
                  {d.modified && <span className={styles.docMeta}>Updated {d.modified}</span>}
                </span>
              </a>
            </li>
          ))}
        </ul>
      )}
    </article>
  );
}

/** Rows reserve their height up front (see .policyRow), so loading, empty and filled states are all the same size. */
function PoliciesTile({ className, policies, count, viewAll, loading }: {
  className: string;
  policies: IPolicyItem[];
  count: number;
  viewAll?: string;
  loading: boolean;
}): React.ReactElement {
  return (
    <article className={`${styles.policies} ${className}`} aria-label="HR policies" aria-busy={loading}>
      <div className={styles.policiesHead}>
        <h3 className={styles.policiesTitle}>HR policies</h3>
        {!loading && viewAll && policies.length > 0 && (
          <a className={styles.policiesAll} href={viewAll} target="_blank" rel="noopener noreferrer">
            <span className={styles.policiesCount}>{count}</span> documents
            <Icon iconName="ChevronRight" />
          </a>
        )}
      </div>

      <ul className={styles.policyList}>
        {loading && [0, 1, 2, 3].map((i: number): React.ReactElement => (
          <li key={i} className={styles.policyRow} aria-hidden="true">
            <span className={styles.policyBone} style={{ width: `${48 + ((i * 17) % 30)}%` }} />
          </li>
        ))}

        {!loading && policies.length === 0 && (
          <li className={styles.policyEmpty}>No HR policies published yet.</li>
        )}

        {!loading && policies.map((p: IPolicyItem, i: number): React.ReactElement => (
          <li key={p.key} className={styles.policyItem} style={{ '--i': i } as React.CSSProperties}>
            <a className={styles.policyRow} href={p.url} target="_blank" rel="noopener noreferrer">
              <span className={styles.policyName}>{p.name}</span>
              {p.status === 'new' && <span className={`${styles.policyPill} ${styles.policyPillNew}`}>New</span>}
              {p.status === 'updated' && <span className={`${styles.policyPill} ${styles.policyPillUpdated}`}>Updated</span>}
              {p.status === '' && <span className={styles.policyExt}>{(p.ext || 'file').toUpperCase()}</span>}
            </a>
          </li>
        ))}
      </ul>
    </article>
  );
}

export function BentoSection({ context, celebrationsListTitle, recognitionListTitle, policiesListTitle, documentsListTitle, isPreview }: IBentoSectionProps): React.ReactElement {
  const [data, setData] = React.useState<IBentoData | undefined>(undefined);

  // One shared frame for both poster tiles, taken from the posters' own proportions (median of all of them),
  // so the two tiles are always the same height and the posters fill them instead of sitting in blurred side bars.
  const [ratio, setRatio] = React.useState<number | undefined>(undefined);
  const posterKey: string = data
    ? [...data.celebrations, ...data.joiners, ...data.recognition]
      .filter((s: ISlide): boolean => !!s.poster && !!s.photoUrl)
      .map((s: ISlide): string => s.photoUrl || '')
      .join('|')
    : '';
  React.useEffect((): (() => void) => {
    let off = false;
    const urls: string[] = posterKey ? posterKey.split('|') : [];
    const found: number[] = [];
    let pending: number = urls.length;
    const done = (): void => {
      pending -= 1;
      if (pending === 0 && !off && found.length > 0) {
        found.sort((a: number, b: number): number => a - b);
        setRatio(Math.min(1, Math.max(0.6, found[Math.floor(found.length / 2)])));
      }
    };
    urls.forEach((url: string): void => {
      const img: HTMLImageElement = new Image();
      img.onload = (): void => {
        if (img.naturalWidth > 0 && img.naturalHeight > 0) {
          found.push(img.naturalWidth / img.naturalHeight);
        }
        done();
      };
      img.onerror = done;
      img.src = url;
    });
    return (): void => { off = true; };
  }, [posterKey]);


  React.useEffect((): (() => void) => {
    let cancelled = false;
    const now: Date = new Date();
    const today: Date = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const empty: IBentoData = { celebrations: [], joiners: [], recognition: [], docs: [], policies: [], policiesCount: 0 };

    if (isPreview) {
      setData(demoData(today));
      return (): void => { cancelled = true; };
    }

    const loadPeople = (): Promise<Partial<IBentoData>> => {
      if (!celebrationsListTitle) {
        return Promise.resolve({});
      }
      return getRows(context, celebrationsListTitle, '?$top=5000')
        .then((rows: IRow[]): Partial<IBentoData> => {
          const celebs: Array<{ days: number; slide: ISlide }> = [];
          const joiners: Array<{ joined: number; slide: ISlide }> = [];
          rows.forEach((row: IRow): void => {
            const name: string = asString(row.Title).trim();
            if (!name) {
              return;
            }
            const id: string = String(row.Id || row.ID || name);
            const photoUrl: string | undefined = imageUrl(asString(pickValue(row, ['PersonPhoto', 'Photo', 'Picture', 'Image'])));
            const dept: string = asString(pickValue(row, ['PersonDepartment', 'Department'])).trim();
            const email: string = asString(pickValue(row, ['PersonEmail', 'Email', 'E_x002d_mail'])).trim();
            const birth: Date | undefined = parseDay(asString(pickValue(row, ['PersonBirthday', 'Birthday', 'BirthDate', 'DateOfBirth', 'DOB'])));
            const join: Date | undefined = parseDay(asString(pickValue(row, ['PersonJoinDate', 'JoinDate', 'Join_x0020_date', 'Join_x0020_Date', 'DateOfJoining'])));

            if (birth) {
              const n = nextOccurrence(birth, today);
              if (n.daysAway <= LOOK_AHEAD_DAYS) {
                celebs.push({
                  days: n.daysAway,
                  slide: {
                    key: `b${id}`,
                    chip: `Birthday ${whenText(n.daysAway, n.date)}`,
                    title: name,
                    sub: dept,
                    photoUrl,
                    email: email || undefined,
                    mailSubject: 'Happy birthday!',
                    accent: 'red'
                  }
                });
              }
            }
            if (join) {
              const years: number = nextOccurrence(join, today).year - join.getFullYear();
              const n = nextOccurrence(join, today);
              if (years >= 1 && n.daysAway <= LOOK_AHEAD_DAYS) {
                celebs.push({
                  days: n.daysAway,
                  slide: {
                    key: `a${id}`,
                    chip: `${years} ${years === 1 ? 'year' : 'years'} with us · ${whenText(n.daysAway, n.date)}`,
                    title: name,
                    sub: dept,
                    photoUrl,
                    email: email || undefined,
                    mailSubject: 'Happy work anniversary!',
                    accent: 'green'
                  }
                });
              }
              const since: number = Math.round((today.getTime() - join.getTime()) / MS_PER_DAY);
              if (since >= 0 && since <= NEW_JOINER_DAYS) {
                joiners.push({
                  joined: join.getTime(),
                  slide: {
                    key: `j${id}`,
                    chip: 'Welcome aboard',
                    title: name,
                    sub: dept,
                    foot: `Joined ${shortDate(join)}`,
                    photoUrl,
                    email: email || undefined,
                    mailSubject: 'Welcome to SML Cosmos!',
                    accent: 'green',
                    poster: true
                  }
                });
              }
            }
          });
          celebs.sort((x: { days: number }, y: { days: number }): number => x.days - y.days);
          joiners.sort((x: { joined: number }, y: { joined: number }): number => y.joined - x.joined);
          return {
            celebrations: celebs.slice(0, MAX_SLIDES).map((c: { slide: ISlide }): ISlide => c.slide),
            joiners: joiners.slice(0, MAX_SLIDES).map((j: { slide: ISlide }): ISlide => j.slide)
          };
        })
        .catch((): Partial<IBentoData> => ({}));
    };

    const loadRecognition = (): Promise<Partial<IBentoData>> => {
      if (!recognitionListTitle) {
        return Promise.resolve({});
      }
      return getRows(context, recognitionListTitle, '?$top=200')
        .then((rows: IRow[]): Partial<IBentoData> => {
          const items: Array<{ when: number; slide: ISlide }> = rows
            .map((row: IRow): { when: number; slide: ISlide } | undefined => {
              const title: string = asString(row.Title).trim();
              if (!title) {
                return undefined;
              }
              const date: Date | undefined = parseDay(asString(pickValue(row, ['RecognitionDate', 'AwardDate', 'Date'])));
              return {
                when: date ? date.getTime() : 0,
                slide: {
                  key: `r${String(row.Id || row.ID || title)}`,
                  chip: asString(pickValue(row, ['RecognitionType', 'Category', 'Type'])).trim() || 'Recognition',
                  title,
                  sub: asString(pickValue(row, ['RecognitionReason', 'Reason', 'Description', 'Message'])).trim(),
                  foot: date ? shortDate(date) : undefined,
                  photoUrl: imageUrl(asString(pickValue(row, ['RecognitionPhoto', 'Photo', 'Picture', 'Image']))),
                  accent: 'gold',
                  poster: true
                }
              };
            })
            .filter((r: { when: number; slide: ISlide } | undefined): boolean => !!r) as Array<{ when: number; slide: ISlide }>;
          items.sort((x: { when: number }, y: { when: number }): number => y.when - x.when);
          return { recognition: items.slice(0, MAX_SLIDES).map((r: { slide: ISlide }): ISlide => r.slide) };
        })
        .catch((): Partial<IBentoData> => ({}));
    };

    const loadDocs = (): Promise<Partial<IBentoData>> => {
      let titles: string[] = documentsListTitle ? [documentsListTitle] : ['Documents', 'Shared Documents'];
      let discovered: boolean = !!documentsListTitle;
      const tried: string[] = [];
      const origin: string = context.pageContext.web.absoluteUrl.replace(/^(https?:\/\/[^/]+).*$/i, '$1');
      const query: string =
        '?$select=Id,FileLeafRef,FileRef,Modified,File_x0020_Type&$filter=FSObjType eq 0&$orderby=Modified desc&$top=4';
      const SYSTEM_LIBRARIES: string[] = ['site assets', 'style library', 'form templates', 'site pages', 'hero images', 'client logos', 'leadership'];

      const attempt = (i: number): Promise<Partial<IBentoData>> => {
        if (i >= titles.length) {
          if (discovered) {
            return Promise.resolve({});
          }
          // No luck with the usual names: look up the site's own document libraries and try those.
          discovered = true;
          return getJson<{ value: Array<{ Title: string }> }>(
            context,
            "/_api/web/lists?$filter=BaseTemplate eq 101 and Hidden eq false&$select=Title&$top=20"
          )
            .then((res: { value: Array<{ Title: string }> }): Promise<Partial<IBentoData>> => {
              titles = (res.value || [])
                .map((l: { Title: string }): string => l.Title)
                .filter((t: string): boolean => tried.indexOf(t) === -1 && SYSTEM_LIBRARIES.indexOf(t.toLowerCase()) === -1);
              return attempt(0);
            })
            .catch((): Partial<IBentoData> => ({}));
        }
        const title: string = titles[i];
        tried.push(title);
        const enc: string = encodeURIComponent(title.replace(/'/g, "''"));
        return Promise.all([
          getRows(context, title, query),
          getJson<{ ServerRelativeUrl?: string }>(context, `/_api/web/lists/getbytitle('${enc}')/rootFolder?$select=ServerRelativeUrl`)
            .catch((): { ServerRelativeUrl?: string } => ({}))
        ])
          .then((res: [IRow[], { ServerRelativeUrl?: string }]): Partial<IBentoData> | Promise<Partial<IBentoData>> => {
            if (res[0].length === 0) {
              return attempt(i + 1);
            }
            const docs: IDocItem[] = res[0].map((row: IRow): IDocItem => {
              const file: string = asString(row.FileLeafRef);
              const ext: string = (asString(row.File_x0020_Type) || extOf(file)).toLowerCase();
              const modified: Date | undefined = parseDay(asString(row.Modified));
              const office: boolean = ['doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx'].indexOf(ext) !== -1;
              const dot: number = file.lastIndexOf('.');
              return {
                key: `d${String(row.Id || file)}`,
                name: dot > 0 ? file.substring(0, dot) : file,
                url: `${origin}${asString(row.FileRef)}${office ? '?web=1' : ''}`,
                ext,
                modified: modified ? shortDate(modified) : undefined
              };
            });
            return { docs, docsViewAll: res[1].ServerRelativeUrl ? `${origin}${res[1].ServerRelativeUrl}` : undefined };
          })
          .catch((): Promise<Partial<IBentoData>> => attempt(i + 1));
      };
      return attempt(0);
    };

    const loadPolicies = (): Promise<Partial<IBentoData>> => {
      const title: string = policiesListTitle || 'HR Policies';
      const enc: string = encodeURIComponent(title.replace(/'/g, "''"));
      const origin: string = context.pageContext.web.absoluteUrl.replace(/^(https?:\/\/[^/]+).*$/i, '$1');
      const fresh: number = POLICY_FRESH_DAYS * MS_PER_DAY;
      return Promise.all([
        getRows(
          context,
          title,
          `?$select=Id,FileLeafRef,FileRef,Created,Modified,File_x0020_Type&$filter=FSObjType eq 0&$orderby=Modified desc&$top=${POLICY_ROWS}`
        ),
        getJson<{ ItemCount?: number; RootFolder?: { ServerRelativeUrl?: string } }>(
          context,
          `/_api/web/lists/getbytitle('${enc}')?$select=ItemCount,RootFolder/ServerRelativeUrl&$expand=RootFolder`
        ).catch((): { ItemCount?: number; RootFolder?: { ServerRelativeUrl?: string } } => ({}))
      ])
        .then((res: [IRow[], { ItemCount?: number; RootFolder?: { ServerRelativeUrl?: string } }]): Partial<IBentoData> => {
          const nowMs: number = Date.now();
          const policies: IPolicyItem[] = res[0].map((row: IRow): IPolicyItem => {
            const file: string = asString(row.FileLeafRef);
            const ext: string = (asString(row.File_x0020_Type) || extOf(file)).toLowerCase();
            const office: boolean = ['doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx'].indexOf(ext) !== -1;
            const dot: number = file.lastIndexOf('.');
            const created: number = Date.parse(asString(row.Created));
            const modified: number = Date.parse(asString(row.Modified));
            const status: IPolicyItem['status'] =
              !isNaN(created) && nowMs - created <= fresh ? 'new'
                : !isNaN(modified) && nowMs - modified <= fresh ? 'updated'
                  : '';
            return {
              key: `p${String(row.Id || file)}`,
              name: dot > 0 ? file.substring(0, dot) : file,
              url: `${origin}${asString(row.FileRef)}${office ? '?web=1' : ''}`,
              ext,
              status
            };
          });
          const root: string | undefined = res[1].RootFolder ? res[1].RootFolder.ServerRelativeUrl : undefined;
          return {
            policies,
            policiesCount: Math.max(res[1].ItemCount || 0, policies.length),
            policiesViewAll: root ? `${origin}${root}` : undefined
          };
        })
        .catch((): Partial<IBentoData> => ({}));
    };

    Promise.all([loadPeople(), loadRecognition(), loadDocs(), loadPolicies()])
      .then((parts: Array<Partial<IBentoData>>): void => {
        if (!cancelled) {
          setData({
            celebrations: parts[0].celebrations || empty.celebrations,
            joiners: parts[0].joiners || empty.joiners,
            recognition: parts[1].recognition || empty.recognition,
            docs: parts[2].docs || empty.docs,
            docsViewAll: parts[2].docsViewAll,
            policies: parts[3].policies || empty.policies,
            policiesCount: parts[3].policiesCount || 0,
            policiesViewAll: parts[3].policiesViewAll
          });
        }
      })
      .catch((): void => {
        if (!cancelled) {
          setData(empty);
        }
      });

    return (): void => { cancelled = true; };
  }, [context, celebrationsListTitle, recognitionListTitle, policiesListTitle, documentsListTitle, isPreview]);

  return (
    <section className={`${shared.section} ${shared.revealed}`} id="highlights" data-reveal="1">
      <div className={shared.sectionHeader}>
        <h2 className={shared.sectionTitle}>Celebrations &amp; recognition</h2>
        <span className={shared.sectionHint}>Birthdays, new joiners and well-deserved shout-outs</span>
      </div>

      <div
        className={styles.grid}
        style={ratio ? ({ '--poster-ratio': String(ratio) } as React.CSSProperties) : undefined}
        aria-busy={!data}
      >
        {!data && (
          <>
            <div className={`${styles.tile} ${styles.tileLoading} ${styles.cel}`} aria-hidden="true" />
            <div className={`${styles.tile} ${styles.tileLoading} ${styles.rec}`} aria-hidden="true" />
            <div className={`${styles.tile} ${styles.tileLoading} ${styles.docs}`} aria-hidden="true">
              {/* invisible rows: same grid as the loaded list, so the tile is the same height at every width */}
              <ul className={styles.docList}>
                {[0, 1, 2, 3].map((i: number): React.ReactElement => (
                  <li key={i} className={styles.docGhost}>
                    <span className={styles.docRow}>
                      <span className={styles.docBadge} />
                      <span className={styles.docText}>
                        <span className={styles.docName}>&nbsp;</span>
                        <span className={styles.docMeta}>&nbsp;</span>
                      </span>
                    </span>
                  </li>
                ))}
              </ul>
            </div>
            <PoliciesTile className={styles.hr} policies={[]} count={0} loading />
          </>
        )}
        {data && <LoopTile
          className={`${styles.cel} ${styles.bentoIn}`}
          icon="Cake"
          label="Celebrations & new joiners"
          slides={data ? [...data.celebrations, ...data.joiners] : []}
          emptyText={`No birthdays, work anniversaries or new joiners right now.`}
          intervalMs={5500}
        />}
        {data && <LoopTile
          className={`${styles.rec} ${styles.bentoIn}`}
          icon="Ribbon"
          label="Recognition"
          slides={data.recognition}
          emptyText="No recognitions to show yet."
          intervalMs={6000}
        />}
        {data && <DocsTile className={`${styles.docs} ${styles.bentoIn}`} docs={data.docs} viewAll={data.docsViewAll} />}
        {data && (
          <PoliciesTile
            className={`${styles.hr} ${styles.bentoIn}`}
            policies={data.policies}
            count={data.policiesCount}
            viewAll={data.policiesViewAll}
            loading={false}
          />
        )}
      </div>
    </section>
  );
}

export default BentoSection;