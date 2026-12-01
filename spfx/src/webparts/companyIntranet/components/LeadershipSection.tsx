import * as React from 'react';
import shared from './CompanyIntranet.module.scss';
import styles from './LeadershipSection.module.scss';
import type { ICompanyIntranetProps } from './ICompanyIntranetProps';
import { asString, pickValue, toDirectImageUrl } from './ListHelpers';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { Icon } from '@fluentui/react/lib/Icon';

/** A leadership team member. Set photoUrl (e.g. /SiteAssets/leaders/name.jpg) to show a real photo. */
export interface ILeader {
  name: string;
  role: string;
  photoUrl?: string;
  linkedinUrl?: string;
}

const LEADERS: ILeader[] = [
  { name: 'Leader Name', role: 'Managing Director' },
  { name: 'Leader Name', role: 'Chief Operating Officer' },
  { name: 'Leader Name', role: 'Chief Financial Officer' },
  { name: 'Leader Name', role: 'Head of Projects & Engineering' },
  { name: 'Leader Name', role: 'Head of Safety & Compliance' },
  { name: 'Leader Name', role: 'Head of People & Culture' }
];

function getInitialsOf(name: string): string {
  return name.split(/\s+/).filter(Boolean).slice(0, 2).map((w: string): string => w.charAt(0).toUpperCase()).join('');
}

/** How long the row waits before sliding on by one card. */
const AUTOPLAY_MS = 4500;

interface ILeadershipSectionProps {
  context: ICompanyIntranetProps['context'];
  listTitle: string;
  /** True on the local/offline preview, where there is no SharePoint to read from. */
  isPreview: boolean;
}

export function LeadershipSection({ context, listTitle, isPreview }: ILeadershipSectionProps): React.ReactElement {
  // undefined = still loading (nothing is drawn, so placeholder names never flash)
  const [leaders, setLeaders] = React.useState<ILeader[] | undefined>(undefined);
  const [paused, setPaused] = React.useState<boolean>(false);
  const [reducedMotion, setReducedMotion] = React.useState<boolean>(false);
  const [brokenPhotos, setBrokenPhotos] = React.useState<Record<string, boolean>>({});
  const [canPrev, setCanPrev] = React.useState<boolean>(false);
  const [canNext, setCanNext] = React.useState<boolean>(false);
  const stripRef = React.useRef<HTMLDivElement>(null);

  const list: ILeader[] = leaders || [];
  const count: number = list.length;

  // ---- Load the leaders from the SharePoint list (HR edits the list, no code change) ----
  React.useEffect((): (() => void) => {
    let cancelled = false;
    const applyLeaders = (items: ILeader[]): void => {
      if (cancelled) {
        return;
      }
      setLeaders(items);
      setBrokenPhotos({});
    };

    if (isPreview || !listTitle) {
      applyLeaders(LEADERS);
      return (): void => { cancelled = true; };
    }

    // No $select: columns made by hand have names like Sort_x0020_order, so read whatever is there.
    const url: string =
      `${context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listTitle)}')/items?$top=100`;

    context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        if (!response.ok) {
          throw new Error(`Unable to load the list "${listTitle}" (${response.status}).`);
        }
        return response.json() as Promise<{ value: Array<Record<string, unknown>> }>;
      })
      .then((data: { value: Array<Record<string, unknown>> }) => {
        const rows: Array<{ order: number; id: number; leader: ILeader }> = (data.value || [])
          .map((row: Record<string, unknown>) => {
            const photo: string = asString(pickValue(row, ['LeaderPhoto', 'Photo', 'Picture', 'Image']));
            const linkedin: string = asString(pickValue(row, ['LeaderLinkedIn', 'LinkedIn', 'Linkedin']));
            const order: number = Number(pickValue(row, ['SortOrder', 'Sort_x0020_order', 'Sort_x0020_Order', 'Order']));
            return {
              order: isNaN(order) ? 9999 : order,
              id: Number(row.Id || row.ID || 0),
              leader: {
                name: asString(row.Title).trim(),
                role: asString(pickValue(row, ['Role', 'JobTitle', 'Job_x0020_title', 'Designation'])).trim(),
                photoUrl: photo ? toDirectImageUrl(photo) : undefined,
                linkedinUrl: linkedin || undefined
              }
            };
          })
          .filter((r: { leader: ILeader }): boolean => !!r.leader.name)
          .sort((x: { order: number; id: number }, y: { order: number; id: number }): number => x.order - y.order || x.id - y.id);
        const items: ILeader[] = rows.map((r: { leader: ILeader }): ILeader => r.leader);
        // An empty/missing list falls back to the placeholder cards so the section never disappears.
        applyLeaders(items.length > 0 ? items : LEADERS);
      })
      .catch(() => applyLeaders(LEADERS));

    return (): void => { cancelled = true; };
  }, [context, listTitle, isPreview]);

  // ---- Respect the operating-system "reduce motion" setting ----
  React.useEffect((): (() => void) | void => {
    if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') {
      return;
    }
    const query: MediaQueryList = window.matchMedia('(prefers-reduced-motion: reduce)');
    setReducedMotion(query.matches);
    const onChange = (e: MediaQueryListEvent): void => setReducedMotion(e.matches);
    if (query.addEventListener) {
      query.addEventListener('change', onChange);
      return (): void => query.removeEventListener('change', onChange);
    }
    return undefined;
  }, []);

  /** Greys out the arrows when the row cannot move any further that way. */
  const updateEdges = React.useCallback((): void => {
    const el: HTMLDivElement | null = stripRef.current;
    if (!el) {
      return;
    }
    setCanPrev(el.scrollLeft > 4);
    setCanNext(el.scrollLeft + el.clientWidth < el.scrollWidth - 4);
  }, []);

  React.useEffect((): (() => void) | void => {
    updateEdges();
    if (typeof window === 'undefined') {
      return;
    }
    window.addEventListener('resize', updateEdges);
    return (): void => window.removeEventListener('resize', updateEdges);
  }, [count, updateEdges]);

  /** Moves the row by one card (direction 1 = forward, -1 = back). */
  const slide = (direction: number): void => {
    const el: HTMLDivElement | null = stripRef.current;
    if (!el) {
      return;
    }
    const first: HTMLElement | null = el.firstElementChild as HTMLElement | null;
    const step: number = first ? first.offsetWidth + 16 : el.clientWidth * 0.8;
    el.scrollBy({ left: direction * step, behavior: reducedMotion ? 'auto' : 'smooth' });
  };

  // Gentle autoplay: slide on every few seconds, wrap back to the start at the end.
  // Hovering or focusing freezes it so nothing moves while someone is reading.
  React.useEffect((): (() => void) | undefined => {
    if (count < 2 || paused || reducedMotion || typeof window === 'undefined') {
      return undefined;
    }
    const timer: number = window.setInterval((): void => {
      const el: HTMLDivElement | null = stripRef.current;
      if (!el) {
        return;
      }
      if (el.scrollLeft + el.clientWidth >= el.scrollWidth - 4) {
        el.scrollTo({ left: 0, behavior: 'smooth' });
      } else {
        slide(1);
      }
    }, AUTOPLAY_MS);
    return (): void => window.clearInterval(timer);
  }, [count, paused, reducedMotion]);

  return (
    <section
      className={shared.section}
      id="about"
      data-reveal="1"
      onMouseEnter={(): void => setPaused(true)}
      onMouseLeave={(): void => setPaused(false)}
      onFocus={(): void => setPaused(true)}
      onBlur={(e: React.FocusEvent<HTMLElement>): void => {
        if (!e.currentTarget.contains(e.relatedTarget as Node)) {
          setPaused(false);
        }
      }}
    >
      <div className={styles.head} id="leadership">
        <h2 className={styles.title}>
          <span className={styles.titleTop}>Our</span>
          <span className={styles.titleSerif}>Leadership</span>
        </h2>

        {count > 1 && (
          <div className={styles.arrows}>
            <button type="button" className={styles.arrow} aria-label="Previous leaders" disabled={!canPrev} onClick={(): void => slide(-1)}>
              <Icon iconName="ChevronLeft" />
            </button>
            <button type="button" className={styles.arrow} aria-label="Next leaders" disabled={!canNext} onClick={(): void => slide(1)}>
              <Icon iconName="ChevronRight" />
            </button>
          </div>
        )}
      </div>

      <div
        ref={stripRef}
        className={styles.strip}
        role="group"
        aria-roledescription="carousel"
        aria-label="Leadership team"
        style={{ minHeight: leaders === undefined ? '360px' : undefined }}
        onScroll={updateEdges}
      >
        {list.map((l: ILeader, i: number): React.ReactElement => {
          const photoKey: string = `${l.name}-${i}`;
          return (
            <article key={photoKey} className={styles.card}>
              {l.photoUrl && !brokenPhotos[photoKey] ? (
                <img
                  className={styles.photo}
                  src={l.photoUrl}
                  alt={l.name}
                  draggable={false}
                  onError={(): void => setBrokenPhotos((prev: Record<string, boolean>) => ({ ...prev, [photoKey]: true }))}
                />
              ) : (
                <div className={styles.fallback}>
                  <span className={styles.initials} aria-hidden="true">{getInitialsOf(l.name)}</span>
                </div>
              )}

              <div className={styles.label}>
                <div className={styles.labelText}>
                  <span className={styles.name}>{l.name}</span>
                  <span className={styles.role}>{l.role || 'SML Cosmos'}</span>
                </div>
                {l.linkedinUrl && (
                  <a
                    className={styles.linkedin}
                    href={l.linkedinUrl}
                    target="_blank"
                    rel="noopener noreferrer"
                    aria-label={`${l.name} on LinkedIn`}
                  >
                    <Icon iconName="LinkedInLogo" />
                  </a>
                )}
              </div>
            </article>
          );
        })}
      </div>
    </section>
  );
}

export default LeadershipSection;