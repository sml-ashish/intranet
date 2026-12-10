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

/** How long each leader stays in the spotlight before the row flows on by one card. */
const AUTOPLAY_MS = 3200;
/** Length of the slide animation (keep in step with the transform transition below). */
const SLIDE_MS = 900;
/** The list is repeated this many times so the row can flow forever in either direction. */
const COPIES = 7;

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
  const [pos, setPos] = React.useState<number>(0);
  const [animate, setAnimate] = React.useState<boolean>(true);
  const [metrics, setMetrics] = React.useState<{ vw: number; cardW: number; stride: number }>({ vw: 0, cardW: 0, stride: 0 });
  const viewportRef = React.useRef<HTMLDivElement>(null);
  const trackRef = React.useRef<HTMLDivElement>(null);

  const list: ILeader[] = leaders || [];
  const count: number = list.length;
  const loops: boolean = count > 1;
  const middle: number = count * Math.floor(COPIES / 2);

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
  React.useEffect((): (() => void) | undefined => {
    if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') {
      return undefined;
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

  // Start with the first leader in the spotlight, in the middle copy of the repeated row.
  React.useEffect((): void => {
    setAnimate(false);
    setPos(loops ? middle : 0);
  }, [count, loops, middle]);

  // Measure the row so the spotlighted card can be centred exactly (and again on resize).
  React.useEffect((): (() => void) | undefined => {
    if (typeof window === 'undefined') {
      return undefined;
    }
    const measure = (): void => {
      const viewport: HTMLDivElement | null = viewportRef.current;
      const track: HTMLDivElement | null = trackRef.current;
      const first: HTMLElement | null = track ? (track.firstElementChild as HTMLElement | null) : null;
      if (!viewport || !track || !first) {
        return;
      }
      const gap: number = parseFloat(window.getComputedStyle(track).columnGap || '0') || 0;
      setMetrics({ vw: viewport.clientWidth, cardW: first.offsetWidth, stride: first.offsetWidth + gap });
    };
    measure();
    window.addEventListener('resize', measure);
    return (): void => window.removeEventListener('resize', measure);
  }, [count]);

  // After the slide ends, silently jump back to the same leader in the middle copy, so the row never runs out.
  React.useEffect((): (() => void) | undefined => {
    if (!loops || (pos >= count * 2 && pos < count * (COPIES - 2))) {
      return undefined;
    }
    const timer: number = window.setTimeout((): void => {
      setAnimate(false);
      setPos(middle + (((pos % count) + count) % count));
    }, SLIDE_MS + 60);
    return (): void => window.clearTimeout(timer);
  }, [pos, count, loops, middle]);

  // Switch the animation back on once that silent jump has been painted.
  React.useEffect((): (() => void) | undefined => {
    if (animate || typeof window === 'undefined') {
      return undefined;
    }
    let second = 0;
    const first: number = window.requestAnimationFrame((): void => {
      second = window.requestAnimationFrame((): void => setAnimate(true));
    });
    return (): void => {
      window.cancelAnimationFrame(first);
      window.cancelAnimationFrame(second);
    };
  }, [animate]);

  const go = (delta: number): void => {
    setAnimate(true);
    setPos((p: number): number => p + delta);
  };

  // Endless flow: every few seconds the spotlight moves to the next leader. Hover/focus freezes it.
  React.useEffect((): (() => void) | undefined => {
    if (!loops || paused || reducedMotion || typeof window === 'undefined') {
      return undefined;
    }
    const timer: number = window.setTimeout((): void => go(1), AUTOPLAY_MS);
    return (): void => window.clearTimeout(timer);
  }, [pos, loops, paused, reducedMotion]);

  // Repeat the list; every card remembers which copy it belongs to.
  const track: Array<{ leader: ILeader; index: number; slot: number }> = [];
  const copies: number = loops ? COPIES : 1;
  for (let c = 0; c < copies; c++) {
    list.forEach((leader: ILeader, index: number): void => {
      track.push({ leader, index, slot: c * count + index });
    });
  }

  const ready: boolean = metrics.stride > 0;
  const shift: number = ready ? metrics.vw / 2 - (pos * metrics.stride + metrics.cardW / 2) : 0;

  return (
    <section
      className={shared.section}
      id="leadership"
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
      <div className={styles.head}>
        <h2 className={styles.title}>
          <span className={styles.titleTop}>Our</span>
          <span className={styles.titleSerif}>Leadership</span>
        </h2>

        {loops && (
          <div className={styles.arrows}>
            <button type="button" className={styles.arrow} aria-label="Previous leader" onClick={(): void => go(-1)}>
              <Icon iconName="ChevronLeft" />
            </button>
            <button type="button" className={styles.arrow} aria-label="Next leader" onClick={(): void => go(1)}>
              <Icon iconName="ChevronRight" />
            </button>
          </div>
        )}
      </div>

      <div
        ref={viewportRef}
        className={styles.viewport}
        role="group"
        aria-roledescription="carousel"
        aria-label="Leadership team"
        style={{ minHeight: leaders === undefined ? '420px' : undefined }}
      >
        <div
          ref={trackRef}
          className={styles.track}
          style={{
            transform: `translateX(${shift}px)`,
            transition: animate && !reducedMotion ? `transform ${SLIDE_MS}ms cubic-bezier(0.22, 0.8, 0.2, 1)` : 'none',
            opacity: ready ? 1 : 0
          }}
        >
          {track.map((t: { leader: ILeader; index: number; slot: number }): React.ReactElement => {
            const l: ILeader = t.leader;
            const photoKey: string = `${l.name}-${t.index}`;
            const on: boolean = t.slot === pos;
            const exposed: boolean = t.slot >= middle && t.slot < middle + count;
            return (
              <article
                key={t.slot}
                className={`${styles.item} ${on ? styles.itemOn : ''}`}
                aria-hidden={exposed ? undefined : true}
                onClick={(): void => { if (!on && loops) { go(t.slot - pos); } }}
              >
                <div className={styles.frame}>
                  {l.photoUrl && !brokenPhotos[photoKey] ? (
                    <img
                      className={styles.photo}
                      src={l.photoUrl}
                      alt={exposed ? l.name : ''}
                      draggable={false}
                      onError={(): void => setBrokenPhotos((prev: Record<string, boolean>) => ({ ...prev, [photoKey]: true }))}
                    />
                  ) : (
                    <div className={styles.fallback}>
                      <span className={styles.initials} aria-hidden="true">{getInitialsOf(l.name)}</span>
                    </div>
                  )}
                </div>

                <div className={styles.label}>
                  <span className={styles.name}>{l.name}</span>
                  <span className={styles.role}>{l.role || 'SML Cosmos'}</span>
                  {l.linkedinUrl && (
                    <a
                      className={styles.linkedin}
                      href={l.linkedinUrl}
                      target="_blank"
                      rel="noopener noreferrer"
                      aria-label={`${l.name} on LinkedIn`}
                      tabIndex={on ? undefined : -1}
                    >
                      <Icon iconName="LinkedInLogo" />
                    </a>
                  )}
                </div>
              </article>
            );
          })}
        </div>
      </div>
    </section>
  );
}

export default LeadershipSection;