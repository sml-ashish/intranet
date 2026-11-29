import * as React from 'react';
import styles from './CompanyIntranet.module.scss';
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

/** How long each leader stays centred before the carousel advances. */
const LEADER_AUTOPLAY_MS = 3000;

/** Cards further than this from the centre are parked off-screen (no transition) so the loop wraps unseen. */
const MAX_VISIBLE_OFFSET = 3;

/** The loop needs enough cards to wrap off-screen, so short lists are repeated up to this many. */
const MIN_LOOP_CARDS = 10;

interface ILeadershipSectionProps {
  context: ICompanyIntranetProps['context'];
  listTitle: string;
  /** True on the local/offline preview, where there is no SharePoint to read from. */
  isPreview: boolean;
}

/** Shortest signed distance from the active card, so the carousel wraps seamlessly. */
function offsetOf(index: number, active: number, count: number): number {
  let d: number = index - active;
  const half: number = count / 2;
  if (d > half) {
    d -= count;
  } else if (d < -half) {
    d += count;
  }
  return d;
}

export function LeadershipSection({ context, listTitle, isPreview }: ILeadershipSectionProps): React.ReactElement {
  // undefined = still loading (nothing is drawn, so placeholder names never flash)
  const [leaders, setLeaders] = React.useState<ILeader[] | undefined>(undefined);
  const [active, setActive] = React.useState<number>(0);
  const [hovered, setHovered] = React.useState<boolean>(false);
  const [focused, setFocused] = React.useState<boolean>(false);
  const [reducedMotion, setReducedMotion] = React.useState<boolean>(false);
  const [brokenPhotos, setBrokenPhotos] = React.useState<Record<string, boolean>>({});

  const base: ILeader[] = leaders || [];
  const baseCount: number = base.length;
  // Repeat short lists so the endless loop always has cards waiting off-screen on both sides.
  const reps: number = baseCount > 0 ? Math.ceil(MIN_LOOP_CARDS / baseCount) : 1;
  const list: ILeader[] = [];
  for (let r = 0; r < reps; r++) {
    base.forEach((l: ILeader): void => { list.push(l); });
  }
  const count: number = list.length;
  const activeBase: number = baseCount > 0 ? active % baseCount : 0;

  // ---- Load the leaders from the SharePoint list (HR edits the list, no code change) ----
  React.useEffect((): (() => void) => {
    let cancelled = false;
    const applyLeaders = (items: ILeader[]): void => {
      if (cancelled) {
        return;
      }
      setLeaders(items);
      setActive(0);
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

  const goTo = (i: number): void => {
    if (count > 0) {
      setActive(((i % count) + count) % count);
    }
  };

  // Autoplay is driven by the progress line under the carousel: when it finishes,
  // the next card slides to the centre. Hovering or focusing freezes it so
  // nothing moves while someone is reading.
  const autoplay: boolean = count > 1 && !reducedMotion;
  const paused: boolean = hovered || focused;

  return (
    <section
      className={styles.section}
      id="about"
      data-reveal="1"
      onMouseEnter={(): void => setHovered(true)}
      onMouseLeave={(): void => setHovered(false)}
      onFocus={(): void => setFocused(true)}
      onBlur={(e: React.FocusEvent<HTMLElement>): void => {
        if (!e.currentTarget.contains(e.relatedTarget as Node)) {
          setFocused(false);
        }
      }}
    >
      <div className={styles.sectionHeader} id="leadership">
        <h2 className={styles.sectionTitle}>Meet our leadership</h2>
        <span className={styles.sectionHint}>The people guiding SML Cosmos</span>
      </div>

      <div className={`${styles.lxCarousel} ${paused ? styles.lxPaused : ''}`}>
        <div
          className={styles.lxStage}
          role="group"
          aria-roledescription="carousel"
          aria-label="Leadership team"
          style={{ minHeight: leaders === undefined ? '420px' : undefined }}
        >
          {list.map((l: ILeader, i: number): React.ReactElement => {
            const on: boolean = i === active;
            const d: number = offsetOf(i, active, count);
            const abs: number = Math.abs(d);
            const hidden: boolean = abs > MAX_VISIBLE_OFFSET;
            const baseIndex: number = i % baseCount;
            const photoKey: string = `${l.name}-${baseIndex}`;
            // Only one copy of each person is exposed to screen readers / keyboard.
            const duplicate: boolean = i >= baseCount;
            return (
              <article
                key={`card-${i}`}
                className={`${styles.lxCard} ${on ? styles.lxCardOn : ''} ${hidden ? styles.lxCardHidden : ''}`}
                style={{ '--abs': abs, '--sign': d === 0 ? 0 : (d > 0 ? 1 : -1) } as React.CSSProperties}
                aria-hidden={hidden || (duplicate && !on)}
              >
                <div className={styles.lxPhotoBox}>
                  {l.photoUrl && !brokenPhotos[photoKey] ? (
                    <img
                      className={styles.lxPhoto}
                      src={l.photoUrl}
                      alt={on ? l.name : ''}
                      draggable={false}
                      onError={(): void => setBrokenPhotos((prev: Record<string, boolean>) => ({ ...prev, [photoKey]: true }))}
                    />
                  ) : (
                    <span className={styles.lxInitials} aria-hidden="true">{getInitialsOf(l.name)}</span>
                  )}

                  {on && l.linkedinUrl && (
                    <div className={styles.lxSocial}>
                      <a className={styles.lxLink} href={l.linkedinUrl} target="_blank" rel="noopener noreferrer" aria-label={`${l.name} on LinkedIn`}>
                        <Icon iconName="LinkedInLogo" />
                      </a>
                    </div>
                  )}

                  {!on && (
                    <button
                      type="button"
                      className={styles.lxPick}
                      aria-label={`Show ${l.name}, ${l.role}`}
                      tabIndex={hidden || duplicate ? -1 : undefined}
                      onClick={(): void => goTo(i)}
                    />
                  )}
                </div>

                <div className={styles.lxCaption}>
                  <span className={styles.lxName}>{l.name}</span>
                  <span className={styles.lxRole}>{l.role || 'SML Cosmos'}</span>
                </div>
              </article>
            );
          })}
        </div>

        {baseCount > 1 && (
          <div className={styles.lxControls}>
            <div className={styles.lxProgress} aria-hidden="true">
              <span
                key={active}
                className={`${styles.lxFill} ${autoplay ? styles.lxFillRun : styles.lxFillStill}`}
                style={{ animationDuration: `${LEADER_AUTOPLAY_MS}ms` }}
                onAnimationEnd={(e: React.AnimationEvent): void => {
                  if (e.target === e.currentTarget) {
                    // Endless loop: the row keeps drifting to the right.
                    goTo(active - 1);
                  }
                }}
              />
            </div>

            <div className={styles.lxArrows}>
              <button
                type="button"
                className={styles.lxArrow}
                aria-label="Slide left"
                onClick={(): void => goTo(active + 1)}
              >
                <Icon iconName="ChevronLeft" />
              </button>
              <button
                type="button"
                className={styles.lxArrow}
                aria-label="Slide right"
                onClick={(): void => goTo(active - 1)}
              >
                <Icon iconName="ChevronRight" />
              </button>
            </div>
            <span className={styles.lxSrOnly} aria-live="polite">{base[activeBase] ? `${base[activeBase].name}, ${base[activeBase].role}` : ''}</span>
          </div>
        )}
      </div>
    </section>
  );
}

export default LeadershipSection;