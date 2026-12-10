import * as React from 'react';
import styles from './CompanyIntranet.module.scss';
import type { ICompanyIntranetProps } from './ICompanyIntranetProps';
import { Icon } from '@fluentui/react/lib/Icon';

/** Sets the stagger position of a hero block (read by the entrance animation in the stylesheet). */
export function heroStep(index: number): React.CSSProperties {
  return { '--i': index } as React.CSSProperties;
}

const CRICKET_VOTE_KEY = 'smCosmosCricketVote';

/** The cricket card is shown blurred with a "Coming soon" label. Set to false to switch voting back on. */
const CRICKET_COMING_SOON = true;

function teamCode(name: string): string {
  const words: string[] = name.trim().split(/\s+/).filter((w: string): boolean => w.length > 0);
  const code: string = words.length > 1 ? words.map((w: string): string => w[0]).join('') : (words[0] || '').slice(0, 3);
  return code.slice(0, 3).toUpperCase();
}

/** "Who will win today?" poll. A vote is kept in this browser (one per match line), on top of the starting counts set in the property pane. */
export function CricketCard({ poll }: { poll: ICompanyIntranetProps['cricket'] }): React.ReactElement {
  const voteId: string = `${poll.tournament}|${poll.matchInfo}|${poll.teamA}|${poll.teamB}`;
  const [voted, setVoted] = React.useState<'A' | 'B' | ''>((): 'A' | 'B' | '' => {
    try {
      const saved: string = window.localStorage.getItem(CRICKET_VOTE_KEY) || '';
      return saved.indexOf(`${voteId}=`) === 0 ? (saved.slice(-1) as 'A' | 'B') : '';
    } catch {
      return '';
    }
  });

  const vote = (team: 'A' | 'B'): void => {
    if (voted) {
      return;
    }
    setVoted(team);
    try {
      window.localStorage.setItem(CRICKET_VOTE_KEY, `${voteId}=${team}`);
    } catch {
      // storage blocked: the vote still counts for this visit
    }
  };

  const votesA: number = poll.votesA + (voted === 'A' ? 1 : 0);
  const votesB: number = poll.votesB + (voted === 'B' ? 1 : 0);
  const total: number = votesA + votesB;
  const percentA: number = total > 0 ? Math.round((votesA / total) * 100) : 50;

  return (
    <section className={`${styles.heroCricket} ${styles.heroItem}`} style={heroStep(5)} aria-label="Cricket poll">
      <div className={`${styles.cricketBody} ${CRICKET_COMING_SOON ? styles.cricketBlurred : ''}`} aria-hidden={CRICKET_COMING_SOON ? 'true' : undefined}>
        <div className={styles.cricketHead}>
          <strong className={styles.cricketTitle}>{poll.tournament}</strong>
          <span className={styles.cricketLive}>
            <span className={styles.cricketLiveDot} aria-hidden="true" />
            Live poll
          </span>
        </div>
        <div className={styles.cricketAsk}>
          <span className={styles.heroKickerPlain}>Who will win today?</span>
          {poll.matchInfo && <span className={styles.cricketMatch}>{poll.matchInfo}</span>}
        </div>

        <div className={styles.cricketTeams}>
          <div className={styles.cricketTeam}>
            <span className={`${styles.cricketBadge} ${styles.cricketBadgeA}`}>{teamCode(poll.teamA)}</span>
            <span className={styles.cricketTeamName}>{poll.teamA}</span>
          </div>
          <span className={styles.cricketVs}>VS</span>
          <div className={styles.cricketTeam}>
            <span className={`${styles.cricketBadge} ${styles.cricketBadgeB}`}>{teamCode(poll.teamB)}</span>
            <span className={styles.cricketTeamName}>{poll.teamB}</span>
          </div>
        </div>

        <div
          className={styles.cricketBar}
          role="img"
          aria-label={`${poll.teamA} ${percentA} percent, ${poll.teamB} ${100 - percentA} percent`}
        >
          <span className={styles.cricketBarFill} style={{ transform: `scaleX(${percentA / 100})` }} />
        </div>
        <div className={styles.cricketPercents}>
          <span>{percentA}%</span>
          <span>{total.toLocaleString()} votes</span>
          <span>{100 - percentA}%</span>
        </div>

        <div className={styles.cricketVotes}>
          <button
            type="button"
            className={`${styles.cricketVoteBtn} ${styles.cricketVoteA}`}
            aria-pressed={voted === 'A'}
            disabled={CRICKET_COMING_SOON || (!!voted && voted !== 'A')}
            onClick={(): void => vote('A')}
          >
            {voted === 'A' ? 'Voted' : `Vote ${poll.teamA}`}
          </button>
          <button
            type="button"
            className={`${styles.cricketVoteBtn} ${styles.cricketVoteB}`}
            aria-pressed={voted === 'B'}
            disabled={CRICKET_COMING_SOON || (!!voted && voted !== 'B')}
            onClick={(): void => vote('B')}
          >
            {voted === 'B' ? 'Voted' : `Vote ${poll.teamB}`}
          </button>
        </div>
      </div>
      {CRICKET_COMING_SOON && (
        <div className={styles.cricketSoon} role="status">
          <span className={styles.cricketSoonPill}>
            <Icon iconName="Clock" />
            Coming soon
          </span>
        </div>
      )}
    </section>
  );
}
