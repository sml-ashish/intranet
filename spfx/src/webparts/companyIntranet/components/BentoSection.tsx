import * as React from 'react';
import styles from './BentoSection.module.scss';
import type { ICompanyIntranetProps } from './ICompanyIntranetProps';
import { asString, pickValue, toDirectImageUrl } from './ListHelpers';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { Icon } from '@fluentui/react/lib/Icon';

const MS_PER_DAY = 86400000;
const LOOK_AHEAD_DAYS = 30;
const NEW_JOINER_DAYS = 90;

type IRow = Record<string, unknown>;

interface IPerson {
  key: string;
  name: string;
  detail: string;
  photoUrl?: string;
  email?: string;
  date: Date;
  daysAway: number;
  years?: number;
  kind: 'birthday' | 'anniversary';
}

interface IJoiner {
  key: string;
  name: string;
  detail: string;
  photoUrl?: string;
  joined: Date;
}

interface IRecognition {
  key: string;
  name: string;
  reason: string;
  photoUrl?: string;
  date?: Date;
}

interface IDocument {
  key: string;
  name: string;
  url: string;
  ext: string;
  modified?: Date;
}

interface IBentoData {
  birthdays: IPerson[];
  anniversaries: IPerson[];
  joiners: IJoiner[];
  recognition: IRecognition[];
  documents: IDocument[];
}

interface IBentoSectionProps {
  context: ICompanyIntranetProps['context'];
  celebrationsListTitle: string;
  recognitionListTitle: string;
  documentsListTitle: string;
  isPreview: boolean;
}

/** Reads Y-M-D from the first 10 characters so a date-only column never shifts a day with the time zone. */
function parseDay(value: string): Date | undefined {
  const m: RegExpMatchArray | null = (value || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) {
    return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  }
  const t: number = Date.parse(value || '');
  return isNaN(t) ? undefined : new Date(new Date(t).getFullYear(), new Date(t).getMonth(), new Date(t).getDate());
}

function initialsOf(name: string): string {
  return name.split(/\s+/).filter(Boolean).slice(0, 2).map((w: string): string => w.charAt(0).toUpperCase()).join('');
}

function shortDate(d: Date): string {
  return d.toLocaleDateString(undefined, { day: 'numeric', month: 'short' });
}

function nextOccurrence(day: Date, today: Date): { date: Date; daysAway: number; year: number } {
  let year: number = today.getFullYear();
  let date: Date = new Date(year, day.getMonth(), day.getDate());
  if (date.getTime() < today.getTime()) {
    year += 1;
    date = new Date(year, day.getMonth(), day.getDate());
  }
  return { date, year, daysAway: Math.round((date.getTime() - today.getTime()) / MS_PER_DAY) };
}

function getJson(context: ICompanyIntranetProps['context'], url: string): Promise<IRow[]> {
  return context.spHttpClient.get(url, SPHttpClient.configurations.v1)
    .then((response: SPHttpClientResponse) => {
      if (!response.ok) {
        throw new Error(String(response.status));
      }
      return response.json() as Promise<{ value: IRow[] }>;
    })
    .then((data: { value: IRow[] }): IRow[] => data.value || []);
}

function listUrl(context: ICompanyIntranetProps['context'], title: string, query: string): string {
  return `${context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(title)}')/items${query}`;
}

function demoData(today: Date): IBentoData {
  const inDays = (n: number): Date => new Date(today.getFullYear(), today.getMonth(), today.getDate() + n);
  return {
    birthdays: [
      { key: 'b1', name: 'Asha Verma', detail: 'Operations', date: inDays(2), daysAway: 2, kind: 'birthday' },
      { key: 'b2', name: 'Rahul Nair', detail: 'Projects', date: inDays(9), daysAway: 9, kind: 'birthday' }
    ],
    anniversaries: [
      { key: 'a1', name: 'Meera Shah', detail: 'Finance', date: inDays(5), daysAway: 5, years: 5, kind: 'anniversary' }
    ],
    joiners: [
      { key: 'j1', name: 'Karan Patel', detail: 'Safety & Compliance', joined: inDays(-6) },
      { key: 'j2', name: 'Neha Iyer', detail: 'People & Culture', joined: inDays(-14) }
    ],
    recognition: [
      { key: 'r1', name: 'Site Team Alpha', reason: 'Zero-incident month on the Pune project', date: inDays(-3) }
    ],
    documents: [
      { key: 'd1', name: 'Safety Handbook.pdf', url: '#', ext: 'pdf', modified: inDays(-1) },
      { key: 'd2', name: 'Leave Policy.docx', url: '#', ext: 'docx', modified: inDays(-4) }
    ]
  };
}

function iconForExt(ext: string): string {
  const e: string = ext.toLowerCase();
  if (e === 'pdf') { return 'PDF'; }
  if (e === 'doc' || e === 'docx') { return 'WordDocument'; }
  if (e === 'xls' || e === 'xlsx' || e === 'csv') { return 'ExcelDocument'; }
  if (e === 'ppt' || e === 'pptx') { return 'PowerPointDocument'; }
  return 'Page';
}

export function BentoSection(props: IBentoSectionProps): React.ReactElement {
  const { context, celebrationsListTitle, recognitionListTitle, documentsListTitle, isPreview } = props;
  const [data, setData] = React.useState<IBentoData | undefined>(undefined);
  const [broken, setBroken] = React.useState<Record<string, boolean>>({});

  React.useEffect((): (() => void) => {
    let cancelled = false;
    const now: Date = new Date();
    const today: Date = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const empty: IBentoData = { birthdays: [], anniversaries: [], joiners: [], recognition: [], documents: [] };

    if (isPreview) {
      setData(demoData(today));
      return (): void => { cancelled = true; };
    }

    const loadPeople = (): Promise<Partial<IBentoData>> => {
      if (!celebrationsListTitle) { return Promise.resolve({}); }
      return getJson(context, listUrl(context, celebrationsListTitle, '?$top=5000'))
        .then((rows: IRow[]): Partial<IBentoData> => {
          const birthdays: IPerson[] = [];
          const anniversaries: IPerson[] = [];
          const joiners: IJoiner[] = [];
          rows.forEach((row: IRow): void => {
            const name: string = asString(row.Title).trim();
            if (!name) { return; }
            const photoRaw: string = asString(pickValue(row, ['PersonPhoto', 'Photo', 'Picture', 'Image']));
            const photoUrl: string | undefined = photoRaw ? toDirectImageUrl(photoRaw) : undefined;
            const detail: string = asString(pickValue(row, ['PersonDepartment', 'Department'])).trim();
            const email: string = asString(pickValue(row, ['PersonEmail', 'Email', 'E_x002d_mail'])).trim();
            const id: string = String(row.Id || row.ID || name);
            const birth: Date | undefined = parseDay(asString(pickValue(row, ['PersonBirthday', 'Birthday', 'BirthDate', 'DateOfBirth', 'DOB'])));
            const join: Date | undefined = parseDay(asString(pickValue(row, ['PersonJoinDate', 'JoinDate', 'Join_x0020_date', 'Join_x0020_Date', 'DateOfJoining'])));
            if (birth) {
              const n = nextOccurrence(birth, today);
              if (n.daysAway <= LOOK_AHEAD_DAYS) {
                birthdays.push({ key: `b${id}`, name, detail, photoUrl, email, date: n.date, daysAway: n.daysAway, kind: 'birthday' });
              }
            }
            if (join) {
              const sinceJoin: number = Math.round((today.getTime() - join.getTime()) / MS_PER_DAY);
              if (sinceJoin >= 0 && sinceJoin <= NEW_JOINER_DAYS) {
                joiners.push({ key: `j${id}`, name, detail, photoUrl, joined: join });
              }
              const n = nextOccurrence(join, today);
              const years: number = n.year - join.getFullYear();
              if (years >= 1 && n.daysAway <= LOOK_AHEAD_DAYS) {
                anniversaries.push({ key: `a${id}`, name, detail, photoUrl, email, date: n.date, daysAway: n.daysAway, years, kind: 'anniversary' });
              }
            }
          });
          joiners.sort((x: IJoiner, y: IJoiner): number => y.joined.getTime() - x.joined.getTime());
          return { birthdays, anniversaries, joiners };
        })
        .catch((): Partial<IBentoData> => ({}));
    };

    const loadRecognition = (): Promise<Partial<IBentoData>> => {
      if (!recognitionListTitle) { return Promise.resolve({}); }
      return getJson(context, listUrl(context, recognitionListTitle, '?$orderby=Id desc&$top=6'))
        .then((rows: IRow[]): Partial<IBentoData> => ({
          recognition: rows
            .map((row: IRow): IRecognition => {
              const title: string = asString(row.Title).trim();
              const who: string = asString(pickValue(row, ['Recipient', 'Employee', 'Person', 'PersonName', 'EmployeeName', 'Name'])).trim();
              const photoRaw: string = asString(pickValue(row, ['Photo', 'Picture', 'Image', 'PersonPhoto']));
              return {
                key: `r${String(row.Id || row.ID || title)}`,
                name: who || title,
                reason: asString(pickValue(row, ['Reason', 'Message', 'Description', 'Citation', 'Award', 'Category', 'Comments', 'Achievement'])).trim() || (who ? title : ''),
                photoUrl: photoRaw ? toDirectImageUrl(photoRaw) : undefined,
                date: parseDay(asString(pickValue(row, ['RecognitionDate', 'AwardDate', 'Date', 'Created'])))
              };
            })
            .filter((r: IRecognition): boolean => !!r.name)
        }))
        .catch((): Partial<IBentoData> => ({}));
    };

    const loadDocuments = (): Promise<Partial<IBentoData>> => {
      if (!documentsListTitle) { return Promise.resolve({}); }
      return getJson(
        context,
        listUrl(context, documentsListTitle, '?$select=Id,FileLeafRef,FileRef,File_x0020_Type,Modified&$filter=FSObjType eq 0&$orderby=Modified desc&$top=6')
      )
        .then((rows: IRow[]): Partial<IBentoData> => ({
          documents: rows.map((row: IRow): IDocument => ({
            key: `d${String(row.Id)}`,
            name: asString(row.FileLeafRef),
            url: encodeURI(asString(row.FileRef)),
            ext: asString(row.File_x0020_Type),
            modified: parseDay(asString(row.Modified))
          })).filter((d: IDocument): boolean => !!d.name)
        }))
        .catch((): Partial<IBentoData> => ({}));
    };

    Promise.all([loadPeople(), loadRecognition(), loadDocuments()])
      .then((parts: Array<Partial<IBentoData>>): void => {
        if (!cancelled) {
          setData({ ...empty, ...parts[0], ...parts[1], ...parts[2] });
        }
      })
      .catch((): void => { if (!cancelled) { setData(empty); } });

    return (): void => { cancelled = true; };
  }, [context, celebrationsListTitle, recognitionListTitle, documentsListTitle, isPreview]);

  if (!data) {
    return <></>;
  }

  const celebrations: IPerson[] = data.birthdays.concat(data.anniversaries)
    .sort((x: IPerson, y: IPerson): number => x.daysAway - y.daysAway || x.name.localeCompare(y.name))
    .slice(0, 5);

  const avatar = (key: string, name: string, photoUrl: string | undefined, cls: string): React.ReactElement => (
    <span className={`${styles.avatar} ${cls}`} aria-hidden="true">
      {photoUrl && !broken[key] ? (
        <img src={photoUrl} alt="" onError={(): void => setBroken((p: Record<string, boolean>) => ({ ...p, [key]: true }))} />
      ) : (
        initialsOf(name)
      )}
    </span>
  );

  const when = (n: number): string => (n === 0 ? 'Today' : n === 1 ? 'Tomorrow' : `In ${n} days`);

  return (
    <section className={styles.bento} id="highlights" aria-label="Around SML Cosmos">
      <div className={styles.head}>
        <h2 className={styles.title}>Around SML Cosmos</h2>
        <span className={styles.hint}>Celebrations, new joiners, recognition and documents</span>
      </div>

      <div className={styles.grid}>
        <article className={`${styles.card} ${styles.cel}`}>
          <h3 className={styles.cardTitle}><Icon iconName="Cake" /> Celebrations</h3>
          {celebrations.length === 0 ? (
            <p className={styles.empty}>No birthdays or work anniversaries in the next {LOOK_AHEAD_DAYS} days.</p>
          ) : (
            <ul className={styles.list}>
              {celebrations.map((c: IPerson): React.ReactElement => (
                <li key={c.key} className={styles.row}>
                  {avatar(c.key, c.name, c.photoUrl, c.kind === 'anniversary' ? styles.green : '')}
                  <div className={styles.text}>
                    <p className={styles.name}>{c.name}</p>
                    <p className={styles.meta}>
                      {c.kind === 'birthday' ? 'Birthday' : `${c.years} ${c.years === 1 ? 'year' : 'years'} with us`}
                      {c.detail ? ` · ${c.detail}` : ''}
                    </p>
                  </div>
                  <span className={`${styles.pill} ${c.daysAway === 0 ? styles.pillOn : ''}`}>{c.daysAway <= 1 ? when(c.daysAway) : shortDate(c.date)}</span>
                  {c.email && (
                    <a className={styles.mail} href={`mailto:${c.email}`} aria-label={`Send ${c.name} a message`}>
                      <Icon iconName="Mail" />
                    </a>
                  )}
                </li>
              ))}
            </ul>
          )}
        </article>

        <article className={`${styles.card} ${styles.join}`}>
          <h3 className={styles.cardTitle}><Icon iconName="AddFriend" /> New joiners</h3>
          {data.joiners.length === 0 ? (
            <p className={styles.empty}>No new joiners in the last {NEW_JOINER_DAYS} days.</p>
          ) : (
            <ul className={styles.list}>
              {data.joiners.slice(0, 4).map((j: IJoiner): React.ReactElement => (
                <li key={j.key} className={styles.row}>
                  {avatar(j.key, j.name, j.photoUrl, styles.green)}
                  <div className={styles.text}>
                    <p className={styles.name}>{j.name}</p>
                    <p className={styles.meta}>{j.detail ? `${j.detail} · ` : ''}Joined {shortDate(j.joined)}</p>
                  </div>
                </li>
              ))}
            </ul>
          )}
        </article>

        <article className={`${styles.card} ${styles.rec}`}>
          <h3 className={styles.cardTitle}><Icon iconName="Ribbon" /> Recognition</h3>
          {data.recognition.length === 0 ? (
            <p className={styles.empty}>No recognitions to show yet.</p>
          ) : (
            <ul className={styles.list}>
              {data.recognition.slice(0, 3).map((r: IRecognition): React.ReactElement => (
                <li key={r.key} className={styles.row}>
                  {avatar(r.key, r.name, r.photoUrl, '')}
                  <div className={styles.text}>
                    <p className={styles.name}>{r.name}</p>
                    {r.reason && <p className={styles.meta}>{r.reason}</p>}
                  </div>
                </li>
              ))}
            </ul>
          )}
        </article>

        <article className={`${styles.card} ${styles.doc}`}>
          <h3 className={styles.cardTitle}><Icon iconName="FolderOpen" /> Latest documents</h3>
          {data.documents.length === 0 ? (
            <p className={styles.empty}>No documents uploaded yet.</p>
          ) : (
            <ul className={styles.list}>
              {data.documents.map((d: IDocument): React.ReactElement => (
                <li key={d.key} className={styles.row}>
                  <span className={styles.docIcon} aria-hidden="true"><Icon iconName={iconForExt(d.ext)} /></span>
                  <div className={styles.text}>
                    <a className={styles.docLink} href={d.url} target="_blank" rel="noopener noreferrer">{d.name}</a>
                    {d.modified && <p className={styles.meta}>Updated {shortDate(d.modified)}</p>}
                  </div>
                </li>
              ))}
            </ul>
          )}
        </article>
      </div>
    </section>
  );
}

export default BentoSection;