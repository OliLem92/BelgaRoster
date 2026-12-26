import type { ActivityStatus, ActivityTimeFilter, BandRecord } from '../types/band';

export interface ActivityAnalysis {
  lastActivityDate?: string;
  activityStatus: ActivityStatus;
  activityNote: string;
  activityCheckedAt: string;
  hasUpcomingEvent: boolean;
}

const FRENCH_MONTHS: Record<string, number> = {
  janvier: 1,
  'janv.': 1,
  janv: 1,
  fevrier: 2,
  février: 2,
  'févr.': 2,
  fevr: 2,
  mars: 3,
  avril: 4,
  'avr.': 4,
  mai: 5,
  juin: 6,
  juillet: 7,
  'juil.': 7,
  juil: 7,
  aout: 8,
  août: 8,
  septembre: 9,
  'sept.': 9,
  sept: 9,
  octobre: 10,
  'oct.': 10,
  novembre: 11,
  'nov.': 11,
  decembre: 12,
  décembre: 12,
  'déc.': 12,
  dec: 12,
};

const ENGLISH_MONTHS: Record<string, number> = {
  jan: 1,
  january: 1,
  feb: 2,
  february: 2,
  mar: 3,
  march: 3,
  apr: 4,
  april: 4,
  may: 5,
  jun: 6,
  june: 6,
  jul: 7,
  july: 7,
  aug: 8,
  august: 8,
  sep: 9,
  sept: 9,
  september: 9,
  oct: 10,
  october: 10,
  nov: 11,
  november: 11,
  dec: 12,
  december: 12,
};

function toIsoDate(year: number, month: number, day: number): string | undefined {
  if (year < 1995 || year > 2035) return undefined;
  if (month < 1 || month > 12) return undefined;
  if (day < 1 || day > 31) return undefined;
  const candidate = new Date(Date.UTC(year, month - 1, day));
  if (
    candidate.getUTCFullYear() !== year ||
    candidate.getUTCMonth() !== month - 1 ||
    candidate.getUTCDate() !== day
  ) {
    return undefined;
  }
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

export function parseFlexibleDateToIso(raw: string): string | undefined {
  const s = raw.trim();
  if (!s) return undefined;

  // ISO YYYY-MM-DD (including YYYY-MM-DDTHH:mm:ss...) or YYYY-MM
  const isoFull = /(?:^|\D)(\d{4})-(\d{2})-(\d{2})(?:T|\D|$)/.exec(s);
  if (isoFull) {
    return toIsoDate(Number(isoFull[1]), Number(isoFull[2]), Number(isoFull[3]));
  }
  const isoMonth = /^(\d{4})-(\d{2})$/.exec(s);
  if (isoMonth) {
    return toIsoDate(Number(isoMonth[1]), Number(isoMonth[2]), 1);
  }
  const isoYear = /^(\d{4})$/.exec(s);
  if (isoYear) {
    return toIsoDate(Number(isoYear[1]), 6, 15);
  }

  // Bandcamp/RFC format: "26 Feb 2026 00:00:00 GMT"
  const rfc = /\b(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})\b/.exec(s);
  if (rfc) {
    const mon = ENGLISH_MONTHS[rfc[2].toLowerCase()];
    if (mon) return toIsoDate(Number(rfc[3]), mon, Number(rfc[1]));
  }

  return undefined;
}

export function formatIsoDateFr(isoDate?: string): string {
  if (!isoDate) return '';
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(isoDate);
  if (!m) return isoDate;
  return `${m[3]}/${m[2]}/${m[1]}`;
}

export function classifyActivityStatus(
  lastActivityDate: string | undefined,
  hasUpcomingEvent = false,
  now: Date = new Date()
): ActivityStatus {
  if (hasUpcomingEvent) return 'actif';
  if (!lastActivityDate) return 'inconnu';
  const parsed = new Date(`${lastActivityDate}T00:00:00Z`);
  if (Number.isNaN(parsed.getTime())) return 'inconnu';

  const diffDays = (now.getTime() - parsed.getTime()) / (1000 * 60 * 60 * 24);
  if (diffDays <= 183) return 'actif'; // <= ~6 mois ou futur
  if (diffDays <= 366) return 'recent'; // <= ~12 mois
  if (diffDays <= 731) return 'dormant'; // <= ~24 mois
  return 'inactif'; // > 2 ans
}

export function getActivityStatusLabel(status?: ActivityStatus): string {
  switch (status) {
    case 'actif':
      return 'Actif';
    case 'recent':
      return 'Récent';
    case 'dormant':
      return 'Dormant';
    case 'inactif':
      return 'Inactif';
    default:
      return 'Non analysé';
  }
}

export function matchesActivityTimeFilter(
  band: Pick<BandRecord, 'lastActivityDate' | 'activityStatus' | 'hasUpcomingEvent'>,
  filter: ActivityTimeFilter,
  now: Date = new Date()
): boolean {
  if (!filter || filter === 'all') return true;
  const computedStatus =
    band.activityStatus && band.activityStatus !== 'inconnu'
      ? band.activityStatus
      : classifyActivityStatus(band.lastActivityDate, Boolean(band.hasUpcomingEvent), now);

  if (filter === 'unknown') {
    return computedStatus === 'inconnu' && !band.lastActivityDate && !band.hasUpcomingEvent;
  }

  if (band.hasUpcomingEvent) {
    return filter === '6m' || filter === '12m' || filter === '24m';
  }

  if (!band.lastActivityDate) {
    return false;
  }

  const parsed = new Date(`${band.lastActivityDate}T00:00:00Z`);
  if (Number.isNaN(parsed.getTime())) return false;
  const diffDays = (now.getTime() - parsed.getTime()) / (1000 * 60 * 60 * 24);

  switch (filter) {
    case '6m':
      return diffDays <= 183;
    case '12m':
      return diffDays <= 366;
    case '24m':
      return diffDays <= 731;
    case 'inactive':
      return diffDays > 731;
    default:
      return true;
  }
}

export function isGenericDirectoryUrl(url: string): boolean {
  if (!url) return true;
  try {
    const u = new URL(url);
    const path = u.pathname.replace(/\/+$/, '');
    const host = u.hostname.toLowerCase().replace(/^www\./, '');
    if ((host === 'court-circuit.band' || host === 'vi.be') && (path === '' || path === '/artistes')) {
      return true;
    }
    return false;
  } catch {
    return true;
  }
}

function extractFrenchYearsFromText(text: string, maxYear: number): string[] {
  const dates: string[] = [];
  const coveredYears = new Set<number>();
  const lower = text.toLowerCase();

  // "février 2024", "sept. 2025", etc.
  const monthYearRegex = new RegExp(
    `\\b(${Object.keys(FRENCH_MONTHS).map((k) => k.replace('.', '\\.')).join('|')})\\s+(20[0-2]\\d)\\b`,
    'gi'
  );
  let match: RegExpExecArray | null;
  while ((match = monthYearRegex.exec(lower)) !== null) {
    const mon = FRENCH_MONTHS[match[1].toLowerCase()];
    const year = Number(match[2]);
    if (mon && year <= maxYear) {
      const iso = toIsoDate(year, mon, 15);
      if (iso) {
        dates.push(iso);
        coveredYears.add(year);
      }
    }
  }

  // Context clues: "sorti en 2024", "album 2025", "EP en 2023", "single 2026"
  // Only add synthetic mid-year date for years that don't already have an explicit month match
  const contextYearRegex =
    /(?:sorti|sortie|release|album|ep|single|tournée|tour|concert|nouvel|nouveau)[^.\n]{0,35}\b(20[0-2]\d)\b/gi;
  while ((match = contextYearRegex.exec(lower)) !== null) {
    const year = Number(match[1]);
    if (year <= maxYear && !coveredYears.has(year)) {
      const iso = toIsoDate(year, 6, 15);
      if (iso) dates.push(iso);
    }
  }

  return dates;
}

export function extractCourtCircuitActivity(html: string, now: Date = new Date()): ActivityAnalysis {
  const checkedAt = now.toISOString().slice(0, 10);
  const currentYear = now.getUTCFullYear();
  const nowUtc = Date.UTC(currentYear, now.getUTCMonth(), now.getUTCDate());

  const pastDates: string[] = [];
  const upcomingDates: string[] = [];

  // Parse structured event date badges: <span class="ccl-ev-date">...</span>
  const evDateBlockRegex = /<span[^>]*class="[^"]*ccl-ev-date[^"]*"[^>]*>([\s\S]*?)<\/span>\s*<\/span>/gi;
  const fallbackEventRegex =
    /ccl-ev-jour[^>]*>\s*(\d{1,2})\s*<\/span>\s*<span[^>]*ccl-ev-mois[^>]*>\s*\.?(\d{1,2})\s*<\/span>((?:\s*<span[^>]*>[^<]*<\/span>){1,4})/gi;

  const parseEventChunk = (dayStr: string, monthStr: string, tail: string) => {
    const day = Number(dayStr);
    const month = Number(monthStr);
    const yearMatch = /ccl-ev-annee[^>]*>\s*(20\d{2})\s*(?:<|$)/i.exec(tail);
    if (yearMatch) {
      const iso = toIsoDate(Number(yearMatch[1]), month, day);
      if (iso) {
        const ts = new Date(`${iso}T00:00:00Z`).getTime();
        if (ts >= nowUtc) upcomingDates.push(iso);
        else pastDates.push(iso);
      }
      return;
    }

    // No year badge => Court-Circuit displays hour (e.g. "17h30") for upcoming gigs
    if (/ccl-ev-heure[^>]*>\s*\d{1,2}h\d{0,2}\s*(?:<|$)/i.test(tail)) {
      let inferredYear = currentYear;
      const candidateThisYear = toIsoDate(currentYear, month, day);
      if (candidateThisYear && new Date(`${candidateThisYear}T00:00:00Z`).getTime() < nowUtc - 86400000) {
        inferredYear = currentYear + 1;
      }
      const iso = toIsoDate(inferredYear, month, day);
      if (iso) upcomingDates.push(iso);
    }
  };

  let m: RegExpExecArray | null;
  while ((m = fallbackEventRegex.exec(html)) !== null) {
    parseEventChunk(m[1], m[2], m[3]);
  }

  // Fallback check if ccl-ev-date markup didn't match cleanly
  if (pastDates.length === 0 && upcomingDates.length === 0) {
    while ((m = evDateBlockRegex.exec(html)) !== null) {
      const chunk = m[1];
      const dm = /ccl-ev-jour[^>]*>\s*(\d{1,2})[\s\S]{0,60}?ccl-ev-mois[^>]*>\s*\.?(\d{1,2})/i.exec(chunk);
      if (dm) parseEventChunk(dm[1], dm[2], chunk);
    }
  }

  if (upcomingDates.length > 0) {
    upcomingDates.sort();
    const nextIso = upcomingDates[0];
    return {
      lastActivityDate: nextIso,
      activityStatus: 'actif',
      activityNote: `Concert à venir (${formatIsoDateFr(nextIso)})`,
      activityCheckedAt: checkedAt,
      hasUpcomingEvent: true,
    };
  }

  if (pastDates.length > 0) {
    pastDates.sort();
    const latestIso = pastDates[pastDates.length - 1];
    return {
      lastActivityDate: latestIso,
      activityStatus: classifyActivityStatus(latestIso, false, now),
      activityNote: `Dernier concert Court-Circuit : ${formatIsoDateFr(latestIso)}`,
      activityCheckedAt: checkedAt,
      hasUpcomingEvent: false,
    };
  }

  // Fallback: inspect JSON-LD MusicGroup description (avoid global CSS/JS dates!)
  const ldRegex = /<script[^>]*application\/ld\+json[^>]*>([\s\S]*?)<\/script>/gi;
  while ((m = ldRegex.exec(html)) !== null) {
    const block = m[1];
    if (!block.includes('MusicGroup')) continue;
    try {
      const parsed = JSON.parse(block.trim()) as { description?: string };
      const desc = parsed.description || '';
      const bioDates = extractFrenchYearsFromText(desc, currentYear);
      if (bioDates.length > 0) {
        bioDates.sort();
        const latestBio = bioDates[bioDates.length - 1];
        return {
          lastActivityDate: latestBio,
          activityStatus: classifyActivityStatus(latestBio, false, now),
          activityNote: `Mention bio Court-Circuit (~${latestBio.slice(0, 4)})`,
          activityCheckedAt: checkedAt,
          hasUpcomingEvent: false,
        };
      }
      if (/(?:séparé|séparation|inactif|dissous|disbanded|split up|hiatus)/i.test(desc)) {
        return {
          lastActivityDate: undefined,
          activityStatus: 'inactif',
          activityNote: 'Groupe indiqué comme séparé / en pause',
          activityCheckedAt: checkedAt,
          hasUpcomingEvent: false,
        };
      }
    } catch {
      // Ignore malformed JSON-LD
    }
  }

  return {
    lastActivityDate: undefined,
    activityStatus: 'inconnu',
    activityNote: 'Aucun concert ni date récente sur Court-Circuit',
    activityCheckedAt: checkedAt,
    hasUpcomingEvent: false,
  };
}

export function extractBandcampReleasePaths(html: string): string[] {
  const matches = html.match(/\/(?:album|track)\/[a-z0-9\-_]+/gi) ?? [];
  return Array.from(new Set(matches)).slice(0, 4);
}

export function extractBandcampReleaseActivity(
  releaseHtml: string,
  now: Date = new Date()
): ActivityAnalysis {
  const checkedAt = now.toISOString().slice(0, 10);
  const candidates: string[] = [];

  const ldRegex = /<script[^>]*application\/ld\+json[^>]*>([\s\S]*?)<\/script>/gi;
  let m: RegExpExecArray | null;
  while ((m = ldRegex.exec(releaseHtml)) !== null) {
    try {
      const parsed = JSON.parse(m[1].trim()) as {
        datePublished?: string;
        dateModified?: string;
      };
      if (parsed.datePublished) {
        const iso = parseFlexibleDateToIso(parsed.datePublished);
        if (iso) candidates.push(iso);
      }
    } catch {
      // Ignore malformed JSON-LD
    }
  }

  const pubMatch = /"publish_date"\s*:\s*"([^"]+)"/i.exec(releaseHtml);
  if (pubMatch) {
    const iso = parseFlexibleDateToIso(pubMatch[1]);
    if (iso) candidates.push(iso);
  }

  const relMatch = /"release_date"\s*:\s*"([^"]+)"/i.exec(releaseHtml);
  if (relMatch) {
    const iso = parseFlexibleDateToIso(relMatch[1]);
    if (iso) candidates.push(iso);
  }

  if (candidates.length === 0) {
    return {
      lastActivityDate: undefined,
      activityStatus: 'inconnu',
      activityNote: 'Date de sortie Bandcamp introuvable',
      activityCheckedAt: checkedAt,
      hasUpcomingEvent: false,
    };
  }

  candidates.sort();
  const latestIso = candidates[candidates.length - 1];
  const isFuture = new Date(`${latestIso}T00:00:00Z`).getTime() > now.getTime();
  return {
    lastActivityDate: latestIso,
    activityStatus: classifyActivityStatus(latestIso, isFuture, now),
    activityNote: `${isFuture ? 'Sortie Bandcamp prévue' : 'Sortie Bandcamp'} : ${formatIsoDateFr(latestIso)}`,
    activityCheckedAt: checkedAt,
    hasUpcomingEvent: isFuture,
  };
}

export function extractWebsiteActivity(html: string, now: Date = new Date()): ActivityAnalysis {
  const checkedAt = now.toISOString().slice(0, 10);
  const currentYear = now.getUTCFullYear();
  const nowUtc = Date.UTC(currentYear, now.getUTCMonth(), now.getUTCDate());
  const candidates: string[] = [];

  // 1. Meta modified / published tags
  const metaRegex =
    /<meta[^>]+(?:property|name)=["'](?:article:modified_time|og:updated_time|article:published_time|last-modified)["'][^>]+content=["']([^"']+)["']/gi;
  let m: RegExpExecArray | null;
  while ((m = metaRegex.exec(html)) !== null) {
    const iso = parseFlexibleDateToIso(m[1]);
    if (iso) candidates.push(iso);
  }

  // 2. JSON-LD dateModified / datePublished
  const ldRegex = /<script[^>]*application\/ld\+json[^>]*>([\s\S]*?)<\/script>/gi;
  while ((m = ldRegex.exec(html)) !== null) {
    const block = m[1];
    const dateMatches = block.matchAll(/"(?:dateModified|datePublished|startDate)"\s*:\s*"([^"]+)"/gi);
    for (const dm of dateMatches) {
      const iso = parseFlexibleDateToIso(dm[1]);
      if (iso) candidates.push(iso);
    }
  }

  // 3. Semantic <time datetime="...">
  const timeRegex = /<time[^>]+datetime=["']([^"']+)["']/gi;
  while ((m = timeRegex.exec(html)) !== null) {
    const iso = parseFlexibleDateToIso(m[1]);
    if (iso) candidates.push(iso);
  }

  const valid = candidates.filter((iso) => {
    const ts = new Date(`${iso}T00:00:00Z`).getTime();
    return !Number.isNaN(ts) && ts <= nowUtc + 365 * 86400000;
  });

  if (valid.length > 0) {
    valid.sort();
    const latestIso = valid[valid.length - 1];
    const isFuture = new Date(`${latestIso}T00:00:00Z`).getTime() > nowUtc;
    return {
      lastActivityDate: latestIso,
      activityStatus: classifyActivityStatus(latestIso, isFuture, now),
      activityNote: `${isFuture ? 'Événement site web' : 'Mise à jour site web'} : ${formatIsoDateFr(latestIso)}`,
      activityCheckedAt: checkedAt,
      hasUpcomingEvent: isFuture,
    };
  }

  // 4. Copyright year fallback (only when footer explicitly has © 20XX)
  const stripped = html.replace(/<script[\s\S]*?<\/script>/gi, ' ').replace(/<style[\s\S]*?<\/style>/gi, ' ');
  const copyRegex = /(?:©|&copy;|copyright)[^<\n]{0,30}\b(20[0-2]\d)\b/gi;
  const copyYears: number[] = [];
  while ((m = copyRegex.exec(stripped)) !== null) {
    const y = Number(m[1]);
    if (y >= 2005 && y <= currentYear) copyYears.push(y);
  }
  if (copyYears.length > 0) {
    const latestYear = Math.max(...copyYears);
    const iso = toIsoDate(latestYear, 6, 15)!;
    return {
      lastActivityDate: iso,
      activityStatus: classifyActivityStatus(iso, false, now),
      activityNote: `Copyright site web : ${latestYear}`,
      activityCheckedAt: checkedAt,
      hasUpcomingEvent: false,
    };
  }

  return {
    lastActivityDate: undefined,
    activityStatus: 'inconnu',
    activityNote: 'Aucune date fiable détectée sur le site',
    activityCheckedAt: checkedAt,
    hasUpcomingEvent: false,
  };
}
