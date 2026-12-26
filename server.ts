import express from 'express';
import cookieParser from 'cookie-parser';
import crypto from 'node:crypto';
import fs from 'fs';
import path from 'path';
import dotenv from 'dotenv';
import { GoogleGenAI, Type } from '@google/genai';
import { createServer as createViteServer } from 'vite';
import * as XLSX from 'xlsx';
import { VERIFIED_BELGIAN_BANDS } from './src/data/verifiedBelgianBands.ts';
import {
  extractEmailsFromHtml,
  buildContactSubpageCandidates,
  slugifyCourtCircuitName,
  belgianRegionFromPostalOrLocation,
  inferContactRole,
  inferBandTier,
  isAgencyEmail,
  sortBandsWithRockMetalPriority,
  deduplicateBands,
} from './src/utils/emailExtractor.ts';
import type {
  ActivityTimeFilter,
  BandRecord,
  BandTier,
  DiscoveryCandidate,
  GenreCategory,
  RegionBelgium,
} from './src/types/band.ts';
import {
  classifyActivityStatus,
  extractBandcampReleaseActivity,
  extractBandcampReleasePaths,
  extractCourtCircuitActivity,
  extractWebsiteActivity,
  formatIsoDateFr,
  isGenericDirectoryUrl,
  matchesActivityTimeFilter,
  parseFlexibleDateToIso,
  type ActivityAnalysis,
} from './src/utils/activityAnalyzer.ts';
import {
  MICROSOFT_SCOPES,
  SESSION_COOKIE_NAME,
  STATE_COOKIE_NAME,
  consumeOAuthState,
  createOAuthState,
  deleteMicrosoftSession,
  formatEmailTextToHtml,
  getMicrosoftClientConfig,
  getMicrosoftSession,
  getRedirectUri,
  getValidMicrosoftAccessToken,
  isAllowedRequestOrigin,
  renderOAuthCallbackHtml,
  saveMicrosoftSession,
} from './server/microsoftAuth.ts';

dotenv.config();

const PORT = Number(process.env.PORT) || 3000;
const DATA_DIR = path.resolve(process.cwd(), 'data');
const DATA_FILE = path.join(DATA_DIR, 'bands.json');

function ensureDb(): BandRecord[] {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
  if (!fs.existsSync(DATA_FILE)) {
    const initial = sortBandsWithRockMetalPriority(VERIFIED_BELGIAN_BANDS);
    fs.writeFileSync(DATA_FILE, JSON.stringify(initial, null, 2), 'utf-8');
    return initial;
  }
  try {
    const raw = fs.readFileSync(DATA_FILE, 'utf-8');
    const parsed = JSON.parse(raw) as BandRecord[];
    if (Array.isArray(parsed) && parsed.length > 0) {
      // Auto-upgrade legacy seed records lacking tier field to the amateur/semi-pro dataset
      const needsUpgrade = parsed.some((b) => !b.tier);
      if (needsUpgrade) {
        const customEntries = parsed
          .filter((b) => b.origin !== 'verified_seed')
          .map((b) => ({
            ...b,
            tier: b.tier ?? inferBandTier(b.email, b.sourceLabel),
          }));
        const upgraded = sortBandsWithRockMetalPriority(
          deduplicateBands(VERIFIED_BELGIAN_BANDS, customEntries)
        );
        fs.writeFileSync(DATA_FILE, JSON.stringify(upgraded, null, 2), 'utf-8');
        return upgraded;
      }
      const existingIds = new Set(parsed.map((b) => b.id));
      const missingSeeds = VERIFIED_BELGIAN_BANDS.filter((seed) => !existingIds.has(seed.id));
      if (missingSeeds.length > 0) {
        const synced = sortBandsWithRockMetalPriority(deduplicateBands(parsed, missingSeeds));
        fs.writeFileSync(DATA_FILE, JSON.stringify(synced, null, 2), 'utf-8');
        return synced;
      }
      return parsed;
    }
  } catch {
    // Re-seed if corrupted
  }
  const fallback = sortBandsWithRockMetalPriority(VERIFIED_BELGIAN_BANDS);
  fs.writeFileSync(DATA_FILE, JSON.stringify(fallback, null, 2), 'utf-8');
  return fallback;
}

function saveDb(bands: BandRecord[]): void {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
  fs.writeFileSync(DATA_FILE, JSON.stringify(bands, null, 2), 'utf-8');
}

function isSafePublicUrl(rawUrl: string): boolean {
  try {
    const u = new URL(rawUrl);
    if (u.protocol !== 'http:' && u.protocol !== 'https:') return false;
    const host = u.hostname.toLowerCase();
    if (
      host === 'localhost' ||
      host === '127.0.0.1' ||
      host === '0.0.0.0' ||
      host.startsWith('10.') ||
      host.startsWith('192.168.') ||
      host.startsWith('172.16.') ||
      host.endsWith('.local')
    ) {
      return false;
    }
    return true;
  } catch {
    return false;
  }
}

async function fetchPageHtmlAndEmails(url: string): Promise<{ html: string; emails: string[]; ok: boolean }> {
  if (!isSafePublicUrl(url)) return { html: '', emails: [], ok: false };
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 5500);
  try {
    const res = await fetch(url, {
      signal: controller.signal,
      headers: {
        'User-Agent': 'BelgaRosterResearch/1.0 (+https://belgaroster.local)',
        Accept: 'text/html,application/xhtml+xml',
      },
    });
    if (!res.ok) return { html: '', emails: [], ok: false };
    const html = (await res.text()).slice(0, 350000);
    return { html, emails: extractEmailsFromHtml(html), ok: true };
  } catch {
    return { html: '', emails: [], ok: false };
  } finally {
    clearTimeout(timer);
  }
}

async function fetchHtmlEmailsWithSubpages(
  url: string
): Promise<{ emails: string[]; scannedUrls: string[] }> {
  const root = await fetchPageHtmlAndEmails(url);
  const foundEmails = new Set<string>(root.emails);
  const scannedUrls: string[] = root.ok ? [url] : [];

  const subpages = buildContactSubpageCandidates(url, root.html).slice(0, 4);
  const shouldCrawlSubpages = foundEmails.size === 0 || subpages.some((u) => /contact|booking/i.test(u));

  if (shouldCrawlSubpages && subpages.length > 0) {
    const targets = foundEmails.size === 0 ? subpages : subpages.filter((u) => /contact|booking/i.test(u)).slice(0, 2);
    const results = await Promise.allSettled(targets.map((subUrl) => fetchPageHtmlAndEmails(subUrl)));
    results.forEach((result, idx) => {
      if (result.status === 'fulfilled' && result.value.ok) {
        scannedUrls.push(targets[idx]);
        result.value.emails.forEach((em) => foundEmails.add(em));
      }
    });
  }

  return {
    emails: Array.from(foundEmails),
    scannedUrls,
  };
}

async function fetchHtmlQuick(url: string, timeoutMs = 5500): Promise<string> {
  if (!isSafePublicUrl(url)) return '';
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const res = await fetch(url, {
      signal: controller.signal,
      headers: {
        'User-Agent': 'BelgaRosterResearch/1.0 (+https://belgaroster.local)',
        Accept: 'text/html,application/xhtml+xml',
      },
    });
    if (!res.ok) return '';
    return (await res.text()).slice(0, 350000);
  } catch {
    return '';
  } finally {
    clearTimeout(timer);
  }
}

async function fetchBandcampActivity(baseUrl: string): Promise<ActivityAnalysis | null> {
  try {
    const parsed = new URL(baseUrl);
    if (!parsed.hostname.toLowerCase().includes('bandcamp.com')) return null;
    const origin = parsed.origin;
    const musicHtml = await fetchHtmlQuick(`${origin}/music`, 5500);
    const paths = extractBandcampReleasePaths(musicHtml);
    if (paths.length === 0) {
      const homeHtml = await fetchHtmlQuick(origin, 5500);
      const homePaths = extractBandcampReleasePaths(homeHtml);
      if (homePaths.length === 0) return null;
      const relHtml = await fetchHtmlQuick(`${origin}${homePaths[0]}`, 5500);
      if (!relHtml) return null;
      return extractBandcampReleaseActivity(relHtml);
    }
    const relHtml = await fetchHtmlQuick(`${origin}${paths[0]}`, 5500);
    if (!relHtml) return null;
    return extractBandcampReleaseActivity(relHtml);
  } catch {
    return null;
  }
}

async function queryMusicBrainzActivity(bandName: string): Promise<ActivityAnalysis | null> {
  const checkedAt = new Date().toISOString().slice(0, 10);
  const query = `artist:"${bandName.trim()}" AND country:BE`;
  const url = `https://musicbrainz.org/ws/2/artist?query=${encodeURIComponent(query)}&limit=3&fmt=json`;
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 5000);
  try {
    const res = await fetch(url, {
      signal: controller.signal,
      headers: {
        'User-Agent': 'BelgaRoster/1.0 (studio-prospection@belgaroster.local)',
      },
    });
    if (!res.ok) return null;
    const data = (await res.json()) as {
      artists?: Array<{
        id: string;
        name: string;
        'life-span'?: { ended?: boolean; end?: string };
      }>;
    };
    const exact = (data.artists ?? []).find(
      (a) => a.name.trim().toLowerCase() === bandName.trim().toLowerCase()
    );
    if (!exact) return null;
    if (exact['life-span']?.ended) {
      const endIso = exact['life-span'].end ? parseFlexibleDateToIso(exact['life-span'].end) : undefined;
      return {
        lastActivityDate: endIso,
        activityStatus: 'inactif',
        activityNote: endIso
          ? `Groupe séparé (MusicBrainz : fin ${endIso.slice(0, 4)})`
          : 'Groupe indiqué comme séparé (MusicBrainz)',
        activityCheckedAt: checkedAt,
        hasUpcomingEvent: false,
      };
    }
    const rgRes = await fetch(
      `https://musicbrainz.org/ws/2/release-group?artist=${exact.id}&limit=50&fmt=json`,
      {
        headers: { 'User-Agent': 'BelgaRoster/1.0 (studio-prospection@belgaroster.local)' },
      }
    );
    if (!rgRes.ok) return null;
    const rgData = (await rgRes.json()) as {
      'release-groups'?: Array<{ 'first-release-date'?: string }>;
    };
    const dates = (rgData['release-groups'] ?? [])
      .map((rg) => parseFlexibleDateToIso(rg['first-release-date'] || ''))
      .filter((d): d is string => Boolean(d))
      .sort();
    if (dates.length === 0) return null;
    const latest = dates[dates.length - 1];
    const isFuture = new Date(`${latest}T00:00:00Z`).getTime() > Date.now();
    return {
      lastActivityDate: latest,
      activityStatus: classifyActivityStatus(latest, isFuture),
      activityNote: `Dernière sortie MusicBrainz : ${formatIsoDateFr(latest)}`,
      activityCheckedAt: checkedAt,
      hasUpcomingEvent: isFuture,
    };
  } catch {
    return null;
  } finally {
    clearTimeout(timer);
  }
}

async function fetchBandActivityOnline(band: {
  name: string;
  sourceUrl?: string;
}): Promise<ActivityAnalysis> {
  const checkedAt = new Date().toISOString().slice(0, 10);
  const srcUrl = (band.sourceUrl || '').trim();
  const hasSpecificUrl = srcUrl && !isGenericDirectoryUrl(srcUrl) && isSafePublicUrl(srcUrl);

  const candidates: ActivityAnalysis[] = [];

  // 1. Direct Bandcamp source URL
  if (hasSpecificUrl && srcUrl.toLowerCase().includes('bandcamp.com')) {
    const bc = await fetchBandcampActivity(srcUrl);
    if (bc && (bc.lastActivityDate || bc.activityStatus === 'inactif')) {
      return bc;
    }
  }

  // 2. Direct Court-Circuit profile URL
  if (hasSpecificUrl && srcUrl.toLowerCase().includes('court-circuit.band')) {
    const ccHtml = await fetchHtmlQuick(srcUrl, 5500);
    if (ccHtml) {
      const cc = extractCourtCircuitActivity(ccHtml);
      if (cc.lastActivityDate || cc.activityStatus === 'inactif') {
        return cc;
      }
      candidates.push(cc);
    }
  }

  // 3. Derived Court-Circuit profile URL (covers generic VI.BE / Court-Circuit seed entries)
  const slug = slugifyCourtCircuitName(band.name);
  if (slug && !(hasSpecificUrl && srcUrl.toLowerCase().includes('court-circuit.band'))) {
    const derivedUrl = `https://court-circuit.band/${slug}`;
    const ccHtml = await fetchHtmlQuick(derivedUrl, 4500);
    if (ccHtml && ccHtml.includes('MusicGroup')) {
      const cc = extractCourtCircuitActivity(ccHtml);
      if (cc.lastActivityDate || cc.activityStatus === 'inactif') {
        return cc;
      }
      candidates.push(cc);
    }
  }

  // 4. Official website metadata (JSON-LD / meta modified / time / copyright)
  if (
    hasSpecificUrl &&
    !srcUrl.toLowerCase().includes('court-circuit.band') &&
    !srcUrl.toLowerCase().includes('vi.be') &&
    !srcUrl.toLowerCase().includes('bandcamp.com')
  ) {
    let siteHtml = await fetchHtmlQuick(srcUrl, 5000);
    if (siteHtml) {
      const siteAct = extractWebsiteActivity(siteHtml);
      if (siteAct.lastActivityDate) candidates.push(siteAct);
    }
    try {
      const u = new URL(srcUrl);
      if (u.pathname && u.pathname !== '/') {
        const homeHtml = await fetchHtmlQuick(u.origin, 5000);
        if (homeHtml) {
          const homeAct = extractWebsiteActivity(homeHtml);
          if (homeAct.lastActivityDate) candidates.push(homeAct);
        }
      }
    } catch {
      // Ignore invalid origin
    }
  }

  // Pick the most recent concrete candidate found so far
  const withDates = candidates.filter((c) => Boolean(c.lastActivityDate));
  if (withDates.length > 0) {
    const upcoming = withDates.find((c) => c.hasUpcomingEvent);
    if (upcoming) return upcoming;
    withDates.sort((a, b) => (b.lastActivityDate || '').localeCompare(a.lastActivityDate || ''));
    return withDates[0];
  }

  // 5. MusicBrainz fallback (handles VI.BE-only or older bands cleanly)
  const mb = await queryMusicBrainzActivity(band.name);
  if (mb && (mb.lastActivityDate || mb.activityStatus === 'inactif')) {
    return mb;
  }

  return (
    candidates[0] ?? {
      lastActivityDate: undefined,
      activityStatus: 'inconnu',
      activityNote: 'Aucune date d’activité publique détectée',
      activityCheckedAt: checkedAt,
      hasUpcomingEvent: false,
    }
  );
}

function normalizeGenre(raw: string): GenreCategory {
  const g = raw.toLowerCase();
  if (
    g.includes('metal') ||
    g.includes('doom') ||
    g.includes('sludge') ||
    g.includes('thrash') ||
    g.includes('death') ||
    g.includes('black')
  )
    return 'Metal';
  if (g.includes('punk') || g.includes('hardcore') || g.includes('grind')) return 'Punk / Hardcore';
  if (g.includes('rock') || g.includes('stoner') || g.includes('grunge')) return 'Rock';
  if (g.includes('indie') || g.includes('alt') || g.includes('shoegaze')) return 'Indie / Alt';
  if (g.includes('electro') || g.includes('techno') || g.includes('synth') || g.includes('house'))
    return 'Electro';
  if (g.includes('hip') || g.includes('rap') || g.includes('urban')) return 'Hip-Hop';
  if (g.includes('jazz') || g.includes('fusion')) return 'Jazz / Fusion';
  return 'Pop / Chanson';
}

function normalizeRegion(raw: string): RegionBelgium {
  const r = raw.toLowerCase();
  if (r.includes('brux') || r.includes('brussel')) return 'Bruxelles';
  if (
    r.includes('wallon') ||
    r.includes('liège') ||
    r.includes('liege') ||
    r.includes('namur') ||
    r.includes('charleroi') ||
    r.includes('mons') ||
    r.includes('hainaut') ||
    r.includes('ardenne')
  ) {
    return 'Wallonie';
  }
  if (
    r.includes('flandr') ||
    r.includes('vlaand') ||
    r.includes('gent') ||
    r.includes('antwerp') ||
    r.includes('anvers') ||
    r.includes('leuven') ||
    r.includes('brugge') ||
    r.includes('kortrijk') ||
    r.includes('hasselt') ||
    r.includes('mechelen') ||
    r.includes('roeselare') ||
    r.includes('gavere')
  ) {
    return 'Flandre';
  }
  return 'Belgique';
}

async function queryMusicBrainzUrls(
  genreTag: string,
  keyword = ''
): Promise<Array<{ name: string; city: string; url: string; subgenre: string }>> {
  const tagMap: Record<string, string> = {
    Metal: 'metal',
    Rock: 'rock',
    'Punk / Hardcore': 'punk',
    'Indie / Alt': 'indie',
    Electro: 'electronic',
    'Hip-Hop': 'hip hop',
    'Jazz / Fusion': 'jazz',
    'Pop / Chanson': 'pop',
  };
  const tag = tagMap[genreTag] ?? 'rock';
  const cleanKeyword = keyword.trim();
  const queryStr = cleanKeyword
    ? `(artist:"${cleanKeyword}" OR "${cleanKeyword}") AND country:BE`
    : `country:BE AND tag:${tag}`;
  const mbUrl = `https://musicbrainz.org/ws/2/artist?query=${encodeURIComponent(queryStr)}&limit=10${
    cleanKeyword ? '' : '&offset=10'
  }&fmt=json`;

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 5000);
  try {
    const res = await fetch(mbUrl, {
      signal: controller.signal,
      headers: {
        'User-Agent': 'BelgaRoster/1.0 (studio-prospection@belgaroster.local)',
      },
    });
    if (!res.ok) return [];
    const data = (await res.json()) as {
      artists?: Array<{
        id: string;
        name: string;
        'begin-area'?: { name?: string };
        area?: { name?: string };
        tags?: Array<{ name: string }>;
      }>;
    };
    const artists = data.artists ?? [];
    const results: Array<{ name: string; city: string; url: string; subgenre: string }> = [];

    for (const artist of artists.slice(0, 4)) {
      try {
        const detailRes = await fetch(
          `https://musicbrainz.org/ws/2/artist/${artist.id}?inc=url-rels&fmt=json`,
          {
            headers: { 'User-Agent': 'BelgaRoster/1.0 (studio-prospection@belgaroster.local)' },
          }
        );
        if (!detailRes.ok) continue;
        const detail = (await detailRes.json()) as {
          relations?: Array<{ type?: string; url?: { resource?: string } }>;
        };
        const urlRel = detail.relations?.find(
          (r) =>
            r.url?.resource &&
            (r.type === 'bandcamp' ||
              r.url.resource.includes('bandcamp.com') ||
              r.type === 'official homepage')
        );
        if (urlRel?.url?.resource) {
          results.push({
            name: artist.name,
            city: artist['begin-area']?.name || artist.area?.name || 'Belgique',
            url: urlRel.url.resource,
            subgenre: artist.tags?.slice(0, 2).map((t) => t.name).join(' / ') || genreTag,
          });
        }
      } catch {
        // Ignore single artist lookup failure
      }
    }
    return results;
  } catch {
    return [];
  } finally {
    clearTimeout(timer);
  }
}

interface CourtCircuitEntry {
  id: number;
  name: string;
  stylesRaw: string;
  city: string;
  region: RegionBelgium;
  weight: number;
}

let ccIndexCache: { fetchedAt: number; entries: CourtCircuitEntry[] } | null = null;

async function getCourtCircuitIndex(): Promise<CourtCircuitEntry[]> {
  const now = Date.now();
  if (ccIndexCache && now - ccIndexCache.fetchedAt < 15 * 60 * 1000) {
    return ccIndexCache.entries;
  }
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 7000);
  try {
    const res = await fetch('https://court-circuit.band/php/ccband-recherche-index.php', {
      signal: controller.signal,
      headers: {
        'User-Agent': 'BelgaRoster/1.0 (+https://belgaroster.local)',
        Accept: 'application/json',
      },
    });
    if (!res.ok) return ccIndexCache?.entries ?? [];
    const data = (await res.json()) as {
      artistes?: Array<[number, string, string, string, string, string, string, number]>;
    };
    const entries: CourtCircuitEntry[] = (data.artistes ?? [])
      .filter((row) => Array.isArray(row) && typeof row[1] === 'string' && row[1].trim().length > 1)
      .map((row) => {
        const [, rawName, rawStyles, rawCity, rawCommune, rawProvince, rawCp, rawWeight] = row;
        const city = (rawCity || rawCommune || rawProvince || 'Belgique').trim();
        const region = belgianRegionFromPostalOrLocation(rawCp || '', `${city} ${rawProvince || ''}`);
        return {
          id: Number(row[0]) || 0,
          name: rawName.trim(),
          stylesRaw: (rawStyles || '').trim(),
          city,
          region,
          weight: Number(rawWeight) || 0,
        };
      });
    ccIndexCache = { fetchedAt: now, entries };
    return entries;
  } catch {
    return ccIndexCache?.entries ?? [];
  } finally {
    clearTimeout(timer);
  }
}

function matchesGenreFilter(stylesRaw: string, targetGenre: GenreCategory | 'Tous'): boolean {
  if (targetGenre === 'Tous') return true;
  const s = stylesRaw.toLowerCase();
  if (!s) return false;
  switch (targetGenre) {
    case 'Metal':
      return /(metal|doom|sludge|thrash|death|black|grind|metalcore|djent|nu-metal|stoner)/i.test(s);
    case 'Rock':
      return /(rock|stoner|grunge|post-rock|psychedel|garage|blues rock)/i.test(s);
    case 'Punk / Hardcore':
      return /(punk|hardcore|post-punk|crust|screamo|emo|oi!)/i.test(s);
    case 'Indie / Alt':
      return /(indie|indé|alt|shoegaze|dream|folk|wave|cold)/i.test(s);
    case 'Electro':
      return /(electro|techno|house|synth|idm|ambient|dub|bass|dance|trance)/i.test(s);
    case 'Hip-Hop':
      return /(hip|rap|trap|boom bap|urban|slam|drill)/i.test(s);
    case 'Jazz / Fusion':
      return /(jazz|fusion|funk|soul|blues|swing)/i.test(s);
    case 'Pop / Chanson':
      return /(pop|chanson|variété|francophone|acoustic|acoustique)/i.test(s);
    default:
      return true;
  }
}

async function discoverFromCourtCircuit(params: {
  genre: GenreCategory | 'Tous';
  region: RegionBelgium | 'Toutes';
  keyword: string;
  tierFilter: 'amateur_semi_pro' | 'all';
  offset: number;
  batchSize: number;
  existingNames: Set<string>;
  existingEmails: Set<string>;
}): Promise<{
  candidates: DiscoveryCandidate[];
  totalMatches: number;
  totalIndexed: number;
  nextOffset: number;
  hasMore: boolean;
}> {
  const index = await getCourtCircuitIndex();
  const kw = params.keyword.toLowerCase().trim();

  const matching = index.filter((entry) => {
    if (!matchesGenreFilter(entry.stylesRaw, params.genre)) return false;
    if (params.region !== 'Toutes' && entry.region !== params.region) return false;
    if (kw) {
      const hay = `${entry.name} ${entry.stylesRaw} ${entry.city}`.toLowerCase();
      if (!hay.includes(kw)) return false;
    } else if (params.existingNames.has(entry.name.toLowerCase())) {
      return false;
    }
    return true;
  });

  // Sort: if keyword provided, exact/startsWith name matches first; otherwise higher weight (more complete profiles)
  matching.sort((a, b) => {
    if (kw) {
      const aName = a.name.toLowerCase();
      const bName = b.name.toLowerCase();
      const aExact = aName === kw ? 2 : aName.includes(kw) ? 1 : 0;
      const bExact = bName === kw ? 2 : bName.includes(kw) ? 1 : 0;
      if (aExact !== bExact) return bExact - aExact;
    }
    return b.weight - a.weight || a.name.localeCompare(b.name, 'fr');
  });

  const batchSize = Math.min(30, Math.max(10, params.batchSize || 20));
  const batch = matching.slice(params.offset, params.offset + batchSize);
  const fetched = await Promise.allSettled(
    batch.map(async (entry) => {
      const slug = slugifyCourtCircuitName(entry.name);
      if (!slug) return null;
      const profileUrl = `https://court-circuit.band/${slug}`;
      const page = await fetchPageHtmlAndEmails(profileUrl);
      if (!page.ok || page.emails.length === 0) return null;
      const validEmail = page.emails.find(
        (em) => !(params.tierFilter === 'amateur_semi_pro' && isAgencyEmail(em))
      );
      if (!validEmail) return null;
      const resolvedGenre =
        params.genre !== 'Tous' ? params.genre : normalizeGenre(entry.stylesRaw);
      const subgenre =
        entry.stylesRaw
          .split('|')
          .map((s) => s.trim())
          .filter(Boolean)
          .slice(0, 3)
          .join(' / ') || resolvedGenre;

      const activity = extractCourtCircuitActivity(page.html);
      return {
        name: entry.name,
        genre: resolvedGenre,
        subgenre,
        tier: inferBandTier(validEmail, 'court-circuit'),
        city: entry.city,
        region: entry.region,
        email: validEmail,
        contactRole: inferContactRole(validEmail, page.html.slice(0, 4000)),
        sourceUrl: profileUrl,
        sourceLabel: 'Court-Circuit',
        alreadyInDb:
          params.existingEmails.has(validEmail) ||
          params.existingNames.has(entry.name.toLowerCase()),
        lastActivityDate: activity.lastActivityDate,
        activityStatus: activity.activityStatus,
        activityNote: activity.activityNote,
        activityCheckedAt: activity.activityCheckedAt,
        hasUpcomingEvent: activity.hasUpcomingEvent,
      } satisfies DiscoveryCandidate;
    })
  );

  const candidates: DiscoveryCandidate[] = [];
  for (const res of fetched) {
    if (res.status === 'fulfilled' && res.value) {
      candidates.push(res.value);
    }
  }

  const nextOffset = params.offset + batch.length;
  return {
    candidates,
    totalMatches: matching.length,
    totalIndexed: index.length,
    nextOffset,
    hasMore: nextOffset < matching.length,
  };
}

async function startServer() {
  const app = express();
  app.set('trust proxy', 1);
  app.use(express.json({ limit: '2mb' }));
  app.use(cookieParser());

  const BASE_COOKIE_OPTIONS = {
    httpOnly: true,
    secure: true,
    sameSite: 'none' as const,
    path: '/',
  };

  const STATE_COOKIE_BASE = {
    httpOnly: true,
    secure: true,
    sameSite: 'none' as const,
    path: '/auth/callback',
  };

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true });
  });

  app.get('/api/auth/status', (req, res) => {
    const { configured } = getMicrosoftClientConfig();
    const sid = req.cookies?.[SESSION_COOKIE_NAME] as string | undefined;
    const session = getMicrosoftSession(sid);
    res.json({
      configured,
      connected: Boolean(session),
      userEmail: session?.userEmail || '',
      userName: session?.userName || '',
      redirectUri: getRedirectUri('/auth/callback'),
    });
  });

  app.get('/api/auth/url', (_req, res) => {
    const { tenantId, clientId, configured } = getMicrosoftClientConfig();
    if (!configured) {
      res.status(400).json({
        error:
          'MICROSOFT_CLIENT_ID et MICROSOFT_CLIENT_SECRET doivent être configurés dans Settings > Secrets.',
      });
      return;
    }

    const { state, nonce, codeChallenge } = createOAuthState();
    res.cookie(STATE_COOKIE_NAME, nonce, {
      ...STATE_COOKIE_BASE,
      maxAge: 10 * 60 * 1000,
    });

    const params = new URLSearchParams({
      client_id: clientId,
      response_type: 'code',
      redirect_uri: getRedirectUri('/auth/callback'),
      response_mode: 'query',
      scope: MICROSOFT_SCOPES,
      state,
      code_challenge: codeChallenge,
      code_challenge_method: 'S256',
      prompt: 'select_account',
    });

    const authorizeUrl = `https://login.microsoftonline.com/${encodeURIComponent(
      tenantId
    )}/oauth2/v2.0/authorize?${params.toString()}`;
    res.json({ url: authorizeUrl });
  });

  app.get(['/auth/callback', '/auth/callback/'], async (req, res) => {
    const error = typeof req.query['error'] === 'string' ? req.query['error'] : undefined;
    const errorDescription =
      typeof req.query['error_description'] === 'string'
        ? req.query['error_description']
        : undefined;
    const code = typeof req.query['code'] === 'string' ? req.query['code'] : undefined;
    const state = typeof req.query['state'] === 'string' ? req.query['state'] : undefined;
    const stateNonce = req.cookies?.[STATE_COOKIE_NAME] as string | undefined;

    res.clearCookie(STATE_COOKIE_NAME, STATE_COOKIE_BASE);

    const stateCheck = consumeOAuthState(state, stateNonce);
    if (error || !code || !stateCheck.valid || !stateCheck.codeVerifier) {
      let message = errorDescription || error || 'Invalid OAuth state';
      if (!error) {
        if (!code) {
          message =
            "Invalid OAuth state : code d'autorisation manquant dans la réponse Microsoft.";
        } else if (stateCheck.reason === 'missing_cookie') {
          message =
            "Invalid OAuth state : le navigateur n'a pas transmis le cookie de sécurité OAuth (cookies tiers bloqués dans l'aperçu AI Studio — ex. Navigation privée, Edge Prévention du suivi stricte, Safari, Firefox ou Brave — ou URL différente de APP_URL).";
        } else if (stateCheck.reason === 'unknown_or_expired_state') {
          message =
            'Invalid OAuth state : session de connexion expirée (> 10 min) ou serveur redémarré pendant la connexion. Veuillez réessayer.';
        } else if (stateCheck.reason === 'nonce_mismatch') {
          message =
            'Invalid OAuth state : le jeton de session ne correspond pas à cette fenêtre. Veuillez réessayer.';
        }
      }
      console.warn('[M365 OAuth] Callback rejected:', {
        hasError: Boolean(error),
        hasCode: Boolean(code),
        hasState: Boolean(state),
        hasStateCookie: Boolean(stateNonce),
        reason: stateCheck.reason || 'provider_error_or_missing_code',
      });
      res.status(400).type('html').send(renderOAuthCallbackHtml(false, message));
      return;
    }

    const { tenantId, clientId, clientSecret, configured } = getMicrosoftClientConfig();
    if (!configured) {
      res
        .status(500)
        .type('html')
        .send(renderOAuthCallbackHtml(false, 'Microsoft 365 credentials missing on server'));
      return;
    }

    try {
      const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(
        tenantId
      )}/oauth2/v2.0/token`;
      const tokenResp = await fetch(tokenUrl, {
        method: 'POST',
        headers: {
          Accept: 'application/json',
          'Content-Type': 'application/x-www-form-urlencoded',
        },
        body: new URLSearchParams({
          client_id: clientId,
          client_secret: clientSecret,
          grant_type: 'authorization_code',
          code,
          redirect_uri: getRedirectUri('/auth/callback'),
          code_verifier: stateCheck.codeVerifier,
        }),
      });

      const tokenData = (await tokenResp.json()) as {
        access_token?: string;
        refresh_token?: string;
        expires_in?: number;
        error?: string;
        error_description?: string;
      };

      if (!tokenResp.ok || !tokenData.access_token) {
        throw new Error(tokenData.error_description || tokenData.error || 'Token exchange failed');
      }

      let userEmail = '';
      let userName = '';
      try {
        const meResp = await fetch(
          'https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName',
          {
            headers: {
              Authorization: `Bearer ${tokenData.access_token}`,
            },
          }
        );
        if (meResp.ok) {
          const meData = (await meResp.json()) as {
            displayName?: string;
            mail?: string;
            userPrincipalName?: string;
          };
          userEmail = (meData.mail || meData.userPrincipalName || '').trim();
          userName = (meData.displayName || '').trim();
        }
      } catch {
        // Profile fetch is optional
      }

      const sessionId = crypto.randomBytes(32).toString('hex');
      saveMicrosoftSession(sessionId, {
        accessToken: tokenData.access_token,
        refreshToken: tokenData.refresh_token,
        tokenExpiresAt: Date.now() + (Number(tokenData.expires_in) || 3600) * 1000,
        userEmail,
        userName,
      });

      res.cookie(SESSION_COOKIE_NAME, sessionId, {
        ...BASE_COOKIE_OPTIONS,
        maxAge: 7 * 24 * 60 * 60 * 1000,
      });
      res.type('html').send(renderOAuthCallbackHtml(true));
    } catch (err) {
      console.error('Microsoft OAuth callback error:', err);
      res
        .status(500)
        .type('html')
        .send(
          renderOAuthCallbackHtml(
            false,
            err instanceof Error ? err.message : 'Microsoft 365 authentication failed'
          )
        );
    }
  });

  app.post('/api/auth/logout', (req, res) => {
    if (!isAllowedRequestOrigin(req.headers.origin)) {
      res.status(403).json({ error: 'Origine non autorisée.' });
      return;
    }
    const sid = req.cookies?.[SESSION_COOKIE_NAME] as string | undefined;
    deleteMicrosoftSession(sid);
    res.clearCookie(SESSION_COOKIE_NAME, BASE_COOKIE_OPTIONS);
    res.json({ ok: true });
  });

  app.post('/api/m365/send', async (req, res) => {
    if (!isAllowedRequestOrigin(req.headers.origin)) {
      res.status(403).json({ error: 'Origine non autorisée.' });
      return;
    }
    const sid = req.cookies?.[SESSION_COOKIE_NAME] as string | undefined;
    const auth = await getValidMicrosoftAccessToken(sid);
    if (!auth) {
      res.status(401).json({ error: 'Session Microsoft 365 expirée ou non connectée.' });
      return;
    }

    const { to, bccEmails = [], subject, body, bandIds = [] } = req.body as {
      to?: string;
      bccEmails?: string[];
      subject?: string;
      body?: string;
      bandIds?: string[];
    };

    const cleanTo = (to || '').trim();
    const cleanSubject = (subject || '').trim();
    const cleanBody = (body || '').trim();
    const uniqueBcc = Array.from(
      new Set(
        (Array.isArray(bccEmails) ? bccEmails : [])
          .map((e) => (typeof e === 'string' ? e.trim().toLowerCase() : ''))
          .filter((e) => e.includes('@'))
      )
    );

    if (!cleanTo || !cleanTo.includes('@') || !cleanSubject || !cleanBody) {
      res.status(400).json({ error: 'Destinataire, objet et contenu requis.' });
      return;
    }

    try {
      const graphResp = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${auth.accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          message: {
            subject: cleanSubject,
            body: {
              contentType: 'HTML',
              content: formatEmailTextToHtml(cleanBody),
            },
            toRecipients: [{ emailAddress: { address: cleanTo } }],
            ...(uniqueBcc.length > 0
              ? {
                  bccRecipients: uniqueBcc.map((address) => ({
                    emailAddress: { address },
                  })),
                }
              : {}),
          },
          saveToSentItems: true,
        }),
      });

      if (!graphResp.ok) {
        const errPayload = (await graphResp.json().catch(() => ({}))) as {
          error?: { message?: string };
        };
        res.status(400).json({
          error:
            errPayload.error?.message ||
            `Erreur Microsoft Graph (${graphResp.status}) lors de l'envoi.`,
        });
        return;
      }

      const idSet = new Set(Array.isArray(bandIds) ? bandIds : []);
      const existing = ensureDb();
      let updatedCount = 0;
      const updated = existing.map((b) => {
        if (!idSet.has(b.id)) return b;
        if (b.status === 'À contacter' || b.status === 'Relance') {
          updatedCount += 1;
          return { ...b, status: 'Contacté' as const };
        }
        return b;
      });
      if (updatedCount > 0) {
        saveDb(updated);
      }

      res.json({ ok: true, updatedCount, bands: updated });
    } catch (err) {
      console.error('Microsoft Graph sendMail error:', err);
      res.status(500).json({ error: "Impossible d'envoyer l'email via Microsoft Graph." });
    }
  });

  app.post('/api/m365/sync-replies', async (req, res) => {
    if (!isAllowedRequestOrigin(req.headers.origin)) {
      res.status(403).json({ error: 'Origine non autorisée.' });
      return;
    }
    const sid = req.cookies?.[SESSION_COOKIE_NAME] as string | undefined;
    const auth = await getValidMicrosoftAccessToken(sid);
    if (!auth) {
      res.status(401).json({ error: 'Session Microsoft 365 expirée ou non connectée.' });
      return;
    }

    try {
      const [inboxResp, sentResp] = await Promise.all([
        fetch(
          'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?$top=100&$select=id,subject,bodyPreview,receivedDateTime,from,replyTo&$orderby=receivedDateTime desc',
          {
            headers: { Authorization: `Bearer ${auth.accessToken}` },
          }
        ),
        fetch(
          'https://graph.microsoft.com/v1.0/me/mailFolders/sentitems/messages?$top=100&$select=id,subject,sentDateTime,toRecipients,bccRecipients&$orderby=sentDateTime desc',
          {
            headers: { Authorization: `Bearer ${auth.accessToken}` },
          }
        ),
      ]);

      if (!inboxResp.ok) {
        const errPayload = (await inboxResp.json().catch(() => ({}))) as {
          error?: { message?: string };
        };
        res.status(400).json({
          error:
            errPayload.error?.message ||
            `Impossible de lire la boîte de réception (${inboxResp.status}).`,
        });
        return;
      }

      const inboxData = (await inboxResp.json()) as {
        value?: Array<{
          id?: string;
          subject?: string;
          bodyPreview?: string;
          receivedDateTime?: string;
          from?: { emailAddress?: { address?: string } };
          replyTo?: Array<{ emailAddress?: { address?: string } }>;
        }>;
      };

      const sentData = sentResp.ok
        ? ((await sentResp.json()) as {
            value?: Array<{
              sentDateTime?: string;
              toRecipients?: Array<{ emailAddress?: { address?: string } }>;
              bccRecipients?: Array<{ emailAddress?: { address?: string } }>;
            }>;
          })
        : { value: [] };

      const replyByEmail = new Map<
        string,
        { messageId: string; subject: string; snippet: string; date: string; receivedAt: string }
      >();
      for (const msg of inboxData.value ?? []) {
        const addrs = [
          msg.from?.emailAddress?.address,
          ...(msg.replyTo ?? []).map((r) => r.emailAddress?.address),
        ]
          .map((a) => (a || '').trim().toLowerCase())
          .filter(Boolean);
        const receivedAt = msg.receivedDateTime || new Date().toISOString();
        const dateStr = receivedAt.slice(0, 10) || new Date().toISOString().slice(0, 10);
        const subj = (msg.subject || 'Réponse reçue').trim().slice(0, 120);
        const snippet = (msg.bodyPreview || '').replace(/\s+/g, ' ').trim().slice(0, 180);
        const messageId = (msg.id || `${dateStr}:${subj}`).slice(0, 120);
        for (const addr of addrs) {
          if (!replyByEmail.has(addr)) {
            replyByEmail.set(addr, {
              messageId,
              subject: subj,
              snippet,
              date: dateStr,
              receivedAt,
            });
          }
        }
      }

      const sentEmails = new Set<string>();
      for (const msg of sentData.value ?? []) {
        const recipients = [
          ...(msg.toRecipients ?? []),
          ...(msg.bccRecipients ?? []),
        ]
          .map((r) => (r.emailAddress?.address || '').trim().toLowerCase())
          .filter(Boolean);
        recipients.forEach((e) => sentEmails.add(e));
      }

      const existing = ensureDb();
      let sentUpdatedCount = 0;
      let replyUpdatedCount = 0;
      const matchedReplies: Array<{
        id: string;
        name: string;
        email: string;
        messageId: string;
        subject: string;
        snippet: string;
        date: string;
        receivedAt: string;
      }> = [];

      const updated = existing.map((band) => {
        const emailLower = band.email.trim().toLowerCase();
        const reply = replyByEmail.get(emailLower);

        if (
          reply &&
          (band.status === 'À contacter' || band.status === 'Contacté' || band.status === 'Relance')
        ) {
          replyUpdatedCount += 1;
          matchedReplies.push({
            id: band.id,
            name: band.name,
            email: band.email,
            messageId: reply.messageId,
            subject: reply.subject,
            snippet: reply.snippet,
            date: reply.date,
            receivedAt: reply.receivedAt,
          });
          const noteTag = `[Outlook ${reply.date}] Réponse reçue : ${reply.subject}`;
          const nextNotes = band.notes.includes(noteTag)
            ? band.notes
            : band.notes
            ? `${band.notes}\n${noteTag}`
            : noteTag;
          return {
            ...band,
            status: 'Réponse reçue' as const,
            notes: nextNotes,
          };
        }

        if (sentEmails.has(emailLower) && band.status === 'À contacter') {
          sentUpdatedCount += 1;
          return {
            ...band,
            status: 'Contacté' as const,
          };
        }

        return band;
      });

      if (sentUpdatedCount > 0 || replyUpdatedCount > 0) {
        saveDb(updated);
      }

      res.json({
        ok: true,
        sentUpdatedCount,
        replyUpdatedCount,
        matchedReplies,
        bands: updated,
      });
    } catch (err) {
      console.error('Microsoft Graph syncReplies error:', err);
      res.status(500).json({ error: 'Erreur lors de la synchronisation Microsoft 365.' });
    }
  });

  app.get('/api/bands', (_req, res) => {
    const bands = ensureDb();
    res.json({ bands });
  });

  app.post('/api/bands', (req, res) => {
    const incoming = req.body as Partial<BandRecord>;
    if (!incoming.name?.trim() || !incoming.email?.trim()) {
      res.status(400).json({ error: 'Le nom du groupe et l’adresse email sont requis.' });
      return;
    }
    const existing = ensureDb();
    const cleanEmail = incoming.email.trim().toLowerCase();
    const newBand: BandRecord = {
      id: `custom-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      name: incoming.name.trim(),
      genre: incoming.genre ?? 'Rock',
      subgenre: incoming.subgenre?.trim() || incoming.genre || 'Rock',
      tier: (incoming.tier as BandTier) ?? inferBandTier(cleanEmail, incoming.sourceLabel ?? ''),
      city: incoming.city?.trim() || 'Belgique',
      region: incoming.region ?? normalizeRegion(incoming.city ?? ''),
      email: cleanEmail,
      contactRole: incoming.contactRole ?? inferContactRole(cleanEmail),
      sourceUrl: incoming.sourceUrl?.trim() || '',
      sourceLabel: incoming.sourceLabel?.trim() || 'Ajout manuel',
      status: incoming.status ?? 'À contacter',
      notes: incoming.notes?.trim() || '',
      verifiedAt: new Date().toISOString().slice(0, 10),
      origin: incoming.origin ?? 'manual',
    };
    const merged = sortBandsWithRockMetalPriority(deduplicateBands(existing, [newBand]));
    saveDb(merged);
    res.json({ band: newBand, bands: merged });
  });

  app.post('/api/bands/bulk', (req, res) => {
    const { items, mergeUpdates = false } = req.body as {
      items?: Partial<BandRecord>[];
      mergeUpdates?: boolean;
    };
    if (!Array.isArray(items) || items.length === 0) {
      res.status(400).json({ error: 'Aucun groupe à importer.' });
      return;
    }
    const existing = ensureDb();
    const validItems: BandRecord[] = items
      .filter((i) => i.name?.trim() && i.email?.trim())
      .map((i, idx) => {
        const cleanEmail = i.email!.trim().toLowerCase();
        return {
          id: `web-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
          name: i.name!.trim(),
          genre: i.genre ?? 'Rock',
          subgenre: i.subgenre?.trim() || i.genre || 'Rock',
          tier: (i.tier as BandTier) ?? inferBandTier(cleanEmail, i.sourceLabel ?? ''),
          city: i.city?.trim() || 'Belgique',
          region: i.region ?? normalizeRegion(i.city ?? ''),
          email: cleanEmail,
          contactRole: i.contactRole ?? inferContactRole(cleanEmail),
          sourceUrl: i.sourceUrl?.trim() || '',
          sourceLabel: i.sourceLabel?.trim() || 'Analyse Web',
          status: i.status ?? 'À contacter',
          notes: i.notes?.trim() || '',
          verifiedAt: i.verifiedAt?.trim() || new Date().toISOString().slice(0, 10),
          origin: i.origin ?? 'web_discovery',
          ...(i.lastActivityDate ? { lastActivityDate: i.lastActivityDate } : {}),
          ...(i.activityStatus ? { activityStatus: i.activityStatus } : {}),
          ...(i.activityNote ? { activityNote: i.activityNote } : {}),
          ...(i.activityCheckedAt ? { activityCheckedAt: i.activityCheckedAt } : {}),
          ...(typeof i.hasUpcomingEvent === 'boolean' ? { hasUpcomingEvent: i.hasUpcomingEvent } : {}),
        };
      });

    let updatedCount = 0;
    let workingBase = existing;

    if (mergeUpdates) {
      const incomingByKey = new Map<string, { record: BandRecord; hasExplicitTier: boolean }>();
      validItems.forEach((item, idx) => {
        incomingByKey.set(`${item.name.toLowerCase().trim()}::${item.email.toLowerCase().trim()}`, {
          record: item,
          hasExplicitTier: Boolean(items[idx]?.tier),
        });
      });
      workingBase = existing.map((band) => {
        const key = `${band.name.toLowerCase().trim()}::${band.email.toLowerCase().trim()}`;
        const entry = incomingByKey.get(key);
        if (!entry) return band;
        const inc = entry.record;
        const nextTier = entry.hasExplicitTier ? inc.tier : band.tier;
        if (
          inc.status !== band.status ||
          (inc.notes && inc.notes !== band.notes) ||
          nextTier !== band.tier
        ) {
          updatedCount += 1;
          return {
            ...band,
            status: inc.status,
            notes: inc.notes || band.notes,
            tier: nextTier,
          };
        }
        return band;
      });
    }

    const merged = sortBandsWithRockMetalPriority(deduplicateBands(workingBase, validItems));
    saveDb(merged);
    res.json({
      addedCount: merged.length - workingBase.length,
      updatedCount,
      bands: merged,
    });
  });

  app.patch('/api/bands/bulk-status', (req, res) => {
    const { ids, status } = req.body as { ids?: string[]; status?: BandRecord['status'] };
    if (!Array.isArray(ids) || ids.length === 0 || !status) {
      res.status(400).json({ error: 'Liste de groupes et statut requis.' });
      return;
    }
    const idSet = new Set(ids);
    const existing = ensureDb();
    let updatedCount = 0;
    const updated = existing.map((b) => {
      if (!idSet.has(b.id)) return b;
      updatedCount += 1;
      return {
        ...b,
        status,
      };
    });
    saveDb(updated);
    res.json({ updatedCount, bands: updated });
  });

  app.patch('/api/bands/:id', (req, res) => {
    const { id } = req.params;
    const patch = req.body as Partial<BandRecord>;
    const existing = ensureDb();
    let found = false;
    const updated = existing.map((b) => {
      if (b.id !== id) return b;
      found = true;
      return {
        ...b,
        ...patch,
        id: b.id,
      };
    });
    if (!found) {
      res.status(404).json({ error: 'Groupe introuvable.' });
      return;
    }
    saveDb(updated);
    res.json({ bands: updated });
  });

  app.delete('/api/bands/:id', (req, res) => {
    const { id } = req.params;
    const existing = ensureDb();
    const updated = existing.filter((b) => b.id !== id);
    saveDb(updated);
    res.json({ bands: updated });
  });

  app.post('/api/bands/reanalyze-activity', async (req, res) => {
    const { ids, offset = 0, batchSize = 12 } = req.body as {
      ids?: string[];
      offset?: number;
      batchSize?: number;
    };

    const existing = ensureDb();
    const targetList =
      Array.isArray(ids) && ids.length > 0
        ? existing.filter((b) => ids.includes(b.id))
        : existing;

    const safeOffset = Math.max(0, Number(offset) || 0);
    const safeBatchSize = Math.min(20, Math.max(1, Number(batchSize) || 12));
    const slice = targetList.slice(safeOffset, safeOffset + safeBatchSize);

    const resultsById = new Map<string, ActivityAnalysis>();
    const concurrency = 5;
    for (let i = 0; i < slice.length; i += concurrency) {
      const chunk = slice.slice(i, i + concurrency);
      const settled = await Promise.allSettled(
        chunk.map(async (band) => ({
          id: band.id,
          analysis: await fetchBandActivityOnline(band),
        }))
      );
      for (const s of settled) {
        if (s.status === 'fulfilled') {
          resultsById.set(s.value.id, s.value.analysis);
        }
      }
    }

    let analyzedCount = 0;
    const updated = existing.map((band) => {
      const analysis = resultsById.get(band.id);
      if (!analysis) return band;
      analyzedCount += 1;
      return {
        ...band,
        lastActivityDate: analysis.lastActivityDate,
        activityStatus: analysis.activityStatus,
        activityNote: analysis.activityNote,
        activityCheckedAt: analysis.activityCheckedAt,
        hasUpcomingEvent: analysis.hasUpcomingEvent,
      };
    });

    if (analyzedCount > 0) {
      saveDb(updated);
    }

    const nextOffset = safeOffset + slice.length;
    res.json({
      analyzedCount,
      totalTargets: targetList.length,
      offset: safeOffset,
      nextOffset,
      hasMore: nextOffset < targetList.length,
      bands: updated,
    });
  });

  app.post('/api/scrape-url', async (req, res) => {
    const { url } = req.body as { url?: string };
    if (!url || !isSafePublicUrl(url)) {
      res.status(400).json({ error: 'Veuillez fournir une URL publique valide (https://...).' });
      return;
    }
    const { emails, scannedUrls } = await fetchHtmlEmailsWithSubpages(url);
    res.json({ url, emails, scannedUrls });
  });

  app.post('/api/discover', async (req, res) => {
    const {
      genre = 'Metal',
      region = 'Toutes',
      keyword = '',
      tierFilter = 'amateur_semi_pro',
      activityFilter = 'all',
      offset = 0,
      batchSize = 20,
      skipExternal = false,
    } = req.body as {
      genre?: GenreCategory | 'Tous';
      region?: RegionBelgium | 'Toutes';
      keyword?: string;
      tierFilter?: 'amateur_semi_pro' | 'all';
      activityFilter?: ActivityTimeFilter;
      offset?: number;
      batchSize?: number;
      skipExternal?: boolean;
    };

    const safeOffset = Math.max(0, Number(offset) || 0);
    const safeBatchSize = Math.min(30, Math.max(10, Number(batchSize) || 20));
    const existing = ensureDb();
    const existingEmails = new Set(existing.map((b) => b.email.toLowerCase()));
    const existingNames = new Set(existing.map((b) => b.name.toLowerCase()));

    const candidates: DiscoveryCandidate[] = [];
    const seenEmails = new Set<string>();
    const groundingSources: Array<{ title: string; uri: string }> = [];

    // 1. Live Court-Circuit 6,400+ Belgian artists directory + email extraction
    const ccResult = await discoverFromCourtCircuit({
      genre,
      region,
      keyword,
      tierFilter,
      offset: safeOffset,
      batchSize: safeBatchSize,
      existingNames,
      existingEmails,
    });
    for (const c of ccResult.candidates) {
      if (!seenEmails.has(c.email)) {
        seenEmails.add(c.email);
        candidates.push(c);
      }
    }

    const apiKey = process.env.GEMINI_API_KEY;
    if (safeOffset === 0 && !skipExternal && apiKey && apiKey !== 'MY_GEMINI_API_KEY') {
      try {
        const ai = new GoogleGenAI({
          apiKey,
          httpOptions: {
            headers: {
              'User-Agent': 'aistudio-build',
            },
          },
        });

        const genreLabel = genre === 'Tous' ? 'rock, metal, punk, indie, electro' : genre;
        const regionLabel =
          region === 'Toutes' ? 'Belgique (Flandre, Wallonie, Bruxelles)' : `${region}, Belgique`;
        const extra = keyword.trim() ? ` Mot-clé / ville : ${keyword.trim()}.` : '';
        const excludeList = Array.from(existingNames).slice(0, 35).join(', ');

        const tierGuidance =
          tierFilter === 'amateur_semi_pro'
            ? `Cible EXCLUSIVEMENT des groupes AMATEURS, ÉMERGENTS, UNDERGROUND ou SEMI-PRO / INDÉPENDANTS (inscrits sur VI.BE, Court-Circuit, Bandcamp, tremplins locaux, écoles de rock ou scènes locales) qui gèrent leur contact directement (@gmail.com, @hotmail.com, @outlook.com ou email direct du groupe). EXCLUE absolument les groupes très connus/mainstream et les grosses agences de booking (Live Nation, Toutpartout, Charmworks, Nada Booking, FKP Scorpio, PIAS).`
            : `Cible des groupes belges actifs publiant une adresse email de contact ou booking publique.`;

        const prompt = `Recherche sur Internet des groupes ou artistes de musique actifs en ${regionLabel} dans le style ${genreLabel} qui publient une adresse email de contact publique.${extra}

${tierGuidance}

Exclus ces groupes déjà enregistrés : ${excludeList}.

Règles strictes :
- Ne devine JAMAIS et n'invente JAMAIS d'adresse email. Inclus UNIQUEMENT les groupes pour lesquels une vraie adresse email publique apparaît dans les résultats de recherche (y compris sur leurs sous-pages /contact, Bandcamp, VI.BE ou Court-Circuit).
- Donne entre 8 et 15 groupes belges vérifiés avec : nom, sous-genre, ville, région (Flandre, Wallonie ou Bruxelles), adresse email exacte, rôle (Groupe / Direct, Booking, Management ou Label / Collectif), et URL source.`;

        const searchResponse = await ai.models.generateContent({
          model: 'gemini-4-hydrogen',
          contents: prompt,
          config: {
            tools: [{ googleSearch: {} }],
          },
        });

        const chunks = searchResponse.candidates?.[0]?.groundingMetadata?.groundingChunks ?? [];
        for (const chunk of chunks) {
          if (chunk.web?.uri) {
            groundingSources.push({
              title: chunk.web.title || chunk.web.uri,
              uri: chunk.web.uri,
            });
          }
        }

        const rawText = searchResponse.text ?? '';
        if (rawText) {
          const parsedResp = await ai.models.generateContent({
            model: 'gemini-4-hydrogen',
            contents: `Extrais uniquement les groupes et emails mentionnés explicitement dans ce texte de recherche. N'invente aucune donnée absente.\n\n${rawText}`,
            config: {
              responseMimeType: 'application/json',
              responseSchema: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    name: { type: Type.STRING },
                    subgenre: { type: Type.STRING },
                    city: { type: Type.STRING },
                    region: { type: Type.STRING },
                    email: { type: Type.STRING },
                    contactRole: { type: Type.STRING },
                    sourceUrl: { type: Type.STRING },
                  },
                  required: ['name', 'email'],
                },
              },
            },
          });

          const parsedList = JSON.parse((parsedResp.text ?? '[]').trim()) as Array<{
            name: string;
            subgenre?: string;
            city?: string;
            region?: string;
            email: string;
            contactRole?: string;
            sourceUrl?: string;
          }>;

          for (const item of parsedList) {
            const cleanEmail = (item.email || '').trim().toLowerCase();
            if (!cleanEmail.includes('@') || cleanEmail.includes('exemple') || cleanEmail.includes('example')) {
              continue;
            }
            if (tierFilter === 'amateur_semi_pro' && isAgencyEmail(cleanEmail)) {
              continue;
            }
            if (seenEmails.has(cleanEmail)) continue;
            const cleanName = (item.name || '').trim();
            if (!cleanName) continue;
            seenEmails.add(cleanEmail);
            const resolvedGenre = genre !== 'Tous' ? genre : normalizeGenre(item.subgenre ?? '');
            const resolvedRegion =
              region !== 'Toutes' ? region : normalizeRegion(`${item.region ?? ''} ${item.city ?? ''}`);
            const srcUrl = item.sourceUrl?.trim() || groundingSources[0]?.uri || 'https://vi.be';

            candidates.push({
              name: cleanName,
              genre: resolvedGenre,
              subgenre: item.subgenre?.trim() || resolvedGenre,
              tier: inferBandTier(cleanEmail, srcUrl),
              city: item.city?.trim() || resolvedRegion,
              region: resolvedRegion,
              email: cleanEmail,
              contactRole: inferContactRole(cleanEmail, item.contactRole ?? ''),
              sourceUrl: srcUrl,
              sourceLabel: srcUrl.includes('vi.be')
                ? 'VI.BE'
                : srcUrl.includes('court-circuit')
                ? 'Court-Circuit'
                : srcUrl.includes('bandcamp')
                ? 'Bandcamp'
                : 'Recherche Web',
              alreadyInDb: existingEmails.has(cleanEmail) || existingNames.has(cleanName.toLowerCase()),
            });
          }
        }
      } catch (err) {
        console.error('Gemini discovery error:', err);
      }
    }

    // MusicBrainz + live HTML + /contact subpage email extraction enrichment (on initial page)
    if (safeOffset === 0 && !skipExternal) {
      try {
        const mbTargetGenre = genre === 'Tous' ? 'Metal' : genre;
        const mbArtists = await queryMusicBrainzUrls(mbTargetGenre, keyword);
        for (const artist of mbArtists) {
          const { emails: htmlEmails } = await fetchHtmlEmailsWithSubpages(artist.url);
          for (const email of htmlEmails.slice(0, 1)) {
            if (tierFilter === 'amateur_semi_pro' && isAgencyEmail(email)) continue;
            if (seenEmails.has(email)) continue;
            seenEmails.add(email);
            const activity = await fetchBandActivityOnline({ name: artist.name, sourceUrl: artist.url });
            candidates.push({
              name: artist.name,
              genre: mbTargetGenre,
              subgenre: artist.subgenre,
              tier: inferBandTier(email, artist.url),
              city: artist.city,
              region: normalizeRegion(artist.city),
              email,
              contactRole: inferContactRole(email),
              sourceUrl: artist.url,
              sourceLabel: artist.url.includes('bandcamp') ? 'Bandcamp' : 'MusicBrainz + Web',
              alreadyInDb: existingEmails.has(email) || existingNames.has(artist.name.toLowerCase()),
              lastActivityDate: activity.lastActivityDate,
              activityStatus: activity.activityStatus,
              activityNote: activity.activityNote,
              activityCheckedAt: activity.activityCheckedAt,
              hasUpcomingEvent: activity.hasUpcomingEvent,
            });
          }
        }
      } catch (err) {
        console.error('MusicBrainz enrichment error:', err);
      }
    }

    const filteredCandidates =
      activityFilter && activityFilter !== 'all'
        ? candidates.filter((c) => matchesActivityTimeFilter(c, activityFilter))
        : candidates;

    res.json({
      candidates: filteredCandidates,
      groundingSources: groundingSources.slice(0, 8),
      directoryStats: {
        totalMatches: ccResult.totalMatches,
        totalIndexed: ccResult.totalIndexed,
        offset: safeOffset,
        nextOffset: ccResult.nextOffset,
        hasMore: ccResult.hasMore,
      },
      aiEnabled: Boolean(apiKey && apiKey !== 'MY_GEMINI_API_KEY'),
    });
  });

  app.get('/api/export/xlsx', (_req, res) => {
    const bands = ensureDb();
    const rows = bands.map((b) => ({
      'Nom du groupe': b.name,
      Niveau: b.tier,
      'Genre principal': b.genre,
      'Sous-genre': b.subgenre,
      Ville: b.city,
      Région: b.region,
      'Email de contact': b.email,
      'Type de contact': b.contactRole,
      Statut: b.status,
      Source: b.sourceLabel,
      'URL Source': b.sourceUrl,
      'Notes studio': b.notes,
      'Vérifié le': b.verifiedAt,
      'Dernière activité': b.lastActivityDate ?? '',
      "Statut d'activité": b.activityStatus ?? '',
      'Détail activité': b.activityNote ?? '',
      'Activité vérifiée le': b.activityCheckedAt ?? '',
    }));
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, 'Groupes Belges');
    const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
    res.setHeader(
      'Content-Disposition',
      'attachment; filename="groupes_belges_prospection.xlsx"'
    );
    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.send(buf);
  });

  if (process.env.NODE_ENV === 'production') {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  } else {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`BelgaRoster server running on http://localhost:${PORT}`);
  });
}

startServer();
