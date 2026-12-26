import type {
  ActivityTimeFilter,
  BandRecord,
  BandTier,
  ContactRole,
  GenreCategory,
} from '../types/band.ts';
import { matchesActivityTimeFilter } from './activityAnalyzer.ts';

const JUNK_EMAIL_PATTERNS = [
  'noreply',
  'no-reply',
  'donotreply',
  'wixpress.com',
  'sentry.io',
  'example.com',
  'domain.com',
  'email.com',
  'yoursite.com',
  'bandcamp.com',
  'facebook.com',
  'instagram.com',
  'spotify.com',
  'youtube.com',
  'privacy@',
  'abuse@',
  'webmaster@',
  'hostmaster@',
  'postmaster@',
  'gdpr@',
  'dmca@',
  'support@wix',
  'wordpress@',
  'squarespace.com',
  '@vi.be',
  'court-circuit.be',
  'courtcircuit.be',
  'court-circuit.band',
  'musicbrainz.org',
  'belgiumbooms.be',
];

const AGENCY_DOMAINS = [
  'livenation.be',
  'toutpartout.be',
  'nadabooking.be',
  'charmworks.net',
  'fkpscorpio.be',
  'odysseybooking.com',
  'unchainedhq.com',
  'lsagency.be',
  'wastedtalent.be',
];

const JUNK_EXTENSIONS = /\.(png|jpe?g|gif|svg|webp|ico|css|js|woff2?|ttf|eot|mp3|wav)$/i;

export function extractEmailsFromHtml(html: string): string[] {
  if (!html) return [];

  const found = new Set<string>();

  const mailtoRegex = /mailto:([a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,})/gi;
  let match: RegExpExecArray | null;
  while ((match = mailtoRegex.exec(html)) !== null) {
    const email = match[1].toLowerCase().trim();
    if (isValidPublicContactEmail(email)) {
      found.add(email);
    }
  }

  const normalizedText = html
    .replace(/&#64;|&#x40;|&commat;/gi, '@')
    .replace(/&#46;|&#x2e;/gi, '.')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/\s*\[at\]\s*|\s*\(at\)\s*|\s*\(a\)\s*|\s*\[a\]\s*/gi, '@')
    .replace(/\s*\[dot\]\s*|\s*\(dot\)\s*/gi, '.');

  const emailRegex = /\b([a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,12})\b/g;
  while ((match = emailRegex.exec(normalizedText)) !== null) {
    const email = match[1].toLowerCase().trim();
    if (isValidPublicContactEmail(email)) {
      found.add(email);
    }
  }

  return Array.from(found);
}

export function slugifyCourtCircuitName(name: string): string {
  return name
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-|-$/g, '');
}

export function belgianRegionFromPostalOrLocation(
  postalCode = '',
  locationText = ''
): 'Bruxelles' | 'Wallonie' | 'Flandre' | 'Belgique' {
  const cpNum = parseInt(postalCode.trim(), 10);
  if (!Number.isNaN(cpNum) && cpNum >= 1000 && cpNum <= 9999) {
    if (cpNum >= 1000 && cpNum <= 1299) return 'Bruxelles';
    if ((cpNum >= 1300 && cpNum <= 1499) || cpNum >= 4000 && cpNum <= 7999) return 'Wallonie';
    if ((cpNum >= 1500 && cpNum <= 3999) || cpNum >= 8000 && cpNum <= 9999) return 'Flandre';
  }
  const loc = locationText.toLowerCase();
  if (loc.includes('brux') || loc.includes('brussel') || loc.includes('ixelles') || loc.includes('schaerbeek')) {
    return 'Bruxelles';
  }
  if (
    loc.includes('wallon') ||
    loc.includes('liège') ||
    loc.includes('liege') ||
    loc.includes('namur') ||
    loc.includes('charleroi') ||
    loc.includes('hainaut') ||
    loc.includes('mons') ||
    loc.includes('luxembourg') ||
    loc.includes('tournai') ||
    loc.includes('verviers') ||
    loc.includes('ardenne')
  ) {
    return 'Wallonie';
  }
  if (
    loc.includes('flandr') ||
    loc.includes('vlaand') ||
    loc.includes('gent') ||
    loc.includes('antwerp') ||
    loc.includes('anvers') ||
    loc.includes('leuven') ||
    loc.includes('brugge') ||
    loc.includes('hasselt') ||
    loc.includes('kortrijk')
  ) {
    return 'Flandre';
  }
  return 'Belgique';
}

const SHARED_PLATFORM_HOSTS = [
  'vi.be',
  'court-circuit.band',
  'facebook.com',
  'instagram.com',
  'youtube.com',
  'spotify.com',
  'soundcloud.com',
  'linktr.ee',
  'discogs.com',
  'musicbrainz.org',
];

const CONTACT_SUBPAGE_PATHS = ['/contact', '/contact/', '/booking', '/about', '/info', '/epk'];

export function buildContactSubpageCandidates(baseUrl: string, html = ''): string[] {
  let parsed: URL;
  try {
    parsed = new URL(baseUrl);
  } catch {
    return [];
  }

  const host = parsed.hostname.toLowerCase().replace(/^www\./, '');
  const isSharedPlatform = SHARED_PLATFORM_HOSTS.some(
    (p) => host === p || host.endsWith(`.${p}`)
  );

  const normalize = (u: string) => u.replace(/#.*$/, '');
  const baseNormalized = normalize(parsed.toString()).replace(/\/+$/, '');
  const candidates = new Set<string>();

  if (html && !isSharedPlatform) {
    const linkRegex = /<a\b[^>]*href=["']([^"'#]+)["'][^>]*>([\s\S]*?)<\/a>/gi;
    let linkMatch: RegExpExecArray | null;
    while ((linkMatch = linkRegex.exec(html)) !== null) {
      const href = linkMatch[1].trim();
      const text = linkMatch[2].replace(/<[^>]+>/g, ' ').toLowerCase();
      if (!href || href.startsWith('mailto:') || href.startsWith('javascript:') || href.startsWith('tel:')) {
        continue;
      }
      if (!/(contact|booking|about|bio|info|epk|press|band|propos)/i.test(`${href} ${text}`)) {
        continue;
      }
      try {
        const resolved = new URL(href, parsed);
        if (resolved.hostname.toLowerCase() !== parsed.hostname.toLowerCase()) continue;
        if (resolved.protocol !== 'http:' && resolved.protocol !== 'https:') continue;
        const clean = normalize(resolved.toString());
        if (clean.replace(/\/+$/, '') !== baseNormalized) {
          candidates.add(clean);
        }
      } catch {
        // Ignore malformed links
      }
    }
  }

  if (!isSharedPlatform) {
    for (const subPath of CONTACT_SUBPAGE_PATHS) {
      const target = `${parsed.origin}${subPath}`;
      if (target.replace(/\/+$/, '') !== baseNormalized) {
        candidates.add(target);
      }
    }
  }

  return Array.from(candidates).slice(0, 5);
}

export function isValidPublicContactEmail(email: string): boolean {
  if (!email || email.length < 6 || email.length > 120) return false;
  if (!/^[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,12}$/.test(email)) {
    return false;
  }
  if (JUNK_EXTENSIONS.test(email)) return false;

  const lower = email.toLowerCase();
  for (const junk of JUNK_EMAIL_PATTERNS) {
    if (lower.includes(junk)) return false;
  }
  return true;
}

export function isAgencyEmail(email: string): boolean {
  const lower = email.toLowerCase();
  return AGENCY_DOMAINS.some((domain) => lower.endsWith(`@${domain}`) || lower.includes(domain));
}

export function inferContactRole(email: string, contextText = ''): ContactRole {
  const combined = `${email} ${contextText}`.toLowerCase();
  if (
    combined.includes('book') ||
    combined.includes('tour') ||
    combined.includes('agent') ||
    isAgencyEmail(email)
  ) {
    return 'Booking';
  }
  if (combined.includes('manage') || combined.includes('mgmt') || combined.includes('mngmt')) {
    return 'Management';
  }
  if (combined.includes('label') || combined.includes('records') || combined.includes('collectif')) {
    return 'Label / Collectif';
  }
  return 'Groupe / Direct';
}

export function inferBandTier(email: string, contextText = ''): BandTier {
  const lower = email.toLowerCase();
  const ctx = contextText.toLowerCase();
  if (isAgencyEmail(lower) || ctx.includes('live nation') || ctx.includes('toutpartout')) {
    return 'Établi / Agence';
  }
  if (
    lower.endsWith('@gmail.com') ||
    lower.endsWith('@hotmail.com') ||
    lower.endsWith('@hotmail.be') ||
    lower.endsWith('@outlook.com') ||
    lower.endsWith('@live.be') ||
    lower.endsWith('@proton.me') ||
    ctx.includes('vi.be') ||
    ctx.includes('court-circuit')
  ) {
    return 'Amateur / Émergent';
  }
  return 'Semi-Pro / Indé';
}

export function isRockOrMetalGenre(genre: GenreCategory): boolean {
  return genre === 'Metal' || genre === 'Rock' || genre === 'Punk / Hardcore';
}

const GENRE_PRIORITY_ORDER: Record<GenreCategory, number> = {
  Metal: 0,
  Rock: 1,
  'Punk / Hardcore': 2,
  'Indie / Alt': 3,
  Electro: 4,
  'Hip-Hop': 5,
  'Jazz / Fusion': 6,
  'Pop / Chanson': 7,
};

const TIER_PRIORITY_ORDER: Record<BandTier, number> = {
  'Amateur / Émergent': 0,
  'Semi-Pro / Indé': 1,
  'Établi / Agence': 2,
};

export function sortBandsWithRockMetalPriority(bands: BandRecord[]): BandRecord[] {
  return [...bands].sort((a, b) => {
    const tierDiff = (TIER_PRIORITY_ORDER[a.tier] ?? 9) - (TIER_PRIORITY_ORDER[b.tier] ?? 9);
    if (tierDiff !== 0) return tierDiff;
    const prioDiff = (GENRE_PRIORITY_ORDER[a.genre] ?? 99) - (GENRE_PRIORITY_ORDER[b.genre] ?? 99);
    if (prioDiff !== 0) return prioDiff;
    return a.name.localeCompare(b.name, 'fr');
  });
}

export function deduplicateBands(existing: BandRecord[], incoming: BandRecord[]): BandRecord[] {
  const seenKeys = new Set(
    existing.map((b) => `${b.name.toLowerCase().trim()}::${b.email.toLowerCase().trim()}`)
  );
  const result = [...existing];
  for (const band of incoming) {
    const key = `${band.name.toLowerCase().trim()}::${band.email.toLowerCase().trim()}`;
    if (!seenKeys.has(key)) {
      seenKeys.add(key);
      result.push(band);
    }
  }
  return result;
}

export function sortBandsByRecentActivity(bands: BandRecord[]): BandRecord[] {
  return [...bands].sort((a, b) => {
    const aUpcoming = a.hasUpcomingEvent ? 1 : 0;
    const bUpcoming = b.hasUpcomingEvent ? 1 : 0;
    if (aUpcoming !== bUpcoming) return bUpcoming - aUpcoming;

    const aDate = a.lastActivityDate || '';
    const bDate = b.lastActivityDate || '';
    if (aDate && bDate && aDate !== bDate) {
      return bDate.localeCompare(aDate);
    }
    if (aDate && !bDate) return -1;
    if (!aDate && bDate) return 1;

    return a.name.localeCompare(b.name, 'fr');
  });
}

export function filterBands(
  bands: BandRecord[],
  options: {
    search?: string;
    genre?: string;
    region?: string;
    status?: string;
    tier?: string;
    rockMetalOnly?: boolean;
    activityFilter?: ActivityTimeFilter;
    now?: Date;
  }
): BandRecord[] {
  const q = (options.search ?? '').toLowerCase().trim();
  const now = options.now ?? new Date();
  return bands.filter((band) => {
    if (options.rockMetalOnly && !isRockOrMetalGenre(band.genre)) {
      return false;
    }
    if (options.genre && options.genre !== 'Tous' && band.genre !== options.genre) {
      return false;
    }
    if (options.region && options.region !== 'Toutes' && band.region !== options.region) {
      return false;
    }
    if (options.status && options.status !== 'Tous' && band.status !== options.status) {
      return false;
    }
    if (options.tier && options.tier !== 'Tous' && band.tier !== options.tier) {
      return false;
    }
    if (
      options.activityFilter &&
      options.activityFilter !== 'all' &&
      !matchesActivityTimeFilter(band, options.activityFilter, now)
    ) {
      return false;
    }
    if (q) {
      const hay = `${band.name} ${band.subgenre} ${band.tier} ${band.city} ${band.region} ${band.email} ${band.contactRole} ${band.activityNote ?? ''}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

export const DEFAULT_OUTLOOK_EMAIL = 'audio@olivierlemaitre.be';

export const DEFAULT_INDIVIDUAL_EMAIL_SUBJECT =
  '{{nom_groupe}} × mixage, mastering & live : on en parle ?';

export const DEFAULT_INDIVIDUAL_EMAIL_BODY = `Hello {{nom_groupe}},

Je suis tombé sur votre groupe en explorant la scène rock & metal belge et j'ai eu envie de vous écrire.

Moi, c'est Olivier : bassiste et guitariste (je joue dans Crescent Sky, du metalcore progressif) et, le reste du temps, celui qui a le nez dans ses sessions de prod. Depuis une dizaine d'années, je m'occupe du son de groupes aux univers très différents, mais j'ai une affection toute particulière pour le rock et le metal de manière générale.

Ce que je peux faire pour votre groupe :

Mixage & mastering : pour que le morceau que vous entendez dans votre tête sorte tel quel des enceintes.
Enregistrement & édition : je peux également enregistrer une guitare ou une basse s'il vous manque un musicien (limite à une guitare 7 cordes ou basse 5 cordes).
Live : son en façade et retours. Si vous cherchez un remplaçant à la basse ou à la guitare pour un concert, je peux aussi m’adapter et dépanner.

Et pour vous faire une idée concrète : envoyez-moi un extrait, et je vous fais gratuitement un mix test sur une section de votre morceau (si vous avez les pistes séparées) ou un test de mastering sur 30 secondes (si votre mix est prêt). Sans engagement.

Pas de projet ficelé ? Aucun souci non plus : une idée, une question, même juste pour en discuter, ce sera avec plaisir (autour d'une bonne trappiste si cela vous dit).

Pour écouter mon travail : https://olivierlemaitre.be et le portfolio. Vous pouvez répondre à ce mail ou m'écrire à audio@olivierlemaitre.be.

À bientôt !

P.S. Un Quad Cortex dans le groupe ? Mes presets sont en téléchargement gratuit sur le Cortex Cloud.

Olivier Lemaître
Mixage · Mastering · Enregistrement · Live
olivierlemaitre.be`;

export const DEFAULT_INDIVIDUAL_EMAIL_SUBJECT_EN =
  "{{band_name}} x mixing, mastering & live shows : let's talk about it";

export const DEFAULT_INDIVIDUAL_EMAIL_BODY_EN = `Hello {{band_name}},

I came across your band while exploring the Belgian rock & metal scene and felt like reaching out.

I'm Olivier: bassist and guitarist (I play in Crescent Sky, a progressive metalcore band) and, the rest of the time, the guy with his nose buried in production sessions. For about ten years I've been working on the sound of bands from very different worlds, but I have a real soft spot for rock and metal in general.

What I can do for your band:

Mixing & mastering: so the track you hear in your heads comes out of the speakers just like that.
Recording & editing: I can also record a guitar or bass part for you if you're short of a player (limited to a 7-string guitar or a 5-string bass).
Live: front-of-house and monitors. If you're looking for a stand-in bassist or guitarist for a gig, I can adapt and step in too.

And to give you a concrete taste: send me a snippet and I'll do a free, no-strings test mix of one section of your track (if you have the separate tracks) or a 30-second mastering test (if your mix is ready).

No project on the table yet? No problem either: an idea, a question, or just a chat, I'd be glad to (over a good Trappist beer, if you're up for it).

To hear my work: https://olivierlemaitre.be and the portfolio (https://olivierlemaitre.be/work/). Reply to this email or write to audio@olivierlemaitre.be.

Talk soon!

P.S. Got a Quad Cortex in the band? My presets are a free download on Cortex Cloud.

Olivier Lemaître
Mixing · Mastering · Recording · Live
olivierlemaitre.be`;

export function applyBandTemplate(
  template: string,
  band: Pick<BandRecord, 'name' | 'city' | 'genre' | 'subgenre'>
): string {
  return template
    .replace(/\{\{\s*(?:nom_groupe|band_name)\s*\}\}/gi, band.name)
    .replace(/\{\{\s*ville\s*\}\}/gi, band.city)
    .replace(/\{\{\s*genre\s*\}\}/gi, band.genre)
    .replace(/\{\{\s*sous_genre\s*\}\}/gi, band.subgenre);
}

export function buildProductionPitch(
  band: BandRecord,
  senderStudio: string,
  language: 'fr' | 'en' | 'nl',
  customTemplate?: { subject?: string; body?: string }
): { subject: string; body: string } {
  const studioName = senderStudio.trim() || 'Olivier Lemaître';
  if (language === 'en') {
    const subjectTpl = customTemplate?.subject?.trim() || DEFAULT_INDIVIDUAL_EMAIL_SUBJECT_EN;
    const bodyTpl = customTemplate?.body?.trim() || DEFAULT_INDIVIDUAL_EMAIL_BODY_EN;
    return {
      subject: applyBandTemplate(subjectTpl, band),
      body: applyBandTemplate(bodyTpl, band),
    };
  }
  if (language === 'nl') {
    return {
      subject: `Muziekproductie & mixing voor ${band.name}`,
      body: `Hallo team van ${band.name},\n\nIk volg jullie ${band.subgenre.toLowerCase()} project uit ${band.city} en waardeer de sound en energie enorm.\n\nVanuit ${studioName} werk ik regelmatig met Belgische ${band.genre.toLowerCase()}-bands aan opname, mixing en productie. Mocht er binnenkort een nieuwe single, EP of album gepland staan, dan stuur ik graag enkele recente producties door om vrijblijvend kennis te maken.\n\nMet vriendelijke groet,\n${studioName}`,
    };
  }
  const subjectTpl = customTemplate?.subject?.trim() || DEFAULT_INDIVIDUAL_EMAIL_SUBJECT;
  const bodyTpl = customTemplate?.body?.trim() || DEFAULT_INDIVIDUAL_EMAIL_BODY;
  return {
    subject: applyBandTemplate(subjectTpl, band),
    body: applyBandTemplate(bodyTpl, band),
  };
}

export const DEFAULT_BULK_EMAIL_SUBJECT =
  'Mixage, mastering & live : on en parle ?';

export const DEFAULT_BULK_EMAIL_BODY = `Hello,

Je suis tombé sur votre groupe en explorant la scène rock & metal belge et j'ai eu envie de vous écrire.

Moi, c'est Olivier : bassiste et guitariste (je joue dans Crescent Sky, du metalcore progressif) et, le reste du temps, celui qui a le nez dans ses sessions de prod. Depuis une dizaine d'années, je m'occupe du son de groupes aux univers très différents, mais j'ai une affection toute particulière pour le rock et le metal de manière générale.

Ce que je peux faire pour votre groupe :

Mixage & mastering : pour que le morceau que vous entendez dans votre tête sorte tel quel des enceintes.
Enregistrement & édition : je peux également enregistrer une guitare ou une basse s'il vous manque un musicien (limite à une guitare 7 cordes ou basse 5 cordes).
Live : son en façade et retours. Si vous cherchez un remplaçant à la basse ou à la guitare pour un concert, je peux aussi m’adapter et dépanner.

Et pour vous faire une idée concrète : envoyez-moi un extrait, et je vous fais gratuitement un mix test sur une section de votre morceau (si vous avez les pistes séparées) ou un test de mastering sur 30 secondes (si votre mix est prêt). Sans engagement.

Pas de projet ficelé ? Aucun souci non plus : une idée, une question, même juste pour en discuter, ce sera avec plaisir (autour d'une bonne trappiste si cela vous dit).

Pour écouter mon travail : https://olivierlemaitre.be et le portfolio. Vous pouvez répondre à ce mail ou m'écrire à audio@olivierlemaitre.be.

À bientôt !

P.S. Un Quad Cortex dans le groupe ? Mes presets sont en téléchargement gratuit sur le Cortex Cloud.

Olivier Lemaître
Mixage · Mastering · Enregistrement · Live
olivierlemaitre.be`;

export const DEFAULT_BULK_EMAIL_SUBJECT_EN =
  "mixing, mastering & live shows : let's talk about it";

export const DEFAULT_BULK_EMAIL_BODY_EN = `Hello,

I came across your band while exploring the Belgian rock & metal scene and felt like reaching out.

I'm Olivier: bassist and guitarist (I play in Crescent Sky, a progressive metalcore band) and, the rest of the time, the guy with his nose buried in production sessions. For about ten years I've been working on the sound of bands from very different worlds, but I have a real soft spot for rock and metal in general.

What I can do for your band:

Mixing & mastering: so the track you hear in your heads comes out of the speakers just like that.
Recording & editing: I can also record a guitar or bass part for you if you're short of a player (limited to a 7-string guitar or a 5-string bass).
Live: front-of-house and monitors. If you're looking for a stand-in bassist or guitarist for a gig, I can adapt and step in too.

And to give you a concrete taste: send me a snippet and I'll do a free, no-strings test mix of one section of your track (if you have the separate tracks) or a 30-second mastering test (if your mix is ready).

No project on the table yet? No problem either: an idea, a question, or just a chat, I'd be glad to (over a good Trappist beer, if you're up for it).

To hear my work: https://olivierlemaitre.be and the portfolio (https://olivierlemaitre.be/work/). Reply to this email or write to audio@olivierlemaitre.be.

Talk soon!

P.S. Got a Quad Cortex in the band? My presets are a free download on Cortex Cloud.

Olivier Lemaître
Mixing · Mastering · Recording · Live
olivierlemaitre.be`;

export function buildOutlookComposeLinks(params: {
  to: string;
  bccEmails: string[];
  subject: string;
  body: string;
}): {
  mailtoHref: string;
  mailtoCompactHref: string;
  outlookWebHref: string;
  mailtoTooLong: boolean;
  bccHeaderValue: string;
} {
  const uniqueBcc = Array.from(
    new Set(params.bccEmails.map((e) => e.trim().toLowerCase()).filter(Boolean))
  );
  const toAddr = params.to.trim() || DEFAULT_OUTLOOK_EMAIL;
  const bccComma = uniqueBcc.join(',');
  const bccSemicolon = uniqueBcc.join('; ');
  const mailtoBody = params.body.replace(/\r?\n/g, '\r\n');

  const compactParts: string[] = [];
  if (bccComma) compactParts.push(`bcc=${encodeURIComponent(bccComma)}`);
  if (params.subject) compactParts.push(`subject=${encodeURIComponent(params.subject)}`);

  const mailtoCompactHref = `mailto:${encodeURIComponent(toAddr)}?${compactParts.join('&')}`;

  const queryParts = [...compactParts];
  if (mailtoBody) queryParts.push(`body=${encodeURIComponent(mailtoBody)}`);

  const mailtoHref = `mailto:${encodeURIComponent(toAddr)}?${queryParts.join('&')}`;

  const webParams = new URLSearchParams();
  webParams.set('to', toAddr);
  if (bccComma) webParams.set('bcc', bccComma);
  if (params.subject) webParams.set('subject', params.subject);
  if (params.body) webParams.set('body', params.body);
  const outlookWebHref = `https://outlook.office.com/mail/deeplink/compose?${webParams.toString()}`;

  return {
    mailtoHref,
    mailtoCompactHref,
    outlookWebHref,
    mailtoTooLong: mailtoHref.length > 1950,
    bccHeaderValue: bccSemicolon,
  };
}

