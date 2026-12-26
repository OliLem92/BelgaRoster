import test from 'node:test';
import assert from 'node:assert/strict';
import {
  extractEmailsFromHtml,
  isValidPublicContactEmail,
  inferContactRole,
  inferBandTier,
  isAgencyEmail,
  sortBandsWithRockMetalPriority,
  deduplicateBands,
  filterBands,
  buildProductionPitch,
  applyBandTemplate,
  buildContactSubpageCandidates,
  slugifyCourtCircuitName,
  belgianRegionFromPostalOrLocation,
  buildOutlookComposeLinks,
  DEFAULT_BULK_EMAIL_BODY,
} from './emailExtractor';
import * as XLSX from 'xlsx';
import { parseImportedSpreadsheet } from './excelExport';
import type { BandRecord } from '../types/band';

const sampleBands: BandRecord[] = [
  {
    id: '1',
    name: 'Nwadez',
    genre: 'Electro',
    subgenre: 'Electronic / Pop',
    tier: 'Amateur / Émergent',
    city: 'Namur',
    region: 'Wallonie',
    email: 'nwadezmg@gmail.com',
    contactRole: 'Groupe / Direct',
    sourceUrl: 'https://court-circuit.band',
    sourceLabel: 'Court-Circuit',
    status: 'À contacter',
    notes: '',
    verifiedAt: '2026-12-10',
    origin: 'verified_seed',
  },
  {
    id: '2',
    name: 'Dead End Path',
    genre: 'Metal',
    subgenre: 'Thrash / Death Metal',
    tier: 'Amateur / Émergent',
    city: 'Antwerpen',
    region: 'Flandre',
    email: 'deadendpath@hotmail.com',
    contactRole: 'Groupe / Direct',
    sourceUrl: 'https://vi.be',
    sourceLabel: 'VI.BE',
    status: 'Contacté',
    notes: 'Relance prévue',
    verifiedAt: '2026-12-10',
    origin: 'verified_seed',
  },
  {
    id: '3',
    name: 'The Flynts',
    genre: 'Rock',
    subgenre: 'Blues-Rock',
    tier: 'Semi-Pro / Indé',
    city: 'Liège',
    region: 'Wallonie',
    email: 'theflyntsmusic@gmail.com',
    contactRole: 'Groupe / Direct',
    sourceUrl: 'https://court-circuit.band',
    sourceLabel: 'Court-Circuit',
    status: 'À contacter',
    notes: '',
    verifiedAt: '2026-12-10',
    origin: 'verified_seed',
  },
];

test('extractEmailsFromHtml extracts mailto and obfuscated emails while ignoring junk', () => {
  const html = `
    <div>
      <a href="mailto:booking@mymetalband.be">Booking</a>
      <p>Direct: bandcontact [at] gmail [dot] com</p>
      <p>Entity: crescentsky.info&#64;gmail.com</p>
      <div class="font-medium">anthony.destruhaut (a) gmail.com</div>
      <img src="logo@2x.png" />
      <span>noreply@wixpress.com</span>
      <span>info@vi.be</span>
      <span>info@courtcircuit.be</span>
      <span>error@sentry.io</span>
    </div>
  `;
  const emails = extractEmailsFromHtml(html);
  assert.deepEqual(emails, [
    'booking@mymetalband.be',
    'bandcontact@gmail.com',
    'crescentsky.info@gmail.com',
    'anthony.destruhaut@gmail.com',
  ]);
});

test('slugifyCourtCircuitName and belgianRegionFromPostalOrLocation map Belgian bands accurately', () => {
  assert.equal(slugifyCourtCircuitName('Through The Void'), 'through-the-void');
  assert.equal(slugifyCourtCircuitName('Down To Insanity'), 'down-to-insanity');
  assert.equal(slugifyCourtCircuitName('Baïki'), 'baiki');

  assert.equal(belgianRegionFromPostalOrLocation('1000', 'Bruxelles'), 'Bruxelles');
  assert.equal(belgianRegionFromPostalOrLocation('5000', 'Namur'), 'Wallonie');
  assert.equal(belgianRegionFromPostalOrLocation('9000', 'Gent'), 'Flandre');
  assert.equal(belgianRegionFromPostalOrLocation('', 'Liège'), 'Wallonie');
});

test('buildContactSubpageCandidates discovers /contact subpages on artist domains but skips shared platforms', () => {
  const html = `
    <nav>
      <a href="/music/">Music</a>
      <a href="https://crescent-sky.com/contact/">Contact Us</a>
      <a href="https://facebook.com/CrescentSkyBE">Facebook</a>
    </nav>
  `;
  const candidates = buildContactSubpageCandidates('https://crescent-sky.com/', html);
  assert.ok(candidates.includes('https://crescent-sky.com/contact/'));
  assert.ok(candidates.includes('https://crescent-sky.com/contact'));
  assert.equal(candidates.some((u) => u.includes('facebook.com')), false);

  const vibeCandidates = buildContactSubpageCandidates('https://vi.be/platform/crescentsky', html);
  assert.equal(vibeCandidates.length, 0);
});

test('isValidPublicContactEmail filters asset filenames and noreply addresses', () => {
  assert.equal(isValidPublicContactEmail('info@afterall.be'), true);
  assert.equal(isValidPublicContactEmail('noreply@domain.com'), false);
  assert.equal(isValidPublicContactEmail('banner@2x.webp'), false);
});

test('inferContactRole and inferBandTier distinguish amateur direct bands from major agencies', () => {
  assert.equal(inferContactRole('steven@toutpartout.be'), 'Booking');
  assert.equal(isAgencyEmail('steven@toutpartout.be'), true);
  assert.equal(inferBandTier('steven@toutpartout.be'), 'Établi / Agence');
  assert.equal(inferBandTier('deadendpath@hotmail.com', 'VI.BE'), 'Amateur / Émergent');
  assert.equal(inferBandTier('info@traels.band', 'Site officiel'), 'Semi-Pro / Indé');
});

test('sortBandsWithRockMetalPriority places Amateur Metal before Semi-Pro Rock and Electro', () => {
  const sorted = sortBandsWithRockMetalPriority(sampleBands);
  assert.equal(sorted[0].name, 'Dead End Path');
  assert.equal(sorted[1].name, 'Nwadez');
  assert.equal(sorted[2].name, 'The Flynts');
});

test('deduplicateBands avoids duplicate name+email pairs', () => {
  const merged = deduplicateBands(sampleBands, [
    { ...sampleBands[0], id: 'dup', email: 'NWADEZMG@GMAIL.COM' },
    { ...sampleBands[0], id: 'new', name: 'NIXNUT', email: 'nixnutmusic@gmail.com', genre: 'Punk / Hardcore' },
  ]);
  assert.equal(merged.length, 4);
});

test('filterBands filters by rockMetalOnly, tier, and search query', () => {
  const rockMetal = filterBands(sampleBands, { rockMetalOnly: true });
  assert.equal(rockMetal.length, 2);

  const amateurOnly = filterBands(sampleBands, { tier: 'Amateur / Émergent' });
  assert.equal(amateurOnly.length, 2);

  const liege = filterBands(sampleBands, { search: 'liège' });
  assert.equal(liege.length, 1);
  assert.equal(liege[0].name, 'The Flynts');
});

test('buildProductionPitch creates localized outreach template with {{nom_groupe}} and {{band_name}} replaced', () => {
  const pitchFr = buildProductionPitch(sampleBands[1], 'Olivier Lemaître', 'fr');
  assert.equal(pitchFr.subject, 'Dead End Path × mixage, mastering & live : on en parle ?');
  assert.ok(pitchFr.body.startsWith('Hello Dead End Path,'));
  assert.ok(pitchFr.body.includes('Olivier Lemaître'));
  assert.ok(pitchFr.body.includes('audio@olivierlemaitre.be'));

  const pitchEn = buildProductionPitch(sampleBands[1], 'Olivier Lemaître', 'en');
  assert.equal(pitchEn.subject, "Dead End Path x mixing, mastering & live shows : let's talk about it");
  assert.ok(pitchEn.body.startsWith('Hello Dead End Path,'));
  assert.ok(pitchEn.body.includes('https://olivierlemaitre.be/work/'));

  const custom = applyBandTemplate('Bonjour {{nom_groupe}} / {{band_name}} de {{ville}} !', sampleBands[1]);
  assert.equal(custom, 'Bonjour Dead End Path / Dead End Path de Antwerpen !');
});

test('parseImportedSpreadsheet parses exported XLSX and semicolon-delimited CSV files', () => {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet([
    {
      'Nom du groupe': 'Crescent Sky',
      Niveau: 'Amateur / Émergent',
      'Genre principal': 'Metal',
      'Sous-genre': 'Progressive Metalcore',
      Ville: 'Bruxelles',
      Région: 'Bruxelles',
      'Email de contact': 'crescentsky.info@gmail.com',
      'Type de contact': 'Groupe / Direct',
      Statut: 'Contacté',
      'Notes studio': 'Démo envoyée',
    },
    {
      'Nom du groupe': 'Ligne invalide',
      'Email de contact': 'not-an-email',
    },
  ]);
  XLSX.utils.book_append_sheet(wb, ws, 'Groupes Belges');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;

  const parsedXlsx = parseImportedSpreadsheet(buf, 'backup.xlsx');
  assert.equal(parsedXlsx.length, 1);
  assert.equal(parsedXlsx[0].name, 'Crescent Sky');
  assert.equal(parsedXlsx[0].status, 'Contacté');
  assert.equal(parsedXlsx[0].notes, 'Démo envoyée');

  const csvContent =
    '\uFEFF"Nom du groupe";"Email de contact";"Ville";"Statut"\r\n"Through The Void";"anthony.destruhaut@gmail.com";"Bruxelles";"En discussion"\r\n';
  const csvBytes = new TextEncoder().encode(csvContent);
  const parsedCsv = parseImportedSpreadsheet(csvBytes, 'backup.csv');
  assert.equal(parsedCsv.length, 1);
  assert.equal(parsedCsv[0].name, 'Through The Void');
  assert.equal(parsedCsv[0].region, 'Bruxelles');
  assert.equal(parsedCsv[0].status, 'En discussion');
});

test('buildOutlookComposeLinks puts sender in To and deduplicated bands in Bcc', () => {
  const res = buildOutlookComposeLinks({
    to: 'audio@olivierlemaitre.be',
    bccEmails: ['band1@gmail.com', 'BAND1@GMAIL.COM', 'band2@hotmail.com'],
    subject: 'Test Prospection',
    body: DEFAULT_BULK_EMAIL_BODY,
  });
  assert.ok(res.mailtoHref.startsWith('mailto:audio%40olivierlemaitre.be?'));
  assert.ok(res.mailtoHref.includes('bcc=band1%40gmail.com%2Cband2%40hotmail.com'));
  assert.equal(res.bccHeaderValue, 'band1@gmail.com; band2@hotmail.com');
  assert.ok(res.outlookWebHref.includes('outlook.office.com/mail/deeplink/compose'));
  assert.equal(res.mailtoTooLong, true);
});

test('formatEmailTextToHtml converts signature olivierlemaitre.be into clickable https link and escapes HTML', async () => {
  const { formatEmailTextToHtml } = await import('../../server/microsoftAuth.ts');
  const html = formatEmailTextToHtml(
    'Hello <Band>,\n\nÉcrire à audio@olivierlemaitre.be ou voir (https://olivierlemaitre.be/work/).\n\nOlivier Lemaître\nMixage · Mastering · Enregistrement · Live\nolivierlemaitre.be'
  );
  assert.ok(html.includes('&lt;Band&gt;'));
  assert.ok(html.includes('<a href="mailto:audio@olivierlemaitre.be"'));
  assert.ok(html.includes('<a href="https://olivierlemaitre.be/work/"'));
  assert.ok(
    html.includes(
      '<a href="https://olivierlemaitre.be" target="_blank" rel="noopener noreferrer" style="color:#b91c1c;text-decoration:underline;">olivierlemaitre.be</a>'
    )
  );
});

