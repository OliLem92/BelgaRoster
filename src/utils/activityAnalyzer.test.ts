import test from 'node:test';
import assert from 'node:assert/strict';
import {
  classifyActivityStatus,
  extractBandcampReleaseActivity,
  extractBandcampReleasePaths,
  extractCourtCircuitActivity,
  extractWebsiteActivity,
  isGenericDirectoryUrl,
  matchesActivityTimeFilter,
} from './activityAnalyzer.ts';
import { filterBands, sortBandsByRecentActivity } from './emailExtractor.ts';
import type { BandRecord } from '../types/band.ts';

const NOW = new Date('2026-12-19T12:00:00Z');

test('classifyActivityStatus classifies upcoming, recent, dormant, inactive, and unknown bands', () => {
  assert.equal(classifyActivityStatus('2027-02-07', true, NOW), 'actif');
  assert.equal(classifyActivityStatus('2026-11-28', false, NOW), 'actif');
  assert.equal(classifyActivityStatus('2026-04-01', false, NOW), 'recent');
  assert.equal(classifyActivityStatus('2025-06-20', false, NOW), 'dormant');
  assert.equal(classifyActivityStatus('2024-07-21', false, NOW), 'inactif');
  assert.equal(classifyActivityStatus(undefined, false, NOW), 'inconnu');
});

test('extractCourtCircuitActivity detects upcoming events and past gigs without matching global CSS dates', () => {
  const upcomingHtml = `
    <link rel="stylesheet" href="https://court-circuit.band/css/partage.css?v=1794607402"> <!-- (2026-11-09) -->
    <div class="ccl-ev"><span class="ccl-ev-date"><span class="ccl-ev-jsem">dim.</span><span class="ccl-ev-jour">07</span><span class="ccl-ev-mois">.02</span><span class="ccl-ev-heure">17h30</span></span></div>
    <div class="ccl-ev"><span class="ccl-ev-date"><span class="ccl-ev-jsem">sam.</span><span class="ccl-ev-jour">28</span><span class="ccl-ev-mois">.11</span><span class="ccl-ev-heure ccl-ev-annee">2026</span></span></div>
  `;
  const resUpcoming = extractCourtCircuitActivity(upcomingHtml, NOW);
  assert.equal(resUpcoming.hasUpcomingEvent, true);
  assert.equal(resUpcoming.activityStatus, 'actif');
  assert.equal(resUpcoming.lastActivityDate, '2027-02-07');

  const oldHtml = `
    <link rel="stylesheet" href="partage.css?v=179"> <!-- (2026-11-09) -->
    <div class="ccl-ev"><span class="ccl-ev-date"><span class="ccl-ev-jsem">dim.</span><span class="ccl-ev-jour">21</span><span class="ccl-ev-mois">.07</span><span class="ccl-ev-heure ccl-ev-annee">2024</span></span></div>
  `;
  const resOld = extractCourtCircuitActivity(oldHtml, NOW);
  assert.equal(resOld.hasUpcomingEvent, false);
  assert.equal(resOld.lastActivityDate, '2024-07-21');
  assert.equal(resOld.activityStatus, 'inactif');
});

test('extractCourtCircuitActivity falls back to MusicGroup JSON-LD bio date', () => {
  const html = `
    <script type="application/ld+json">{"@type":"MusicGroup","name":"Test","description":"Premier album sorti en février 2024."}</script>
  `;
  const res = extractCourtCircuitActivity(html, NOW);
  assert.equal(res.lastActivityDate, '2024-02-15');
  assert.equal(res.activityStatus, 'inactif');
});

test('extractBandcampReleasePaths and extractBandcampReleaseActivity parse album release dates', () => {
  const musicHtml = `<a href="/album/luchtbegrafenis">Album</a><a href="/track/lament">Track</a>`;
  assert.deepEqual(extractBandcampReleasePaths(musicHtml), ['/album/luchtbegrafenis', '/track/lament']);

  const relHtml = `<script type="application/ld+json">{"datePublished":"26 Feb 2026 00:00:00 GMT"}</script>`;
  const res = extractBandcampReleaseActivity(relHtml, NOW);
  assert.equal(res.lastActivityDate, '2026-02-26');
  assert.equal(res.activityStatus, 'recent');
});

test('extractWebsiteActivity reads meta/JSON-LD dates and ignores asset versions', () => {
  const html = `
    <script src="app.js?ver=5.9.21"></script>
    <script type="application/ld+json">{"dateModified":"2020-03-22T14:46:23+00:00"}</script>
  `;
  const res = extractWebsiteActivity(html, NOW);
  assert.equal(res.lastActivityDate, '2020-03-22');
  assert.equal(res.activityStatus, 'inactif');
});

test('isGenericDirectoryUrl distinguishes directory homepages from band profiles', () => {
  assert.equal(isGenericDirectoryUrl('https://vi.be'), true);
  assert.equal(isGenericDirectoryUrl('https://court-circuit.band/'), true);
  assert.equal(isGenericDirectoryUrl('https://court-circuit.band/through-the-void'), false);
  assert.equal(isGenericDirectoryUrl('https://aufhebung.bandcamp.com'), false);
});

test('matchesActivityTimeFilter, filterBands, and sortBandsByRecentActivity filter accurately by time window', () => {
  const base: Omit<BandRecord, 'id' | 'name' | 'lastActivityDate' | 'activityStatus' | 'hasUpcomingEvent'> = {
    genre: 'Metal',
    subgenre: 'Metalcore',
    tier: 'Amateur / Émergent',
    city: 'Bruxelles',
    region: 'Bruxelles',
    email: 'test@example.com',
    contactRole: 'Groupe / Direct',
    sourceUrl: 'https://court-circuit.band',
    sourceLabel: 'Court-Circuit',
    status: 'À contacter',
    notes: '',
    verifiedAt: '2026-12-10',
    origin: 'verified_seed',
  };

  const bands: BandRecord[] = [
    { ...base, id: '1', name: 'Active', lastActivityDate: '2027-02-07', activityStatus: 'actif', hasUpcomingEvent: true },
    { ...base, id: '2', name: 'Recent', lastActivityDate: '2026-03-10', activityStatus: 'recent', hasUpcomingEvent: false },
    { ...base, id: '3', name: 'Old', lastActivityDate: '2023-05-01', activityStatus: 'inactif', hasUpcomingEvent: false },
    { ...base, id: '4', name: 'Unknown' },
  ];

  assert.equal(matchesActivityTimeFilter(bands[0], '6m', NOW), true);
  assert.equal(matchesActivityTimeFilter(bands[1], '6m', NOW), false);
  assert.deepEqual(filterBands(bands, { activityFilter: '12m', now: NOW }).map((b) => b.name), ['Active', 'Recent']);
  assert.deepEqual(filterBands(bands, { activityFilter: 'inactive', now: NOW }).map((b) => b.name), ['Old']);
  assert.deepEqual(filterBands(bands, { activityFilter: 'unknown', now: NOW }).map((b) => b.name), ['Unknown']);
  assert.deepEqual(sortBandsByRecentActivity(bands).map((b) => b.name), ['Active', 'Recent', 'Old', 'Unknown']);
});
