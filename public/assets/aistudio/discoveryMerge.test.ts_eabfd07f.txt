import test from 'node:test';
import assert from 'node:assert/strict';
import {
  mergeDiscoveryCandidates,
  markCandidatesAsImported,
  getImportableCandidates,
  computeTargetProfileLimit,
} from './discoveryMerge';
import type { DiscoveryCandidate } from '../types/band';

function makeCandidate(overrides: Partial<DiscoveryCandidate>): DiscoveryCandidate {
  return {
    name: 'Test Band',
    genre: 'Metal',
    subgenre: 'Doom Metal',
    tier: 'Amateur / Émergent',
    city: 'Liège',
    region: 'Wallonie',
    email: 'testband@gmail.com',
    contactRole: 'Groupe / Direct',
    sourceUrl: 'https://court-circuit.band/test-band',
    sourceLabel: 'Court-Circuit',
    alreadyInDb: false,
    ...overrides,
  };
}

test('mergeDiscoveryCandidates accumulates batches without duplicating emails', () => {
  const batch1 = [
    makeCandidate({ name: 'Band A', email: 'a@gmail.com' }),
    makeCandidate({ name: 'Band B', email: 'b@gmail.com', alreadyInDb: true }),
  ];
  const batch2 = [
    makeCandidate({ name: 'Band A Dup', email: 'A@GMAIL.COM' }),
    makeCandidate({ name: 'Band C', email: 'c@gmail.com' }),
  ];

  const { merged, newlyAddedEmails } = mergeDiscoveryCandidates(batch1, batch2);
  assert.equal(merged.length, 3);
  assert.deepEqual(
    merged.map((c) => c.name),
    ['Band A', 'Band B', 'Band C']
  );
  assert.deepEqual(newlyAddedEmails, ['c@gmail.com']);
});

test('markCandidatesAsImported marks all imported emails as alreadyInDb', () => {
  const list = [
    makeCandidate({ name: 'Band A', email: 'a@gmail.com', alreadyInDb: false }),
    makeCandidate({ name: 'Band B', email: 'b@gmail.com', alreadyInDb: false }),
  ];
  const updated = markCandidatesAsImported(list, new Set(['A@GMAIL.COM']));
  assert.equal(updated[0].alreadyInDb, true);
  assert.equal(updated[1].alreadyInDb, false);
  assert.equal(getImportableCandidates(updated).length, 1);
});

test('computeTargetProfileLimit respects depth presets and totalMatches', () => {
  assert.equal(computeTargetProfileLimit('standard', 250), 100);
  assert.equal(computeTargetProfileLimit('standard', 42), 42);
  assert.equal(computeTargetProfileLimit('deep', 450), 200);
  assert.equal(computeTargetProfileLimit('all', 1200), 1000);
  assert.equal(computeTargetProfileLimit('all', 320), 320);
});
