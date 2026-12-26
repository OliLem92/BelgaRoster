import type { DiscoveryCandidate } from '../types/band';

export type GeneralScanDepth = 'standard' | 'deep' | 'all';

export function mergeDiscoveryCandidates(
  current: DiscoveryCandidate[],
  incoming: DiscoveryCandidate[]
): { merged: DiscoveryCandidate[]; newlyAddedEmails: string[] } {
  const seenEmails = new Set(current.map((c) => c.email.toLowerCase()));
  const merged = [...current];
  const newlyAddedEmails: string[] = [];

  for (const candidate of incoming) {
    const emailKey = candidate.email.toLowerCase();
    if (seenEmails.has(emailKey)) continue;
    seenEmails.add(emailKey);
    merged.push(candidate);
    if (!candidate.alreadyInDb) {
      newlyAddedEmails.push(candidate.email);
    }
  }

  return { merged, newlyAddedEmails };
}

export function markCandidatesAsImported(
  candidates: DiscoveryCandidate[],
  importedEmails: Set<string>
): DiscoveryCandidate[] {
  const normalized = new Set(Array.from(importedEmails).map((e) => e.toLowerCase()));
  return candidates.map((c) =>
    normalized.has(c.email.toLowerCase()) ? { ...c, alreadyInDb: true } : c
  );
}

export function getImportableCandidates(
  candidates: DiscoveryCandidate[]
): DiscoveryCandidate[] {
  return candidates.filter((c) => !c.alreadyInDb);
}

export function computeTargetProfileLimit(
  depth: GeneralScanDepth,
  totalMatches: number
): number {
  const cap = depth === 'standard' ? 100 : depth === 'deep' ? 200 : 1000;
  if (totalMatches <= 0) return cap;
  return Math.min(cap, totalMatches);
}
