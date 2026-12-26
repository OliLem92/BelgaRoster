import React, { useMemo, useRef, useState } from 'react';
import { Globe, Loader2, Plus, Check, ExternalLink, Search, Square, Layers } from 'lucide-react';
import type {
  ActivityStatus,
  ActivityTimeFilter,
  BandRecord,
  DiscoveryCandidate,
  GenreCategory,
  RegionBelgium,
} from '../types/band';
import { formatIsoDateFr, getActivityStatusLabel } from '../utils/activityAnalyzer';
import {
  computeTargetProfileLimit,
  getImportableCandidates,
  markCandidatesAsImported,
  mergeDiscoveryCandidates,
  type GeneralScanDepth,
} from '../utils/discoveryMerge';

const DISCOVERY_ACTIVITY_COLOR: Record<ActivityStatus, string> = {
  actif: 'text-emerald-700',
  recent: 'text-blue-700',
  dormant: 'text-amber-700',
  inactif: 'text-red-700',
  inconnu: 'text-slate-400',
};

interface WebDiscoveryPanelProps {
  onImportCandidates: (items: Partial<BandRecord>[]) => Promise<number>;
  onSwitchToDb: () => void;
  onQuickAdd?: (email: string, sourceUrl: string) => void;
}

const GENRES: Array<GenreCategory | 'Tous'> = [
  'Metal',
  'Rock',
  'Punk / Hardcore',
  'Indie / Alt',
  'Electro',
  'Hip-Hop',
  'Jazz / Fusion',
  'Pop / Chanson',
  'Tous',
];

const REGIONS: Array<RegionBelgium | 'Toutes'> = ['Toutes', 'Wallonie', 'Flandre', 'Bruxelles'];

interface DirectoryStats {
  totalMatches: number;
  totalIndexed: number;
  offset: number;
  nextOffset: number;
  hasMore: boolean;
}

interface ScanProgress {
  scannedProfiles: number;
  targetProfiles: number;
  batchNumber: number;
  isGeneral: boolean;
}

export const WebDiscoveryPanel: React.FC<WebDiscoveryPanelProps> = ({
  onImportCandidates,
  onSwitchToDb,
  onQuickAdd,
}) => {
  const [genre, setGenre] = useState<GenreCategory | 'Tous'>('Metal');
  const [region, setRegion] = useState<RegionBelgium | 'Toutes'>('Toutes');
  const [tierFilter, setTierFilter] = useState<'amateur_semi_pro' | 'all'>('amateur_semi_pro');
  const [activityFilter, setActivityFilter] = useState<ActivityTimeFilter>('all');
  const [keyword, setKeyword] = useState('');
  const [scanDepth, setScanDepth] = useState<GeneralScanDepth>('deep');
  const [autoImport, setAutoImport] = useState(false);
  const [loading, setLoading] = useState(false);
  const [importingAll, setImportingAll] = useState(false);
  const [scanProgress, setScanProgress] = useState<ScanProgress | null>(null);
  const [error, setError] = useState('');
  const [candidates, setCandidates] = useState<DiscoveryCandidate[]>([]);
  const [selectedEmails, setSelectedEmails] = useState<Set<string>>(new Set());
  const [sources, setSources] = useState<Array<{ title: string; uri: string }>>([]);
  const [directoryStats, setDirectoryStats] = useState<DirectoryStats | null>(null);
  const [hasSearched, setHasSearched] = useState(false);
  const [importMessage, setImportMessage] = useState('');
  const abortRef = useRef<AbortController | null>(null);
  const candidatesRef = useRef<DiscoveryCandidate[]>([]);
  const importedEmailsRef = useRef<Set<string>>(new Set());

  // Single URL extractor state
  const [singleUrl, setSingleUrl] = useState('');
  const [singleLoading, setSingleLoading] = useState(false);
  const [singleEmails, setSingleEmails] = useState<string[]>([]);
  const [singleScannedUrls, setSingleScannedUrls] = useState<string[]>([]);
  const [singleError, setSingleError] = useState('');

  const importableCandidates = useMemo(
    () => getImportableCandidates(candidates),
    [candidates]
  );

  const allImportableSelected =
    importableCandidates.length > 0 &&
    importableCandidates.every((c) => selectedEmails.has(c.email));

  const syncCandidates = (next: DiscoveryCandidate[]) => {
    const marked = markCandidatesAsImported(next, importedEmailsRef.current);
    candidatesRef.current = marked;
    setCandidates(marked);
  };

  const fetchBatch = async (
    offset: number,
    batchSize: number,
    skipExternal: boolean,
    signal?: AbortSignal
  ) => {
    const res = await fetch('/api/discover', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      signal,
      body: JSON.stringify({
        genre,
        region,
        keyword,
        tierFilter,
        activityFilter,
        offset,
        batchSize,
        skipExternal,
      }),
    });
    const data = (await res.json()) as {
      candidates?: DiscoveryCandidate[];
      groundingSources?: Array<{ title: string; uri: string }>;
      directoryStats?: DirectoryStats;
      error?: string;
    };
    if (!res.ok) {
      throw new Error(data.error || 'Erreur lors de la recherche Internet.');
    }
    return data;
  };

  const runSingleBatch = async (offset = 0, append = false) => {
    abortRef.current?.abort();
    const controller = new AbortController();
    abortRef.current = controller;

    setLoading(true);
    setError('');
    setImportMessage('');
    setScanProgress({
      scannedProfiles: offset,
      targetProfiles: offset + 20,
      batchNumber: 1,
      isGeneral: false,
    });

    try {
      const data = await fetchBatch(offset, 20, offset > 0, controller.signal);
      const incoming = data.candidates ?? [];
      setHasSearched(true);
      setDirectoryStats(data.directoryStats ?? null);

      if (append) {
        const { merged, newlyAddedEmails } = mergeDiscoveryCandidates(
          candidatesRef.current,
          incoming
        );
        syncCandidates(merged);
        if (newlyAddedEmails.length > 0) {
          setSelectedEmails((sel) => {
            const next = new Set(sel);
            newlyAddedEmails.forEach((em) => {
              if (!importedEmailsRef.current.has(em.toLowerCase())) next.add(em);
            });
            return next;
          });
        }
      } else {
        importedEmailsRef.current = new Set();
        syncCandidates(incoming);
        setSources(data.groundingSources ?? []);
        setSelectedEmails(new Set(incoming.filter((c) => !c.alreadyInDb).map((c) => c.email)));
      }
    } catch (err) {
      if ((err as Error).name !== 'AbortError') {
        setError(
          err instanceof Error && err.message
            ? err.message
            : 'Impossible de joindre le moteur de recherche serveur.'
        );
      }
    } finally {
      setLoading(false);
      setScanProgress(null);
      abortRef.current = null;
    }
  };

  const runGeneralScan = async () => {
    abortRef.current?.abort();
    const controller = new AbortController();
    abortRef.current = controller;

    setLoading(true);
    setError('');
    setImportMessage('');
    importedEmailsRef.current = new Set();
    syncCandidates([]);
    setSources([]);
    setSelectedEmails(new Set());
    setHasSearched(false);

    const batchSize = 28;
    let currentOffset = 0;
    let batchNumber = 0;
    let keepGoing = true;
    let accumulated: DiscoveryCandidate[] = [];

    try {
      while (keepGoing && !controller.signal.aborted) {
        batchNumber += 1;
        const estimatedTarget = computeTargetProfileLimit(scanDepth, 0);
        setScanProgress((prev) => ({
          scannedProfiles: currentOffset,
          targetProfiles: prev?.targetProfiles || estimatedTarget,
          batchNumber,
          isGeneral: true,
        }));

        const data = await fetchBatch(
          currentOffset,
          batchSize,
          batchNumber > 1,
          controller.signal
        );

        const incoming = data.candidates ?? [];
        const stats = data.directoryStats ?? null;
        setHasSearched(true);
        if (stats) setDirectoryStats(stats);
        if (batchNumber === 1 && data.groundingSources) {
          setSources(data.groundingSources);
        }

        const { merged, newlyAddedEmails } = mergeDiscoveryCandidates(accumulated, incoming);
        accumulated = merged;
        syncCandidates(accumulated);

        if (newlyAddedEmails.length > 0) {
          setSelectedEmails((prev) => {
            const next = new Set(prev);
            newlyAddedEmails.forEach((em) => {
              if (!importedEmailsRef.current.has(em.toLowerCase())) next.add(em);
            });
            return next;
          });
        }

        const totalMatches = stats?.totalMatches ?? 0;
        const targetProfiles = computeTargetProfileLimit(scanDepth, totalMatches);
        const nextOffset = stats?.nextOffset ?? currentOffset + batchSize;

        setScanProgress({
          scannedProfiles: Math.min(nextOffset, targetProfiles),
          targetProfiles,
          batchNumber,
          isGeneral: true,
        });

        if (!stats?.hasMore || nextOffset >= targetProfiles) {
          keepGoing = false;
        } else {
          currentOffset = nextOffset;
        }
      }
    } catch (err) {
      if ((err as Error).name !== 'AbortError') {
        setError(
          err instanceof Error && err.message
            ? err.message
            : 'Erreur pendant l’analyse générale.'
        );
      }
    } finally {
      if (autoImport) {
        const toAutoImport = getImportableCandidates(accumulated);
        if (toAutoImport.length > 0) {
          try {
            const added = await onImportCandidates(toAutoImport);
            toAutoImport.forEach((c) => importedEmailsRef.current.add(c.email.toLowerCase()));
            syncCandidates(accumulated);
            setSelectedEmails(new Set());
            setImportMessage(
              `${added} nouveau(x) groupe(s) ajouté(s) automatiquement à votre base de données.`
            );
          } catch {
            setError('Analyse terminée, mais impossible d’ajouter automatiquement les groupes.');
          }
        }
      }
      setLoading(false);
      setScanProgress(null);
      abortRef.current = null;
    }
  };

  const handleStopScan = () => {
    abortRef.current?.abort();
  };

  const handleDiscover = async (e: React.FormEvent) => {
    e.preventDefault();
    await runGeneralScan();
  };

  const toggleSelect = (email: string) => {
    setSelectedEmails((prev) => {
      const next = new Set(prev);
      if (next.has(email)) next.delete(email);
      else next.add(email);
      return next;
    });
  };

  const toggleSelectAll = () => {
    if (allImportableSelected) {
      setSelectedEmails(new Set());
    } else {
      setSelectedEmails(new Set(importableCandidates.map((c) => c.email)));
    }
  };

  const importCandidateList = async (chosen: DiscoveryCandidate[]) => {
    if (chosen.length === 0 || importingAll) return;
    setImportingAll(true);
    setError('');
    try {
      const added = await onImportCandidates(chosen);
      const chosenEmails = new Set(chosen.map((c) => c.email));
      chosen.forEach((c) => importedEmailsRef.current.add(c.email.toLowerCase()));
      setImportMessage(`${added} nouveau(x) groupe(s) ajouté(s) à votre base de données.`);
      syncCandidates(candidatesRef.current);
      setSelectedEmails((prev) => {
        const next = new Set(prev);
        chosenEmails.forEach((em) => next.delete(em));
        return next;
      });
    } catch {
      setError('Impossible d’ajouter les groupes sélectionnés à la base de données.');
    } finally {
      setImportingAll(false);
    }
  };

  const handleImportSelected = async () => {
    const chosen = candidates.filter((c) => !c.alreadyInDb && selectedEmails.has(c.email));
    await importCandidateList(chosen);
  };

  const handleImportAllAvailable = async () => {
    await importCandidateList(importableCandidates);
  };

  const handleScrapeSingleUrl = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!singleUrl.trim()) return;
    setSingleLoading(true);
    setSingleError('');
    setSingleEmails([]);
    setSingleScannedUrls([]);
    try {
      const res = await fetch('/api/scrape-url', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ url: singleUrl.trim() }),
      });
      const data = (await res.json()) as {
        emails?: string[];
        scannedUrls?: string[];
        error?: string;
      };
      if (!res.ok) {
        setSingleError(data.error || 'Erreur lors de l’analyse de cette page.');
        return;
      }
      const emails = data.emails ?? [];
      setSingleEmails(emails);
      setSingleScannedUrls(data.scannedUrls ?? []);
      if (emails.length === 0) {
        setSingleError(
          'Aucune adresse email publique détectée sur cette URL ni dans ses sous-pages /contact.'
        );
      }
    } catch {
      setSingleError('Impossible d’accéder à cette URL depuis le serveur.');
    } finally {
      setSingleLoading(false);
    }
  };

  const progressPct =
    scanProgress && scanProgress.targetProfiles > 0
      ? Math.min(100, Math.round((scanProgress.scannedProfiles / scanProgress.targetProfiles) * 100))
      : 0;

  return (
    <div className="space-y-6">
      <div className="bg-white border border-slate-200 rounded-xl p-6">
        <div className="max-w-3xl mb-5">
          <h2 className="text-xl font-bold text-slate-900">
            Analyse Internet des groupes belges amateurs &amp; semi-pro
          </h2>
          <p className="text-sm text-slate-600 mt-1">
            Lancez une analyse générale pour parcourir plusieurs lots d’affilée sur Court-Circuit, VI.BE et
            Bandcamp, cumuler tous les groupes détectés dans un seul tableau et les ajouter à votre base en
            un clic.
          </p>
        </div>

        <form onSubmit={handleDiscover} className="space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <div>
              <label htmlFor="disc-genre" className="block text-xs font-medium text-slate-700 mb-1">
                Genre musical
              </label>
              <select
                id="disc-genre"
                value={genre}
                onChange={(e) => setGenre(e.target.value as GenreCategory | 'Tous')}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
              >
                {GENRES.map((g) => (
                  <option key={g} value={g}>
                    {g}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="disc-region" className="block text-xs font-medium text-slate-700 mb-1">
                Région belge
              </label>
              <select
                id="disc-region"
                value={region}
                onChange={(e) => setRegion(e.target.value as RegionBelgium | 'Toutes')}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
              >
                {REGIONS.map((r) => (
                  <option key={r} value={r}>
                    {r}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label htmlFor="disc-tier" className="block text-xs font-medium text-slate-700 mb-1">
                Niveau ciblé
              </label>
              <select
                id="disc-tier"
                value={tierFilter}
                onChange={(e) => setTierFilter(e.target.value as 'amateur_semi_pro' | 'all')}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
              >
                <option value="amateur_semi_pro">Amateurs &amp; Semi-Pro</option>
                <option value="all">Tous niveaux</option>
              </select>
            </div>

            <div>
              <label htmlFor="disc-keyword" className="block text-xs font-medium text-slate-700 mb-1">
                Mot-clé ou ville (optionnel)
              </label>
              <input
                id="disc-keyword"
                type="text"
                value={keyword}
                onChange={(e) => setKeyword(e.target.value)}
                placeholder="Ex : stoner, vi.be, Liège..."
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
              />
            </div>
          </div>

          <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3 pt-2 border-t border-slate-100">
            <div className="flex flex-wrap items-center gap-4">
              <div className="flex items-center gap-2.5">
                <label htmlFor="disc-depth" className="text-xs font-medium text-slate-600 whitespace-nowrap">
                  Portée :
                </label>
                <select
                  id="disc-depth"
                  value={scanDepth}
                  onChange={(e) => setScanDepth(e.target.value as GeneralScanDepth)}
                  disabled={loading}
                  className="px-2.5 py-1.5 text-xs bg-[#F8F9FA] border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C] disabled:opacity-60"
                >
                  <option value="standard">Standard (jusqu’à 100 profils)</option>
                  <option value="deep">Approfondie (jusqu’à 200 profils)</option>
                  <option value="all">Complète (jusqu’à 1 000 profils)</option>
                </select>
              </div>

              <div className="flex items-center gap-2.5">
                <label htmlFor="disc-activity" className="text-xs font-medium text-slate-600 whitespace-nowrap">
                  Activité :
                </label>
                <select
                  id="disc-activity"
                  value={activityFilter}
                  onChange={(e) => setActivityFilter(e.target.value as ActivityTimeFilter)}
                  disabled={loading}
                  className="px-2.5 py-1.5 text-xs bg-[#F8F9FA] border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C] disabled:opacity-60"
                >
                  <option value="all">Toutes les périodes</option>
                  <option value="6m">Actifs (&lt; 6 mois / à venir)</option>
                  <option value="12m">Récents (&lt; 12 mois)</option>
                  <option value="24m">Moins de 2 ans</option>
                </select>
              </div>

              <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={autoImport}
                  onChange={(e) => setAutoImport(e.target.checked)}
                  disabled={loading}
                  className="w-4 h-4 accent-[#B91C1C]"
                />
                <span>Ajouter automatiquement à la base pendant l’analyse</span>
              </label>
            </div>

            <div className="flex flex-wrap items-center gap-2.5">
              {loading ? (
                <button
                  type="button"
                  onClick={handleStopScan}
                  className="inline-flex items-center justify-center gap-2 px-4 py-2 text-sm font-semibold text-slate-800 bg-slate-100 border border-slate-300 rounded-md hover:bg-slate-200 transition-colors h-[38px] whitespace-nowrap"
                >
                  <Square className="w-3.5 h-3.5 fill-current text-[#B91C1C]" />
                  Arrêter l’analyse
                </button>
              ) : (
                <>
                  <button
                    type="button"
                    onClick={() => runSingleBatch(0, false)}
                    className="inline-flex items-center justify-center gap-2 px-3.5 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-200 rounded-md hover:bg-slate-50 transition-colors h-[38px] whitespace-nowrap"
                  >
                    <Globe className="w-4 h-4" />
                    Analyse rapide (1 lot)
                  </button>
                  <button
                    type="submit"
                    className="inline-flex items-center justify-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-[#B91C1C] rounded-md hover:bg-[#991B1B] transition-colors h-[38px] whitespace-nowrap"
                  >
                    <Layers className="w-4 h-4" />
                    Lancer l’analyse générale
                  </button>
                </>
              )}
            </div>
          </div>
        </form>

        {loading && scanProgress && (
          <div className="mt-4 p-3.5 bg-[#F8F9FA] border border-slate-200 rounded-lg space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
              <span className="inline-flex items-center gap-2 font-medium text-slate-800">
                <Loader2 className="w-3.5 h-3.5 animate-spin text-[#B91C1C]" />
                {scanProgress.isGeneral
                  ? `Analyse générale en cours (lot ${scanProgress.batchNumber})…`
                  : 'Analyse rapide en cours…'}
              </span>
              <span className="font-mono text-slate-600 tabular-nums">
                {scanProgress.scannedProfiles} / {scanProgress.targetProfiles} profils ·{' '}
                {importableCandidates.length} nouveaux emails trouvés
                {autoImport ? ' (ajout auto en fin d’analyse)' : ''}
              </span>
            </div>
            {scanProgress.isGeneral && (
              <div className="w-full h-1.5 bg-slate-200 rounded-full overflow-hidden">
                <div
                  className="h-full bg-[#B91C1C] transition-all duration-300"
                  style={{ width: `${Math.max(6, progressPct)}%` }}
                />
              </div>
            )}
          </div>
        )}

        {error && (
          <div className="mt-4 p-3 text-xs font-medium text-red-800 bg-red-50 border border-red-200 rounded-md">
            {error}
          </div>
        )}

        {importMessage && (
          <div className="mt-4 p-3 text-xs font-medium text-emerald-800 bg-emerald-50 border border-emerald-200 rounded-md flex items-center justify-between">
            <span>{importMessage}</span>
            <button
              type="button"
              onClick={onSwitchToDb}
              className="underline font-semibold hover:text-emerald-950"
            >
              Voir dans la base
            </button>
          </div>
        )}

        {hasSearched && (
          <div className="mt-6 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div>
                <h3 className="text-sm font-semibold text-slate-900">
                  Résultats détectés ({candidates.length})
                  {importableCandidates.length > 0 && (
                    <span className="ml-2 text-xs font-normal text-slate-600">
                      · {importableCandidates.length} prêt(s) à importer
                    </span>
                  )}
                </h3>
                {directoryStats && directoryStats.totalIndexed > 0 && (
                  <p className="text-xs text-slate-500 mt-0.5">
                    Annuaire Court-Circuit ({directoryStats.totalIndexed.toLocaleString('fr-BE')} artistes
                    indexés) : {directoryStats.totalMatches} correspondances trouvées (parcourus jusqu’à{' '}
                    {directoryStats.nextOffset})
                  </p>
                )}
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {directoryStats?.hasMore && !loading && (
                  <button
                    type="button"
                    onClick={() => runSingleBatch(directoryStats.nextOffset, true)}
                    className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-md hover:bg-slate-50"
                  >
                    Charger un lot supplémentaire
                  </button>
                )}
                {selectedEmails.size > 0 && selectedEmails.size < importableCandidates.length && (
                  <button
                    type="button"
                    disabled={importingAll}
                    onClick={handleImportSelected}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-800 bg-white border border-slate-300 rounded-md hover:bg-slate-50 disabled:opacity-50"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Ajouter la sélection ({selectedEmails.size})
                  </button>
                )}
                {importableCandidates.length > 0 && (
                  <button
                    type="button"
                    disabled={importingAll}
                    onClick={
                      selectedEmails.size === importableCandidates.length
                        ? handleImportSelected
                        : handleImportAllAvailable
                    }
                    className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-slate-900 rounded-md hover:bg-slate-800 disabled:opacity-50"
                  >
                    {importingAll ? (
                      <Loader2 className="w-3.5 h-3.5 animate-spin" />
                    ) : (
                      <Plus className="w-3.5 h-3.5" />
                    )}
                    Tout ajouter à la base ({importableCandidates.length})
                  </button>
                )}
              </div>
            </div>

            {candidates.length === 0 ? (
              <div className="p-6 text-center border border-slate-200 rounded-lg bg-[#F8F9FA] text-sm text-slate-600">
                Aucun nouvel email public trouvé pour cette requête précise. Essayez un autre mot-clé (ex :
                &laquo; bandcamp &raquo;, &laquo; doom &raquo;, &laquo; Liège &raquo;) ou inspectez une URL
                directement ci-dessous.
              </div>
            ) : (
              <div className="border border-slate-200 rounded-lg overflow-x-auto">
                <table className="w-full text-left border-collapse" data-testid="discovery-results-table">
                  <thead>
                    <tr className="bg-[#F8F9FA] border-b border-slate-200 text-xs font-semibold text-slate-600">
                      <th className="py-2.5 px-3 w-10">
                        <input
                          type="checkbox"
                          checked={allImportableSelected}
                          onChange={toggleSelectAll}
                          disabled={importableCandidates.length === 0}
                          aria-label="Tout sélectionner"
                          title="Tout sélectionner / désélectionner"
                          className="w-4 h-4 accent-[#B91C1C]"
                        />
                      </th>
                      <th className="py-2.5 px-3">Groupe</th>
                      <th className="py-2.5 px-3">Genre / Niveau / Ville</th>
                      <th className="py-2.5 px-3">Activité</th>
                      <th className="py-2.5 px-3">Email détecté</th>
                      <th className="py-2.5 px-3">Source</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200 text-sm">
                    {candidates.map((c) => (
                      <tr key={`${c.name}-${c.email}`} className="hover:bg-slate-50">
                        <td className="py-2.5 px-3">
                          {c.alreadyInDb ? (
                            <span title="Déjà dans votre base" className="text-emerald-700 text-xs font-medium inline-flex items-center gap-1">
                              <Check className="w-3.5 h-3.5" />
                            </span>
                          ) : (
                            <input
                              type="checkbox"
                              checked={selectedEmails.has(c.email)}
                              onChange={() => toggleSelect(c.email)}
                              aria-label={`Sélectionner ${c.name}`}
                              className="w-4 h-4 accent-[#B91C1C]"
                            />
                          )}
                        </td>
                        <td className="py-2.5 px-3 font-medium text-slate-900">{c.name}</td>
                        <td className="py-2.5 px-3 text-xs text-slate-600">
                          {c.genre} · {c.tier} · {c.city}
                        </td>
                        <td className="py-2.5 px-3 text-xs whitespace-nowrap">
                          <div
                            className={`font-semibold ${
                              DISCOVERY_ACTIVITY_COLOR[c.activityStatus ?? 'inconnu']
                            }`}
                          >
                            {getActivityStatusLabel(c.activityStatus)}
                          </div>
                          {c.lastActivityDate && (
                            <div className="font-mono text-[11px] text-slate-500">
                              {c.hasUpcomingEvent ? 'À venir · ' : ''}
                              {formatIsoDateFr(c.lastActivityDate)}
                            </div>
                          )}
                        </td>
                        <td className="py-2.5 px-3 font-mono text-xs text-slate-800">{c.email}</td>
                        <td className="py-2.5 px-3 text-xs">
                          <a
                            href={c.sourceUrl}
                            target="_blank"
                            rel="noreferrer"
                            className="inline-flex items-center gap-1 text-[#B91C1C] hover:underline"
                          >
                            {c.sourceLabel}
                            <ExternalLink className="w-3 h-3" />
                          </a>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}

            {sources.length > 0 && (
              <div className="pt-2 text-xs text-slate-500">
                <span className="font-medium text-slate-700">Pages consultées : </span>
                {sources.map((s, idx) => (
                  <React.Fragment key={s.uri}>
                    {idx > 0 && ' · '}
                    <a
                      href={s.uri}
                      target="_blank"
                      rel="noreferrer"
                      className="hover:text-slate-900 underline"
                    >
                      {s.title}
                    </a>
                  </React.Fragment>
                ))}
              </div>
            )}
          </div>
        )}
      </div>

      <div className="bg-white border border-slate-200 rounded-xl p-6">
        <h3 className="text-base font-bold text-slate-900">Inspecter une page web précise</h3>
        <p className="text-xs text-slate-600 mt-1 mb-4">
          Collez l’adresse du site officiel, Bandcamp, VI.BE ou Court-Circuit d’un groupe belge : l’outil
          explore automatiquement la page et ses sous-pages <span className="font-mono">/contact</span> ou{' '}
          <span className="font-mono">/booking</span> pour extraire les emails publics.
        </p>

        <form onSubmit={handleScrapeSingleUrl} className="flex flex-col sm:flex-row gap-3">
          <input
            type="url"
            value={singleUrl}
            onChange={(e) => setSingleUrl(e.target.value)}
            placeholder="https://crescent-sky.com/"
            className="flex-1 px-3 py-2 text-sm border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
          />
          <button
            type="submit"
            disabled={singleLoading || !singleUrl.trim()}
            className="inline-flex items-center justify-center gap-1.5 px-4 py-2 text-sm font-medium text-slate-900 bg-slate-100 border border-slate-200 rounded-md hover:bg-slate-200 disabled:opacity-50 whitespace-nowrap"
          >
            {singleLoading ? <Loader2 className="w-4 h-4 animate-spin" /> : <Search className="w-4 h-4" />}
            Extraire les emails
          </button>
        </form>

        {singleError && <p className="mt-3 text-xs text-red-700">{singleError}</p>}

        {singleEmails.length > 0 && (
          <div className="mt-4 p-4 bg-[#F8F9FA] border border-slate-200 rounded-lg space-y-3">
            <div className="text-xs font-semibold text-slate-700">
              Emails publics détectés :
            </div>
            <div className="flex flex-wrap items-center gap-2">
              {singleEmails.map((em) => (
                <div
                  key={em}
                  className="inline-flex items-center gap-2 px-2.5 py-1 text-xs font-mono bg-white border border-slate-200 rounded text-slate-900"
                >
                  <span>{em}</span>
                  {onQuickAdd && (
                    <button
                      type="button"
                      onClick={() => onQuickAdd(em, singleScannedUrls[singleScannedUrls.length - 1] || singleUrl.trim())}
                      className="font-sans font-semibold text-[#B91C1C] hover:underline"
                    >
                      + Ajouter
                    </button>
                  )}
                </div>
              ))}
            </div>
            {singleScannedUrls.length > 0 && (
              <div className="text-[11px] text-slate-500">
                Pages inspectées : {singleScannedUrls.join(' · ')}
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
};
