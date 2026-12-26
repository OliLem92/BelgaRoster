import * as XLSX from 'xlsx';
import type {
  ActivityStatus,
  BandRecord,
  BandTier,
  ContactRole,
  GenreCategory,
  OutreachStatus,
} from '../types/band';
import { classifyActivityStatus, getActivityStatusLabel, parseFlexibleDateToIso } from './activityAnalyzer';
import {
  belgianRegionFromPostalOrLocation,
  inferContactRole,
  isValidPublicContactEmail,
} from './emailExtractor';

const VALID_GENRES: GenreCategory[] = [
  'Metal',
  'Rock',
  'Punk / Hardcore',
  'Indie / Alt',
  'Electro',
  'Hip-Hop',
  'Jazz / Fusion',
  'Pop / Chanson',
];

const VALID_TIERS: BandTier[] = ['Amateur / Émergent', 'Semi-Pro / Indé', 'Établi / Agence'];
const VALID_ROLES: ContactRole[] = ['Groupe / Direct', 'Booking', 'Management', 'Label / Collectif'];
const VALID_STATUSES: OutreachStatus[] = [
  'À contacter',
  'Contacté',
  'Réponse reçue',
  'Relance',
  'En discussion',
  'Client',
  'Archivé',
];

function normalizeGenreValue(raw: string): GenreCategory {
  const exact = VALID_GENRES.find((g) => g.toLowerCase() === raw.toLowerCase().trim());
  if (exact) return exact;
  const g = raw.toLowerCase();
  if (g.includes('metal') || g.includes('doom') || g.includes('thrash') || g.includes('death')) return 'Metal';
  if (g.includes('punk') || g.includes('hardcore')) return 'Punk / Hardcore';
  if (g.includes('rock') || g.includes('stoner') || g.includes('grunge')) return 'Rock';
  if (g.includes('indie') || g.includes('alt')) return 'Indie / Alt';
  if (g.includes('electro') || g.includes('techno') || g.includes('synth')) return 'Electro';
  if (g.includes('hip') || g.includes('rap')) return 'Hip-Hop';
  if (g.includes('jazz') || g.includes('fusion')) return 'Jazz / Fusion';
  if (g.includes('pop') || g.includes('chanson')) return 'Pop / Chanson';
  return 'Rock';
}

function getRowField(row: Record<string, unknown>, candidates: string[]): string {
  const normalizedMap = new Map<string, string>();
  for (const [k, v] of Object.entries(row)) {
    normalizedMap.set(k.toLowerCase().trim(), String(v ?? '').trim());
  }
  for (const key of candidates) {
    const val = normalizedMap.get(key.toLowerCase());
    if (val) return val;
  }
  return '';
}

export function parseImportedSpreadsheet(
  data: ArrayBuffer | Uint8Array,
  filename = 'import.xlsx'
): Partial<BandRecord>[] {
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
  let wb: XLSX.WorkBook;

  if (filename.toLowerCase().endsWith('.csv')) {
    const text = new TextDecoder('utf-8').decode(bytes).replace(/^\uFEFF/, '');
    const firstLine = text.split(/\r?\n/)[0] ?? '';
    const fs = firstLine.includes(';') ? ';' : ',';
    wb = XLSX.read(text, { type: 'string', FS: fs });
  } else {
    wb = XLSX.read(bytes, { type: 'array' });
  }

  const sheetName =
    wb.SheetNames.find((s) => s.toLowerCase().includes('groupe')) ?? wb.SheetNames[0];
  if (!sheetName) return [];
  const ws = wb.Sheets[sheetName];
  if (!ws) return [];

  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: '' });
  const results: Partial<BandRecord>[] = [];

  for (const row of rows) {
    const name = getRowField(row, ['Nom du groupe', 'Nom', 'Groupe', 'Band', 'Name']);
    const rawEmail = getRowField(row, ['Email de contact', 'Email', 'E-mail', 'Mail', 'Contact Email']);
    const email = rawEmail.toLowerCase().trim();
    if (!name || !isValidPublicContactEmail(email)) continue;

    const rawGenre = getRowField(row, ['Genre principal', 'Genre', 'Style']);
    const genre = normalizeGenreValue(rawGenre);
    const subgenre = getRowField(row, ['Sous-genre', 'Sous genre', 'Subgenre']) || genre;
    const city = getRowField(row, ['Ville', 'City', 'Localisation']) || 'Belgique';
    const rawRegion = getRowField(row, ['Région', 'Region']);
    const region =
      rawRegion === 'Flandre' ||
      rawRegion === 'Wallonie' ||
      rawRegion === 'Bruxelles' ||
      rawRegion === 'Belgique'
        ? rawRegion
        : belgianRegionFromPostalOrLocation('', `${city} ${rawRegion}`);

    const rawSourceLabel = getRowField(row, ['Source', 'Origine']) || 'Import Excel/CSV';
    const rawSourceUrl = getRowField(row, ['URL Source', 'URL', 'Site']);
    const rawTier = getRowField(row, ['Niveau', 'Tier']);
    const tier = VALID_TIERS.find((t) => t.toLowerCase() === rawTier.toLowerCase());

    const rawRole = getRowField(row, ['Type de contact', 'Type', 'Rôle', 'Role']);
    const contactRole =
      VALID_ROLES.find((r) => r.toLowerCase() === rawRole.toLowerCase()) ??
      inferContactRole(email, rawRole);

    const rawStatus = getRowField(row, ['Statut', 'Status']);
    const status =
      VALID_STATUSES.find((s) => s.toLowerCase() === rawStatus.toLowerCase()) ?? 'À contacter';

    const notes = getRowField(row, ['Notes studio', 'Notes', 'Commentaire']);
    const verifiedAt =
      getRowField(row, ['Vérifié le', 'Date', 'Verified']) ||
      new Date().toISOString().slice(0, 10);
    const rawLastActivity = getRowField(row, ['Dernière activité', 'Last Activity', 'Activité']);
    const lastActivityDate = parseFlexibleDateToIso(rawLastActivity);
    const activityNote = getRowField(row, ['Détail activité', 'Note activité']) || undefined;
    const activityCheckedAt =
      parseFlexibleDateToIso(getRowField(row, ['Activité vérifiée le'])) || undefined;
    const rawActivityStatus = getRowField(row, ["Statut d'activité", 'Statut activité']).toLowerCase();
    const mappedStatus: ActivityStatus | undefined =
      rawActivityStatus === 'actif'
        ? 'actif'
        : rawActivityStatus === 'récent' || rawActivityStatus === 'recent'
        ? 'recent'
        : rawActivityStatus === 'dormant'
        ? 'dormant'
        : rawActivityStatus === 'inactif'
        ? 'inactif'
        : lastActivityDate
        ? classifyActivityStatus(lastActivityDate, false)
        : undefined;

    results.push({
      name,
      genre,
      subgenre,
      tier,
      city,
      region,
      email,
      contactRole,
      sourceLabel: rawSourceLabel,
      sourceUrl: rawSourceUrl,
      status,
      notes,
      verifiedAt,
      origin: 'manual',
      ...(lastActivityDate ? { lastActivityDate } : {}),
      ...(mappedStatus ? { activityStatus: mappedStatus } : {}),
      ...(activityNote ? { activityNote } : {}),
      ...(activityCheckedAt ? { activityCheckedAt } : {}),
    });
  }

  return results;
}

export function exportBandsToExcel(bands: BandRecord[], filename = 'groupes_belges_prospection.xlsx'): void {
  const mainRows = bands.map((band) => ({
    'Nom du groupe': band.name,
    Niveau: band.tier,
    'Genre principal': band.genre,
    'Sous-genre': band.subgenre,
    Ville: band.city,
    Région: band.region,
    'Email de contact': band.email,
    'Type de contact': band.contactRole,
    Statut: band.status,
    Source: band.sourceLabel,
    'URL Source': band.sourceUrl,
    'Notes studio': band.notes,
    'Vérifié le': band.verifiedAt,
    'Dernière activité': band.lastActivityDate ?? '',
    "Statut d'activité": band.activityStatus ? getActivityStatusLabel(band.activityStatus) : '',
    'Détail activité': band.activityNote ?? '',
    'Activité vérifiée le': band.activityCheckedAt ?? '',
  }));

  const genreCounts = new Map<string, number>();
  const regionCounts = new Map<string, number>();
  const tierCounts = new Map<string, number>();
  for (const b of bands) {
    genreCounts.set(b.genre, (genreCounts.get(b.genre) ?? 0) + 1);
    regionCounts.set(b.region, (regionCounts.get(b.region) ?? 0) + 1);
    tierCounts.set(b.tier, (tierCounts.get(b.tier) ?? 0) + 1);
  }

  const summaryRows = [
    { Indicateur: 'Total groupes exportés', Valeur: bands.length },
    {
      Indicateur: 'Rock / Metal / Punk',
      Valeur: bands.filter((b) =>
        ['Metal', 'Rock', 'Punk / Hardcore'].includes(b.genre)
      ).length,
    },
    {
      Indicateur: 'Contacts directs groupe',
      Valeur: bands.filter((b) => b.contactRole === 'Groupe / Direct').length,
    },
    { Indicateur: '--- Par niveau ---', Valeur: '' },
    ...Array.from(tierCounts.entries()).map(([tier, count]) => ({
      Indicateur: tier,
      Valeur: count,
    })),
    { Indicateur: '--- Par genre ---', Valeur: '' },
    ...Array.from(genreCounts.entries()).map(([genre, count]) => ({
      Indicateur: genre,
      Valeur: count,
    })),
    { Indicateur: '--- Par région ---', Valeur: '' },
    ...Array.from(regionCounts.entries()).map(([region, count]) => ({
      Indicateur: region,
      Valeur: count,
    })),
  ];

  const wb = XLSX.utils.book_new();

  const wsMain = XLSX.utils.json_to_sheet(mainRows);
  wsMain['!cols'] = [
    { wch: 26 }, // Nom
    { wch: 20 }, // Niveau
    { wch: 16 }, // Genre
    { wch: 26 }, // Sous-genre
    { wch: 16 }, // Ville
    { wch: 12 }, // Région
    { wch: 32 }, // Email
    { wch: 18 }, // Type
    { wch: 14 }, // Statut
    { wch: 18 }, // Source
    { wch: 34 }, // URL
    { wch: 28 }, // Notes
    { wch: 12 }, // Date
    { wch: 16 }, // Dernière activité
    { wch: 14 }, // Statut d'activité
    { wch: 30 }, // Détail activité
    { wch: 16 }, // Activité vérifiée le
  ];

  const wsSummary = XLSX.utils.json_to_sheet(summaryRows);
  wsSummary['!cols'] = [{ wch: 28 }, { wch: 14 }];

  XLSX.utils.book_append_sheet(wb, wsMain, 'Groupes Belges');
  XLSX.utils.book_append_sheet(wb, wsSummary, 'Synthèse');

  XLSX.writeFile(wb, filename);
}

export function exportBandsToCsv(bands: BandRecord[], filename = 'groupes_belges_prospection.csv'): void {
  const headers = [
    'Nom du groupe',
    'Niveau',
    'Genre principal',
    'Sous-genre',
    'Ville',
    'Région',
    'Email de contact',
    'Type de contact',
    'Statut',
    'Source',
    'URL Source',
    'Notes studio',
    'Vérifié le',
    'Dernière activité',
    "Statut d'activité",
    'Détail activité',
    'Activité vérifiée le',
  ];

  const escape = (val: string) => `"${String(val ?? '').replace(/"/g, '""')}"`;

  const lines = [
    headers.map(escape).join(';'),
    ...bands.map((b) =>
      [
        b.name,
        b.tier,
        b.genre,
        b.subgenre,
        b.city,
        b.region,
        b.email,
        b.contactRole,
        b.status,
        b.sourceLabel,
        b.sourceUrl,
        b.notes,
        b.verifiedAt,
        b.lastActivityDate ?? '',
        b.activityStatus ? getActivityStatusLabel(b.activityStatus) : '',
        b.activityNote ?? '',
        b.activityCheckedAt ?? '',
      ]
        .map(escape)
        .join(';')
    ),
  ];

  const bom = '\uFEFF';
  const blob = new Blob([bom + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}
