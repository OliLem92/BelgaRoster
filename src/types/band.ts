export type GenreCategory =
  | 'Metal'
  | 'Rock'
  | 'Punk / Hardcore'
  | 'Indie / Alt'
  | 'Electro'
  | 'Hip-Hop'
  | 'Jazz / Fusion'
  | 'Pop / Chanson';

export type RegionBelgium = 'Flandre' | 'Wallonie' | 'Bruxelles' | 'Belgique';

export type ContactRole = 'Groupe / Direct' | 'Booking' | 'Management' | 'Label / Collectif';

export type BandTier = 'Amateur / Émergent' | 'Semi-Pro / Indé' | 'Établi / Agence';

export type OutreachStatus =
  | 'À contacter'
  | 'Contacté'
  | 'Réponse reçue'
  | 'Relance'
  | 'En discussion'
  | 'Client'
  | 'Archivé';

export type ActivityStatus = 'actif' | 'recent' | 'dormant' | 'inactif' | 'inconnu';

export type ActivityTimeFilter = 'all' | '6m' | '12m' | '24m' | 'inactive' | 'unknown';

export interface BandRecord {
  id: string;
  name: string;
  genre: GenreCategory;
  subgenre: string;
  tier: BandTier;
  city: string;
  region: RegionBelgium;
  email: string;
  contactRole: ContactRole;
  sourceUrl: string;
  sourceLabel: string;
  status: OutreachStatus;
  notes: string;
  verifiedAt: string;
  origin: 'verified_seed' | 'web_discovery' | 'manual';
  lastActivityDate?: string;
  activityStatus?: ActivityStatus;
  activityNote?: string;
  activityCheckedAt?: string;
  hasUpcomingEvent?: boolean;
}

export interface DiscoveryCandidate {
  name: string;
  genre: GenreCategory;
  subgenre: string;
  tier: BandTier;
  city: string;
  region: RegionBelgium;
  email: string;
  contactRole: ContactRole;
  sourceUrl: string;
  sourceLabel: string;
  alreadyInDb: boolean;
  lastActivityDate?: string;
  activityStatus?: ActivityStatus;
  activityNote?: string;
  activityCheckedAt?: string;
  hasUpcomingEvent?: boolean;
}
