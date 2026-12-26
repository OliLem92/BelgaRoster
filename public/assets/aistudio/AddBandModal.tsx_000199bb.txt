import React, { useEffect, useState } from 'react';
import { X, Search, Loader2 } from 'lucide-react';
import type { BandRecord, BandTier, ContactRole, GenreCategory, RegionBelgium } from '../types/band';

interface AddBandModalProps {
  open: boolean;
  onClose: () => void;
  onAddBand: (band: Partial<BandRecord>) => Promise<void>;
  initialEmail?: string;
  initialUrl?: string;
}

const GENRES: GenreCategory[] = [
  'Metal',
  'Rock',
  'Punk / Hardcore',
  'Indie / Alt',
  'Electro',
  'Hip-Hop',
  'Jazz / Fusion',
  'Pop / Chanson',
];

const REGIONS: RegionBelgium[] = ['Wallonie', 'Flandre', 'Bruxelles', 'Belgique'];
const ROLES: ContactRole[] = ['Groupe / Direct', 'Booking', 'Management', 'Label / Collectif'];
const TIERS: BandTier[] = ['Amateur / Émergent', 'Semi-Pro / Indé', 'Établi / Agence'];

export const AddBandModal: React.FC<AddBandModalProps> = ({
  open,
  onClose,
  onAddBand,
  initialEmail = '',
  initialUrl = '',
}) => {
  const [name, setName] = useState('');
  const [genre, setGenre] = useState<GenreCategory>('Metal');
  const [subgenre, setSubgenre] = useState('');
  const [tier, setTier] = useState<BandTier>('Amateur / Émergent');
  const [city, setCity] = useState('');
  const [region, setRegion] = useState<RegionBelgium>('Wallonie');
  const [email, setEmail] = useState(initialEmail);
  const [contactRole, setContactRole] = useState<ContactRole>('Groupe / Direct');
  const [sourceUrl, setSourceUrl] = useState(initialUrl);
  const [notes, setNotes] = useState('');
  const [error, setError] = useState('');
  const [scraping, setScraping] = useState(false);
  const [foundEmails, setFoundEmails] = useState<string[]>([]);
  const [scannedUrls, setScannedUrls] = useState<string[]>([]);
  const [submitting, setSubmitting] = useState(false);

  useEffect(() => {
    if (open) {
      if (initialEmail) setEmail(initialEmail);
      if (initialUrl) setSourceUrl(initialUrl);
    }
  }, [open, initialEmail, initialUrl]);

  if (!open) return null;

  const handleScanUrl = async () => {
    if (!sourceUrl.trim()) return;
    setScraping(true);
    setError('');
    setFoundEmails([]);
    setScannedUrls([]);
    try {
      const res = await fetch('/api/scrape-url', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ url: sourceUrl.trim() }),
      });
      const data = (await res.json()) as { emails?: string[]; scannedUrls?: string[]; error?: string };
      if (!res.ok) {
        setError(data.error || 'Impossible d’analyser cette page.');
        return;
      }
      const list = data.emails ?? [];
      setFoundEmails(list);
      setScannedUrls(data.scannedUrls ?? []);
      if (list.length > 0 && !email) {
        setEmail(list[0]);
      } else if (list.length === 0) {
        setError('Aucune adresse email publique détectée sur cette page ni sur ses sous-pages /contact.');
      }
    } catch {
      setError('Erreur réseau lors de l’analyse de la page.');
    } finally {
      setScraping(false);
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!name.trim() || !email.trim()) {
      setError('Le nom du groupe et l’adresse email sont obligatoires.');
      return;
    }
    if (!email.includes('@') || !email.includes('.')) {
      setError('Veuillez saisir une adresse email valide.');
      return;
    }
    setSubmitting(true);
    setError('');
    try {
      await onAddBand({
        name: name.trim(),
        genre,
        subgenre: subgenre.trim() || genre,
        tier,
        city: city.trim() || region,
        region,
        email: email.trim().toLowerCase(),
        contactRole,
        sourceUrl: sourceUrl.trim(),
        sourceLabel: sourceUrl.trim() ? 'Site / Bandcamp' : 'Ajout manuel',
        notes: notes.trim(),
        origin: 'manual',
      });
      setName('');
      setSubgenre('');
      setCity('');
      setEmail('');
      setSourceUrl('');
      setNotes('');
      setFoundEmails([]);
      onClose();
    } catch {
      setError('Impossible d’ajouter le groupe.');
    } finally {
      setSubmitting(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/40 p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Ajouter un groupe belge"
    >
      <div className="w-full max-w-lg bg-white border border-slate-200 rounded-xl shadow-lg overflow-hidden">
        <div className="flex items-center justify-between px-6 py-4 border-b border-slate-200">
          <h2 className="text-lg font-bold text-slate-900">Ajouter un groupe à la base</h2>
          <button
            type="button"
            onClick={onClose}
            aria-label="Fermer la fenêtre d'ajout"
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded-md hover:bg-slate-100"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-6 space-y-4">
          {error && (
            <div className="p-3 text-xs font-medium text-red-800 bg-red-50 border border-red-200 rounded-md">
              {error}
            </div>
          )}

          <div>
            <label htmlFor="add-url" className="block text-xs font-medium text-slate-700 mb-1">
              URL du site officiel / Bandcamp / VI.BE (extraction auto)
            </label>
            <div className="flex gap-2">
              <input
                id="add-url"
                type="url"
                value={sourceUrl}
                onChange={(e) => setSourceUrl(e.target.value)}
                placeholder="https://groupe.bandcamp.com"
                className="flex-1 px-3 py-2 text-sm border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
              />
              <button
                type="button"
                onClick={handleScanUrl}
                disabled={scraping || !sourceUrl.trim()}
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-slate-100 border border-slate-200 rounded-md hover:bg-slate-200 disabled:opacity-50 whitespace-nowrap shrink-0"
              >
                {scraping ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Search className="w-3.5 h-3.5" />}
                Extraire email
              </button>
            </div>
            {foundEmails.length > 0 && (
              <div className="mt-2 space-y-1.5">
                <div className="flex flex-wrap gap-2">
                  {foundEmails.map((em) => (
                    <button
                      key={em}
                      type="button"
                      onClick={() => setEmail(em)}
                      className="px-2.5 py-1 text-xs font-mono bg-emerald-50 text-emerald-800 border border-emerald-200 rounded hover:bg-emerald-100"
                    >
                      {em}
                    </button>
                  ))}
                </div>
                {scannedUrls.length > 1 && (
                  <p className="text-[11px] text-slate-500">
                    Sous-pages /contact explorées automatiquement ({scannedUrls.length} pages)
                  </p>
                )}
              </div>
            )}
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label htmlFor="add-name" className="block text-xs font-medium text-slate-700 mb-1">
                Nom du groupe *
              </label>
              <input
                id="add-name"
                type="text"
                required
                value={name}
                onChange={(e) => setName(e.target.value)}
                placeholder="Ex : Wyatt E."
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
              />
            </div>

            <div>
              <label htmlFor="add-email" className="block text-xs font-medium text-slate-700 mb-1">
                Adresse email *
              </label>
              <input
                id="add-email"
                type="email"
                required
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                placeholder="contact@groupe.be"
                className="w-full px-3 py-2 text-sm font-mono border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label htmlFor="add-genre" className="block text-xs font-medium text-slate-700 mb-1">
                Genre principal
              </label>
              <select
                id="add-genre"
                value={genre}
                onChange={(e) => setGenre(e.target.value as GenreCategory)}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white focus:outline-none focus:border-[#B91C1C]"
              >
                {GENRES.map((g) => (
                  <option key={g} value={g}>
                    {g}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label htmlFor="add-subgenre" className="block text-xs font-medium text-slate-700 mb-1">
                Sous-genre
              </label>
              <input
                id="add-subgenre"
                type="text"
                value={subgenre}
                onChange={(e) => setSubgenre(e.target.value)}
                placeholder="Ex : Doom / Stoner"
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label htmlFor="add-city" className="block text-xs font-medium text-slate-700 mb-1">
                Ville
              </label>
              <input
                id="add-city"
                type="text"
                value={city}
                onChange={(e) => setCity(e.target.value)}
                placeholder="Liège, Gent..."
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
              />
            </div>
            <div>
              <label htmlFor="add-region" className="block text-xs font-medium text-slate-700 mb-1">
                Région
              </label>
              <select
                id="add-region"
                value={region}
                onChange={(e) => setRegion(e.target.value as RegionBelgium)}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white focus:outline-none focus:border-[#B91C1C]"
              >
                {REGIONS.map((r) => (
                  <option key={r} value={r}>
                    {r}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label htmlFor="add-tier" className="block text-xs font-medium text-slate-700 mb-1">
                Niveau
              </label>
              <select
                id="add-tier"
                value={tier}
                onChange={(e) => setTier(e.target.value as BandTier)}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white focus:outline-none focus:border-[#B91C1C]"
              >
                {TIERS.map((t) => (
                  <option key={t} value={t}>
                    {t}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label htmlFor="add-role" className="block text-xs font-medium text-slate-700 mb-1">
                Type de contact
              </label>
              <select
                id="add-role"
                value={contactRole}
                onChange={(e) => setContactRole(e.target.value as ContactRole)}
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md bg-white focus:outline-none focus:border-[#B91C1C]"
              >
                {ROLES.map((role) => (
                  <option key={role} value={role}>
                    {role}
                  </option>
                ))}
              </select>
            </div>
          </div>

          <div>
            <label htmlFor="add-notes" className="block text-xs font-medium text-slate-700 mb-1">
              Notes
            </label>
            <input
              id="add-notes"
              type="text"
              value={notes}
              onChange={(e) => setNotes(e.target.value)}
              placeholder="Infos complémentaires..."
              className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
            />
          </div>

          <div className="flex items-center justify-end gap-3 pt-2">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-md hover:bg-slate-50"
            >
              Annuler
            </button>
            <button
              type="submit"
              disabled={submitting}
              className="px-4 py-2 text-xs font-semibold text-white bg-[#B91C1C] rounded-md hover:bg-[#991B1B] disabled:opacity-60"
            >
              {submitting ? 'Ajout...' : 'Ajouter le groupe'}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
