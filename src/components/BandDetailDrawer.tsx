import React, { useState, useEffect, useMemo } from 'react';
import {
  X,
  Copy,
  Check,
  ExternalLink,
  Mail,
  Trash2,
  AlertTriangle,
  RotateCcw,
  Send,
  RefreshCw,
} from 'lucide-react';
import type { ActivityStatus, BandRecord, OutreachStatus } from '../types/band';
import type { Microsoft365SendPayload } from '../utils/microsoft365';
import { formatIsoDateFr, getActivityStatusLabel } from '../utils/activityAnalyzer';
import {
  buildOutlookComposeLinks,
  buildProductionPitch,
  DEFAULT_INDIVIDUAL_EMAIL_BODY,
  DEFAULT_INDIVIDUAL_EMAIL_BODY_EN,
  DEFAULT_INDIVIDUAL_EMAIL_SUBJECT,
  DEFAULT_INDIVIDUAL_EMAIL_SUBJECT_EN,
} from '../utils/emailExtractor';

const ACTIVITY_TEXT_STYLE: Record<ActivityStatus, string> = {
  actif: 'text-emerald-700',
  recent: 'text-blue-700',
  dormant: 'text-amber-700',
  inactif: 'text-red-700',
  inconnu: 'text-slate-500',
};

interface BandDetailDrawerProps {
  band: BandRecord | null;
  studioName: string;
  individualSubject?: string;
  individualBody?: string;
  individualSubjectEn?: string;
  individualBodyEn?: string;
  m365Connected?: boolean;
  m365Configured?: boolean;
  onConnectM365?: () => void;
  onSendViaM365?: (payload: Microsoft365SendPayload) => Promise<void>;
  onClose: () => void;
  onUpdateBand: (id: string, patch: Partial<BandRecord>) => Promise<void>;
  onDeleteBand: (id: string) => Promise<void>;
  onReanalyzeBand?: (id: string) => Promise<void>;
}

const STATUS_OPTIONS: OutreachStatus[] = [
  'À contacter',
  'Contacté',
  'Réponse reçue',
  'Relance',
  'En discussion',
  'Client',
  'Archivé',
];

export const BandDetailDrawer: React.FC<BandDetailDrawerProps> = ({
  band,
  studioName,
  individualSubject = DEFAULT_INDIVIDUAL_EMAIL_SUBJECT,
  individualBody = DEFAULT_INDIVIDUAL_EMAIL_BODY,
  individualSubjectEn = DEFAULT_INDIVIDUAL_EMAIL_SUBJECT_EN,
  individualBodyEn = DEFAULT_INDIVIDUAL_EMAIL_BODY_EN,
  m365Connected = false,
  m365Configured = false,
  onConnectM365,
  onSendViaM365,
  onClose,
  onUpdateBand,
  onDeleteBand,
  onReanalyzeBand,
}) => {
  const [notes, setNotes] = useState('');
  const [status, setStatus] = useState<OutreachStatus>('À contacter');
  const [lang, setLang] = useState<'fr' | 'en' | 'nl'>('fr');
  const [draftSubject, setDraftSubject] = useState('');
  const [draftBody, setDraftBody] = useState('');
  const [copiedEmail, setCopiedEmail] = useState(false);
  const [copiedPitch, setCopiedPitch] = useState(false);
  const [saving, setSaving] = useState(false);
  const [checkingActivity, setCheckingActivity] = useState(false);
  const [sendingM365, setSendingM365] = useState(false);
  const [sendFeedback, setSendFeedback] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  useEffect(() => {
    if (band) {
      setNotes(band.notes);
      setStatus(band.status);
      setLang('fr');
      setSendFeedback(null);
    }
  }, [band]);

  const computedPitch = useMemo(() => {
    if (!band) return { subject: '', body: '' };
    return buildProductionPitch(
      band,
      studioName,
      lang,
      lang === 'en'
        ? { subject: individualSubjectEn, body: individualBodyEn }
        : { subject: individualSubject, body: individualBody }
    );
  }, [band, studioName, lang, individualSubject, individualBody, individualSubjectEn, individualBodyEn]);

  useEffect(() => {
    setDraftSubject(computedPitch.subject);
    setDraftBody(computedPitch.body);
  }, [computedPitch]);

  const links = useMemo(() => {
    if (!band) return null;
    return buildOutlookComposeLinks({
      to: band.email,
      bccEmails: [],
      subject: draftSubject,
      body: draftBody,
    });
  }, [band, draftSubject, draftBody]);

  if (!band || !links) return null;

  const handleSaveNotes = async () => {
    setSaving(true);
    try {
      await onUpdateBand(band.id, { notes, status });
    } finally {
      setSaving(false);
    }
  };

  const handleCopyEmail = async () => {
    await navigator.clipboard.writeText(band.email);
    setCopiedEmail(true);
    setTimeout(() => setCopiedEmail(false), 1800);
  };

  const handleCopyPitch = async () => {
    await navigator.clipboard.writeText(`Objet: ${draftSubject}\n\n${draftBody}`);
    setCopiedPitch(true);
    setTimeout(() => setCopiedPitch(false), 1800);
  };

  const handleAutoMarkContacted = () => {
    if (band.status === 'À contacter') {
      void onUpdateBand(band.id, { status: 'Contacté' });
      setStatus('Contacté');
    }
  };

  const handleDirectSendM365 = async () => {
    if (!onSendViaM365) return;
    setSendingM365(true);
    setSendFeedback(null);
    try {
      await onSendViaM365({
        to: band.email,
        subject: draftSubject,
        body: draftBody,
        bandIds: [band.id],
      });
      if (status === 'À contacter' || status === 'Relance') {
        setStatus('Contacté');
      }
      setSendFeedback({
        type: 'ok',
        text: `Email envoyé via Microsoft 365 à ${band.email} et statut mis à jour.`,
      });
    } catch (err) {
      setSendFeedback({
        type: 'err',
        text: err instanceof Error ? err.message : "Échec de l'envoi via Microsoft 365.",
      });
    } finally {
      setSendingM365(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex justify-end bg-slate-950/35"
      role="dialog"
      aria-modal="true"
      aria-label={`Détails de ${band.name}`}
    >
      <div className="w-full max-w-xl bg-white h-full border-l border-slate-200 flex flex-col overflow-hidden">
        <div className="flex items-center justify-between px-6 py-4 border-b border-slate-200">
          <div>
            <h2 className="text-xl font-bold text-slate-900">{band.name}</h2>
            <p className="text-xs text-slate-500 mt-0.5">
              {band.tier} · {band.genre} · {band.subgenre} · {band.city} ({band.region})
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label={`Fermer la fiche de ${band.name}`}
            className="p-2 text-slate-500 hover:text-slate-900 rounded-md hover:bg-slate-100 transition-colors"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-6 space-y-6">
          <section className="space-y-3">
            <h3 className="text-sm font-semibold text-slate-900">Coordonnées vérifiées</h3>
            <div className="border border-slate-200 rounded-lg p-4 bg-[#F8F9FA] space-y-3">
              <div className="flex items-center justify-between gap-3">
                <div>
                  <div className="text-xs text-slate-500">{band.contactRole}</div>
                  <div className="font-mono text-sm font-medium text-slate-900 break-all">
                    {band.email}
                  </div>
                </div>
                <button
                  type="button"
                  onClick={handleCopyEmail}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
                >
                  {copiedEmail ? (
                    <>
                      <Check className="w-3.5 h-3.5 text-emerald-600" />
                      Copié
                    </>
                  ) : (
                    <>
                      <Copy className="w-3.5 h-3.5" />
                      Copier
                    </>
                  )}
                </button>
              </div>
              <div className="flex items-center justify-between text-xs text-slate-500 pt-2 border-t border-slate-200">
                <span>Source : {band.sourceLabel}</span>
                {band.sourceUrl && (
                  <a
                    href={band.sourceUrl}
                    target="_blank"
                    rel="noreferrer"
                    className="inline-flex items-center gap-1 text-[#B91C1C] hover:underline font-medium"
                  >
                    Voir la source
                    <ExternalLink className="w-3 h-3" />
                  </a>
                )}
              </div>

              <div className="flex items-start justify-between gap-3 pt-2 border-t border-slate-200 text-xs">
                <div className="space-y-0.5">
                  <div className="flex items-center gap-2">
                    <span className="text-slate-500">Activité :</span>
                    <span
                      className={`font-semibold ${
                        ACTIVITY_TEXT_STYLE[band.activityStatus ?? 'inconnu']
                      }`}
                    >
                      {getActivityStatusLabel(band.activityStatus)}
                    </span>
                    {band.lastActivityDate && (
                      <span className="font-mono text-slate-700">
                        {formatIsoDateFr(band.lastActivityDate)}
                      </span>
                    )}
                  </div>
                  {band.activityNote && (
                    <div className="text-[11px] text-slate-500">{band.activityNote}</div>
                  )}
                  {band.activityCheckedAt && (
                    <div className="text-[11px] text-slate-400">
                      Analysé le {formatIsoDateFr(band.activityCheckedAt)}
                    </div>
                  )}
                </div>
                {onReanalyzeBand && (
                  <button
                    type="button"
                    disabled={checkingActivity}
                    onClick={async () => {
                      setCheckingActivity(true);
                      try {
                        await onReanalyzeBand(band.id);
                      } finally {
                        setCheckingActivity(false);
                      }
                    }}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-200 rounded hover:bg-slate-50 disabled:opacity-50 shrink-0"
                  >
                    <RefreshCw className={`w-3 h-3 ${checkingActivity ? 'animate-spin' : ''}`} />
                    {checkingActivity ? 'Analyse...' : 'Vérifier'}
                  </button>
                )}
              </div>
            </div>
          </section>

          <section className="space-y-3">
            <h3 className="text-sm font-semibold text-slate-900">Suivi de prospection</h3>
            <div className="grid grid-cols-1 gap-3">
              <div>
                <label htmlFor="drawer-status" className="block text-xs font-medium text-slate-600 mb-1">
                  Statut actuel
                </label>
                <select
                  id="drawer-status"
                  value={status}
                  onChange={(e) => setStatus(e.target.value as OutreachStatus)}
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-[#B91C1C]/20 focus:border-[#B91C1C]"
                >
                  {STATUS_OPTIONS.map((opt) => (
                    <option key={opt} value={opt}>
                      {opt}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label htmlFor="drawer-notes" className="block text-xs font-medium text-slate-600 mb-1">
                  Notes studio / historique
                </label>
                <textarea
                  id="drawer-notes"
                  rows={3}
                  value={notes}
                  onChange={(e) => setNotes(e.target.value)}
                  placeholder="Ex : Envoyé lien démo mixage metal, relance prévue dans 10 jours..."
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-200 rounded-md focus:outline-none focus:ring-2 focus:ring-[#B91C1C]/20 focus:border-[#B91C1C]"
                />
              </div>
              <div className="flex justify-end">
                <button
                  type="button"
                  disabled={saving}
                  onClick={handleSaveNotes}
                  className="px-4 py-2 text-xs font-semibold text-white bg-slate-900 rounded-md hover:bg-slate-800 transition-colors disabled:opacity-60"
                >
                  {saving ? 'Enregistrement...' : 'Enregistrer le suivi'}
                </button>
              </div>
            </div>
          </section>

          <section className="space-y-3 pt-2 border-t border-slate-200">
            <div className="flex items-center justify-between gap-2">
              <h3 className="text-sm font-semibold text-slate-900">Email personnalisé pour {band.name}</h3>
              <div className="flex items-center gap-1 p-0.5 bg-slate-100 rounded-md">
                {(['fr', 'nl', 'en'] as const).map((code) => (
                  <button
                    key={code}
                    type="button"
                    onClick={() => setLang(code)}
                    className={`px-2.5 py-1 text-xs font-medium rounded transition-colors uppercase ${
                      lang === code ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {code}
                  </button>
                ))}
              </div>
            </div>

            <div className="space-y-2.5">
              <div>
                <label htmlFor="drawer-email-subject" className="block text-xs font-medium text-slate-600 mb-1">
                  Objet
                </label>
                <input
                  id="drawer-email-subject"
                  type="text"
                  value={draftSubject}
                  onChange={(e) => setDraftSubject(e.target.value)}
                  className="w-full px-3 py-1.5 text-xs font-medium bg-white border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
                />
              </div>

              <div>
                <div className="flex items-center justify-between mb-1">
                  <label htmlFor="drawer-email-body" className="text-xs font-medium text-slate-600">
                    Message (personnalisé avec « {band.name} »)
                  </label>
                  {(draftSubject !== computedPitch.subject || draftBody !== computedPitch.body) && (
                    <button
                      type="button"
                      onClick={() => {
                        setDraftSubject(computedPitch.subject);
                        setDraftBody(computedPitch.body);
                      }}
                      className="inline-flex items-center gap-1 text-[11px] text-slate-500 hover:text-slate-800"
                    >
                      <RotateCcw className="w-3 h-3" />
                      Réinitialiser
                    </button>
                  )}
                </div>
                <textarea
                  id="drawer-email-body"
                  rows={12}
                  value={draftBody}
                  onChange={(e) => setDraftBody(e.target.value)}
                  className="w-full px-3 py-2 text-xs leading-relaxed bg-[#F8F9FA] border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-[#B91C1C]"
                />
              </div>
            </div>

            {sendFeedback && (
              <div
                role={sendFeedback.type === 'err' ? 'alert' : 'status'}
                className={`p-2.5 text-xs font-medium rounded-lg border ${
                  sendFeedback.type === 'ok'
                    ? 'text-emerald-800 bg-emerald-50 border-emerald-200'
                    : 'text-red-800 bg-red-50 border-red-200'
                }`}
              >
                {sendFeedback.text}
              </div>
            )}

            {!m365Connected && links.mailtoTooLong && (
              <div className="p-2.5 text-xs text-amber-900 bg-amber-50 border border-amber-200 rounded-lg flex items-start gap-2">
                <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                <span>
                  Pour Outlook Desktop sous Windows, le texte est copié automatiquement dans votre presse-papiers
                  (faites <span className="font-mono font-semibold">Ctrl+V</span> dans le message). Sur{' '}
                  <strong>Outlook Web</strong>, tout est pré-rempli automatiquement.
                </span>
              </div>
            )}

            <div className="flex flex-wrap items-center gap-2.5">
              {m365Connected && onSendViaM365 ? (
                <button
                  type="button"
                  disabled={sendingM365}
                  onClick={handleDirectSendM365}
                  className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-[#B91C1C] rounded-md hover:bg-[#991B1B] transition-colors disabled:opacity-60"
                >
                  <Send className="w-3.5 h-3.5" />
                  {sendingM365 ? 'Envoi via Microsoft 365...' : 'Envoyer via Microsoft 365'}
                </button>
              ) : (
                m365Configured &&
                onConnectM365 && (
                  <button
                    type="button"
                    onClick={onConnectM365}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-slate-900 rounded-md hover:bg-slate-800 transition-colors"
                  >
                    <Mail className="w-3.5 h-3.5" />
                    Connecter Microsoft 365
                  </button>
                )
              )}

              <button
                type="button"
                onClick={handleCopyPitch}
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-800 bg-white border border-slate-200 rounded-md hover:bg-slate-50 transition-colors"
              >
                {copiedPitch ? <Check className="w-3.5 h-3.5 text-emerald-600" /> : <Copy className="w-3.5 h-3.5" />}
                {copiedPitch ? 'Texte copié' : 'Copier le message'}
              </button>

              <a
                href={links.outlookWebHref}
                target="_blank"
                rel="noreferrer"
                onClick={handleAutoMarkContacted}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-slate-900 bg-white border border-slate-300 rounded-md hover:bg-slate-50 transition-colors"
              >
                <ExternalLink className="w-3.5 h-3.5" />
                Outlook Web
              </a>

              {links.mailtoTooLong ? (
                <a
                  href={links.mailtoCompactHref}
                  onClick={() => {
                    navigator.clipboard.writeText(draftBody).catch(() => {});
                    setCopiedPitch(true);
                    setTimeout(() => setCopiedPitch(false), 2500);
                    handleAutoMarkContacted();
                  }}
                  className={`inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold rounded-md transition-colors ${
                    m365Connected
                      ? 'text-slate-900 bg-white border border-slate-300 hover:bg-slate-50'
                      : 'text-white bg-[#B91C1C] hover:bg-[#991B1B]'
                  }`}
                >
                  <Mail className="w-3.5 h-3.5" />
                  Copier &amp; ouvrir Outlook
                </a>
              ) : (
                <a
                  href={links.mailtoHref}
                  onClick={handleAutoMarkContacted}
                  className={`inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold rounded-md transition-colors ${
                    m365Connected
                      ? 'text-slate-900 bg-white border border-slate-300 hover:bg-slate-50'
                      : 'text-white bg-[#B91C1C] hover:bg-[#991B1B]'
                  }`}
                >
                  <Mail className="w-3.5 h-3.5" />
                  Ouvrir dans Outlook
                </a>
              )}
            </div>
          </section>
        </div>

        <div className="px-6 py-3 border-t border-slate-200 bg-[#F8F9FA] flex items-center justify-between">
          <span className="text-xs text-slate-500">Vérifié le {band.verifiedAt}</span>
          <button
            type="button"
            onClick={() => {
              onDeleteBand(band.id);
              onClose();
            }}
            className="inline-flex items-center gap-1.5 text-xs font-medium text-red-700 hover:text-red-900"
          >
            <Trash2 className="w-3.5 h-3.5" />
            Supprimer de la base
          </button>
        </div>
      </div>
    </div>
  );
};
