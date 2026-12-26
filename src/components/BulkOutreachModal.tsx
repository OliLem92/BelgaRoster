import React, { useMemo, useState } from 'react';
import { X, Mail, Copy, Check, ExternalLink, AlertTriangle, RotateCcw, Send } from 'lucide-react';
import type { BandRecord } from '../types/band';
import type { Microsoft365SendPayload } from '../utils/microsoft365';
import {
  buildOutlookComposeLinks,
  DEFAULT_BULK_EMAIL_BODY,
  DEFAULT_BULK_EMAIL_BODY_EN,
  DEFAULT_BULK_EMAIL_SUBJECT,
  DEFAULT_BULK_EMAIL_SUBJECT_EN,
} from '../utils/emailExtractor';

interface BulkOutreachModalProps {
  open: boolean;
  bands: BandRecord[];
  outlookEmail: string;
  subjectFr: string;
  bodyFr: string;
  subjectEn: string;
  bodyEn: string;
  m365Connected?: boolean;
  m365Configured?: boolean;
  onConnectM365?: () => void;
  onSendViaM365?: (payload: Microsoft365SendPayload) => Promise<void>;
  onChangeOutlookEmail: (val: string) => void;
  onChangeSubjectFr: (val: string) => void;
  onChangeBodyFr: (val: string) => void;
  onChangeSubjectEn: (val: string) => void;
  onChangeBodyEn: (val: string) => void;
  onRemoveBand: (id: string) => void;
  onMarkContacted: (ids: string[]) => Promise<void>;
  onClose: () => void;
}

export const BulkOutreachModal: React.FC<BulkOutreachModalProps> = ({
  open,
  bands,
  outlookEmail,
  subjectFr,
  bodyFr,
  subjectEn,
  bodyEn,
  m365Connected = false,
  m365Configured = false,
  onConnectM365,
  onSendViaM365,
  onChangeOutlookEmail,
  onChangeSubjectFr,
  onChangeBodyFr,
  onChangeSubjectEn,
  onChangeBodyEn,
  onRemoveBand,
  onMarkContacted,
  onClose,
}) => {
  const [lang, setLang] = useState<'fr' | 'en'>('fr');
  const [markAsContacted, setMarkAsContacted] = useState(true);
  const [copiedBcc, setCopiedBcc] = useState(false);
  const [copiedBody, setCopiedBody] = useState(false);
  const [marking, setMarking] = useState(false);
  const [sendingM365, setSendingM365] = useState(false);
  const [actionDone, setActionDone] = useState('');
  const [sendError, setSendError] = useState('');

  const subject = lang === 'en' ? subjectEn : subjectFr;
  const body = lang === 'en' ? bodyEn : bodyFr;
  const onChangeSubject = lang === 'en' ? onChangeSubjectEn : onChangeSubjectFr;
  const onChangeBody = lang === 'en' ? onChangeBodyEn : onChangeBodyFr;

  const links = useMemo(
    () =>
      buildOutlookComposeLinks({
        to: outlookEmail,
        bccEmails: bands.map((b) => b.email),
        subject,
        body,
      }),
    [outlookEmail, bands, subject, body]
  );

  if (!open) return null;

  const handleCopyBcc = async () => {
    await navigator.clipboard.writeText(links.bccHeaderValue);
    setCopiedBcc(true);
    setTimeout(() => setCopiedBcc(false), 1800);
  };

  const handleCopyMessage = async () => {
    await navigator.clipboard.writeText(`Objet : ${subject}\n\n${body}`);
    setCopiedBody(true);
    setTimeout(() => setCopiedBody(false), 1800);
  };

  const handleTriggerMarkContacted = async () => {
    if (!markAsContacted || bands.length === 0) return;
    setMarking(true);
    try {
      await onMarkContacted(bands.map((b) => b.id));
      setActionDone(`${bands.length} groupe(s) passé(s) au statut « Contacté ».`);
    } finally {
      setMarking(false);
    }
  };

  const handleMarkOnly = async () => {
    if (bands.length === 0) return;
    setMarking(true);
    try {
      await onMarkContacted(bands.map((b) => b.id));
      setActionDone(`${bands.length} groupe(s) marqué(s) « Contacté ».`);
      setTimeout(() => {
        setActionDone('');
        onClose();
      }, 900);
    } finally {
      setMarking(false);
    }
  };

  const handleDirectSendM365 = async () => {
    if (!onSendViaM365 || bands.length === 0) return;
    setSendingM365(true);
    setSendError('');
    setActionDone('');
    try {
      await onSendViaM365({
        to: outlookEmail,
        bccEmails: bands.map((b) => b.email),
        subject,
        body,
        bandIds: bands.map((b) => b.id),
      });
      setActionDone(
        `Email Cci envoyé via Microsoft 365 à ${bands.length} groupe(s) et statuts mis à jour.`
      );
      setTimeout(() => {
        setActionDone('');
        onClose();
      }, 1200);
    } catch (err) {
      setSendError(
        err instanceof Error ? err.message : "Échec de l'envoi groupé via Microsoft 365."
      );
    } finally {
      setSendingM365(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/40 p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Envoi groupé via Outlook en Cci"
    >
      <div className="w-full max-w-3xl max-h-[90vh] bg-white border border-slate-200 rounded-xl shadow-lg flex flex-col overflow-hidden">
        <div className="flex items-center justify-between px-6 py-4 border-b border-slate-200 shrink-0 gap-3">
          <div>
            <h2 className="text-lg font-bold text-slate-900">
              Envoi groupé via Outlook (Cci / Bcc)
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Tous les groupes sélectionnés sont placés en copie cachée (Cci) : aucun destinataire ne voit les autres.
            </p>
          </div>
          <div className="flex items-center gap-3 shrink-0">
            <div className="flex items-center gap-1 p-0.5 bg-slate-100 rounded-md">
              {(['fr', 'en'] as const).map((code) => (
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
            <button
              type="button"
              onClick={onClose}
              aria-label="Fermer la fenêtre d'envoi groupé"
              className="p-1.5 text-slate-500 hover:text-slate-900 rounded-md hover:bg-slate-100"
            >
              <X className="w-5 h-5" />
            </button>
          </div>
        </div>

        <div className="flex-1 overflow-y-auto p-6 space-y-5">
          {bands.length === 0 ? (
            <div className="p-6 text-center text-sm text-slate-600 bg-[#F8F9FA] border border-slate-200 rounded-lg">
              Aucun groupe sélectionné. Cochez au moins un groupe dans la base de données pour préparer un envoi.
            </div>
          ) : (
            <>
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label htmlFor="bulk-to-email" className="block text-xs font-medium text-slate-700 mb-1">
                    À (To) — votre adresse Outlook
                  </label>
                  <input
                    id="bulk-to-email"
                    type="email"
                    value={outlookEmail}
                    onChange={(e) => onChangeOutlookEmail(e.target.value)}
                    placeholder="audio@olivierlemaitre.be"
                    className="w-full px-3 py-2 text-sm font-mono border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
                  />
                </div>

                <div>
                  <label htmlFor="bulk-subject" className="block text-xs font-medium text-slate-700 mb-1">
                    Objet de l’email ({lang.toUpperCase()})
                  </label>
                  <input
                    id="bulk-subject"
                    type="text"
                    value={subject}
                    onChange={(e) => onChangeSubject(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
                  />
                </div>
              </div>

              <div className="space-y-2">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-xs font-medium text-slate-700">
                    Destinataires en Cci ({bands.length})
                  </span>
                  <button
                    type="button"
                    onClick={handleCopyBcc}
                    className="inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded hover:bg-slate-50"
                  >
                    {copiedBcc ? (
                      <>
                        <Check className="w-3.5 h-3.5 text-emerald-600" />
                        Cci copiés
                      </>
                    ) : (
                      <>
                        <Copy className="w-3.5 h-3.5" />
                        Copier les emails Cci
                      </>
                    )}
                  </button>
                </div>

                <div className="max-h-28 overflow-y-auto p-2.5 bg-[#F8F9FA] border border-slate-200 rounded-lg flex flex-wrap gap-1.5">
                  {bands.map((b) => (
                    <span
                      key={b.id}
                      className="inline-flex items-center gap-1.5 px-2 py-1 text-xs bg-white border border-slate-200 rounded text-slate-800"
                    >
                      <span className="font-medium">{b.name}</span>
                      <span className="font-mono text-[11px] text-slate-500">{b.email}</span>
                      <button
                        type="button"
                        onClick={() => onRemoveBand(b.id)}
                        aria-label={`Retirer ${b.name} de l'envoi`}
                        className="text-slate-400 hover:text-[#B91C1C]"
                      >
                        <X className="w-3 h-3" />
                      </button>
                    </span>
                  ))}
                </div>
              </div>

              {links.mailtoTooLong && (
                <div className="p-3 text-xs text-amber-900 bg-amber-50 border border-amber-200 rounded-lg flex items-start gap-2.5">
                  <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                  <div>
                    <span className="font-semibold">Texte long pour Outlook Desktop :</span>{' '}
                    pour éviter que Windows ne tronque le message, utilisez{' '}
                    <strong>Outlook Web (Microsoft 365)</strong> (tout est pré-rempli), ou cliquez sur{' '}
                    <strong>Copier le texte &amp; ouvrir Outlook</strong> (les Cci et l’objet sont pré-remplis,
                    il suffira de faire <span className="font-mono font-semibold">Ctrl+V</span> dans le corps du mail).
                  </div>
                </div>
              )}

              <div className="space-y-1.5">
                <div className="flex items-center justify-between gap-2">
                  <label htmlFor="bulk-body" className="text-xs font-medium text-slate-700">
                    Contenu du message ({lang === 'en' ? 'English' : 'Français'})
                  </label>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        if (lang === 'en') {
                          onChangeSubjectEn(DEFAULT_BULK_EMAIL_SUBJECT_EN);
                          onChangeBodyEn(DEFAULT_BULK_EMAIL_BODY_EN);
                        } else {
                          onChangeSubjectFr(DEFAULT_BULK_EMAIL_SUBJECT);
                          onChangeBodyFr(DEFAULT_BULK_EMAIL_BODY);
                        }
                      }}
                      className="inline-flex items-center gap-1 text-xs text-slate-500 hover:text-slate-800"
                    >
                      <RotateCcw className="w-3 h-3" />
                      Modèle d’origine
                    </button>
                    <button
                      type="button"
                      onClick={handleCopyMessage}
                      className="inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded hover:bg-slate-50"
                    >
                      {copiedBody ? (
                        <>
                          <Check className="w-3.5 h-3.5 text-emerald-600" />
                          Copié
                        </>
                      ) : (
                        <>
                          <Copy className="w-3.5 h-3.5" />
                          Copier le message
                        </>
                      )}
                    </button>
                  </div>
                </div>

                <textarea
                  id="bulk-body"
                  rows={11}
                  value={body}
                  onChange={(e) => onChangeBody(e.target.value)}
                  className="w-full px-3 py-2.5 text-xs sm:text-sm leading-relaxed border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
                />
              </div>

              <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={markAsContacted}
                  onChange={(e) => setMarkAsContacted(e.target.checked)}
                  className="w-4 h-4 accent-[#B91C1C]"
                />
                <span>
                  Passer automatiquement ces {bands.length} groupe(s) au statut « Contacté » lors de l’ouverture d’Outlook
                </span>
              </label>

              {sendError && (
                <div role="alert" className="p-2.5 text-xs font-medium text-red-800 bg-red-50 border border-red-200 rounded-md">
                  {sendError}
                </div>
              )}

              {actionDone && (
                <div className="p-2.5 text-xs font-medium text-emerald-800 bg-emerald-50 border border-emerald-200 rounded-md">
                  {actionDone}
                </div>
              )}
            </>
          )}
        </div>

        <div className="px-6 py-4 border-t border-slate-200 bg-[#F8F9FA] flex flex-wrap items-center justify-between gap-3 shrink-0">
          <button
            type="button"
            disabled={bands.length === 0 || marking || sendingM365}
            onClick={handleMarkOnly}
            className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-md hover:bg-slate-50 disabled:opacity-50"
          >
            Marquer « Contacté » uniquement
          </button>

          <div className="flex flex-wrap items-center gap-2.5">
            {bands.length > 0 && (
              <>
                {m365Connected && onSendViaM365 ? (
                  <button
                    type="button"
                    disabled={sendingM365}
                    onClick={handleDirectSendM365}
                    className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-[#B91C1C] rounded-md hover:bg-[#991B1B] transition-colors disabled:opacity-60"
                  >
                    <Send className="w-3.5 h-3.5" />
                    {sendingM365
                      ? 'Envoi via Microsoft 365...'
                      : `Envoyer via Microsoft 365 (Cci · ${bands.length})`}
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

                <a
                  href={links.outlookWebHref}
                  target="_blank"
                  rel="noreferrer"
                  onClick={handleTriggerMarkContacted}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-slate-900 bg-white border border-slate-300 rounded-md hover:bg-slate-50 transition-colors"
                >
                  <ExternalLink className="w-3.5 h-3.5" />
                  Outlook Web (Microsoft 365)
                </a>
                {links.mailtoTooLong ? (
                  <a
                    href={links.mailtoCompactHref}
                    onClick={() => {
                      navigator.clipboard.writeText(body).catch(() => {});
                      setCopiedBody(true);
                      setTimeout(() => setCopiedBody(false), 2500);
                      void handleTriggerMarkContacted();
                    }}
                    className={`inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold rounded-md transition-colors ${
                      m365Connected
                        ? 'text-slate-900 bg-white border border-slate-300 hover:bg-slate-50'
                        : 'text-white bg-[#B91C1C] hover:bg-[#991B1B]'
                    }`}
                  >
                    <Mail className="w-3.5 h-3.5" />
                    Copier le texte &amp; ouvrir Outlook (Cci)
                  </a>
                ) : (
                  <a
                    href={links.mailtoHref}
                    onClick={handleTriggerMarkContacted}
                    className={`inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold rounded-md transition-colors ${
                      m365Connected
                        ? 'text-slate-900 bg-white border border-slate-300 hover:bg-slate-50'
                        : 'text-white bg-[#B91C1C] hover:bg-[#991B1B]'
                    }`}
                  >
                    <Mail className="w-3.5 h-3.5" />
                    Ouvrir dans Outlook (Cci)
                  </a>
                )}
              </>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
