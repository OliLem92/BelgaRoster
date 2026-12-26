import React, { useState } from 'react';
import { Copy, Check, RotateCcw } from 'lucide-react';
import {
  buildProductionPitch,
  DEFAULT_BULK_EMAIL_BODY,
  DEFAULT_BULK_EMAIL_BODY_EN,
  DEFAULT_BULK_EMAIL_SUBJECT,
  DEFAULT_BULK_EMAIL_SUBJECT_EN,
  DEFAULT_INDIVIDUAL_EMAIL_BODY,
  DEFAULT_INDIVIDUAL_EMAIL_BODY_EN,
  DEFAULT_INDIVIDUAL_EMAIL_SUBJECT,
  DEFAULT_INDIVIDUAL_EMAIL_SUBJECT_EN,
} from '../utils/emailExtractor';
import type { BandRecord } from '../types/band';

interface OutreachTemplateViewProps {
  studioName: string;
  onChangeStudioName: (name: string) => void;
  outlookEmail: string;
  onChangeOutlookEmail: (email: string) => void;
  bulkSubject: string;
  onChangeBulkSubject: (subject: string) => void;
  bulkBody: string;
  onChangeBulkBody: (body: string) => void;
  bulkSubjectEn: string;
  onChangeBulkSubjectEn: (subject: string) => void;
  bulkBodyEn: string;
  onChangeBulkBodyEn: (body: string) => void;
  individualSubject: string;
  onChangeIndividualSubject: (subject: string) => void;
  individualBody: string;
  onChangeIndividualBody: (body: string) => void;
  individualSubjectEn: string;
  onChangeIndividualSubjectEn: (subject: string) => void;
  individualBodyEn: string;
  onChangeIndividualBodyEn: (body: string) => void;
  sampleBand: BandRecord;
}

export const OutreachTemplateView: React.FC<OutreachTemplateViewProps> = ({
  studioName,
  onChangeStudioName,
  outlookEmail,
  onChangeOutlookEmail,
  bulkSubject,
  onChangeBulkSubject,
  bulkBody,
  onChangeBulkBody,
  bulkSubjectEn,
  onChangeBulkSubjectEn,
  bulkBodyEn,
  onChangeBulkBodyEn,
  individualSubject,
  onChangeIndividualSubject,
  individualBody,
  onChangeIndividualBody,
  individualSubjectEn,
  onChangeIndividualSubjectEn,
  individualBodyEn,
  onChangeIndividualBodyEn,
  sampleBand,
}) => {
  const [mode, setMode] = useState<'individual' | 'bulk'>('individual');
  const [lang, setLang] = useState<'fr' | 'nl' | 'en'>('fr');
  const [bulkLang, setBulkLang] = useState<'fr' | 'en'>('fr');
  const [copied, setCopied] = useState(false);

  const preview = buildProductionPitch(
    sampleBand,
    studioName,
    lang,
    lang === 'en'
      ? { subject: individualSubjectEn, body: individualBodyEn }
      : { subject: individualSubject, body: individualBody }
  );

  const activeBulkSubject = bulkLang === 'en' ? bulkSubjectEn : bulkSubject;
  const activeBulkBody = bulkLang === 'en' ? bulkBodyEn : bulkBody;

  const handleCopy = async () => {
    if (mode === 'bulk') {
      await navigator.clipboard.writeText(`Objet : ${activeBulkSubject}\n\n${activeBulkBody}`);
    } else {
      await navigator.clipboard.writeText(`Objet: ${preview.subject}\n\n${preview.body}`);
    }
    setCopied(true);
    setTimeout(() => setCopied(false), 1800);
  };

  return (
    <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
      <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
        <h2 className="text-lg font-bold text-slate-900">Paramètres de votre studio</h2>
        <p className="text-xs text-slate-600 leading-relaxed">
          Configurez votre nom et votre adresse Outlook utilisés pour les envois groupés en Cci et les
          fiches individuelles personnalisées.
        </p>

        <div>
          <label htmlFor="studio-name-input" className="block text-xs font-medium text-slate-700 mb-1">
            Nom du studio / producteur
          </label>
          <input
            id="studio-name-input"
            type="text"
            value={studioName}
            onChange={(e) => onChangeStudioName(e.target.value)}
            placeholder="Ex : Olivier Lemaître"
            className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
          />
        </div>

        <div>
          <label htmlFor="outlook-email-input" className="block text-xs font-medium text-slate-700 mb-1">
            Adresse Outlook d’envoi (À / To en Cci)
          </label>
          <input
            id="outlook-email-input"
            type="email"
            value={outlookEmail}
            onChange={(e) => onChangeOutlookEmail(e.target.value)}
            placeholder="audio@olivierlemaitre.be"
            className="w-full px-3 py-2 text-sm font-mono border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
          />
        </div>

        <div className="pt-3 border-t border-slate-200 space-y-2 text-xs text-slate-600">
          <div className="font-semibold text-slate-900">Variables dynamiques disponibles</div>
          <p>
            • Dans le modèle de <strong>fiche individuelle</strong>, utilisez{' '}
            <code className="px-1.5 py-0.5 bg-slate-100 rounded font-mono text-slate-900">
              {'{{nom_groupe}}'}
            </code>{' '}
            (en français) ou{' '}
            <code className="px-1.5 py-0.5 bg-slate-100 rounded font-mono text-slate-900">
              {'{{band_name}}'}
            </code>{' '}
            (en anglais) pour insérer automatiquement le nom du groupe.
          </p>
          <p>
            • Dans l’<strong>envoi groupé (Cci)</strong>, les versions FR et EN utilisent une salutation
            générique (<span className="font-medium">Hello,</span>) pour contacter plusieurs groupes en copie cachée.
          </p>
        </div>
      </div>

      <div className="lg:col-span-2 bg-white border border-slate-200 rounded-xl p-6 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-lg font-bold text-slate-900">
              {mode === 'bulk' ? 'Modèle d’envoi groupé (Outlook Cci)' : 'Modèle de fiche individuelle'}
            </h2>
            <p className="text-xs text-slate-500">
              {mode === 'bulk'
                ? 'Ce texte est utilisé automatiquement lors de vos envois groupés en Cci (FR ou EN).'
                : `Personnalisé automatiquement pour chaque groupe (aperçu : ${sampleBand.name}).`}
            </p>
          </div>

          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
            <button
              type="button"
              onClick={() => setMode('individual')}
              className={`px-3 py-1 text-xs font-medium rounded-md transition-colors ${
                mode === 'individual' ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Fiche individuelle
            </button>
            <button
              type="button"
              onClick={() => setMode('bulk')}
              className={`px-3 py-1 text-xs font-medium rounded-md transition-colors ${
                mode === 'bulk' ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Envoi groupé (Cci)
            </button>
          </div>
        </div>

        {mode === 'bulk' ? (
          <div className="space-y-3">
            <div className="flex items-center justify-end">
              <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
                {(['fr', 'en'] as const).map((code) => (
                  <button
                    key={code}
                    type="button"
                    onClick={() => setBulkLang(code)}
                    className={`px-3 py-1 text-xs font-medium rounded-md transition-colors ${
                      bulkLang === code ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {code === 'fr' ? 'Français' : 'English'}
                  </button>
                ))}
              </div>
            </div>

            <div>
              <label htmlFor="template-bulk-subject" className="block text-xs font-medium text-slate-700 mb-1">
                Objet par défaut ({bulkLang === 'en' ? 'English' : 'Français'})
              </label>
              <input
                id="template-bulk-subject"
                type="text"
                value={activeBulkSubject}
                onChange={(e) =>
                  bulkLang === 'en'
                    ? onChangeBulkSubjectEn(e.target.value)
                    : onChangeBulkSubject(e.target.value)
                }
                className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
              />
            </div>

            <div>
              <label htmlFor="template-bulk-body" className="block text-xs font-medium text-slate-700 mb-1">
                Message type (sauvegardé automatiquement)
              </label>
              <textarea
                id="template-bulk-body"
                rows={15}
                value={activeBulkBody}
                onChange={(e) =>
                  bulkLang === 'en'
                    ? onChangeBulkBodyEn(e.target.value)
                    : onChangeBulkBody(e.target.value)
                }
                className="w-full px-3 py-2.5 text-sm leading-relaxed border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
              />
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2">
              <button
                type="button"
                onClick={() => {
                  if (bulkLang === 'en') {
                    onChangeBulkSubjectEn(DEFAULT_BULK_EMAIL_SUBJECT_EN);
                    onChangeBulkBodyEn(DEFAULT_BULK_EMAIL_BODY_EN);
                  } else {
                    onChangeBulkSubject(DEFAULT_BULK_EMAIL_SUBJECT);
                    onChangeBulkBody(DEFAULT_BULK_EMAIL_BODY);
                  }
                }}
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-600 hover:text-slate-900"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Restaurer le modèle d’origine
              </button>

              <button
                type="button"
                onClick={handleCopy}
                className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-slate-900 rounded-md hover:bg-slate-800 transition-colors"
              >
                {copied ? <Check className="w-3.5 h-3.5 text-emerald-400" /> : <Copy className="w-3.5 h-3.5" />}
                {copied ? 'Modèle copié' : 'Copier le modèle'}
              </button>
            </div>
          </div>
        ) : (
          <div className="space-y-4">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs text-slate-500">
                La variable{' '}
                <code className="font-mono text-slate-800">
                  {lang === 'en' ? '{{band_name}}' : '{{nom_groupe}}'}
                </code>{' '}
                est remplacée automatiquement à l’ouverture d’une fiche.
              </span>
              <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg shrink-0">
                {(['fr', 'nl', 'en'] as const).map((code) => (
                  <button
                    key={code}
                    type="button"
                    onClick={() => setLang(code)}
                    className={`px-3 py-1 text-xs font-medium rounded-md transition-colors uppercase ${
                      lang === code ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {code === 'fr' ? 'Français' : code === 'nl' ? 'Nederlands' : 'English'}
                  </button>
                ))}
              </div>
            </div>

            {(lang === 'fr' || lang === 'en') && (
              <div className="space-y-3">
                <div>
                  <label
                    htmlFor="template-individual-subject"
                    className="block text-xs font-medium text-slate-700 mb-1"
                  >
                    Objet type (supporte {lang === 'en' ? '{{band_name}}' : '{{nom_groupe}}'})
                  </label>
                  <input
                    id="template-individual-subject"
                    type="text"
                    value={lang === 'en' ? individualSubjectEn : individualSubject}
                    onChange={(e) =>
                      lang === 'en'
                        ? onChangeIndividualSubjectEn(e.target.value)
                        : onChangeIndividualSubject(e.target.value)
                    }
                    className="w-full px-3 py-2 text-sm border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
                  />
                </div>

                <div>
                  <label
                    htmlFor="template-individual-body"
                    className="block text-xs font-medium text-slate-700 mb-1"
                  >
                    Message type individuel ({lang === 'en' ? 'English' : 'Français'} — sauvegardé automatiquement)
                  </label>
                  <textarea
                    id="template-individual-body"
                    rows={12}
                    value={lang === 'en' ? individualBodyEn : individualBody}
                    onChange={(e) =>
                      lang === 'en'
                        ? onChangeIndividualBodyEn(e.target.value)
                        : onChangeIndividualBody(e.target.value)
                    }
                    className="w-full px-3 py-2.5 text-sm leading-relaxed border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
                  />
                </div>
              </div>
            )}

            <div className="rounded-lg p-5 bg-[#F8F9FA] border border-slate-200 space-y-2.5">
              <div className="text-[11px] uppercase tracking-wide font-semibold text-slate-500">
                Aperçu appliqué à « {sampleBand.name} »
              </div>
              <div className="text-sm font-semibold text-slate-900">Objet : {preview.subject}</div>
              <pre className="whitespace-pre-wrap font-sans text-xs sm:text-sm leading-relaxed text-slate-700">
                {preview.body}
              </pre>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2">
              {lang === 'fr' || lang === 'en' ? (
                <button
                  type="button"
                  onClick={() => {
                    if (lang === 'en') {
                      onChangeIndividualSubjectEn(DEFAULT_INDIVIDUAL_EMAIL_SUBJECT_EN);
                      onChangeIndividualBodyEn(DEFAULT_INDIVIDUAL_EMAIL_BODY_EN);
                    } else {
                      onChangeIndividualSubject(DEFAULT_INDIVIDUAL_EMAIL_SUBJECT);
                      onChangeIndividualBody(DEFAULT_INDIVIDUAL_EMAIL_BODY);
                    }
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-600 hover:text-slate-900"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  Restaurer le modèle d’origine
                </button>
              ) : (
                <span />
              )}

              <button
                type="button"
                onClick={handleCopy}
                className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-slate-900 rounded-md hover:bg-slate-800 transition-colors"
              >
                {copied ? <Check className="w-3.5 h-3.5 text-emerald-400" /> : <Copy className="w-3.5 h-3.5" />}
                {copied ? 'Aperçu copié' : 'Copier l’aperçu'}
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
