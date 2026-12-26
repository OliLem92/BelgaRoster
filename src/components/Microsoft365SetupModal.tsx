import React, { useState } from 'react';
import { X, Copy, Check, ExternalLink } from 'lucide-react';

interface Microsoft365SetupModalProps {
  open: boolean;
  onClose: () => void;
  configured: boolean;
  redirectUri?: string;
  onConnect?: () => void;
}

export const Microsoft365SetupModal: React.FC<Microsoft365SetupModalProps> = ({
  open,
  onClose,
  configured,
  redirectUri,
  onConnect,
}) => {
  const [copiedUri, setCopiedUri] = useState(false);

  if (!open) return null;

  const currentCallbackUrl = redirectUri || `${window.location.origin}/auth/callback`;

  const handleCopyUri = async () => {
    await navigator.clipboard.writeText(currentCallbackUrl);
    setCopiedUri(true);
    setTimeout(() => setCopiedUri(false), 1800);
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/40 p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Configuration Microsoft 365"
    >
      <div className="w-full max-w-2xl max-h-[90vh] bg-white border border-slate-200 rounded-xl shadow-lg flex flex-col overflow-hidden">
        <div className="flex items-center justify-between px-6 py-4 border-b border-slate-200">
          <div>
            <h2 className="text-lg font-bold text-slate-900">
              Automatisation Microsoft 365 (Entra ID)
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              {configured
                ? 'Les clés Microsoft 365 sont détectées sur le serveur.'
                : 'Configurez votre application dans Microsoft Entra ID puis ajoutez vos clés dans AI Studio.'}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Fermer la fenêtre Microsoft 365"
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded-md hover:bg-slate-100"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-6 space-y-4 text-xs sm:text-sm text-slate-700">
          <div className="p-3.5 bg-[#F8F9FA] border border-slate-200 rounded-lg space-y-2">
            <div className="font-semibold text-slate-900">
              1. Créer l’application dans Microsoft Entra ID
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              Connectez-vous en Global Admin sur{' '}
              <a
                href="https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade"
                target="_blank"
                rel="noreferrer"
                className="inline-flex items-center gap-1 text-[#B91C1C] font-medium hover:underline"
              >
                entra.microsoft.com (Inscriptions d’applications)
                <ExternalLink className="w-3 h-3" />
              </a>{' '}
              puis cliquez sur <strong>Nouvelle inscription</strong> (type de compte :{' '}
              <em>Annuaire organisationnel uniquement / Single tenant</em>).
            </p>
          </div>

          <div className="p-3.5 bg-[#F8F9FA] border border-slate-200 rounded-lg space-y-2">
            <div className="font-semibold text-slate-900">
              2. Ajouter l’URI de redirection Web (Authentication → Web)
            </div>
            <div className="flex items-center justify-between gap-2 bg-white border border-slate-200 rounded-md px-3 py-2">
              <code className="font-mono text-xs text-slate-900 break-all">{currentCallbackUrl}</code>
              <button
                type="button"
                onClick={handleCopyUri}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-700 bg-slate-50 border border-slate-200 rounded hover:bg-slate-100 shrink-0"
              >
                {copiedUri ? <Check className="w-3.5 h-3.5 text-emerald-600" /> : <Copy className="w-3.5 h-3.5" />}
                {copiedUri ? 'Copié' : 'Copier'}
              </button>
            </div>
          </div>

          <div className="p-3.5 bg-[#F8F9FA] border border-slate-200 rounded-lg space-y-1.5">
            <div className="font-semibold text-slate-900">
              3. Autorisations Microsoft Graph (API permissions → Delegated)
            </div>
            <p className="text-xs text-slate-600">
              Ajoutez les autorisations déléguées :{' '}
              <code className="font-mono text-slate-900">User.Read</code>,{' '}
              <code className="font-mono text-slate-900">Mail.Read</code>,{' '}
              <code className="font-mono text-slate-900">Mail.Send</code>,{' '}
              <code className="font-mono text-slate-900">offline_access</code>, puis cliquez sur{' '}
              <strong>Accorder le consentement administrateur</strong>.
            </p>
          </div>

          <div className="p-3.5 bg-[#F8F9FA] border border-slate-200 rounded-lg space-y-1.5">
            <div className="font-semibold text-slate-900">
              4. Copier les clés dans AI Studio (Settings → Secrets)
            </div>
            <ul className="text-xs text-slate-600 space-y-1 font-mono">
              <li>• MICROSOFT_TENANT_ID (ID de l’annuaire / locataire)</li>
              <li>• MICROSOFT_CLIENT_ID (ID d’application / client)</li>
              <li>• MICROSOFT_CLIENT_SECRET (Valeur du secret client)</li>
            </ul>
          </div>
        </div>

        <div className="px-6 py-3.5 border-t border-slate-200 bg-[#F8F9FA] flex justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-md hover:bg-slate-50"
          >
            Fermer
          </button>
          {configured && onConnect && (
            <button
              type="button"
              onClick={onConnect}
              className="px-4 py-2 text-xs font-semibold text-white bg-[#B91C1C] rounded-md hover:bg-[#991B1B]"
            >
              Connecter Microsoft 365 maintenant
            </button>
          )}
        </div>
      </div>
    </div>
  );
};
