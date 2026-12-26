import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Download,
  Upload,
  Plus,
  Search,
  Copy,
  Check,
  ExternalLink,
  FileSpreadsheet,
  SlidersHorizontal,
  Mail,
  RefreshCw,
  LogOut,
  Settings,
  Bell,
  CheckCheck,
  X,
} from 'lucide-react';
import type {
  ActivityStatus,
  ActivityTimeFilter,
  BandRecord,
  BandTier,
  GenreCategory,
  OutreachStatus,
  RegionBelgium,
} from './types/band';
import { VERIFIED_BELGIAN_BANDS } from './data/verifiedBelgianBands';
import {
  DEFAULT_BULK_EMAIL_BODY,
  DEFAULT_BULK_EMAIL_BODY_EN,
  DEFAULT_BULK_EMAIL_SUBJECT,
  DEFAULT_BULK_EMAIL_SUBJECT_EN,
  DEFAULT_INDIVIDUAL_EMAIL_BODY,
  DEFAULT_INDIVIDUAL_EMAIL_BODY_EN,
  DEFAULT_INDIVIDUAL_EMAIL_SUBJECT,
  DEFAULT_INDIVIDUAL_EMAIL_SUBJECT_EN,
  DEFAULT_OUTLOOK_EMAIL,
  filterBands,
  isRockOrMetalGenre,
  sortBandsByRecentActivity,
  sortBandsWithRockMetalPriority,
} from './utils/emailExtractor';
import {
  formatIsoDateFr,
  getActivityStatusLabel,
  matchesActivityTimeFilter,
} from './utils/activityAnalyzer';
import { exportBandsToCsv, exportBandsToExcel, parseImportedSpreadsheet } from './utils/excelExport';
import {
  isTrustedOAuthOrigin,
  type MatchedReplyPayload,
  type Microsoft365SendPayload,
  type Microsoft365Status,
  type ReplyNotification,
} from './utils/microsoft365';
import { BandDetailDrawer } from './components/BandDetailDrawer';
import { AddBandModal } from './components/AddBandModal';
import { BulkOutreachModal } from './components/BulkOutreachModal';
import { Microsoft365SetupModal } from './components/Microsoft365SetupModal';
import { WebDiscoveryPanel } from './components/WebDiscoveryPanel';
import { OutreachTemplateView } from './components/OutreachTemplateView';

type ActiveTab = 'database' | 'discover' | 'template';

const STORAGE_KEY = 'belgaroster_bands_v4';
const STUDIO_NAME_KEY = 'belgaroster_studio_name';
const OUTLOOK_EMAIL_KEY = 'belgaroster_outlook_email';
const BULK_SUBJECT_KEY = 'belgaroster_bulk_subject';
const BULK_BODY_KEY = 'belgaroster_bulk_body';
const BULK_SUBJECT_EN_KEY = 'belgaroster_bulk_subject_en';
const BULK_BODY_EN_KEY = 'belgaroster_bulk_body_en';
const INDIVIDUAL_SUBJECT_KEY = 'belgaroster_individual_subject';
const INDIVIDUAL_BODY_KEY = 'belgaroster_individual_body';
const INDIVIDUAL_SUBJECT_EN_KEY = 'belgaroster_individual_subject_en';
const INDIVIDUAL_BODY_EN_KEY = 'belgaroster_individual_body_en';
const REPLY_NOTIFICATIONS_KEY = 'belgaroster_reply_notifications_v1';

const GENRE_OPTIONS: Array<GenreCategory | 'Tous'> = [
  'Tous',
  'Metal',
  'Rock',
  'Punk / Hardcore',
  'Indie / Alt',
  'Electro',
  'Hip-Hop',
  'Jazz / Fusion',
  'Pop / Chanson',
];

const REGION_OPTIONS: Array<RegionBelgium | 'Toutes'> = [
  'Toutes',
  'Flandre',
  'Wallonie',
  'Bruxelles',
  'Belgique',
];

const STATUS_OPTIONS: Array<OutreachStatus | 'Tous'> = [
  'Tous',
  'À contacter',
  'Contacté',
  'Réponse reçue',
  'Relance',
  'En discussion',
  'Client',
  'Archivé',
];

const TIER_OPTIONS: Array<BandTier | 'Tous'> = [
  'Tous',
  'Amateur / Émergent',
  'Semi-Pro / Indé',
  'Établi / Agence',
];

const STATUS_TEXT_COLOR: Record<OutreachStatus, string> = {
  'À contacter': 'text-slate-800',
  Contacté: 'text-amber-700',
  'Réponse reçue': 'text-indigo-700',
  Relance: 'text-orange-700',
  'En discussion': 'text-blue-700',
  Client: 'text-emerald-700',
  Archivé: 'text-slate-400',
};

const ACTIVITY_FILTER_OPTIONS: Array<{ value: ActivityTimeFilter; label: string }> = [
  { value: 'all', label: 'Activité : Toutes' },
  { value: '6m', label: 'Actifs (< 6 mois / à venir)' },
  { value: '12m', label: 'Récents (< 12 mois)' },
  { value: '24m', label: 'Moins de 2 ans' },
  { value: 'inactive', label: 'Inactifs (> 2 ans)' },
  { value: 'unknown', label: 'Non analysés' },
];

const ACTIVITY_TEXT_COLOR: Record<ActivityStatus, string> = {
  actif: 'text-emerald-700',
  recent: 'text-blue-700',
  dormant: 'text-amber-700',
  inactif: 'text-red-700',
  inconnu: 'text-slate-400',
};

export default function App() {
  const [activeTab, setActiveTab] = useState<ActiveTab>('database');
  const [bands, setBands] = useState<BandRecord[]>(() => {
    try {
      const cached = localStorage.getItem(STORAGE_KEY);
      if (cached) {
        const parsed = JSON.parse(cached) as BandRecord[];
        if (Array.isArray(parsed) && parsed.length > 0 && parsed.every((b) => Boolean(b.tier))) {
          return parsed;
        }
      }
    } catch {
      // Ignore cache error
    }
    return sortBandsWithRockMetalPriority(VERIFIED_BELGIAN_BANDS);
  });
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');

  // Filters
  const [search, setSearch] = useState('');
  const [rockMetalOnly, setRockMetalOnly] = useState(false);
  const [genreFilter, setGenreFilter] = useState<string>('Tous');
  const [tierFilter, setTierFilter] = useState<string>('Tous');
  const [regionFilter, setRegionFilter] = useState<string>('Toutes');
  const [statusFilter, setStatusFilter] = useState<string>('Tous');
  const [activityFilter, setActivityFilter] = useState<ActivityTimeFilter>('all');
  const [sortMode, setSortMode] = useState<'priority' | 'recent_activity'>('priority');
  const [activityScan, setActivityScan] = useState<{
    running: boolean;
    done: number;
    total: number;
  } | null>(null);
  const activityAbortRef = useRef<AbortController | null>(null);

  // UI state
  const [selectedBandId, setSelectedBandId] = useState<string | null>(null);
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [bulkModalOpen, setBulkModalOpen] = useState(false);
  const [addModalOpen, setAddModalOpen] = useState(false);
  const [m365SetupOpen, setM365SetupOpen] = useState(false);
  const [m365Status, setM365Status] = useState<Microsoft365Status>({
    configured: false,
    connected: false,
    userEmail: '',
    userName: '',
    redirectUri: '',
  });
  const [m365Connecting, setM365Connecting] = useState(false);
  const [m365Syncing, setM365Syncing] = useState(false);
  const [replyNotifications, setReplyNotifications] = useState<ReplyNotification[]>(() => {
    try {
      const saved = localStorage.getItem(REPLY_NOTIFICATIONS_KEY);
      if (saved) {
        const parsed = JSON.parse(saved) as ReplyNotification[];
        if (Array.isArray(parsed)) return parsed;
      }
    } catch {
      // Ignore invalid notification cache
    }
    return [];
  });
  const [notificationsOpen, setNotificationsOpen] = useState<boolean>(() => {
    try {
      const saved = localStorage.getItem(REPLY_NOTIFICATIONS_KEY);
      if (saved) {
        const parsed = JSON.parse(saved) as ReplyNotification[];
        return Array.isArray(parsed) && parsed.some((n) => !n.read);
      }
    } catch {
      // Ignore
    }
    return false;
  });
  const m365PopupRef = useRef<Window | null>(null);
  const m365PollTimerRef = useRef<number | null>(null);
  const [quickAddPrefill, setQuickAddPrefill] = useState<{ email: string; url: string }>({
    email: '',
    url: '',
  });
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [exportNotice, setExportNotice] = useState('');
  const [importingFile, setImportingFile] = useState(false);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [studioName, setStudioName] = useState(() => {
    const saved = localStorage.getItem(STUDIO_NAME_KEY);
    if (!saved || saved === 'Mon Studio de Production') {
      return 'Olivier Lemaître';
    }
    return saved;
  });
  const [outlookEmail, setOutlookEmail] = useState(() => {
    return localStorage.getItem(OUTLOOK_EMAIL_KEY) || DEFAULT_OUTLOOK_EMAIL;
  });
  const [bulkSubject, setBulkSubject] = useState(() => {
    const saved = localStorage.getItem(BULK_SUBJECT_KEY);
    if (
      !saved ||
      saved === 'Mixage, mastering & session prod pour votre groupe — Olivier Lemaître'
    ) {
      return DEFAULT_BULK_EMAIL_SUBJECT;
    }
    return saved;
  });
  const [bulkBody, setBulkBody] = useState(() => {
    return localStorage.getItem(BULK_BODY_KEY) || DEFAULT_BULK_EMAIL_BODY;
  });
  const [individualSubject, setIndividualSubject] = useState(() => {
    const saved = localStorage.getItem(INDIVIDUAL_SUBJECT_KEY);
    if (
      !saved ||
      saved === 'Mixage, mastering & session prod pour {{nom_groupe}} — Olivier Lemaître'
    ) {
      return DEFAULT_INDIVIDUAL_EMAIL_SUBJECT;
    }
    return saved;
  });
  const [individualBody, setIndividualBody] = useState(() => {
    return localStorage.getItem(INDIVIDUAL_BODY_KEY) || DEFAULT_INDIVIDUAL_EMAIL_BODY;
  });
  const [bulkSubjectEn, setBulkSubjectEn] = useState(() => {
    return localStorage.getItem(BULK_SUBJECT_EN_KEY) || DEFAULT_BULK_EMAIL_SUBJECT_EN;
  });
  const [bulkBodyEn, setBulkBodyEn] = useState(() => {
    return localStorage.getItem(BULK_BODY_EN_KEY) || DEFAULT_BULK_EMAIL_BODY_EN;
  });
  const [individualSubjectEn, setIndividualSubjectEn] = useState(() => {
    return localStorage.getItem(INDIVIDUAL_SUBJECT_EN_KEY) || DEFAULT_INDIVIDUAL_EMAIL_SUBJECT_EN;
  });
  const [individualBodyEn, setIndividualBodyEn] = useState(() => {
    return localStorage.getItem(INDIVIDUAL_BODY_EN_KEY) || DEFAULT_INDIVIDUAL_EMAIL_BODY_EN;
  });

  useEffect(() => {
    localStorage.setItem(STUDIO_NAME_KEY, studioName);
  }, [studioName]);

  useEffect(() => {
    localStorage.setItem(OUTLOOK_EMAIL_KEY, outlookEmail);
  }, [outlookEmail]);

  useEffect(() => {
    localStorage.setItem(BULK_SUBJECT_KEY, bulkSubject);
  }, [bulkSubject]);

  useEffect(() => {
    localStorage.setItem(BULK_BODY_KEY, bulkBody);
  }, [bulkBody]);

  useEffect(() => {
    localStorage.setItem(INDIVIDUAL_SUBJECT_KEY, individualSubject);
  }, [individualSubject]);

  useEffect(() => {
    localStorage.setItem(INDIVIDUAL_BODY_KEY, individualBody);
  }, [individualBody]);

  useEffect(() => {
    localStorage.setItem(BULK_SUBJECT_EN_KEY, bulkSubjectEn);
  }, [bulkSubjectEn]);

  useEffect(() => {
    localStorage.setItem(BULK_BODY_EN_KEY, bulkBodyEn);
  }, [bulkBodyEn]);

  useEffect(() => {
    localStorage.setItem(INDIVIDUAL_SUBJECT_EN_KEY, individualSubjectEn);
  }, [individualSubjectEn]);

  useEffect(() => {
    localStorage.setItem(INDIVIDUAL_BODY_EN_KEY, individualBodyEn);
  }, [individualBodyEn]);

  useEffect(() => {
    try {
      localStorage.setItem(REPLY_NOTIFICATIONS_KEY, JSON.stringify(replyNotifications));
    } catch {
      // Ignore quota errors
    }
  }, [replyNotifications]);

  useEffect(() => {
    let cancelled = false;
    async function loadBands() {
      try {
        const res = await fetch('/api/bands');
        if (!res.ok) throw new Error('Erreur serveur');
        const data = (await res.json()) as { bands?: BandRecord[] };
        if (!cancelled && Array.isArray(data.bands) && data.bands.length > 0) {
          setBands(data.bands);
          localStorage.setItem(STORAGE_KEY, JSON.stringify(data.bands));
        }
      } catch {
        if (!cancelled) {
          setError('');
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    }
    loadBands();
    return () => {
      cancelled = true;
    };
  }, []);

  const fetchM365Status = async () => {
    try {
      const res = await fetch('/api/auth/status', { credentials: 'include' });
      if (res.ok) {
        const data = (await res.json()) as Microsoft365Status;
        setM365Status(data);
        if (data.connected && data.userEmail) {
          setOutlookEmail((prev) => prev || data.userEmail);
        }
      }
    } catch {
      // Ignore transient auth status check failures
    }
  };

  useEffect(() => {
    void fetchM365Status();
    const onFocus = () => {
      void fetchM365Status();
    };
    window.addEventListener('focus', onFocus);
    return () => window.removeEventListener('focus', onFocus);
  }, []);

  const stopM365Polling = () => {
    if (m365PollTimerRef.current !== null) {
      window.clearInterval(m365PollTimerRef.current);
      m365PollTimerRef.current = null;
    }
  };

  const handleSyncM365Replies = async (silent = false) => {
    if (!m365Status.connected) return;
    setM365Syncing(true);
    try {
      const res = await fetch('/api/m365/sync-replies', {
        method: 'POST',
        credentials: 'include',
        headers: { 'Content-Type': 'application/json' },
      });
      if (res.status === 401) {
        await fetchM365Status();
        return;
      }
      if (!res.ok) {
        if (!silent) {
          const errData = (await res.json().catch(() => ({}))) as { error?: string };
          setError(errData.error || 'Erreur lors de la synchronisation Microsoft 365.');
        }
        return;
      }
      const data = (await res.json()) as {
        sentUpdatedCount: number;
        replyUpdatedCount: number;
        matchedReplies?: MatchedReplyPayload[];
        bands?: BandRecord[];
      };
      if (Array.isArray(data.bands)) {
        persistLocal(data.bands);
      }
      if (Array.isArray(data.matchedReplies) && data.matchedReplies.length > 0) {
        setReplyNotifications((prev) => {
          const existingKeys = new Set(prev.map((n) => n.key));
          const incoming: ReplyNotification[] = [];
          for (const item of data.matchedReplies!) {
            const key = `${item.id}:${item.messageId || `${item.date}:${item.subject}`}`;
            if (existingKeys.has(key)) continue;
            existingKeys.add(key);
            incoming.push({
              key,
              bandId: item.id,
              bandName: item.name,
              bandEmail: item.email,
              subject: item.subject,
              snippet: item.snippet,
              date: item.date,
              receivedAt: item.receivedAt,
              read: false,
            });
          }
          if (incoming.length === 0) return prev;
          return [...incoming, ...prev].slice(0, 30);
        });
        setNotificationsOpen(true);
      }
      if (!silent || data.replyUpdatedCount > 0 || data.sentUpdatedCount > 0) {
        setExportNotice(
          data.replyUpdatedCount > 0 || data.sentUpdatedCount > 0
            ? `Outlook 365 synchronisé : ${data.replyUpdatedCount} réponse(s) reçue(s), ${data.sentUpdatedCount} envoi(s) mis à jour.`
            : 'Outlook 365 synchronisé : aucune nouvelle réponse détectée.'
        );
        setTimeout(() => setExportNotice(''), 4500);
      }
    } catch {
      if (!silent) {
        setError('Impossible de contacter Microsoft 365.');
      }
    } finally {
      setM365Syncing(false);
    }
  };

  const unreadReplyCount = useMemo(
    () => replyNotifications.filter((n) => !n.read).length,
    [replyNotifications]
  );

  const markNotificationRead = (key: string) => {
    setReplyNotifications((prev) =>
      prev.map((n) => (n.key === key ? { ...n, read: true } : n))
    );
  };

  const markAllNotificationsRead = () => {
    setReplyNotifications((prev) => prev.map((n) => ({ ...n, read: true })));
  };

  const dismissNotification = (key: string) => {
    setReplyNotifications((prev) => {
      const next = prev.filter((n) => n.key !== key);
      if (next.length === 0) setNotificationsOpen(false);
      return next;
    });
  };

  const clearAllNotifications = () => {
    setReplyNotifications([]);
    setNotificationsOpen(false);
  };

  const openBandFromNotification = (notif: ReplyNotification) => {
    markNotificationRead(notif.key);
    setActiveTab('database');
    setSelectedBandId(notif.bandId);
  };

  useEffect(() => {
    const handleMessage = (event: MessageEvent) => {
      if (!isTrustedOAuthOrigin(event.origin)) return;
      if (!m365PopupRef.current || event.source !== m365PopupRef.current) return;
      if (event.data?.type === 'OAUTH_AUTH_SUCCESS') {
        stopM365Polling();
        m365PopupRef.current = null;
        setM365Connecting(false);
        setError('');
        void fetchM365Status().then(() => {
          setExportNotice('Compte Microsoft 365 connecté.');
          setTimeout(() => setExportNotice(''), 3500);
        });
      } else if (event.data?.type === 'OAUTH_AUTH_ERROR') {
        stopM365Polling();
        m365PopupRef.current = null;
        setM365Connecting(false);
        setError(event.data?.error || 'Échec de la connexion Microsoft 365.');
      }
    };
    window.addEventListener('message', handleMessage);
    return () => {
      window.removeEventListener('message', handleMessage);
      stopM365Polling();
    };
  }, []);

  useEffect(() => {
    if (!m365Status.connected) return;
    void handleSyncM365Replies(true);
    const timer = window.setInterval(() => {
      void handleSyncM365Replies(true);
    }, 60_000);
    return () => window.clearInterval(timer);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [m365Status.connected]);

  const handleConnectM365 = async () => {
    if (!m365Status.configured) {
      setM365SetupOpen(true);
      return;
    }
    if (m365Status.redirectUri) {
      try {
        const expectedOrigin = new URL(m365Status.redirectUri).origin;
        if (window.location.origin !== expectedOrigin) {
          setError(
            `Pour connecter Microsoft 365, ouvrez l'application directement sur son URL Cloud Run (${expectedOrigin}) plutôt que sur ${window.location.origin}, et vérifiez que ${expectedOrigin}/auth/callback est bien ajouté dans Microsoft Entra ID (Authentication → Web).`
          );
          return;
        }
      } catch {
        // Ignore malformed redirectUri fallback
      }
    }
    setError('');
    setM365Connecting(true);
    try {
      if (
        typeof document.hasStorageAccess === 'function' &&
        typeof document.requestStorageAccess === 'function'
      ) {
        try {
          const hasAccess = await document.hasStorageAccess();
          if (!hasAccess) {
            await document.requestStorageAccess();
          }
        } catch {
          // Storage access request not required or denied by browser; proceed and let server diagnostics report if cookies are blocked
        }
      }
      const response = await fetch('/api/auth/url', { credentials: 'include' });
      const data = (await response.json()) as { url?: string; error?: string };
      if (!response.ok || !data.url) {
        throw new Error(data.error || "Impossible d'obtenir l'URL Microsoft 365.");
      }
      const popup = window.open(data.url, 'oauth_popup', 'width=600,height=700');
      if (!popup) {
        setM365Connecting(false);
        setError('Veuillez autoriser les fenêtres pop-up pour connecter Microsoft 365.');
        return;
      }
      m365PopupRef.current = popup;
      stopM365Polling();
      m365PollTimerRef.current = window.setInterval(async () => {
        if (!popup.closed) return;
        stopM365Polling();
        m365PopupRef.current = null;
        setM365Connecting(false);
        await fetchM365Status();
      }, 500);
    } catch (err) {
      setM365Connecting(false);
      setError(err instanceof Error ? err.message : 'Erreur OAuth Microsoft 365.');
    }
  };

  const handleDisconnectM365 = async () => {
    try {
      await fetch('/api/auth/logout', {
        method: 'POST',
        credentials: 'include',
        headers: { 'Content-Type': 'application/json' },
      });
    } finally {
      await fetchM365Status();
    }
  };

  const handleSendViaM365 = async (payload: Microsoft365SendPayload) => {
    const res = await fetch('/api/m365/send', {
      method: 'POST',
      credentials: 'include',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
    });
    const data = (await res.json().catch(() => ({}))) as {
      ok?: boolean;
      error?: string;
      bands?: BandRecord[];
    };
    if (!res.ok) {
      if (res.status === 401) {
        await fetchM365Status();
      }
      throw new Error(data.error || "Erreur lors de l'envoi via Microsoft 365.");
    }
    if (Array.isArray(data.bands)) {
      persistLocal(data.bands);
    }
  };

  const persistLocal = (nextBands: BandRecord[]) => {
    setBands(nextBands);
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(nextBands));
    } catch {
      // Ignore quota errors
    }
  };

  const handleUpdateBand = async (id: string, patch: Partial<BandRecord>) => {
    const optimistic = bands.map((b) => (b.id === id ? { ...b, ...patch } : b));
    persistLocal(optimistic);
    try {
      const res = await fetch(`/api/bands/${encodeURIComponent(id)}`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(patch),
      });
      if (res.ok) {
        const data = (await res.json()) as { bands?: BandRecord[] };
        if (data.bands) persistLocal(data.bands);
      }
    } catch {
      // Optimistic local state remains
    }
  };

  const handleAddBand = async (newBand: Partial<BandRecord>) => {
    const res = await fetch('/api/bands', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(newBand),
    });
    if (!res.ok) throw new Error('Erreur ajout');
    const data = (await res.json()) as { bands: BandRecord[] };
    persistLocal(data.bands);
  };

  const handleImportCandidates = async (items: Partial<BandRecord>[]): Promise<number> => {
    const res = await fetch('/api/bands/bulk', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ items }),
    });
    if (!res.ok) throw new Error('Erreur import');
    const data = (await res.json()) as { addedCount: number; bands: BandRecord[] };
    persistLocal(data.bands);
    return data.addedCount;
  };

  const handleDeleteBand = async (id: string) => {
    const optimistic = bands.filter((b) => b.id !== id);
    persistLocal(optimistic);
    setSelectedIds((prev) => {
      if (!prev.has(id)) return prev;
      const next = new Set(prev);
      next.delete(id);
      return next;
    });
    try {
      const res = await fetch(`/api/bands/${encodeURIComponent(id)}`, { method: 'DELETE' });
      if (res.ok) {
        const data = (await res.json()) as { bands?: BandRecord[] };
        if (data.bands) persistLocal(data.bands);
      }
    } catch {
      // Optimistic remains
    }
  };

  const handleBulkStatusUpdate = async (ids: string[], nextStatus: OutreachStatus) => {
    if (ids.length === 0) return;
    const idSet = new Set(ids);
    const optimistic = bands.map((b) => (idSet.has(b.id) ? { ...b, status: nextStatus } : b));
    persistLocal(optimistic);
    try {
      const res = await fetch('/api/bands/bulk-status', {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ ids, status: nextStatus }),
      });
      if (res.ok) {
        const data = (await res.json()) as { bands?: BandRecord[] };
        if (data.bands) persistLocal(data.bands);
      }
    } catch {
      // Optimistic remains
    }
  };

  const handleReanalyzeActivity = async (targetIds?: string[]) => {
    activityAbortRef.current?.abort();
    const controller = new AbortController();
    activityAbortRef.current = controller;

    const totalInitial = targetIds && targetIds.length > 0 ? targetIds.length : bands.length;
    setError('');
    setActivityScan({ running: true, done: 0, total: totalInitial });

    let offset = 0;
    const batchSize = 12;
    let totalAnalyzed = 0;
    let keepGoing = true;

    try {
      while (keepGoing && !controller.signal.aborted) {
        const res = await fetch('/api/bands/reanalyze-activity', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          signal: controller.signal,
          body: JSON.stringify({
            ...(targetIds && targetIds.length > 0 ? { ids: targetIds } : {}),
            offset,
            batchSize,
          }),
        });
        if (!res.ok) {
          const errData = (await res.json().catch(() => ({}))) as { error?: string };
          throw new Error(errData.error || 'Erreur lors de la réanalyse de l’activité.');
        }
        const data = (await res.json()) as {
          analyzedCount: number;
          totalTargets: number;
          nextOffset: number;
          hasMore: boolean;
          bands: BandRecord[];
        };
        if (Array.isArray(data.bands)) {
          persistLocal(data.bands);
        }
        totalAnalyzed += data.analyzedCount;
        setActivityScan({
          running: true,
          done: data.nextOffset,
          total: data.totalTargets,
        });
        if (!data.hasMore) {
          keepGoing = false;
        } else {
          offset = data.nextOffset;
        }
      }

      setExportNotice(
        controller.signal.aborted
          ? `Analyse interrompue après ${totalAnalyzed} groupe(s) vérifié(s).`
          : `Activité réanalysée pour ${totalAnalyzed} groupe(s). Utilisez le filtre « Activité » pour cibler les groupes récents.`
      );
      setTimeout(() => setExportNotice(''), 5000);
    } catch (err) {
      if ((err as Error).name !== 'AbortError') {
        setError(
          err instanceof Error ? err.message : 'Impossible de réanalyser l’activité des groupes.'
        );
      }
    } finally {
      setActivityScan(null);
      activityAbortRef.current = null;
    }
  };

  const handleStopActivityScan = () => {
    activityAbortRef.current?.abort();
  };

  const handleReanalyzeSingleBand = async (bandId: string) => {
    const res = await fetch('/api/bands/reanalyze-activity', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ids: [bandId], offset: 0, batchSize: 1 }),
    });
    if (!res.ok) return;
    const data = (await res.json()) as { bands?: BandRecord[] };
    if (Array.isArray(data.bands)) {
      persistLocal(data.bands);
    }
  };

  const filteredBands = useMemo(() => {
    const list = filterBands(bands, {
      search,
      genre: genreFilter,
      tier: tierFilter,
      region: regionFilter,
      status: statusFilter,
      rockMetalOnly,
      activityFilter,
    });
    return sortMode === 'recent_activity' ? sortBandsByRecentActivity(list) : list;
  }, [
    bands,
    search,
    genreFilter,
    tierFilter,
    regionFilter,
    statusFilter,
    rockMetalOnly,
    activityFilter,
    sortMode,
  ]);

  const selectedBands = useMemo(
    () => bands.filter((b) => selectedIds.has(b.id)),
    [bands, selectedIds]
  );

  const allFilteredSelected =
    filteredBands.length > 0 && filteredBands.every((b) => selectedIds.has(b.id));

  const toggleSelectBand = (id: string) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleSelectAllFiltered = () => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (allFilteredSelected) {
        filteredBands.forEach((b) => next.delete(b.id));
      } else {
        filteredBands.forEach((b) => next.add(b.id));
      }
      return next;
    });
  };

  const selectFilteredToContact = () => {
    const targets = filteredBands.filter((b) => b.status === 'À contacter');
    setSelectedIds(new Set(targets.map((b) => b.id)));
  };

  const stats = useMemo(() => {
    const rockMetalCount = bands.filter((b) => isRockOrMetalGenre(b.genre)).length;
    const emergingCount = bands.filter((b) => b.tier === 'Amateur / Émergent').length;
    const readyCount = bands.filter((b) => b.status === 'À contacter').length;
    const active12mCount = bands.filter((b) => matchesActivityTimeFilter(b, '12m')).length;
    const inactiveCount = bands.filter((b) => matchesActivityTimeFilter(b, 'inactive')).length;
    return {
      total: bands.length,
      rockMetal: rockMetalCount,
      emerging: emergingCount,
      ready: readyCount,
      active12m: active12mCount,
      inactive: inactiveCount,
    };
  }, [bands]);

  const selectedBand = useMemo(
    () => bands.find((b) => b.id === selectedBandId) ?? null,
    [bands, selectedBandId]
  );

  const handleCopyRowEmail = async (e: React.MouseEvent, band: BandRecord) => {
    e.stopPropagation();
    await navigator.clipboard.writeText(band.email);
    setCopiedId(band.id);
    setTimeout(() => setCopiedId(null), 1500);
  };

  const handleExportExcel = () => {
    const target = filteredBands.length > 0 ? filteredBands : bands;
    exportBandsToExcel(target, 'groupes_belges_prospection.xlsx');
    setExportNotice(`Fichier Excel (.xlsx) exporté avec ${target.length} groupes.`);
    setTimeout(() => setExportNotice(''), 3500);
  };

  const handleExportCsv = () => {
    const target = filteredBands.length > 0 ? filteredBands : bands;
    exportBandsToCsv(target, 'groupes_belges_prospection.csv');
    setExportNotice(`Fichier CSV exporté avec ${target.length} groupes.`);
    setTimeout(() => setExportNotice(''), 3500);
  };

  const handleFileImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImportingFile(true);
    setError('');
    try {
      const buffer = await file.arrayBuffer();
      const parsedItems = parseImportedSpreadsheet(buffer, file.name);
      if (parsedItems.length === 0) {
        setError('Aucun groupe avec une adresse email valide n’a été détecté dans ce fichier.');
        return;
      }
      const res = await fetch('/api/bands/bulk', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ items: parsedItems, mergeUpdates: true }),
      });
      if (!res.ok) throw new Error('Erreur import fichier');
      const data = (await res.json()) as {
        addedCount: number;
        updatedCount?: number;
        bands: BandRecord[];
      };
      persistLocal(data.bands);
      const updated = data.updatedCount ?? 0;
      setExportNotice(
        `Import terminé : ${data.addedCount} ajouté(s)${updated > 0 ? `, ${updated} mis à jour` : ''}.`
      );
      setTimeout(() => setExportNotice(''), 4500);
    } catch {
      setError('Impossible de lire ce fichier Excel ou CSV.');
    } finally {
      setImportingFile(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  const resetFilters = () => {
    setSearch('');
    setRockMetalOnly(false);
    setGenreFilter('Tous');
    setTierFilter('Tous');
    setRegionFilter('Toutes');
    setStatusFilter('Tous');
    setActivityFilter('all');
    setSortMode('priority');
  };

  return (
    <div className="min-h-screen bg-[#F8F9FA] text-[#0F172A] flex flex-col">
      {/* Top Bar Contract: 3 zones separated by gap-8 */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-30">
        <div className="max-w-[1720px] mx-auto px-4 sm:px-6 h-16 flex items-center justify-between gap-8">
          <a
            href="#top"
            onClick={(e) => {
              e.preventDefault();
              setActiveTab('database');
            }}
            className="font-display text-xl font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0"
          >
            BelgaRoster
          </a>

          <nav className="hidden md:flex items-center gap-6 text-sm font-medium" aria-label="Navigation principale">
            <button
              type="button"
              onClick={() => setActiveTab('database')}
              className={`py-1 transition-colors whitespace-nowrap shrink-0 border-b-2 ${
                activeTab === 'database'
                  ? 'text-slate-900 border-[#B91C1C]'
                  : 'text-slate-600 border-transparent hover:text-slate-900'
              }`}
            >
              Base de données
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('discover')}
              className={`py-1 transition-colors whitespace-nowrap shrink-0 border-b-2 ${
                activeTab === 'discover'
                  ? 'text-slate-900 border-[#B91C1C]'
                  : 'text-slate-600 border-transparent hover:text-slate-900'
              }`}
            >
              Analyse Internet
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('template')}
              className={`py-1 transition-colors whitespace-nowrap shrink-0 border-b-2 ${
                activeTab === 'template'
                  ? 'text-slate-900 border-[#B91C1C]'
                  : 'text-slate-600 border-transparent hover:text-slate-900'
              }`}
            >
              Modèle d’email
            </button>
          </nav>

          <div className="shrink-0">
            <button
              type="button"
              onClick={handleExportExcel}
              className="inline-flex items-center gap-2 px-4 py-2 text-xs sm:text-sm font-semibold text-white bg-[#B91C1C] rounded-lg hover:bg-[#991B1B] transition-colors whitespace-nowrap shrink-0"
            >
              <FileSpreadsheet className="w-4 h-4" />
              Exporter Excel (.xlsx)
            </button>
          </div>
        </div>

        {/* Mobile navigation row */}
        <div className="md:hidden border-t border-slate-200 px-4 py-2 flex items-center gap-4 overflow-x-auto text-xs font-medium">
          <button
            type="button"
            onClick={() => setActiveTab('database')}
            className={`whitespace-nowrap shrink-0 py-1 ${
              activeTab === 'database' ? 'text-[#B91C1C] font-semibold' : 'text-slate-600'
            }`}
          >
            Base de données
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('discover')}
            className={`whitespace-nowrap shrink-0 py-1 ${
              activeTab === 'discover' ? 'text-[#B91C1C] font-semibold' : 'text-slate-600'
            }`}
          >
            Analyse Internet
          </button>
          <button
            type="button"
            onClick={() => setActiveTab('template')}
            className={`whitespace-nowrap shrink-0 py-1 ${
              activeTab === 'template' ? 'text-[#B91C1C] font-semibold' : 'text-slate-600'
            }`}
          >
            Modèle d’email
          </button>
        </div>
      </header>

      <main className="flex-1 max-w-[1720px] w-full mx-auto px-4 sm:px-6 py-6 space-y-6">
        {/* Page Heading + Export Notice */}
        <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
          <div>
            <h1 className="text-2xl sm:text-3xl font-bold text-slate-900 tracking-tight">
              Prospection des groupes belges amateurs &amp; semi-pro
            </h1>
            <p className="text-sm text-slate-600 mt-1">
              Base d’adresses email directes issues de VI.BE, Court-Circuit et Bandcamp pour vos services de
              production musicale — priorité Rock &amp; Metal.
            </p>
          </div>

          {exportNotice && (
            <div
              role="status"
              className="px-3.5 py-2 text-xs font-medium text-emerald-800 bg-emerald-50 border border-emerald-200 rounded-md"
            >
              {exportNotice}
            </div>
          )}
        </div>

        {/* Microsoft 365 Automation Bar (always visible across all tabs) */}
        <div className="bg-white border border-slate-200 rounded-xl px-4 py-3 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 text-xs sm:text-sm">
            <Mail className="w-4 h-4 text-[#B91C1C] shrink-0" />
            {m365Status.connected ? (
              <span className="text-slate-700">
                Microsoft 365 connecté :{' '}
                <span className="font-mono font-semibold text-slate-900">
                  {m365Status.userEmail || m365Status.userName || 'Compte actif'}
                </span>{' '}
                — envoi direct et détection automatique des réponses activés
              </span>
            ) : m365Status.configured ? (
              <span className="text-slate-700">
                <strong>Microsoft 365 prêt :</strong> connectez votre boîte Outlook pro pour envoyer vos emails
                et passer automatiquement les réponses au statut « Réponse reçue ».
              </span>
            ) : (
              <span className="text-slate-600">
                Automatisation Microsoft 365 prête à être activée (envoi direct + passage automatique à «
                Réponse reçue »).
              </span>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {(m365Status.connected || replyNotifications.length > 0) && (
              <button
                type="button"
                onClick={() => setNotificationsOpen((prev) => !prev)}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                  unreadReplyCount > 0
                    ? 'text-indigo-900 bg-indigo-50 border-indigo-200 hover:bg-indigo-100'
                    : 'text-slate-700 bg-white border-slate-300 hover:bg-slate-50'
                }`}
              >
                <Bell className={`w-3.5 h-3.5 ${unreadReplyCount > 0 ? 'text-indigo-700' : 'text-slate-500'}`} />
                <span>
                  {unreadReplyCount > 0
                    ? `Réponses (${unreadReplyCount} nouvelle${unreadReplyCount > 1 ? 's' : ''})`
                    : `Notifications (${replyNotifications.length})`}
                </span>
              </button>
            )}

            {m365Status.connected ? (
              <>
                <button
                  type="button"
                  disabled={m365Syncing}
                  onClick={() => void handleSyncM365Replies(false)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-900 bg-white border border-slate-300 rounded-md hover:bg-slate-50 disabled:opacity-50"
                >
                  <RefreshCw className={`w-3.5 h-3.5 ${m365Syncing ? 'animate-spin' : ''}`} />
                  {m365Syncing ? 'Synchronisation...' : 'Synchroniser Outlook'}
                </button>
                <button
                  type="button"
                  onClick={() => void handleDisconnectM365()}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-500 hover:text-slate-900"
                >
                  <LogOut className="w-3.5 h-3.5" />
                  Déconnecter
                </button>
              </>
            ) : m365Status.configured ? (
              <button
                type="button"
                disabled={m365Connecting}
                onClick={() => void handleConnectM365()}
                className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-[#B91C1C] rounded-md hover:bg-[#991B1B] transition-colors disabled:opacity-60"
              >
                <Mail className="w-3.5 h-3.5" />
                {m365Connecting ? 'Connexion en cours...' : 'Connecter Microsoft 365'}
              </button>
            ) : (
              <button
                type="button"
                onClick={() => setM365SetupOpen(true)}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-900 bg-white border border-slate-300 rounded-md hover:bg-slate-50"
              >
                <Settings className="w-3.5 h-3.5" />
                Configurer Microsoft 365
              </button>
            )}
          </div>
        </div>

        {notificationsOpen && (
          <section
            aria-label="Zone de notification des réponses"
            className="bg-white border border-indigo-200 rounded-xl overflow-hidden shadow-xs"
          >
            <div className="px-4 py-3 bg-indigo-50/70 border-b border-indigo-100 flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2 text-xs sm:text-sm font-semibold text-indigo-950">
                <Bell className="w-4 h-4 text-indigo-700 shrink-0" />
                <span>
                  Notifications de réponses email
                  {unreadReplyCount > 0 ? ` — ${unreadReplyCount} non lue${unreadReplyCount > 1 ? 's' : ''}` : ''}
                </span>
              </div>

              <div className="flex items-center gap-2">
                {unreadReplyCount > 0 && (
                  <button
                    type="button"
                    onClick={markAllNotificationsRead}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-indigo-800 bg-white border border-indigo-200 rounded hover:bg-indigo-50"
                  >
                    <CheckCheck className="w-3.5 h-3.5" />
                    Tout marquer comme lu
                  </button>
                )}
                {replyNotifications.length > 0 && (
                  <button
                    type="button"
                    onClick={clearAllNotifications}
                    className="px-2.5 py-1 text-xs font-medium text-slate-600 hover:text-slate-900"
                  >
                    Tout effacer
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => setNotificationsOpen(false)}
                  aria-label="Masquer les notifications"
                  className="p-1 text-slate-500 hover:text-slate-900 rounded hover:bg-white"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>

            {replyNotifications.length === 0 ? (
              <div className="px-4 py-5 text-xs sm:text-sm text-slate-500 text-center">
                Aucune nouvelle réponse détectée pour le moment. Dès qu’un groupe vous répond sur{' '}
                <span className="font-mono text-slate-700">{outlookEmail}</span>, une alerte apparaît ici et son statut passe à « Réponse reçue ».
              </div>
            ) : (
              <div className="divide-y divide-slate-100 max-h-72 overflow-y-auto">
                {replyNotifications.map((notif) => {
                  let formattedTime = notif.date;
                  try {
                    formattedTime = new Intl.DateTimeFormat('fr-BE', {
                      dateStyle: 'short',
                      timeStyle: 'short',
                    }).format(new Date(notif.receivedAt));
                  } catch {
                    // Fallback to notif.date
                  }
                  return (
                    <div
                      key={notif.key}
                      className={`px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-3 transition-colors ${
                        notif.read ? 'bg-white' : 'bg-indigo-50/35'
                      }`}
                    >
                      <div className="space-y-1 min-w-0">
                        <div className="flex flex-wrap items-center gap-2 text-xs sm:text-sm">
                          {!notif.read && (
                            <span
                              className="w-2 h-2 rounded-full bg-[#B91C1C] shrink-0"
                              aria-label="Non lu"
                            />
                          )}
                          <span className="font-semibold text-slate-900">{notif.bandName}</span>
                          <span className="font-mono text-xs text-slate-500">{notif.bandEmail}</span>
                          <span className="text-xs text-slate-400">· {formattedTime}</span>
                        </div>
                        <div className="text-xs font-medium text-slate-800 truncate">
                          Objet : {notif.subject}
                        </div>
                        {notif.snippet && (
                          <p className="text-xs text-slate-500 line-clamp-2">{notif.snippet}</p>
                        )}
                      </div>

                      <div className="flex items-center gap-2 shrink-0">
                        <button
                          type="button"
                          onClick={() => openBandFromNotification(notif)}
                          className="px-3 py-1.5 text-xs font-semibold text-white bg-[#B91C1C] rounded-md hover:bg-[#991B1B] transition-colors whitespace-nowrap"
                        >
                          Ouvrir la fiche
                        </button>
                        {!notif.read && (
                          <button
                            type="button"
                            onClick={() => markNotificationRead(notif.key)}
                            className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-md hover:bg-slate-50 whitespace-nowrap"
                          >
                            Marquer lu
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => dismissNotification(notif.key)}
                          aria-label={`Supprimer la notification de ${notif.bandName}`}
                          className="p-1.5 text-slate-400 hover:text-slate-700 rounded hover:bg-slate-100"
                        >
                          <X className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </section>
        )}

        {error && (
          <div
            role="alert"
            className="p-4 text-sm text-red-800 bg-red-50 border border-red-200 rounded-xl flex items-start justify-between gap-3"
          >
            <div className="space-y-2">
              <p>{error}</p>
              {m365Status.redirectUri &&
                (() => {
                  try {
                    const expectedOrigin = new URL(m365Status.redirectUri).origin;
                    if (expectedOrigin !== window.location.origin) {
                      return (
                        <a
                          href={expectedOrigin}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-[#B91C1C] rounded-md hover:bg-[#991B1B]"
                        >
                          <ExternalLink className="w-3.5 h-3.5" />
                          Ouvrir sur {expectedOrigin}
                        </a>
                      );
                    }
                  } catch {
                    return null;
                  }
                  return null;
                })()}
            </div>
            <button
              type="button"
              onClick={() => setError('')}
              aria-label="Fermer le message d'erreur"
              className="text-red-700 hover:text-red-950 font-semibold text-xs shrink-0 px-1.5 py-0.5 rounded hover:bg-red-100"
            >
              Fermer
            </button>
          </div>
        )}

        {/* 4-column Summary Strip */}
        <section
          aria-label="Indicateurs de la base"
          className="grid grid-cols-2 lg:grid-cols-4 gap-px bg-slate-200 border border-slate-200 rounded-xl overflow-hidden"
        >
          <div className="bg-white p-4 sm:p-5">
            <div className="text-xs font-medium text-slate-500">Groupes vérifiés</div>
            <div className="text-2xl font-bold font-mono tabular-nums text-slate-900 mt-1">
              {stats.total}
            </div>
          </div>
          <div className="bg-white p-4 sm:p-5">
            <div className="text-xs font-medium text-slate-500">Rock · Metal · Punk</div>
            <div className="text-2xl font-bold font-mono tabular-nums text-[#B91C1C] mt-1">
              {stats.rockMetal}
            </div>
          </div>
          <div className="bg-white p-4 sm:p-5">
            <div className="text-xs font-medium text-slate-500">Amateurs &amp; Émergents</div>
            <div className="text-2xl font-bold font-mono tabular-nums text-slate-900 mt-1">
              {stats.emerging}
            </div>
          </div>
          <div className="bg-white p-4 sm:p-5">
            <div className="text-xs font-medium text-slate-500">À contacter</div>
            <div className="flex items-baseline gap-2 mt-1">
              <span className="text-2xl font-bold font-mono tabular-nums text-slate-900">
                {stats.ready}
              </span>
              {(stats.active12m > 0 || stats.inactive > 0) && (
                <span className="text-[11px] font-medium text-emerald-700">
                  {stats.active12m} actif{stats.active12m > 1 ? 's' : ''} &lt;12m
                </span>
              )}
            </div>
          </div>
        </section>

        {activeTab === 'database' && (
          <section className="space-y-4">
            {/* Filter & Action Toolbar */}
            <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-3">
              <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
                <div className="flex flex-col sm:flex-row sm:items-center gap-3 flex-1">
                  <div className="relative flex-1 max-w-md">
                    <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="search"
                      value={search}
                      onChange={(e) => setSearch(e.target.value)}
                      placeholder="Rechercher un groupe, une ville, un email..."
                      aria-label="Rechercher dans la base"
                      className="w-full pl-9 pr-3 py-2 text-sm bg-[#F8F9FA] border border-slate-200 rounded-lg focus:outline-none focus:bg-white focus:border-[#B91C1C]"
                    />
                  </div>

                  {/* Segmented Priority Switch */}
                  <div className="inline-flex items-center p-1 bg-slate-100 rounded-lg shrink-0 self-start">
                    <button
                      type="button"
                      onClick={() => setRockMetalOnly(false)}
                      className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
                        !rockMetalOnly
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      Tous les genres
                    </button>
                    <button
                      type="button"
                      onClick={() => setRockMetalOnly(true)}
                      className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
                        rockMetalOnly
                          ? 'bg-white text-[#B91C1C] shadow-xs font-semibold'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      Priorité Rock &amp; Metal
                    </button>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2 shrink-0">
                  <input
                    ref={fileInputRef}
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    onChange={handleFileImport}
                    aria-label="Importer un fichier Excel ou CSV"
                    className="hidden"
                  />
                  <button
                    type="button"
                    disabled={importingFile}
                    onClick={() => fileInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap shrink-0"
                  >
                    <Upload className="w-3.5 h-3.5" />
                    {importingFile ? 'Import...' : 'Importer Excel / CSV'}
                  </button>
                  <button
                    type="button"
                    onClick={handleExportCsv}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 whitespace-nowrap shrink-0"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Exporter CSV
                  </button>
                  <button
                    type="button"
                    disabled={Boolean(activityScan?.running) || bands.length === 0}
                    onClick={() => void handleReanalyzeActivity()}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-800 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap shrink-0"
                  >
                    <RefreshCw
                      className={`w-3.5 h-3.5 ${activityScan?.running ? 'animate-spin text-[#B91C1C]' : ''}`}
                    />
                    {activityScan?.running ? 'Analyse en cours...' : 'Réanalyser l’activité'}
                  </button>
                  <button
                    type="button"
                    onClick={() => setAddModalOpen(true)}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-slate-900 rounded-lg hover:bg-slate-800 whitespace-nowrap shrink-0"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Ajouter un groupe
                  </button>
                </div>
              </div>

              {activityScan?.running && (
                <div className="p-3 bg-[#F8F9FA] border border-slate-200 rounded-lg space-y-2">
                  <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                    <span className="font-medium text-slate-800">
                      Vérification de l’activité des groupes (concerts Court-Circuit, sorties Bandcamp, sites officiels, MusicBrainz)…
                    </span>
                    <div className="flex items-center gap-3">
                      <span className="font-mono tabular-nums text-slate-600">
                        {Math.min(activityScan.done, activityScan.total)} / {activityScan.total}
                      </span>
                      <button
                        type="button"
                        onClick={handleStopActivityScan}
                        className="px-2 py-0.5 text-[11px] font-semibold text-red-700 bg-white border border-red-200 rounded hover:bg-red-50"
                      >
                        Arrêter
                      </button>
                    </div>
                  </div>
                  <div className="w-full h-1.5 bg-slate-200 rounded-full overflow-hidden">
                    <div
                      className="h-full bg-[#B91C1C] transition-all duration-300"
                      style={{
                        width: `${Math.max(
                          4,
                          activityScan.total > 0
                            ? Math.min(100, Math.round((activityScan.done / activityScan.total) * 100))
                            : 0
                        )}%`,
                      }}
                    />
                  </div>
                </div>
              )}

              <div className="flex flex-wrap items-center gap-3 pt-2 border-t border-slate-100 text-xs">
                <div className="flex items-center gap-1.5 text-slate-500">
                  <SlidersHorizontal className="w-3.5 h-3.5" />
                  <span>Filtres :</span>
                </div>

                <select
                  aria-label="Filtrer par genre"
                  value={genreFilter}
                  onChange={(e) => setGenreFilter(e.target.value)}
                  className="px-2.5 py-1.5 text-xs bg-[#F8F9FA] border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
                >
                  {GENRE_OPTIONS.map((g) => (
                    <option key={g} value={g}>
                      {g === 'Tous' ? 'Genre : Tous' : g}
                    </option>
                  ))}
                </select>

                <select
                  aria-label="Filtrer par niveau"
                  value={tierFilter}
                  onChange={(e) => setTierFilter(e.target.value)}
                  className="px-2.5 py-1.5 text-xs bg-[#F8F9FA] border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
                >
                  {TIER_OPTIONS.map((t) => (
                    <option key={t} value={t}>
                      {t === 'Tous' ? 'Niveau : Tous' : t}
                    </option>
                  ))}
                </select>

                <select
                  aria-label="Filtrer par région"
                  value={regionFilter}
                  onChange={(e) => setRegionFilter(e.target.value)}
                  className="px-2.5 py-1.5 text-xs bg-[#F8F9FA] border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
                >
                  {REGION_OPTIONS.map((r) => (
                    <option key={r} value={r}>
                      {r === 'Toutes' ? 'Région : Toutes' : r}
                    </option>
                  ))}
                </select>

                <select
                  aria-label="Filtrer par statut"
                  value={statusFilter}
                  onChange={(e) => setStatusFilter(e.target.value)}
                  className="px-2.5 py-1.5 text-xs bg-[#F8F9FA] border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
                >
                  {STATUS_OPTIONS.map((s) => (
                    <option key={s} value={s}>
                      {s === 'Tous' ? 'Statut : Tous' : s}
                    </option>
                  ))}
                </select>

                <select
                  aria-label="Filtrer par période d'activité"
                  value={activityFilter}
                  onChange={(e) => setActivityFilter(e.target.value as ActivityTimeFilter)}
                  className="px-2.5 py-1.5 text-xs bg-[#F8F9FA] border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
                >
                  {ACTIVITY_FILTER_OPTIONS.map((opt) => (
                    <option key={opt.value} value={opt.value}>
                      {opt.label}
                    </option>
                  ))}
                </select>

                <select
                  aria-label="Trier les résultats"
                  value={sortMode}
                  onChange={(e) => setSortMode(e.target.value as 'priority' | 'recent_activity')}
                  className="px-2.5 py-1.5 text-xs bg-[#F8F9FA] border border-slate-200 rounded-md focus:outline-none focus:border-[#B91C1C]"
                >
                  <option value="priority">Tri : Priorité Rock &amp; Metal</option>
                  <option value="recent_activity">Tri : Plus récents d’abord</option>
                </select>

                <div className="ml-auto flex items-center gap-3">
                  <button
                    type="button"
                    onClick={selectFilteredToContact}
                    className="px-2.5 py-1 text-xs font-medium text-slate-700 bg-[#F8F9FA] border border-slate-200 rounded hover:bg-slate-100 whitespace-nowrap"
                  >
                    Cocher « À contacter »
                  </button>
                  <span className="font-mono tabular-nums text-slate-500">
                    {filteredBands.length} / {bands.length} affichés
                  </span>
                </div>
              </div>
            </div>

            {selectedBands.length > 0 && (
              <div className="bg-white border border-[#B91C1C]/30 rounded-xl px-4 py-3 flex flex-wrap items-center justify-between gap-3 shadow-xs">
                <div className="flex items-center gap-3 text-xs sm:text-sm">
                  <span className="font-semibold text-slate-900">
                    {selectedBands.length} groupe{selectedBands.length > 1 ? 's' : ''} sélectionné
                    {selectedBands.length > 1 ? 's' : ''}
                  </span>
                  <button
                    type="button"
                    onClick={() => setSelectedIds(new Set())}
                    className="text-xs text-slate-500 hover:text-slate-900 underline"
                  >
                    Tout désélectionner
                  </button>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  {selectedBands.length === 1 && (
                    <button
                      type="button"
                      onClick={() => setSelectedBandId(selectedBands[0].id)}
                      className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-slate-900 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
                    >
                      <Mail className="w-3.5 h-3.5" />
                      Email personnalisé ({selectedBands[0].name})
                    </button>
                  )}
                  <button
                    type="button"
                    disabled={Boolean(activityScan?.running)}
                    onClick={() => void handleReanalyzeActivity(selectedBands.map((b) => b.id))}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-800 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap disabled:opacity-50"
                  >
                    <RefreshCw className="w-3.5 h-3.5" />
                    Réanalyser l’activité ({selectedBands.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => setBulkModalOpen(true)}
                    className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-[#B91C1C] rounded-lg hover:bg-[#991B1B] transition-colors whitespace-nowrap"
                  >
                    <Mail className="w-3.5 h-3.5" />
                    Envoyer par Outlook (Cci · {selectedBands.length})
                  </button>
                </div>
              </div>
            )}

            {/* High-Density Data Table + Mobile List */}
            <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
              {loading && bands.length === 0 ? (
                <div className="p-8 space-y-3">
                  {[1, 2, 3, 4, 5].map((i) => (
                    <div key={i} className="h-10 bg-slate-100 rounded animate-pulse" />
                  ))}
                </div>
              ) : filteredBands.length === 0 ? (
                <div className="p-10 text-center space-y-3">
                  <p className="text-sm font-medium text-slate-900">
                    Aucun groupe ne correspond à vos filtres actuels.
                  </p>
                  <p className="text-xs text-slate-500">
                    Réinitialisez les filtres ou lancez une nouvelle analyse sur Internet pour enrichir la base.
                  </p>
                  <div className="flex items-center justify-center gap-3 pt-2">
                    <button
                      type="button"
                      onClick={resetFilters}
                      className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded-md hover:bg-slate-50"
                    >
                      Réinitialiser les filtres
                    </button>
                    <button
                      type="button"
                      onClick={() => setActiveTab('discover')}
                      className="px-3.5 py-2 text-xs font-semibold text-white bg-[#B91C1C] rounded-md hover:bg-[#991B1B]"
                    >
                      Rechercher sur Internet
                    </button>
                  </div>
                </div>
              ) : (
                <>
                  {/* Mobile list view */}
                  <div className="md:hidden divide-y divide-slate-200">
                    {filteredBands.map((band) => (
                      <div key={band.id} className="p-4 space-y-2.5">
                        <div className="flex items-start justify-between gap-2">
                          <div className="flex items-start gap-2.5">
                            <input
                              type="checkbox"
                              checked={selectedIds.has(band.id)}
                              onChange={() => toggleSelectBand(band.id)}
                              aria-label={`Sélectionner ${band.name}`}
                              className="w-4 h-4 mt-1 accent-[#B91C1C] shrink-0"
                            />
                            <div>
                              <div className="font-semibold text-slate-900">{band.name}</div>
                              <div className="text-xs text-slate-500">
                                <span
                                  className={
                                    isRockOrMetalGenre(band.genre)
                                      ? 'text-[#B91C1C] font-medium'
                                      : 'text-slate-600 font-medium'
                                  }
                                >
                                  {band.genre}
                                </span>
                                <span aria-hidden="true"> · </span>
                                <span>{band.city}</span>
                              </div>
                            </div>
                          </div>
                          <button
                            type="button"
                            onClick={() => setSelectedBandId(band.id)}
                            className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded shrink-0"
                          >
                            Contacter
                          </button>
                        </div>

                        <div className="flex items-center justify-between gap-2 bg-[#F8F9FA] rounded-md px-2.5 py-1.5">
                          <span className="font-mono text-xs text-slate-900 truncate">{band.email}</span>
                          <button
                            type="button"
                            onClick={(e) => handleCopyRowEmail(e, band)}
                            aria-label={`Copier l'email de ${band.name}`}
                            className="p-1 text-slate-500 hover:text-slate-900 shrink-0"
                          >
                            {copiedId === band.id ? (
                              <Check className="w-3.5 h-3.5 text-emerald-600" />
                            ) : (
                              <Copy className="w-3.5 h-3.5" />
                            )}
                          </button>
                        </div>

                        <div className="flex items-center justify-between gap-2 text-xs text-slate-500">
                          <div className="space-y-0.5">
                            <div>
                              {band.tier} · {band.contactRole}
                            </div>
                            <div className="text-[11px]">
                              <span
                                className={`font-semibold ${
                                  ACTIVITY_TEXT_COLOR[band.activityStatus ?? 'inconnu']
                                }`}
                              >
                                {getActivityStatusLabel(band.activityStatus)}
                              </span>
                              {band.lastActivityDate && (
                                <span className="font-mono text-slate-500">
                                  {' '}
                                  · {formatIsoDateFr(band.lastActivityDate)}
                                </span>
                              )}
                            </div>
                          </div>
                          <select
                            aria-label={`Statut mobile de ${band.name}`}
                            value={band.status}
                            onChange={(e) =>
                              handleUpdateBand(band.id, {
                                status: e.target.value as OutreachStatus,
                              })
                            }
                            className={`text-xs font-medium bg-transparent border border-slate-200 rounded px-2 py-1 ${
                              STATUS_TEXT_COLOR[band.status]
                            }`}
                          >
                            {STATUS_OPTIONS.filter((s) => s !== 'Tous').map((opt) => (
                              <option key={opt} value={opt} className="text-slate-900">
                                {opt}
                              </option>
                            ))}
                          </select>
                        </div>
                      </div>
                    ))}
                  </div>

                  {/* Desktop table view */}
                  <div className="hidden md:block overflow-x-auto">
                    <table className="w-full text-left border-collapse" data-testid="bands-table">
                      <thead>
                        <tr className="bg-[#F8F9FA] border-b border-slate-200 text-xs font-semibold text-slate-600">
                          <th className="py-3 pl-3 pr-1.5 w-9">
                            <input
                              type="checkbox"
                              checked={allFilteredSelected}
                              onChange={toggleSelectAllFiltered}
                              aria-label="Sélectionner tous les groupes affichés"
                              title="Sélectionner / désélectionner tous les groupes affichés"
                              className="w-4 h-4 accent-[#B91C1C]"
                            />
                          </th>
                          <th className="py-3 px-2.5 lg:px-3">Groupe &amp; Style</th>
                          <th className="py-3 px-2.5 lg:px-3">Localisation</th>
                          <th className="py-3 px-2.5 lg:px-3">Email de contact</th>
                          <th className="py-3 px-2.5 lg:px-3">Niveau &amp; Contact</th>
                          <th className="py-3 px-2.5 lg:px-3">Activité</th>
                          <th className="py-3 px-2.5 lg:px-3">Source</th>
                          <th className="py-3 px-2.5 lg:px-3">Statut</th>
                          <th className="py-3 pl-2.5 pr-3 text-right sticky right-0 bg-[#F8F9FA] shadow-[-1px_0_0_0_rgb(226,232,240)]">
                            Action
                          </th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200 text-sm">
                        {filteredBands.map((band) => {
                          const isSelected = selectedIds.has(band.id);
                          return (
                          <tr
                            key={band.id}
                            onClick={() => setSelectedBandId(band.id)}
                            className={`group hover:bg-slate-50/90 transition-colors cursor-pointer ${
                              isSelected ? 'bg-red-50/40' : 'bg-white'
                            }`}
                          >
                            <td className="py-2.5 pl-3 pr-1.5" onClick={(e) => e.stopPropagation()}>
                              <input
                                type="checkbox"
                                checked={isSelected}
                                onChange={() => toggleSelectBand(band.id)}
                                aria-label={`Sélectionner ${band.name}`}
                                className="w-4 h-4 accent-[#B91C1C]"
                              />
                            </td>
                            <td className="py-2.5 px-2.5 lg:px-3 max-w-[240px]">
                              <div className="font-semibold text-slate-900 truncate" title={band.name}>
                                {band.name}
                              </div>
                              <div
                                className="text-xs text-slate-500 truncate"
                                title={`${band.genre} · ${band.subgenre}`}
                              >
                                <span
                                  className={
                                    isRockOrMetalGenre(band.genre)
                                      ? 'text-[#B91C1C] font-medium'
                                      : 'text-slate-600 font-medium'
                                  }
                                >
                                  {band.genre}
                                </span>
                                <span aria-hidden="true"> · </span>
                                <span>{band.subgenre}</span>
                              </div>
                            </td>

                            <td className="py-2.5 px-2.5 lg:px-3 text-xs text-slate-600 whitespace-nowrap">
                              <span className="font-medium text-slate-800">{band.city}</span>
                              <span aria-hidden="true"> · </span>
                              <span>{band.region}</span>
                            </td>

                            <td className="py-2.5 px-2.5 lg:px-3 max-w-[260px]">
                              <div className="flex items-center gap-1.5 min-w-0">
                                <span
                                  className="font-mono text-xs text-slate-900 truncate"
                                  title={band.email}
                                >
                                  {band.email}
                                </span>
                                <button
                                  type="button"
                                  onClick={(e) => handleCopyRowEmail(e, band)}
                                  aria-label={`Copier l'email de ${band.name}`}
                                  className="p-1 text-slate-400 hover:text-slate-800 rounded shrink-0"
                                >
                                  {copiedId === band.id ? (
                                    <Check className="w-3.5 h-3.5 text-emerald-600" />
                                  ) : (
                                    <Copy className="w-3.5 h-3.5" />
                                  )}
                                </button>
                              </div>
                            </td>

                            <td className="py-2.5 px-2.5 lg:px-3 text-xs whitespace-nowrap">
                              <div className="font-medium text-slate-800">{band.tier}</div>
                              <div className="text-slate-500">{band.contactRole}</div>
                            </td>

                            <td
                              className="py-2.5 px-2.5 lg:px-3 text-xs whitespace-nowrap"
                              title={band.activityNote || undefined}
                            >
                              <div
                                className={`font-semibold ${
                                  ACTIVITY_TEXT_COLOR[band.activityStatus ?? 'inconnu']
                                }`}
                              >
                                {getActivityStatusLabel(band.activityStatus)}
                              </div>
                              {band.lastActivityDate ? (
                                <div className="font-mono text-[11px] text-slate-500">
                                  {band.hasUpcomingEvent ? 'À venir · ' : ''}
                                  {formatIsoDateFr(band.lastActivityDate)}
                                </div>
                              ) : (
                                <div className="text-[11px] text-slate-400">
                                  {band.activityCheckedAt ? 'Aucune date' : 'À vérifier'}
                                </div>
                              )}
                            </td>

                            <td className="py-2.5 px-2.5 lg:px-3 text-xs whitespace-nowrap">
                              {band.sourceUrl ? (
                                <a
                                  href={band.sourceUrl}
                                  target="_blank"
                                  rel="noreferrer"
                                  onClick={(e) => e.stopPropagation()}
                                  className="inline-flex items-center gap-1 text-slate-600 hover:text-[#B91C1C] hover:underline"
                                >
                                  {band.sourceLabel}
                                  <ExternalLink className="w-3 h-3 shrink-0" />
                                </a>
                              ) : (
                                <span className="text-slate-500">{band.sourceLabel}</span>
                              )}
                            </td>

                            <td className="py-2.5 px-2.5 lg:px-3 whitespace-nowrap" onClick={(e) => e.stopPropagation()}>
                              <select
                                aria-label={`Statut de ${band.name}`}
                                value={band.status}
                                onChange={(e) =>
                                  handleUpdateBand(band.id, {
                                    status: e.target.value as OutreachStatus,
                                  })
                                }
                                className={`text-xs font-medium bg-transparent border border-slate-200 rounded px-2 py-1 focus:outline-none focus:border-[#B91C1C] ${
                                  STATUS_TEXT_COLOR[band.status]
                                }`}
                              >
                                {STATUS_OPTIONS.filter((s) => s !== 'Tous').map((opt) => (
                                  <option key={opt} value={opt} className="text-slate-900">
                                    {opt}
                                  </option>
                                ))}
                              </select>
                            </td>

                            <td
                              className={`py-2.5 pl-2.5 pr-3 text-right whitespace-nowrap sticky right-0 shadow-[-1px_0_0_0_rgb(226,232,240)] transition-colors ${
                                isSelected
                                  ? 'bg-[#fef2f2]'
                                  : 'bg-white group-hover:bg-slate-50'
                              }`}
                            >
                              <button
                                type="button"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  setSelectedBandId(band.id);
                                }}
                                className="px-2.5 py-1 text-xs font-medium text-slate-700 bg-white border border-slate-200 rounded hover:bg-slate-100 transition-colors"
                              >
                                Contacter
                              </button>
                            </td>
                          </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </>
              )}
            </div>
          </section>
        )}

        {activeTab === 'discover' && (
          <WebDiscoveryPanel
            onImportCandidates={handleImportCandidates}
            onSwitchToDb={() => setActiveTab('database')}
            onQuickAdd={(email, url) => {
              setQuickAddPrefill({ email, url });
              setAddModalOpen(true);
            }}
          />
        )}

        {activeTab === 'template' && (
          <OutreachTemplateView
            studioName={studioName}
            onChangeStudioName={setStudioName}
            outlookEmail={outlookEmail}
            onChangeOutlookEmail={setOutlookEmail}
            bulkSubject={bulkSubject}
            onChangeBulkSubject={setBulkSubject}
            bulkBody={bulkBody}
            onChangeBulkBody={setBulkBody}
            bulkSubjectEn={bulkSubjectEn}
            onChangeBulkSubjectEn={setBulkSubjectEn}
            bulkBodyEn={bulkBodyEn}
            onChangeBulkBodyEn={setBulkBodyEn}
            individualSubject={individualSubject}
            onChangeIndividualSubject={setIndividualSubject}
            individualBody={individualBody}
            onChangeIndividualBody={setIndividualBody}
            individualSubjectEn={individualSubjectEn}
            onChangeIndividualSubjectEn={setIndividualSubjectEn}
            individualBodyEn={individualBodyEn}
            onChangeIndividualBodyEn={setIndividualBodyEn}
            sampleBand={bands[0] ?? VERIFIED_BELGIAN_BANDS[0]}
          />
        )}
      </main>

      <footer className="border-t border-slate-200 bg-white py-4 px-6 text-xs text-slate-500">
        <div className="max-w-[1720px] mx-auto flex flex-col sm:flex-row items-center justify-between gap-2">
          <span>BelgaRoster · Prospection studio de groupes belges</span>
          <span>Données publiques issues de VI.BE, Court-Circuit, Bandcamp et pages officielles d’artistes</span>
        </div>
      </footer>

      <BandDetailDrawer
        band={selectedBand}
        studioName={studioName}
        individualSubject={individualSubject}
        individualBody={individualBody}
        individualSubjectEn={individualSubjectEn}
        individualBodyEn={individualBodyEn}
        m365Connected={m365Status.connected}
        m365Configured={m365Status.configured}
        onConnectM365={handleConnectM365}
        onSendViaM365={handleSendViaM365}
        onClose={() => setSelectedBandId(null)}
        onUpdateBand={handleUpdateBand}
        onDeleteBand={handleDeleteBand}
        onReanalyzeBand={handleReanalyzeSingleBand}
      />

      <AddBandModal
        open={addModalOpen}
        onClose={() => {
          setAddModalOpen(false);
          setQuickAddPrefill({ email: '', url: '' });
        }}
        onAddBand={handleAddBand}
        initialEmail={quickAddPrefill.email}
        initialUrl={quickAddPrefill.url}
      />

      <BulkOutreachModal
        open={bulkModalOpen}
        bands={selectedBands}
        outlookEmail={outlookEmail}
        subjectFr={bulkSubject}
        bodyFr={bulkBody}
        subjectEn={bulkSubjectEn}
        bodyEn={bulkBodyEn}
        m365Connected={m365Status.connected}
        m365Configured={m365Status.configured}
        onConnectM365={handleConnectM365}
        onSendViaM365={handleSendViaM365}
        onChangeOutlookEmail={setOutlookEmail}
        onChangeSubjectFr={setBulkSubject}
        onChangeBodyFr={setBulkBody}
        onChangeSubjectEn={setBulkSubjectEn}
        onChangeBodyEn={setBulkBodyEn}
        onRemoveBand={(id) => toggleSelectBand(id)}
        onMarkContacted={async (ids) => {
          await handleBulkStatusUpdate(ids, 'Contacté');
        }}
        onClose={() => setBulkModalOpen(false)}
      />

      <Microsoft365SetupModal
        open={m365SetupOpen}
        onClose={() => setM365SetupOpen(false)}
        configured={m365Status.configured}
        redirectUri={m365Status.redirectUri}
        onConnect={() => {
          setM365SetupOpen(false);
          void handleConnectM365();
        }}
      />
    </div>
  );
}
