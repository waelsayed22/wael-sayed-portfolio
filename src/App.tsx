import React, { useCallback, useEffect, useState } from 'react';
import {
  BookOpen,
  Download,
  FileText,
  FolderGit2,
  History,
  Moon,
  QrCode,
  Settings,
  Sun,
} from 'lucide-react';
import { APP_VERSION } from './config/version';
import { AboutCard } from './components/AboutCard';
import { ChangelogView } from './components/ChangelogView';
import { DownloadsView } from './components/DownloadsView';
import { ProjectsView } from './components/ProjectsView';
import { ResumeView } from './components/ResumeView';
import { SettingsView } from './components/SettingsView';
import { ShareModal } from './components/ShareModal';
import { ToastItem, ToastStack } from './components/ToastStack';
import { UserGuideView } from './components/UserGuideView';
import { AppTab, ResumeStyle, RoleTrack, UserPreferences } from './types/resume';
import {
  getDefaultPreferences,
  getLastSeenVersion,
  loadPreferences,
  savePreferences,
  setLastSeenVersion,
} from './utils/storage';

const TABS: Array<{ id: AppTab; label: string; icon: React.ReactNode }> = [
  { id: 'resume', label: 'Resume', icon: <FileText size={16} aria-hidden="true" /> },
  { id: 'projects', label: 'Projects', icon: <FolderGit2 size={16} aria-hidden="true" /> },
  { id: 'downloads', label: 'DOCX & PDF', icon: <Download size={16} aria-hidden="true" /> },
  { id: 'guide', label: 'User Guide', icon: <BookOpen size={16} aria-hidden="true" /> },
  { id: 'changelog', label: 'Changelog', icon: <History size={16} aria-hidden="true" /> },
  { id: 'settings', label: 'Settings', icon: <Settings size={16} aria-hidden="true" /> },
];

function getInitialTab(): AppTab {
  if (typeof window === 'undefined') return 'resume';
  const param = new URLSearchParams(window.location.search).get('tab');
  if (param && TABS.some((t) => t.id === param)) {
    return param as AppTab;
  }
  return 'resume';
}

export const App: React.FC = () => {
  const [prefs, setPrefs] = useState<UserPreferences>(() => loadPreferences());
  const [activeTab, setActiveTab] = useState<AppTab>(() => getInitialTab());
  const [shareOpen, setShareOpen] = useState(false);
  const [toasts, setToasts] = useState<ToastItem[]>([]);
  const [waitingWorker, setWaitingWorker] = useState<ServiceWorker | null>(null);
  const [hasUnreadChangelog, setHasUnreadChangelog] = useState<boolean>(() => {
    const last = getLastSeenVersion();
    return Boolean(last && last !== APP_VERSION);
  });

  const pushToast = useCallback((message: string, actionLabel?: string, onAction?: () => void) => {
    const id = `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
    setToasts((prev) => [...prev, { id, message, actionLabel, onAction }]);
    if (!onAction) {
      window.setTimeout(() => {
        setToasts((prev) => prev.filter((t) => t.id !== id));
      }, 4000);
    }
  }, []);

  const dismissToast = useCallback((id: string) => {
    setToasts((prev) => prev.filter((t) => t.id !== id));
  }, []);

  useEffect(() => {
    document.documentElement.setAttribute('data-theme', prefs.theme);
    savePreferences(prefs);
  }, [prefs]);

  useEffect(() => {
    if (activeTab === 'changelog') {
      setLastSeenVersion(APP_VERSION);
      setHasUnreadChangelog(false);
    }
  }, [activeTab]);

  useEffect(() => {
    if (!('serviceWorker' in navigator)) return;

    let refreshing = false;
    const onControllerChange = () => {
      if (refreshing) return;
      refreshing = true;
      window.location.reload();
    };
    navigator.serviceWorker.addEventListener('controllerchange', onControllerChange);

    navigator.serviceWorker
      .register('/sw.js')
      .then((reg) => {
        if (reg.waiting) {
          setWaitingWorker(reg.waiting);
        }
        reg.addEventListener('updatefound', () => {
          const installing = reg.installing;
          if (!installing) return;
          installing.addEventListener('statechange', () => {
            if (installing.state === 'installed' && navigator.serviceWorker.controller) {
              setWaitingWorker(installing);
            }
          });
        });
      })
      .catch((err) => {
        console.warn('Service Worker registration skipped:', err);
      });

    return () => {
      navigator.serviceWorker.removeEventListener('controllerchange', onControllerChange);
    };
  }, []);

  useEffect(() => {
    if (!waitingWorker) return;
    pushToast('Update Available — Click to Refresh', 'Refresh', () => {
      waitingWorker.postMessage({ type: 'SKIP_WAITING' });
    });
  }, [waitingWorker, pushToast]);

  const handleCheckPwaUpdate = async () => {
    if (!('serviceWorker' in navigator)) {
      pushToast('Offline service worker is not supported in this browser.');
      return;
    }
    try {
      const reg = await navigator.serviceWorker.getRegistration();
      if (!reg) {
        pushToast('No active service worker registration found.');
        return;
      }
      await reg.update();
      if (reg.waiting) {
        setWaitingWorker(reg.waiting);
      } else {
        pushToast(`You are on the latest version (v${APP_VERSION}).`);
      }
    } catch {
      pushToast('Could not check for updates while offline.');
    }
  };

  const handleUpdatePrefs = (next: UserPreferences) => {
    setPrefs(next);
  };

  const handleStyleChange = (style: ResumeStyle) => {
    setPrefs((prev) => ({ ...prev, style }));
  };

  const handleTrackChange = (track: RoleTrack) => {
    setPrefs((prev) => ({ ...prev, track }));
  };

  const handlePreviewVariant = (style: ResumeStyle, track: RoleTrack) => {
    setPrefs((prev) => ({ ...prev, style, track }));
    setActiveTab('resume');
  };

  return (
    <div className="app-shell">
      <header className="topbar no-print">
        <div className="container">
          <div className="topbar-inner">
            <div className="brand">
              <div className="brand-monogram" aria-hidden="true">
                WS
              </div>
              <div className="brand-text">
                <h1 className="brand-title">Wael Sayed</h1>
                <span className="brand-version">v{APP_VERSION} • Resume &amp; Portfolio</span>
              </div>
            </div>

            <div className="topbar-actions">
              <button
                type="button"
                className="btn"
                onClick={() => setShareOpen(true)}
                aria-label="Share portfolio QR code"
              >
                <QrCode size={16} aria-hidden="true" />
                <span>Share QR</span>
              </button>
              <button
                type="button"
                className="btn btn-icon"
                onClick={() =>
                  setPrefs((prev) => ({
                    ...prev,
                    theme: prev.theme === 'dark' ? 'light' : 'dark',
                  }))
                }
                aria-label={`Switch to ${prefs.theme === 'dark' ? 'light' : 'dark'} theme`}
                title="Toggle dark or light theme"
              >
                {prefs.theme === 'dark' ? <Sun size={18} aria-hidden="true" /> : <Moon size={18} aria-hidden="true" />}
              </button>
            </div>
          </div>

          <nav className="nav-tabs" aria-label="Primary sections">
            {TABS.map((tab) => (
              <button
                key={tab.id}
                type="button"
                className={`tab-btn ${activeTab === tab.id ? 'active' : ''}`}
                onClick={() => setActiveTab(tab.id)}
              >
                {tab.icon}
                <span>{tab.label}</span>
                {tab.id === 'changelog' && hasUnreadChangelog && (
                  <span className="tag tag-accent" style={{ fontSize: '0.7rem', padding: '0.05rem 0.4rem' }}>
                    New
                  </span>
                )}
              </button>
            ))}
          </nav>
        </div>
      </header>

      <main className="main-content">
        <div className="container">
          {activeTab === 'resume' && (
            <ResumeView
              prefs={prefs}
              onChangeStyle={handleStyleChange}
              onChangeTrack={handleTrackChange}
            />
          )}
          {activeTab === 'projects' && <ProjectsView />}
          {activeTab === 'downloads' && <DownloadsView onPreviewVariant={handlePreviewVariant} />}
          {activeTab === 'guide' && <UserGuideView />}
          {activeTab === 'changelog' && <ChangelogView />}
          {activeTab === 'settings' && (
            <SettingsView
              prefs={prefs}
              onUpdatePrefs={handleUpdatePrefs}
              onResetPrefs={() => setPrefs(getDefaultPreferences())}
              onOpenChangelog={() => setActiveTab('changelog')}
              onCheckPwaUpdate={handleCheckPwaUpdate}
              onNotify={(msg) => pushToast(msg)}
            />
          )}

          <AboutCard prefs={prefs} />
        </div>
      </main>

      <ShareModal
        open={shareOpen}
        onClose={() => setShareOpen(false)}
        onNotify={(msg) => pushToast(msg)}
      />

      <ToastStack toasts={toasts} onDismiss={dismissToast} />
    </div>
  );
};

export default App;
