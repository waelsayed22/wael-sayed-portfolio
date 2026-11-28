import React, { useRef, useState } from 'react';
import { Download, History, RefreshCw, RotateCcw, Upload } from 'lucide-react';
import { APP_VERSION, RELEASE_DATE } from '../config/version';
import { UserPreferences } from '../types/resume';
import { parseImportedPreferences, sanitizeExternalUrl } from '../utils/storage';
import { ConfirmModal } from './ConfirmModal';

interface SettingsViewProps {
  prefs: UserPreferences;
  onUpdatePrefs: (next: UserPreferences) => void;
  onResetPrefs: () => void;
  onOpenChangelog: () => void;
  onCheckPwaUpdate: () => void;
  onNotify: (message: string) => void;
}

export const SettingsView: React.FC<SettingsViewProps> = ({
  prefs,
  onUpdatePrefs,
  onResetPrefs,
  onOpenChangelog,
  onCheckPwaUpdate,
  onNotify,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [confirmResetOpen, setConfirmResetOpen] = useState(false);

  const [linkedinInput, setLinkedinInput] = useState(prefs.linkedinUrl);
  const [githubInput, setGithubInput] = useState(prefs.githubUrl);
  const [headlineInput, setHeadlineInput] = useState(prefs.customHeadline);

  const handleSaveLinks = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanLinkedin = linkedinInput.trim() ? sanitizeExternalUrl(linkedinInput) : '';
    const cleanGithub = githubInput.trim() ? sanitizeExternalUrl(githubInput) : '';

    if (linkedinInput.trim() && !cleanLinkedin) {
      onNotify('Please enter a valid http/https LinkedIn URL.');
      return;
    }
    if (githubInput.trim() && !cleanGithub) {
      onNotify('Please enter a valid http/https GitHub URL.');
      return;
    }

    onUpdatePrefs({
      ...prefs,
      linkedinUrl: cleanLinkedin,
      githubUrl: cleanGithub,
      customHeadline: headlineInput.trim(),
    });
    onNotify('Profile links and headline updated locally.');
  };

  const handleExportJson = () => {
    const payload = JSON.stringify(prefs, null, 2);
    const blob = new Blob([payload], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `wael-sayed-resume-settings-v${APP_VERSION}.json`;
    a.click();
    URL.revokeObjectURL(url);
    onNotify('Settings JSON backup exported.');
  };

  const handleImportJson = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    event.target.value = '';
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = parseImportedPreferences(text);
      if (!parsed.ok) {
        onNotify(parsed.error);
        return;
      }
      onUpdatePrefs(parsed.data);
      setLinkedinInput(parsed.data.linkedinUrl);
      setGithubInput(parsed.data.githubUrl);
      setHeadlineInput(parsed.data.customHeadline);
      onNotify('Settings backup imported and validated.');
    } catch {
      onNotify('Failed to read the selected JSON file.');
    }
  };

  return (
    <div style={{ display: 'grid', gap: '1.25rem' }}>
      {/* App Info & Version */}
      <section className="glass-card">
        <h2 style={{ margin: '0 0 0.75rem', fontSize: '1.2rem' }}>App Info &amp; Version</h2>
        <div
          style={{
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            flexWrap: 'wrap',
            gap: '0.75rem',
          }}
        >
          <div>
            <div>
              <strong>Version {APP_VERSION}</strong>
            </div>
            <div style={{ color: 'var(--text-secondary)', fontSize: '0.9rem' }}>
              Release Date: {RELEASE_DATE}
            </div>
          </div>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '0.5rem' }}>
            <button type="button" className="btn" onClick={onOpenChangelog}>
              <History size={16} aria-hidden="true" />
              View Changelog
            </button>
            <button type="button" className="btn btn-primary" onClick={onCheckPwaUpdate}>
              <RefreshCw size={16} aria-hidden="true" />
              Check for PWA Updates
            </button>
          </div>
        </div>
      </section>

      {/* Profile Links & Privacy Controls */}
      <section className="glass-card">
        <h2 style={{ margin: '0 0 0.75rem', fontSize: '1.2rem' }}>Profile Links &amp; Display Preferences</h2>
        <form onSubmit={handleSaveLinks} style={{ display: 'grid', gap: '0.9rem' }}>
          <div>
            <label className="field-label" htmlFor="linkedin-url-input">
              LinkedIn Profile URL
            </label>
            <input
              id="linkedin-url-input"
              type="url"
              className="text-input"
              placeholder="https://www.linkedin.com/in/your-handle"
              value={linkedinInput}
              onChange={(e) => setLinkedinInput(e.target.value)}
            />
          </div>

          <div>
            <label className="field-label" htmlFor="github-url-input">
              GitHub Profile URL (optional)
            </label>
            <input
              id="github-url-input"
              type="url"
              className="text-input"
              placeholder="https://github.com/your-username"
              value={githubInput}
              onChange={(e) => setGithubInput(e.target.value)}
            />
          </div>

          <div>
            <label className="field-label" htmlFor="custom-headline-input">
              Custom Headline Override (leave blank to use role-track headline)
            </label>
            <input
              id="custom-headline-input"
              type="text"
              className="text-input"
              placeholder="e.g., AI Trainer • Vibe Coding Developer • Data & Excel Analyst"
              value={headlineInput}
              onChange={(e) => setHeadlineInput(e.target.value)}
            />
          </div>

          <div>
            <button type="submit" className="btn btn-primary">
              Save Preferences
            </button>
          </div>
        </form>
      </section>

      {/* JSON Backup Export & Import */}
      <section className="glass-card">
        <h2 style={{ margin: '0 0 0.45rem', fontSize: '1.2rem' }}>Backup, Export &amp; Import</h2>
        <p style={{ margin: '0 0 1rem', color: 'var(--text-secondary)', fontSize: '0.9rem' }}>
          Export your configured links, visual style, and preferences as a schema-validated JSON file, or restore a previous backup.
        </p>

        <input
          ref={fileInputRef}
          type="file"
          accept="application/json,.json"
          onChange={handleImportJson}
          style={{ display: 'none' }}
        />

        <div style={{ display: 'flex', flexWrap: 'wrap', gap: '0.6rem' }}>
          <button type="button" className="btn btn-primary" onClick={handleExportJson}>
            <Download size={16} aria-hidden="true" />
            Export JSON Backup
          </button>
          <button type="button" className="btn" onClick={() => fileInputRef.current?.click()}>
            <Upload size={16} aria-hidden="true" />
            Import JSON Backup
          </button>
          <button type="button" className="btn" onClick={() => setConfirmResetOpen(true)}>
            <RotateCcw size={16} aria-hidden="true" />
            Reset to Defaults
          </button>
        </div>
      </section>

      <ConfirmModal
        open={confirmResetOpen}
        title="Reset Local Preferences?"
        description="This clears your custom LinkedIn/GitHub link overrides and reverts the style, theme, and track settings to defaults."
        confirmLabel="Reset Defaults"
        onConfirm={() => {
          onResetPrefs();
          setLinkedinInput('');
          setGithubInput('');
          setHeadlineInput('');
          setConfirmResetOpen(false);
          onNotify('Preferences reset to defaults.');
        }}
        onCancel={() => setConfirmResetOpen(false)}
      />
    </div>
  );
};
