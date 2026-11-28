import React from 'react';
import { CHANGELOG_RELEASES } from '../data/catalog';

export const ChangelogView: React.FC = () => {
  return (
    <div style={{ display: 'grid', gap: '1rem' }}>
      <div className="glass-card">
        <h2 style={{ margin: 0, fontSize: '1.25rem' }}>Release Changelog</h2>
        <p style={{ margin: '0.3rem 0 0', color: 'var(--text-secondary)', fontSize: '0.9rem' }}>
          Future updates and improvements will appear here.
        </p>
      </div>

      {CHANGELOG_RELEASES.length === 0 ? (
        <div className="glass-card" style={{ textAlign: 'center', padding: '2rem', color: 'var(--text-secondary)' }}>
          No changelog entries yet. Updates made from here forward will be logged here.
        </div>
      ) : (
        CHANGELOG_RELEASES.map((release) => (
          <article key={release.version} className="glass-card">
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'baseline', flexWrap: 'wrap', gap: '0.5rem' }}>
              <h3 style={{ margin: 0, fontSize: '1.1rem' }}>
                v{release.version} — {release.title}
              </h3>
              <span className="tag tag-accent">{release.date}</span>
            </div>

            <div style={{ display: 'grid', gap: '0.75rem', marginTop: '0.9rem' }}>
              {Object.entries(release.sections).map(([category, items]) => {
                if (!items || items.length === 0) return null;
                return (
                  <div key={category}>
                    <strong style={{ color: 'var(--accent)', fontSize: '0.9rem' }}>{category}</strong>
                    <ul className="sheet-list">
                      {items.map((entry) => (
                        <li key={entry}>{entry}</li>
                      ))}
                    </ul>
                  </div>
                );
              })}
            </div>
          </article>
        ))
      )}
    </div>
  );
};
