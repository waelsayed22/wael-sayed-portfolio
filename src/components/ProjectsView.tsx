import React, { useMemo, useState } from 'react';
import { ExternalLink, Search } from 'lucide-react';
import { RESUME_DATA } from '../data/catalog';

export const ProjectsView: React.FC = () => {
  const [selectedCategory, setSelectedCategory] = useState<string>('All');
  const [query, setQuery] = useState<string>('');

  const categories = useMemo(() => {
    const unique = Array.from(new Set(RESUME_DATA.projects.map((p) => p.category)));
    return ['All', ...unique];
  }, []);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return RESUME_DATA.projects.filter((project) => {
      const catOk = selectedCategory === 'All' || project.category === selectedCategory;
      if (!catOk) return false;
      if (!q) return true;
      return (
        project.name.toLowerCase().includes(q) ||
        project.summary.toLowerCase().includes(q) ||
        project.stack.some((s) => s.toLowerCase().includes(q))
      );
    });
  }, [selectedCategory, query]);

  return (
    <div>
      <div className="glass-card" style={{ marginBottom: '1.25rem' }}>
        <div
          style={{
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            flexWrap: 'wrap',
            gap: '0.75rem',
            marginBottom: '0.9rem',
          }}
        >
          <div>
            <h2 style={{ margin: 0, fontSize: '1.25rem' }}>Live Projects &amp; Deployed Web Tools</h2>
            <p style={{ margin: '0.2rem 0 0', color: 'var(--text-secondary)', fontSize: '0.9rem' }}>
              Selected production builds spanning Healthcare Stock Analytics, PC Diagnostics, EdTech, and Productivity PWAs.
            </p>
          </div>
          <div style={{ position: 'relative', minWidth: 'min(100%, 260px)' }}>
            <Search
              size={16}
              aria-hidden="true"
              style={{
                position: 'absolute',
                insetInlineStart: '0.75rem',
                top: '50%',
                transform: 'translateY(-50%)',
                color: 'var(--text-muted)',
              }}
            />
            <input
              type="search"
              className="text-input"
              style={{ paddingInlineStart: '2.25rem' }}
              placeholder="Filter by name or stack…"
              aria-label="Filter projects"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
            />
          </div>
        </div>

        <div className="pill-group" role="group" aria-label="Project categories">
          {categories.map((cat) => (
            <button
              key={cat}
              type="button"
              className={`chip-btn ${selectedCategory === cat ? 'active' : ''}`}
              onClick={() => setSelectedCategory(cat)}
            >
              {cat}
            </button>
          ))}
        </div>
      </div>

      {filtered.length === 0 ? (
        <div className="glass-card" style={{ textAlign: 'center', padding: '2rem' }}>
          <p style={{ margin: '0 0 0.75rem', color: 'var(--text-secondary)' }}>
            No projects matched your current filter.
          </p>
          <button
            type="button"
            className="btn btn-primary"
            onClick={() => {
              setSelectedCategory('All');
              setQuery('');
            }}
          >
            Reset Filters
          </button>
        </div>
      ) : (
        <div className="cards-grid">
          {filtered.map((project) => (
            <article
              key={project.id}
              className="glass-card"
              style={{ display: 'flex', flexDirection: 'column', justifyContent: 'space-between', gap: '0.85rem' }}
            >
              <div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: '0.5rem' }}>
                  <h3 style={{ margin: 0, fontSize: '1.08rem' }}>{project.name}</h3>
                  <span className="tag tag-accent">{project.category}</span>
                </div>
                <p style={{ margin: '0.55rem 0 0.75rem', color: 'var(--text-secondary)', fontSize: '0.92rem' }}>
                  {project.summary}
                </p>
                <div className="stack-tags">
                  {project.stack.map((tech) => (
                    <span key={tech} className="tag">
                      {tech}
                    </span>
                  ))}
                </div>
              </div>

              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '0.5rem', flexWrap: 'wrap' }}>
                {project.url ? (
                  <a
                    href={project.url}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="btn btn-primary"
                    style={{ width: '100%' }}
                  >
                    Open Live App
                    <ExternalLink size={15} aria-hidden="true" />
                  </a>
                ) : (
                  <span
                    className="tag"
                    style={{ width: '100%', justifyContent: 'center', minHeight: '44px' }}
                  >
                    Local PWA Build (Redeploy Pending on Vercel)
                  </span>
                )}
              </div>
            </article>
          ))}
        </div>
      )}
    </div>
  );
};
