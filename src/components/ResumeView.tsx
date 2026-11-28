import React from 'react';
import { Download, ExternalLink, Printer } from 'lucide-react';
import { DOWNLOAD_ASSETS, RESUME_DATA, STYLE_OPTIONS, TRACK_OPTIONS } from '../data/catalog';
import { ResumeStyle, RoleTrack, UserPreferences } from '../types/resume';
import { sanitizeExternalUrl } from '../utils/storage';

interface ResumeViewProps {
  prefs: UserPreferences;
  onChangeStyle: (style: ResumeStyle) => void;
  onChangeTrack: (track: RoleTrack) => void;
}

export const ResumeView: React.FC<ResumeViewProps> = ({
  prefs,
  onChangeStyle,
  onChangeTrack,
}) => {
  const activeTrackInfo = TRACK_OPTIONS.find((t) => t.id === prefs.track) ?? TRACK_OPTIONS[0];
  const matchingAsset =
    DOWNLOAD_ASSETS.find((a) => a.track === prefs.track) ?? DOWNLOAD_ASSETS[0];

  const filteredExperience = RESUME_DATA.experience.filter((exp) =>
    exp.tracks.includes(prefs.track)
  );

  const featuredProjects = RESUME_DATA.projects.filter((p) => p.featuredInResume);

  const linkedin = sanitizeExternalUrl(prefs.linkedinUrl || RESUME_DATA.identity.linkedin);
  const github = sanitizeExternalUrl(prefs.githubUrl || RESUME_DATA.identity.github);
  const headline = prefs.customHeadline.trim() || activeTrackInfo.subtitle;

  return (
    <div>
      {/* Live Style & Role Track Switcher */}
      <div className="control-bar no-print">
        <div className="glass-card">
          <span className="field-label">Visual Resume Style</span>
          <div className="pill-group" role="group" aria-label="Resume visual styles">
            {STYLE_OPTIONS.map((styleOpt) => (
              <button
                key={styleOpt.id}
                type="button"
                className={`chip-btn ${prefs.style === styleOpt.id ? 'active' : ''}`}
                onClick={() => onChangeStyle(styleOpt.id)}
                title={styleOpt.description}
              >
                {styleOpt.label}
              </button>
            ))}
          </div>
        </div>

        <div className="glass-card">
          <span className="field-label">Target Platform / Role Focus</span>
          <div className="pill-group" role="group" aria-label="Target role track">
            {TRACK_OPTIONS.map((trackOpt) => (
              <button
                key={trackOpt.id}
                type="button"
                className={`chip-btn ${prefs.track === trackOpt.id ? 'active' : ''}`}
                onClick={() => onChangeTrack(trackOpt.id)}
              >
                {trackOpt.label}
              </button>
            ))}
          </div>
        </div>
      </div>

      {/* Quick Export Bar */}
      <div
        className="glass-card no-print"
        style={{
          marginBottom: '1.25rem',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          flexWrap: 'wrap',
          gap: '0.75rem',
        }}
      >
        <div style={{ minWidth: 0 }}>
          <strong style={{ display: 'block' }}>{matchingAsset.title}</strong>
          <span style={{ fontSize: '0.86rem', color: 'var(--text-secondary)' }}>
            Recommended for: {matchingAsset.recommendedFor}
          </span>
        </div>
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: '0.5rem' }}>
          <a className="btn btn-primary" href={matchingAsset.pdfPath} download>
            <Download size={16} aria-hidden="true" />
            Download PDF
          </a>
          <a className="btn" href={matchingAsset.docxPath} download>
            <Download size={16} aria-hidden="true" />
            Download DOCX
          </a>
          <button type="button" className="btn" onClick={() => window.print()}>
            <Printer size={16} aria-hidden="true" />
            Print / Save Current View
          </button>
        </div>
      </div>

      {/* Interactive Resume Document Sheet (Photo-Free per user request) */}
      <article className="resume-sheet" data-resume-style={prefs.style} aria-label="Resume Preview">
        <header className="sheet-header">
          <h1 className="sheet-name">{RESUME_DATA.identity.name}</h1>
          <p className="sheet-subtitle">{headline}</p>
          <div className="sheet-contacts">
            <span>{RESUME_DATA.identity.location}</span>
            {prefs.showPhonePublicly && RESUME_DATA.identity.phone && (
              <a href={`tel:${RESUME_DATA.identity.phone.replace(/[^+0-9]/g, '')}`}>
                {RESUME_DATA.identity.phone}
              </a>
            )}
            <a href={`mailto:${RESUME_DATA.identity.email}`}>{RESUME_DATA.identity.email}</a>
            {linkedin && (
              <a href={linkedin} target="_blank" rel="noopener noreferrer">
                LinkedIn <ExternalLink size={12} style={{ verticalAlign: 'middle' }} aria-hidden="true" />
              </a>
            )}
            {github && (
              <a href={github} target="_blank" rel="noopener noreferrer">
                GitHub <ExternalLink size={12} style={{ verticalAlign: 'middle' }} aria-hidden="true" />
              </a>
            )}
          </div>
        </header>

        <section className="sheet-section">
          <h2 className="sheet-heading">Professional Summary</h2>
          <p style={{ margin: 0 }}>{RESUME_DATA.summaries[prefs.track]}</p>
        </section>

        <section className="sheet-section">
          <h2 className="sheet-heading">Core Competencies &amp; Technical Skills</h2>
          {prefs.style === 'tech' || prefs.style === 'creative' ? (
            <div className="skills-pill-grid">
              {RESUME_DATA.skillGroups.map((group) => (
                <div key={group.category} className="skill-box">
                  <div className="skill-box-title">{group.category}</div>
                  <div className="stack-tags">
                    {group.skills.map((skill) => (
                      <span key={skill} className="tag">
                        {skill}
                      </span>
                    ))}
                  </div>
                </div>
              ))}
            </div>
          ) : (
            <div style={{ display: 'grid', gap: '0.4rem' }}>
              {RESUME_DATA.skillGroups.map((group) => (
                <div key={group.category}>
                  <strong>{group.category}: </strong>
                  <span>{group.skills.join(' • ')}</span>
                </div>
              ))}
            </div>
          )}
        </section>

        <section className="sheet-section">
          <h2 className="sheet-heading">Professional Experience</h2>
          {filteredExperience.map((exp) => (
            <div key={exp.role} className="exp-entry">
              <div className="exp-header">
                <span className="exp-role">{exp.role}</span>
                <span className="exp-period">{exp.period}</span>
              </div>
              <div className="exp-org">
                {exp.organization} • {exp.location}
              </div>
              <ul className="sheet-list">
                {exp.bullets.map((bullet) => (
                  <li key={bullet}>{bullet}</li>
                ))}
              </ul>
            </div>
          ))}
        </section>

        <section className="sheet-section">
          <h2 className="sheet-heading">Selected Projects &amp; Deployed Web Applications</h2>
          <div style={{ display: 'grid', gap: '0.75rem' }}>
            {featuredProjects.map((project) => (
              <div key={project.id} style={{ breakInside: 'avoid' }}>
                <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'baseline', gap: '0.5rem' }}>
                  <strong>{project.name}</strong>
                  <span className="tag tag-accent">{project.category}</span>
                  {project.url && (
                    <a
                      href={project.url}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="wrap-anywhere"
                      style={{ marginInlineStart: 'auto', fontSize: '0.86rem' }}
                    >
                      {project.url.replace('https://', '')}
                    </a>
                  )}
                </div>
                <p style={{ margin: '0.2rem 0' }}>{project.summary}</p>
                <div style={{ fontSize: '0.84rem', color: 'var(--sheet-muted)' }}>
                  Stack: {project.stack.join(', ')}
                </div>
              </div>
            ))}
          </div>
        </section>

        <section className="sheet-section">
          <h2 className="sheet-heading">Education</h2>
          {RESUME_DATA.education.map((edu) => (
            <div key={edu.degree}>
              <strong>{edu.degree}</strong> — {edu.institution}, {edu.location} ({edu.year})
            </div>
          ))}
        </section>

        <section className="sheet-section">
          <h2 className="sheet-heading">Courses &amp; Applied Proficiencies</h2>
          <ul className="sheet-list">
            {RESUME_DATA.certifications.map((cert) => (
              <li key={cert.title}>
                <strong>{cert.title}</strong> — {cert.issuer} ({cert.year})
              </li>
            ))}
          </ul>
        </section>

        <section className="sheet-section">
          <h2 className="sheet-heading">Languages</h2>
          <div style={{ display: 'flex', flexWrap: 'wrap', gap: '0.5rem 1.5rem' }}>
            {RESUME_DATA.languages.map((lang) => (
              <div key={lang.name}>
                <strong>{lang.name}:</strong> {lang.level}
              </div>
            ))}
          </div>
        </section>
      </article>
    </div>
  );
};
