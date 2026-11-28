import React from 'react';
import { ExternalLink, Mail } from 'lucide-react';
import { RESUME_DATA } from '../data/catalog';
import { UserPreferences } from '../types/resume';
import { sanitizeExternalUrl } from '../utils/storage';

interface AboutCardProps {
  prefs: UserPreferences;
}

export const AboutCard: React.FC<AboutCardProps> = ({ prefs }) => {
  const linkedin = sanitizeExternalUrl(prefs.linkedinUrl || RESUME_DATA.identity.linkedin);
  const github = sanitizeExternalUrl(prefs.githubUrl || RESUME_DATA.identity.github);

  return (
    <footer className="site-footer no-print">
      <div
        className="glass-card"
        style={{
          textAlign: 'center',
          borderStyle: 'dashed',
          display: 'grid',
          justifyItems: 'center',
          gap: '0.65rem',
        }}
      >
        <img
          src="/images/about-me.jpg"
          alt="Wael Sayed"
          loading="lazy"
          style={{
            width: '84px',
            height: '84px',
            borderRadius: '50%',
            objectFit: 'cover',
            border: '3px solid var(--accent)',
            boxShadow: 'var(--shadow-sm)',
          }}
        />
        <h3 style={{ margin: 0, fontSize: '1.15rem' }}>Designed by Wael Sayed</h3>
        <p
          style={{
            margin: 0,
            maxWidth: '540px',
            color: 'var(--text-secondary)',
            fontSize: '0.92rem',
          }}
        >
          Vibe coder, Excel &amp; data analyst, health inspector, and Arabic/English writer. Here you can switch between my resume styles, explore live apps, and download ATS-ready DOCX or PDF copies.
        </p>
        <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'center', gap: '0.5rem', marginTop: '0.25rem' }}>
          <a className="btn" href={`mailto:${RESUME_DATA.identity.email}`}>
            <Mail size={16} aria-hidden="true" />
            Email
          </a>
          {linkedin && (
            <a className="btn" href={linkedin} target="_blank" rel="noopener noreferrer">
              LinkedIn
              <ExternalLink size={15} aria-hidden="true" />
            </a>
          )}
          {github && (
            <a className="btn" href={github} target="_blank" rel="noopener noreferrer">
              GitHub
              <ExternalLink size={15} aria-hidden="true" />
            </a>
          )}
        </div>
      </div>
    </footer>
  );
};
