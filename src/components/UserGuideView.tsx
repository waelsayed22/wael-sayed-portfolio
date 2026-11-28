import React from 'react';

export const UserGuideView: React.FC = () => {
  return (
    <div style={{ display: 'grid', gap: '1rem' }}>
      <article className="glass-card">
        <h2 style={{ margin: '0 0 0.5rem', fontSize: '1.25rem' }}>User Guide — How to Use Your Resume &amp; Portfolio Hub</h2>
        <p style={{ margin: 0, color: 'var(--text-secondary)' }}>
          This hub unifies your ATS-ready Word/PDF resumes and your live portfolio into one place so you can apply confidently on Alignerr, corporate portals, and direct recruiter outreach.
        </p>
      </article>

      <article className="glass-card">
        <h3 style={{ margin: '0 0 0.45rem' }}>1. Which Resume File Should You Upload?</h3>
        <ul className="sheet-list">
          <li>
            <strong>Alignerr, Outlier, Mercor &amp; ATS Portals:</strong> Use <code>Wael_Sayed_ATS_Alignerr.pdf</code> (or <code>.docx</code> if the form asks for Word). Single-column, parser-proof, photo-free.
          </li>
          <li>
            <strong>HR, Operations, Healthcare &amp; Excel Roles:</strong> Use <code>Wael_Sayed_Corporate_Executive.pdf</code> / <code>.docx</code>.
          </li>
          <li>
            <strong>Startups, Tech &amp; Vibe-Coding Teams:</strong> Use <code>Wael_Sayed_Modern_Tech.pdf</code> / <code>.docx</code>.
          </li>
          <li>
            <strong>Creative Writing, EdTech &amp; Bilingual Roles:</strong> Use <code>Wael_Sayed_Bilingual_Creative.pdf</code> / <code>.docx</code>.
          </li>
        </ul>
      </article>

      <article className="glass-card">
        <h3 style={{ margin: '0 0 0.45rem' }}>2. Live Style &amp; Role Track Switching</h3>
        <p style={{ margin: 0, color: 'var(--text-secondary)' }}>
          In the <strong>Resume</strong> tab, toggle between all 4 visual styles and 4 role tracks in real time. Click <strong>Print / Save Current View</strong> to export any custom combination straight from your browser as a clean A4 PDF.
        </p>
      </article>

      <article className="glass-card">
        <h3 style={{ margin: '0 0 0.45rem' }}>3. Adding Your LinkedIn / GitHub &amp; Sharing via QR</h3>
        <p style={{ margin: 0, color: 'var(--text-secondary)' }}>
          Open <strong>Settings</strong> to add your LinkedIn and GitHub URLs, hide or show your phone number publicly, or export a JSON backup. Click <strong>Share QR</strong> in the top bar anytime to generate an offline scannable QR code for the live page URL.
        </p>
      </article>
    </div>
  );
};
