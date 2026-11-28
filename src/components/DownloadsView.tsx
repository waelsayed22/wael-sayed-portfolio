import React from 'react';
import { Download, Eye, FileText } from 'lucide-react';
import { DOWNLOAD_ASSETS } from '../data/catalog';
import { ResumeStyle, RoleTrack } from '../types/resume';

interface DownloadsViewProps {
  onPreviewVariant: (style: ResumeStyle, track: RoleTrack) => void;
}

export const DownloadsView: React.FC<DownloadsViewProps> = ({ onPreviewVariant }) => {
  return (
    <div>
      <div className="glass-card" style={{ marginBottom: '1.25rem' }}>
        <h2 style={{ margin: 0, fontSize: '1.25rem' }}>Resume Downloads Center (DOCX &amp; PDF)</h2>
        <p style={{ margin: '0.35rem 0 0', color: 'var(--text-secondary)', fontSize: '0.92rem' }}>
          All 4 resume styles are bundled in both editable Microsoft Word (<code>.docx</code>) and print-ready vector PDF (<code>.pdf</code>), photo-free and engineered for ATS parsers like Alignerr, Greenhouse, Lever, and Workday.
        </p>
      </div>

      <div className="cards-grid">
        {DOWNLOAD_ASSETS.map((asset) => (
          <article
            key={asset.slug}
            className="glass-card"
            style={{ display: 'flex', flexDirection: 'column', justifyContent: 'space-between', gap: '1rem' }}
          >
            <div>
              <div style={{ display: 'flex', alignItems: 'center', gap: '0.5rem', marginBottom: '0.4rem' }}>
                <FileText size={20} style={{ color: 'var(--accent)', flexShrink: 0 }} aria-hidden="true" />
                <h3 style={{ margin: 0, fontSize: '1.08rem' }}>{asset.title}</h3>
              </div>
              <p style={{ margin: '0 0 0.7rem', color: 'var(--text-secondary)', fontSize: '0.9rem' }}>
                {asset.subtitle}
              </p>
              <div className="tag tag-accent" style={{ display: 'inline-flex', whiteSpace: 'normal' }}>
                Best for: {asset.recommendedFor}
              </div>
            </div>

            <div style={{ display: 'flex', flexWrap: 'wrap', gap: '0.5rem' }}>
              <a className="btn btn-primary" href={asset.pdfPath} download style={{ flex: '1 1 120px' }}>
                <Download size={16} aria-hidden="true" />
                PDF
              </a>
              <a className="btn" href={asset.docxPath} download style={{ flex: '1 1 120px' }}>
                <Download size={16} aria-hidden="true" />
                DOCX
              </a>
              <button
                type="button"
                className="btn btn-ghost"
                style={{ width: '100%' }}
                onClick={() => onPreviewVariant(asset.style, asset.track)}
              >
                <Eye size={16} aria-hidden="true" />
                Preview Style in Browser
              </button>
            </div>
          </article>
        ))}
      </div>
    </div>
  );
};
