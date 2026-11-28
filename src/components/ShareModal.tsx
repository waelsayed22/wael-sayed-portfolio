import React, { useEffect, useMemo, useState } from 'react';
import QRCode from 'qrcode';
import { Copy, Download, Share2, X } from 'lucide-react';

interface ShareModalProps {
  open: boolean;
  onClose: () => void;
  onNotify: (message: string) => void;
}

export const ShareModal: React.FC<ShareModalProps> = ({ open, onClose, onNotify }) => {
  const [svgMarkup, setSvgMarkup] = useState<string>('');
  const [pngDataUrl, setPngDataUrl] = useState<string>('');
  const [qrError, setQrError] = useState<string>('');

  const shareUrl = useMemo(() => {
    if (typeof window === 'undefined') return '';
    return `${window.location.origin}${window.location.pathname}`;
  }, [open]);

  useEffect(() => {
    if (!open || !shareUrl) return;
    let active = true;

    const generateQr = async () => {
      try {
        setQrError('');
        const [svg, png] = await Promise.all([
          QRCode.toString(shareUrl, {
            type: 'svg',
            margin: 3,
            width: 240,
            color: { dark: '#0f172a', light: '#ffffff' },
          }),
          QRCode.toDataURL(shareUrl, {
            margin: 3,
            width: 512,
            color: { dark: '#0f172a', light: '#ffffff' },
          }),
        ]);
        if (!active) return;
        setSvgMarkup(svg);
        setPngDataUrl(png);
      } catch (err) {
        if (!active) return;
        console.error('QR generation failed:', err);
        setQrError('Unable to generate QR code offline in this browser.');
      }
    };

    void generateQr();

    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => {
      active = false;
      window.removeEventListener('keydown', onKeyDown);
    };
  }, [open, shareUrl, onClose]);

  if (!open) return null;

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(shareUrl);
      onNotify('Portfolio link copied to clipboard.');
    } catch {
      onNotify('Copy failed — please select and copy the link manually.');
    }
  };

  const handleDownloadPng = () => {
    if (!pngDataUrl) return;
    const link = document.createElement('a');
    link.href = pngDataUrl;
    link.download = 'wael-sayed-portfolio-qr.png';
    link.click();
  };

  const handleDownloadSvg = () => {
    if (!svgMarkup) return;
    const blob = new Blob([svgMarkup], { type: 'image/svg+xml;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = 'wael-sayed-portfolio-qr.svg';
    link.click();
    URL.revokeObjectURL(url);
  };

  const handleNativeShare = async () => {
    if (!navigator.share) return;
    try {
      await navigator.share({
        title: 'Wael Sayed — Resume & Portfolio',
        text: 'Interactive Resume, Portfolio & ATS DOCX/PDF Downloads for Wael Sayed',
        url: shareUrl,
      });
    } catch {
      // User cancelled share sheet
    }
  };

  return (
    <div
      className="modal-backdrop no-print"
      role="dialog"
      aria-modal="true"
      aria-labelledby="share-modal-title"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="modal-panel">
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '0.75rem' }}>
          <h2 id="share-modal-title" style={{ margin: 0, fontSize: '1.15rem' }}>
            Share Portfolio &amp; QR Code
          </h2>
          <button
            type="button"
            className="btn btn-ghost btn-icon"
            onClick={onClose}
            aria-label="Close share dialog"
          >
            <X size={18} aria-hidden="true" />
          </button>
        </div>

        <p style={{ color: 'var(--text-secondary)', fontSize: '0.9rem', marginBlock: '0.6rem 1rem' }}>
          Scan this offline-generated QR code or copy the dynamic link below. It automatically adapts to localhost, LAN previews, or production URLs.
        </p>

        <div
          style={{
            display: 'flex',
            justifyContent: 'center',
            padding: '1rem',
            background: '#ffffff',
            borderRadius: '14px',
            border: '2px solid #e2e8f0',
            marginBottom: '1rem',
          }}
        >
          {qrError ? (
            <p style={{ color: '#b91c1c', margin: 0 }}>{qrError}</p>
          ) : pngDataUrl ? (
            <img
              src={pngDataUrl}
              alt="QR code for Wael Sayed portfolio URL"
              style={{ width: '210px', height: '210px', display: 'block' }}
            />
          ) : (
            <p style={{ color: '#475569', margin: 0 }}>Generating QR code…</p>
          )}
        </div>

        <div style={{ marginBottom: '1rem' }}>
          <label className="field-label" htmlFor="share-url-input">
            Resolved Live URL
          </label>
          <input
            id="share-url-input"
            className="text-input"
            type="text"
            readOnly
            value={shareUrl}
            onFocus={(e) => e.currentTarget.select()}
          />
        </div>

        <div style={{ display: 'flex', flexWrap: 'wrap', gap: '0.5rem' }}>
          <button type="button" className="btn btn-primary" onClick={handleCopy}>
            <Copy size={16} aria-hidden="true" />
            Copy Link
          </button>
          <button type="button" className="btn" onClick={handleDownloadPng} disabled={!pngDataUrl}>
            <Download size={16} aria-hidden="true" />
            QR PNG
          </button>
          <button type="button" className="btn" onClick={handleDownloadSvg} disabled={!svgMarkup}>
            <Download size={16} aria-hidden="true" />
            QR SVG
          </button>
          {typeof navigator !== 'undefined' && typeof navigator.share === 'function' && (
            <button type="button" className="btn" onClick={handleNativeShare}>
              <Share2 size={16} aria-hidden="true" />
              Native Share
            </button>
          )}
        </div>
      </div>
    </div>
  );
};
