import rawResume from './resume_data.json';
import rawChangelog from './changelog.json';
import {
  ChangelogRelease,
  DownloadAsset,
  ResumeData,
  ResumeStyle,
  RoleTrack,
} from '../types/resume';

export const RESUME_DATA: ResumeData = rawResume as ResumeData;
export const CHANGELOG_RELEASES: ChangelogRelease[] = rawChangelog as ChangelogRelease[];

export const STYLE_OPTIONS: Array<{
  id: ResumeStyle;
  label: string;
  description: string;
}> = [
  {
    id: 'ats',
    label: 'ATS / Alignerr Clean',
    description: 'Single-column parser-proof layout for Alignerr, Workday & Greenhouse',
  },
  {
    id: 'corporate',
    label: 'Corporate Executive',
    description: 'Navy & serif editorial layout for HR, Operations & Data roles',
  },
  {
    id: 'tech',
    label: 'Modern Tech',
    description: 'Teal & slate builder layout highlighting live Vercel apps & stack',
  },
  {
    id: 'creative',
    label: 'Creative & Bilingual',
    description: 'Indigo editorial layout for Arabic/English writing & EdTech roles',
  },
];

export const TRACK_OPTIONS: Array<{
  id: RoleTrack;
  label: string;
  badge: string;
  subtitle: string;
}> = [
  {
    id: 'alignerr',
    label: 'Alignerr & AI Trainer',
    badge: 'AI / LLM / Bilingual',
    subtitle: 'AI Evaluation • Vibe Coding • Data & Excel Analytics • Arabic/English Bilingual',
  },
  {
    id: 'corporate',
    label: 'HR, Ops & Data',
    badge: 'Corporate',
    subtitle: 'Public Health Operations • HR Coordination • Excel & Data Reporting',
  },
  {
    id: 'tech',
    label: 'Vibe Coding & Tech',
    badge: 'Full-Stack / PWA',
    subtitle: 'AI-Assisted Full-Stack Developer • React / TypeScript / PWA • Data Tooling',
  },
  {
    id: 'creative',
    label: 'Creative & Bilingual',
    badge: 'Writing / EdTech',
    subtitle: 'Arabic (Native) / English (C1) Writer • EdTech Builder • Prompt & Visual Design',
  },
];

export const DOWNLOAD_ASSETS: DownloadAsset[] = [
  {
    slug: 'Wael_Sayed_ATS_Alignerr',
    title: 'ATS / Alignerr Standard',
    subtitle: 'Single-column clean format engineered for 100% ATS & AI platform parsing',
    recommendedFor: 'Alignerr, Mercor, Outlier, Greenhouse, Lever, Workday',
    style: 'ats',
    track: 'alignerr',
    docxPath: '/downloads/Wael_Sayed_ATS_Alignerr.docx',
    pdfPath: '/downloads/Wael_Sayed_ATS_Alignerr.pdf',
  },
  {
    slug: 'Wael_Sayed_Corporate_Executive',
    title: 'Corporate & Executive',
    subtitle: 'Structured navy executive resume emphasizing Health Inspection, HR & Excel',
    recommendedFor: 'Corporate HR, Operations, Administration & Healthcare Data roles',
    style: 'corporate',
    track: 'corporate',
    docxPath: '/downloads/Wael_Sayed_Corporate_Executive.docx',
    pdfPath: '/downloads/Wael_Sayed_Corporate_Executive.pdf',
  },
  {
    slug: 'Wael_Sayed_Modern_Tech',
    title: 'Modern Tech & Vibe Coding',
    subtitle: 'Builder-focused resume spotlighting React, TypeScript, PWAs & Vercel apps',
    recommendedFor: 'Tech startups, Product/Vibe-Coding teams & Direct recruiter outreach',
    style: 'tech',
    track: 'tech',
    docxPath: '/downloads/Wael_Sayed_Modern_Tech.docx',
    pdfPath: '/downloads/Wael_Sayed_Modern_Tech.pdf',
  },
  {
    slug: 'Wael_Sayed_Bilingual_Creative',
    title: 'Creative & Bilingual Specialist',
    subtitle: 'Editorial layout showcasing Arabic/English fluency, EdTech & Photoshop',
    recommendedFor: 'Creative Writing, Localization, EdTech & Prompt Engineering roles',
    style: 'creative',
    track: 'creative',
    docxPath: '/downloads/Wael_Sayed_Bilingual_Creative.docx',
    pdfPath: '/downloads/Wael_Sayed_Bilingual_Creative.pdf',
  },
];
