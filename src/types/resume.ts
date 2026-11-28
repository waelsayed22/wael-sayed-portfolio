import { z } from 'zod';

export type ResumeStyle = 'ats' | 'corporate' | 'tech' | 'creative';
export type RoleTrack = 'alignerr' | 'corporate' | 'tech' | 'creative';
export type AppTab = 'resume' | 'projects' | 'downloads' | 'guide' | 'changelog' | 'settings';
export type ThemeMode = 'light' | 'dark';

export interface IdentityInfo {
  name: string;
  headline: string;
  location: string;
  email: string;
  phone: string;
  linkedin: string;
  github: string;
  photoFree: boolean;
}

export interface LanguageEntry {
  name: string;
  level: string;
  notes: string;
}

export interface EducationEntry {
  institution: string;
  degree: string;
  year: string;
  location: string;
}

export interface CertificationEntry {
  title: string;
  issuer: string;
  year: string;
}

export interface SkillGroup {
  category: string;
  skills: string[];
}

export interface ExperienceEntry {
  role: string;
  organization: string;
  location: string;
  period: string;
  tracks: RoleTrack[];
  bullets: string[];
}

export interface ProjectEntry {
  id: string;
  name: string;
  category: string;
  url: string;
  pendingUrl?: string;
  stack: string[];
  summary: string;
  featuredInResume: boolean;
}

export interface ResumeData {
  identity: IdentityInfo;
  summaries: Record<RoleTrack, string>;
  languages: LanguageEntry[];
  education: EducationEntry[];
  certifications: CertificationEntry[];
  skillGroups: SkillGroup[];
  experience: ExperienceEntry[];
  projects: ProjectEntry[];
}

export interface ChangelogRelease {
  version: string;
  date: string;
  title: string;
  sections: {
    Added?: string[];
    Improved?: string[];
    Fixed?: string[];
    Breaking?: string[];
  };
}

export const UserPreferencesSchema = z.object({
  schemaVersion: z.number().int().min(1),
  theme: z.enum(['light', 'dark']),
  style: z.enum(['ats', 'corporate', 'tech', 'creative']),
  track: z.enum(['alignerr', 'corporate', 'tech', 'creative']),
  showPhonePublicly: z.boolean(),
  linkedinUrl: z.string().max(300),
  githubUrl: z.string().max(300),
  customHeadline: z.string().max(220),
});

export type UserPreferences = z.infer<typeof UserPreferencesSchema>;

export interface DownloadAsset {
  slug: string;
  title: string;
  subtitle: string;
  recommendedFor: string;
  style: ResumeStyle;
  track: RoleTrack;
  docxPath: string;
  pdfPath: string;
}
