import { SemesterType } from '../types';

export const FORM_DRAFT_PREFIX = 'portal_eguru_form_draft:';
const LEGACY_TEACHER_DRAFT_PREFIX = 'portal_eguru_teacher_draft:';

export function buildFormDraftKey(
  scope: 'teacher' | 'journal' | 'schedule' | 'student' | 'account',
  email: string | undefined,
  academicYear: string | undefined,
  semester: SemesterType | string | undefined
): string {
  const safeEmail = (email || 'anon').trim().toLowerCase() || 'anon';
  const safeYear = (academicYear || 'default').trim() || 'default';
  const safeSem = (semester || 'Ganjil').trim() || 'Ganjil';
  return `${FORM_DRAFT_PREFIX}${scope}:${safeEmail}:${safeYear}:${safeSem}`;
}

export function readFormDraft<T extends object>(key: string): Partial<T> | null {
  try {
    const raw = window.sessionStorage.getItem(key);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return null;
    return parsed as Partial<T>;
  } catch {
    return null;
  }
}

export function writeFormDraft<T extends object>(
  key: string,
  draft: T,
  stripHeavyDataUrls?: (d: T) => T
): void {
  try {
    window.sessionStorage.setItem(key, JSON.stringify(draft));
  } catch {
    if (stripHeavyDataUrls) {
      try {
        window.sessionStorage.setItem(key, JSON.stringify(stripHeavyDataUrls(draft)));
      } catch {
        // ignore storage quota errors
      }
    }
  }
}

export function clearFormDraft(key: string): void {
  try {
    window.sessionStorage.removeItem(key);
  } catch {
    // ignore storage errors
  }
}

export function clearAllFormDrafts(): void {
  try {
    Object.keys(window.sessionStorage).forEach((k) => {
      if (k.startsWith(FORM_DRAFT_PREFIX) || k.startsWith(LEGACY_TEACHER_DRAFT_PREFIX)) {
        window.sessionStorage.removeItem(k);
      }
    });
  } catch {
    // ignore storage errors
  }
}
