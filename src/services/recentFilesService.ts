import { RecentFileRecord } from '../types';
import {
  saveDocxBufferToIndexedDB,
  loadDocxBufferFromIndexedDB,
  deleteDocxBufferFromIndexedDB,
  clearAllDocxBuffersFromIndexedDB,
  getRecentDocxStorageKey,
} from './docxStorageService';

const RECENT_FILES_STORAGE_KEY = 'chinghams_docuverify_recent_worked_files';
const MAX_RECENT_FILES = 5;
const MAX_RECENT_TEXT_CHARS = 300_000;

export const getRecentWorkedFiles = (): RecentFileRecord[] => {
  try {
    const raw = localStorage.getItem(RECENT_FILES_STORAGE_KEY);
    if (!raw) return [];
    const list = JSON.parse(raw);
    if (Array.isArray(list)) {
      return list.filter(item => item && typeof item.content === 'string');
    }
    return [];
  } catch (err) {
    console.warn('Failed to load recent worked files from localStorage:', err);
    return [];
  }
};

export const getTop3WorkedFiles = (): RecentFileRecord[] => {
  const all = getRecentWorkedFiles();
  return all.slice(0, 3);
};

export const saveRecentWorkedFile = (
  file: {
    id?: string;
    filename: string;
    content: string;
    qualityScore?: number;
    issuesCount?: number;
    resolvedCount?: number;
    format?: string;
    headerText?: string;
    footerText?: string;
    docxBuffer?: ArrayBuffer | null;
  }
): RecentFileRecord[] => {
  try {
    const currentList = getRecentWorkedFiles();
    const titleMatch = file.content.match(/^#\s+([^\n\r]+)/m);
    const summaryTitle = titleMatch ? titleMatch[1].trim() : file.filename.replace(/\.[^/.]+$/, '');
    const wordCount = (file.content.trim().match(/\S+/g) || []).length;
    const sizeBytes = new Blob([file.content]).size;

    const fileId = getRecentDocxStorageKey(file.filename, file.id);

    // Strip ephemeral blob URLs from cached markdown string and cap oversized text for localStorage health
    const persistedContent = file.content.length > MAX_RECENT_TEXT_CHARS
      ? file.content.slice(0, MAX_RECENT_TEXT_CHARS)
      : file.content;

    const newRecord: RecentFileRecord = {
      id: fileId,
      filename: file.filename,
      content: persistedContent,
      lastWorkedAt: Date.now(),
      sizeBytes,
      wordCount,
      qualityScore: file.qualityScore ?? 85,
      issuesCount: file.issuesCount ?? 0,
      resolvedCount: file.resolvedCount ?? 0,
      summaryTitle,
      format: file.format || file.filename.split('.').pop()?.toUpperCase() || 'DOCX',
      headerText: file.headerText,
      footerText: file.footerText,
    };

    if (file.docxBuffer && file.docxBuffer.byteLength > 0) {
      void saveDocxBufferToIndexedDB(fileId, file.docxBuffer);
    }

    // Filter out existing record with same id or filename to avoid duplicates
    const filtered = currentList.filter(item => item.id !== fileId && item.filename !== file.filename);

    // Evict buffers dropped past MAX_RECENT_FILES
    const combined = [newRecord, ...filtered];
    const evicted = combined.slice(MAX_RECENT_FILES);
    for (const oldItem of evicted) {
      void deleteDocxBufferFromIndexedDB(oldItem.id);
    }

    const updated = combined.slice(0, MAX_RECENT_FILES);

    localStorage.setItem(RECENT_FILES_STORAGE_KEY, JSON.stringify(updated));
    return updated;
  } catch (err) {
    console.warn('Failed to save worked file to localStorage:', err);
    return getRecentWorkedFiles();
  }
};

export const loadRecentFileDocxBuffer = async (file: RecentFileRecord): Promise<ArrayBuffer | null> => {
  return loadDocxBufferFromIndexedDB(getRecentDocxStorageKey(file.filename, file.id));
};

export const deleteRecentWorkedFile = (id: string): RecentFileRecord[] => {
  try {
    const currentList = getRecentWorkedFiles();
    const updated = currentList.filter(item => item.id !== id);
    localStorage.setItem(RECENT_FILES_STORAGE_KEY, JSON.stringify(updated));
    void deleteDocxBufferFromIndexedDB(id);
    return updated;
  } catch (err) {
    console.warn('Failed to delete recent worked file:', err);
    return getRecentWorkedFiles();
  }
};

export const clearAllRecentFiles = (): void => {
  try {
    localStorage.removeItem(RECENT_FILES_STORAGE_KEY);
    void clearAllDocxBuffersFromIndexedDB();
  } catch (err) {
    console.warn('Failed to clear recent files:', err);
  }
};
