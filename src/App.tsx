import React, { useState, useEffect, useMemo, useCallback, useRef } from 'react';
import {
  LayoutDashboard,
  Library,
  BookOpen,
  GraduationCap,
  Layers,
  BarChart3,
  Settings as SettingsIcon,
  Upload,
  Download,
  Search,
  Bookmark,
  BookmarkCheck,
  CheckCircle2,
  XCircle,
  AlertTriangle,
  HelpCircle,
  Play,
  ArrowRight,
  ArrowLeft,
  RotateCcw,
  Trash2,
  Edit3,
  Plus,
  X,
  Clock,
  Flag,
  Volume2,
  VolumeX,
  ChevronLeft,
  ChevronRight,
  Menu,
  Sparkles,
  Award,
  Target,
  FileSpreadsheet,
  Shuffle,
  Check,
  Database,
  ShieldAlert,
  Eye,
  Tag
} from 'lucide-react';
import {
  ResponsiveContainer,
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  PieChart,
  Pie,
  Cell,
  LineChart,
  Line
} from 'recharts';

// ============================================================================
// 1. SHEETJS RUNTIME LOADER (CDN FALLBACK FOR BROWSER ENVIRONMENT)
// ============================================================================

declare global {
  interface Window {
    XLSX?: any;
  }
}

let xlsxPromise: Promise<any> | null = null;

function getSheetJS(): Promise<any> {
  if (typeof window !== 'undefined' && window.XLSX) {
    return Promise.resolve(window.XLSX);
  }
  if (xlsxPromise) return xlsxPromise;

  xlsxPromise = new Promise((resolve, reject) => {
    const existing = document.querySelector('script[data-sheetjs="true"]');
    if (existing) {
      existing.addEventListener('load', () => resolve(window.XLSX));
      existing.addEventListener('error', () => reject(new Error('Failed to load SheetJS library.')));
      return;
    }
    const script = document.createElement('script');
    script.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
    script.async = true;
    script.dataset.sheetjs = 'true';
    script.onload = () => {
      if (window.XLSX) resolve(window.XLSX);
      else reject(new Error('SheetJS loaded but window.XLSX is unavailable.'));
    };
    script.onerror = () => {
      xlsxPromise = null;
      reject(new Error('Unable to load Excel parser from CDN. Check your internet connection.'));
    };
    document.head.appendChild(script);
  });

  return xlsxPromise;
}

// ============================================================================
// 2. DATA MODELS & TYPES (8-COLUMN SCHEMA WITH TOPIC)
// ============================================================================

export type AnswerKey = 'A' | 'B' | 'C' | 'D';

export type NavSection =
  | 'dashboard'
  | 'banks'
  | 'practice'
  | 'exam'
  | 'flashcards'
  | 'statistics'
  | 'settings';

export interface Question {
  id: string;
  bankId: string;
  questionNumber: number;
  question: string;
  options: {
    A: string;
    B: string;
    C: string;
    D: string;
  };
  correctAnswer: AnswerKey | null;
  topic: string;
}

export interface QuestionBank {
  id: string;
  name: string;
  fileName: string;
  importedAt: string;
  updatedAt: string;
  questionCount: number;
}

export interface BookmarkRecord {
  questionId: string;
  bankId: string;
  createdAt: string;
}

export interface IncorrectRecord {
  questionId: string;
  bankId: string;
  incorrectCount: number;
  resolved: boolean;
  lastMissedAt: string;
}

export interface SessionQuestionResult {
  questionId: string;
  questionNumber: number;
  topic: string;
  selectedAnswer: AnswerKey | null;
  correctAnswer: AnswerKey | null;
  isCorrect: boolean | null;
}

export interface StudySession {
  id: string;
  mode: 'practice' | 'exam';
  bankId: string;
  bankName: string;
  completedAt: string;
  durationSeconds: number;
  totalQuestions: number;
  scorableQuestions: number;
  answeredCount: number;
  correctCount: number;
  incorrectCount: number;
  unansweredCount: number;
  accuracy: number;
  results: SessionQuestionResult[];
}

export interface UserSettings {
  soundEnabled: boolean;
  soundVolume: number; // 0 to 1
  defaultOrder: 'sequential' | 'random';
  defaultQuestionCount: number;
  defaultExamDurationMinutes: number;
  reducedMotion: boolean;
}

export interface ToastMessage {
  id: string;
  type: 'success' | 'error' | 'info' | 'warning';
  title: string;
  description?: string;
}

const DEFAULT_SETTINGS: UserSettings = {
  soundEnabled: true,
  soundVolume: 0.35,
  defaultOrder: 'sequential',
  defaultQuestionCount: 20,
  defaultExamDurationMinutes: 30,
  reducedMotion: false
};

// ============================================================================
// 3. UTILITIES & STRICT 8-COLUMN EXCEL PARSER
// ============================================================================

export function generateUniqueId(prefix = 'id'): string {
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 9)}`;
}

export function normalizeQuestion(value: unknown): string {
  if (value === null || value === undefined) return '';
  return String(value).trim();
}

export function normalizeOption(value: unknown): string {
  if (value === null || value === undefined) {
    return 'No data';
  }
  const text = String(value).trim();
  return text === '' ? 'No data' : text;
}

export function normalizeCorrectAnswer(value: unknown): AnswerKey | null {
  if (value === null || value === undefined) {
    return null;
  }
  const cleaned = String(value).trim().toUpperCase();
  if (cleaned === 'A' || cleaned === 'B' || cleaned === 'C' || cleaned === 'D') {
    return cleaned;
  }
  return null;
}

export function normalizeTopic(value: unknown): string {
  if (value === null || value === undefined) {
    return 'Uncategorized';
  }
  const text = String(value).trim();
  return text === '' ? 'Uncategorized' : text;
}

export interface ParsedImportPreview {
  fileName: string;
  suggestedBankName: string;
  questions: Question[];
  totalQuestions: number;
  uniqueTopics: string[];
  validAnswerKeyCount: number;
  missingOptionQuestionsCount: number;
  invalidAnswerKeyCount: number;
  headerSkipped: boolean;
}

function isHeaderRow(row: unknown[]): boolean {
  if (!row || row.length === 0) return false;
  const col0 = String(row[0] ?? '').trim().toLowerCase();
  const col1 = String(row[1] ?? '').trim().toLowerCase();
  const col6 = String(row[6] ?? '').trim().toLowerCase();
  const col7 = String(row[7] ?? '').trim().toLowerCase();

  const headerCol0Tokens = ['stt', 'no', 'no.', '#', 'số thứ tự', 'id', 'index', 'câu'];
  const headerCol1Tokens = ['question', 'câu hỏi', 'nội dung', 'prompt', 'đề bài'];
  const headerCol6Tokens = ['correct', 'correct answer', 'đáp án', 'đáp án đúng', 'answer', 'key'];
  const headerCol7Tokens = ['topic', 'chủ đề', 'chương', 'phân loại', 'subject', 'category'];

  const col0IsNonNumericHeader =
    headerCol0Tokens.includes(col0) ||
    (col0 !== '' && isNaN(Number(col0)) && headerCol1Tokens.some((t) => col1.includes(t)));
  const col1IsHeader = headerCol1Tokens.some((t) => col1 === t || col1.startsWith(t));
  const col6IsHeader = headerCol6Tokens.some((t) => col6 === t || col6.includes(t));
  const col7IsHeader = headerCol7Tokens.some((t) => col7 === t || col7.includes(t));

  return col0IsNonNumericHeader || (col1IsHeader && (col6IsHeader || col7IsHeader));
}

function isCompletelyEmptyRow(row: unknown[]): boolean {
  if (!row || !Array.isArray(row)) return true;
  for (let i = 0; i < 8; i++) {
    const cell = row[i];
    if (cell !== null && cell !== undefined && String(cell).trim() !== '') {
      return false;
    }
  }
  return true;
}

export async function parseExcelFileStrict(
  file: File,
  targetBankId: string
): Promise<ParsedImportPreview> {
  const XLSX = await getSheetJS();
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', raw: false });
  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) {
    throw new Error('The uploaded workbook contains no sheets.');
  }
  const worksheet = workbook.Sheets[firstSheetName];

  const rawRows = XLSX.utils.sheet_to_json<unknown[]>(worksheet, {
    header: 1,
    defval: null,
    blankrows: true
  });

  const nonEmptyRows = rawRows.filter((r) => !isCompletelyEmptyRow(r));
  if (nonEmptyRows.length === 0) {
    throw new Error('The uploaded file is empty or contains no readable rows.');
  }

  let startIndex = 0;
  let headerSkipped = false;
  if (isHeaderRow(nonEmptyRows[0])) {
    startIndex = 1;
    headerSkipped = true;
  }

  const parsedQuestions: Question[] = [];
  let fallbackCounter = 1;

  for (let i = startIndex; i < nonEmptyRows.length; i++) {
    const row = nonEmptyRows[i];
    if (isCompletelyEmptyRow(row)) continue;

    // Exact positional extraction: Columns A-H (indices 0..7)
    const rawStt = row[0];
    const rawQuestion = row[1];
    const rawOptA = row[2];
    const rawOptB = row[3];
    const rawOptC = row[4];
    const rawOptD = row[5];
    const rawCorrect = row[6];
    const rawTopic = row[7];

    const questionText = normalizeQuestion(rawQuestion);
    const optA = normalizeOption(rawOptA);
    const optB = normalizeOption(rawOptB);
    const optC = normalizeOption(rawOptC);
    const optD = normalizeOption(rawOptD);
    const correctAnswer = normalizeCorrectAnswer(rawCorrect);
    const topic = normalizeTopic(rawTopic);

    if (
      questionText === '' &&
      optA === 'No data' &&
      optB === 'No data' &&
      optC === 'No data' &&
      optD === 'No data' &&
      correctAnswer === null
    ) {
      continue;
    }

    const parsedNum = Number(String(rawStt ?? '').trim());
    const questionNumber =
      rawStt !== null &&
      rawStt !== undefined &&
      String(rawStt).trim() !== '' &&
      !isNaN(parsedNum)
        ? parsedNum
        : fallbackCounter;

    fallbackCounter = Math.max(fallbackCounter + 1, questionNumber + 1);

    parsedQuestions.push({
      id: generateUniqueId('q'),
      bankId: targetBankId,
      questionNumber,
      question: questionText || `(Question #${questionNumber} - Empty prompt)`,
      options: {
        A: optA,
        B: optB,
        C: optC,
        D: optD
      },
      correctAnswer,
      topic
    });
  }

  if (parsedQuestions.length === 0) {
    throw new Error('No valid question rows were found after the header row.');
  }

  let validAnswerKeyCount = 0;
  let missingOptionQuestionsCount = 0;
  let invalidAnswerKeyCount = 0;
  const topicSet = new Set<string>();

  for (const q of parsedQuestions) {
    topicSet.add(q.topic);
    if (q.correctAnswer !== null) {
      validAnswerKeyCount++;
    } else {
      invalidAnswerKeyCount++;
    }
    if (
      q.options.A === 'No data' ||
      q.options.B === 'No data' ||
      q.options.C === 'No data' ||
      q.options.D === 'No data'
    ) {
      missingOptionQuestionsCount++;
    }
  }

  const baseName = file.name.replace(/\.(xlsx|xls|csv)$/i, '').trim() || 'Imported Question Bank';

  return {
    fileName: file.name,
    suggestedBankName: baseName,
    questions: parsedQuestions,
    totalQuestions: parsedQuestions.length,
    uniqueTopics: Array.from(topicSet),
    validAnswerKeyCount,
    missingOptionQuestionsCount,
    invalidAnswerKeyCount,
    headerSkipped
  };
}

export async function exportBankToExcel(bank: QuestionBank, questions: Question[]) {
  const XLSX = await getSheetJS();
  const sorted = [...questions].sort((a, b) => a.questionNumber - b.questionNumber);
  const aoa: (string | number)[][] = [
    ['STT', 'Question', 'Answer A', 'Answer B', 'Answer C', 'Answer D', 'Correct Answer', 'Topic']
  ];
  for (const q of sorted) {
    aoa.push([
      q.questionNumber,
      q.question,
      q.options.A,
      q.options.B,
      q.options.C,
      q.options.D,
      q.correctAnswer ?? '',
      q.topic || 'Uncategorized'
    ]);
  }
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [
    { wch: 8 },
    { wch: 48 },
    { wch: 24 },
    { wch: 24 },
    { wch: 24 },
    { wch: 24 },
    { wch: 16 },
    { wch: 24 }
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Questions');
  const safeFileName =
    bank.name.replace(/[^a-zA-Z0-9_\-\u00C0-\u1EF9\s]/g, '').trim() || 'QuestionBank';
  XLSX.writeFile(wb, `${safeFileName}.xlsx`);
}

export async function downloadSampleExcelTemplate() {
  const XLSX = await getSheetJS();
  const aoa: (string | number | null)[][] = [
    ['STT', 'Question', 'Answer A', 'Answer B', 'Answer C', 'Answer D', 'Correct', 'Topic'],
    [
      1,
      'Trong triết học Mác - Lênin, phạm trù nào dùng để chỉ tính quy định vốn có của sự vật, hiện tượng về các thuộc tính, yếu tố cấu thành?',
      'Chất',
      'Lượng',
      'Độ',
      'Điểm nút',
      'A',
      'Triết học Mác - Lênin'
    ],
    [
      2,
      'Which organelle is primarily responsible for oxidative phosphorylation and ATP synthesis in eukaryotic cells?',
      'Endoplasmic Reticulum',
      'Mitochondrion',
      'Golgi Apparatus',
      'Lysosome',
      'B',
      'Sinh học tế bào'
    ],
    [
      3,
      'Ví dụ kiểm tra ô đáp án trống (Cột E trống sẽ tự động chuyển thành "No data" mà không dịch chuyển cột):',
      'Phương án A hợp lệ',
      'Phương án B hợp lệ',
      null,
      'Phương án D hợp lệ',
      'D',
      'Kiểm thử dữ liệu'
    ],
    [
      4,
      'Văn bản nào được coi là bản Tuyên ngôn Độc lập đầu tiên của nước Việt Nam?',
      'Bình Ngô đại cáo',
      'Hịch tướng sĩ',
      'Nam quốc sơn hà',
      'Tuyên ngôn Độc lập 1945',
      'c',
      'Lịch sử Việt Nam'
    ],
    [
      5,
      'Example row with missing answer key & empty topic (Column G & H empty -> safe defaults):',
      'Option Alpha',
      'Option Beta',
      'Option Gamma',
      'Option Delta',
      null,
      null
    ]
  ];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [
    { wch: 8 },
    { wch: 56 },
    { wch: 26 },
    { wch: 26 },
    { wch: 26 },
    { wch: 26 },
    { wch: 14 },
    { wch: 24 }
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Template_8_Columns');
  XLSX.writeFile(wb, 'Athenaeum_8Column_Topic_Template.xlsx');
}

// ============================================================================
// 4. TRIPLE-LAYER PERSISTENCE ENGINE (INDEXEDDB + LOCALSTORAGE + WINDOW.NAME)
//    Resilient against sandboxed iframe restrictions (e.g., Google Sites Embeds)
// ============================================================================

const DB_NAME = 'AthenaeumAcademicDB_v2';
const DB_VERSION = 1;
const FALLBACK_STORAGE_KEY = 'ATHENAEUM_SNAPSHOT_V2';
const WINDOW_NAME_PREFIX = 'ATHENAEUM_WIN_SNAPSHOT::';

export type StorageBackendMode = 'IndexedDB' | 'LocalStorage' | 'SessionWindow' | 'MemoryOnly';

const STORES = {
  BANKS: 'questionBanks',
  QUESTIONS: 'questions',
  BOOKMARKS: 'bookmarks',
  INCORRECT: 'incorrectQuestions',
  SESSIONS: 'studySessions',
  SETTINGS: 'settings'
} as const;

interface FallbackSnapshot {
  questionBanks: Record<string, QuestionBank>;
  questions: Record<string, Question>;
  bookmarks: Record<string, BookmarkRecord>;
  incorrectQuestions: Record<string, IncorrectRecord>;
  studySessions: Record<string, StudySession>;
  settings: Record<string, { key: string; value: UserSettings }>;
}

const memoryFallbackStore: FallbackSnapshot = {
  questionBanks: {},
  questions: {},
  bookmarks: {},
  incorrectQuestions: {},
  studySessions: {},
  settings: {}
};

let activeStorageMode: StorageBackendMode = 'IndexedDB';

function readFallbackSnapshot(): FallbackSnapshot {
  try {
    const raw = window.localStorage.getItem(FALLBACK_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      return {
        questionBanks: parsed.questionBanks || {},
        questions: parsed.questions || {},
        bookmarks: parsed.bookmarks || {},
        incorrectQuestions: parsed.incorrectQuestions || {},
        studySessions: parsed.studySessions || {},
        settings: parsed.settings || {}
      };
    }
  } catch {
    // localStorage blocked by sandboxed iframe
  }

  try {
    if (typeof window !== 'undefined' && window.name?.startsWith(WINDOW_NAME_PREFIX)) {
      const parsed = JSON.parse(window.name.slice(WINDOW_NAME_PREFIX.length));
      return {
        questionBanks: parsed.questionBanks || {},
        questions: parsed.questions || {},
        bookmarks: parsed.bookmarks || {},
        incorrectQuestions: parsed.incorrectQuestions || {},
        studySessions: parsed.studySessions || {},
        settings: parsed.settings || {}
      };
    }
  } catch {
    // ignore
  }

  return memoryFallbackStore;
}

function writeFallbackSnapshot(snapshot: FallbackSnapshot): StorageBackendMode {
  Object.assign(memoryFallbackStore, snapshot);
  const serialized = JSON.stringify(snapshot);

  try {
    window.localStorage.setItem(FALLBACK_STORAGE_KEY, serialized);
    return 'LocalStorage';
  } catch {
    // localStorage unavailable or quota exceeded in iframe; fall back to window.name
  }

  try {
    if (typeof window !== 'undefined') {
      window.name = WINDOW_NAME_PREFIX + serialized;
      return 'SessionWindow';
    }
  } catch {
    // ignore
  }

  return 'MemoryOnly';
}

function getKeyField(storeName: string): string {
  if (storeName === STORES.BOOKMARKS || storeName === STORES.INCORRECT) return 'questionId';
  if (storeName === STORES.SETTINGS) return 'key';
  return 'id';
}

function openDatabase(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB unavailable'));
      return;
    }
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORES.BANKS)) {
        db.createObjectStore(STORES.BANKS, { keyPath: 'id' });
      }
      if (!db.objectStoreNames.contains(STORES.QUESTIONS)) {
        const qStore = db.createObjectStore(STORES.QUESTIONS, { keyPath: 'id' });
        qStore.createIndex('bankId', 'bankId', { unique: false });
      }
      if (!db.objectStoreNames.contains(STORES.BOOKMARKS)) {
        db.createObjectStore(STORES.BOOKMARKS, { keyPath: 'questionId' });
      }
      if (!db.objectStoreNames.contains(STORES.INCORRECT)) {
        db.createObjectStore(STORES.INCORRECT, { keyPath: 'questionId' });
      }
      if (!db.objectStoreNames.contains(STORES.SESSIONS)) {
        db.createObjectStore(STORES.SESSIONS, { keyPath: 'id' });
      }
      if (!db.objectStoreNames.contains(STORES.SETTINGS)) {
        db.createObjectStore(STORES.SETTINGS, { keyPath: 'key' });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function dbGetAll<T>(storeName: string): Promise<T[]> {
  try {
    const db = await openDatabase();
    const idbItems = await new Promise<T[]>((resolve, reject) => {
      const tx = db.transaction(storeName, 'readonly');
      const store = tx.objectStore(storeName);
      const req = store.getAll();
      req.onsuccess = () => resolve(req.result || []);
      req.onerror = () => reject(req.error);
    });
    activeStorageMode = 'IndexedDB';
    if (idbItems.length > 0) return idbItems;

    // If IndexedDB is empty (e.g. iframe origin reset), check fallback mirror
    const snap = readFallbackSnapshot();
    const bucket = snap[storeName as keyof FallbackSnapshot] as Record<string, T>;
    return Object.values(bucket || {});
  } catch {
    const snap = readFallbackSnapshot();
    const bucket = snap[storeName as keyof FallbackSnapshot] as Record<string, T>;
    return Object.values(bucket || {});
  }
}

async function dbPut<T>(storeName: string, item: T): Promise<void> {
  // Always mirror into fallback storage so iframe reloads preserve state
  const snap = readFallbackSnapshot();
  const keyField = getKeyField(storeName);
  const keyVal = String((item as Record<string, unknown>)[keyField]);
  (snap[storeName as keyof FallbackSnapshot] as Record<string, T>)[keyVal] = item;
  const fallbackMode = writeFallbackSnapshot(snap);

  try {
    const db = await openDatabase();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(storeName, 'readwrite');
      tx.objectStore(storeName).put(item);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    activeStorageMode = 'IndexedDB';
  } catch {
    activeStorageMode = fallbackMode;
  }
}

async function dbPutMany<T>(storeName: string, items: T[]): Promise<void> {
  if (items.length === 0) return;

  const snap = readFallbackSnapshot();
  const keyField = getKeyField(storeName);
  const bucket = snap[storeName as keyof FallbackSnapshot] as Record<string, T>;
  for (const item of items) {
    const keyVal = String((item as Record<string, unknown>)[keyField]);
    bucket[keyVal] = item;
  }
  const fallbackMode = writeFallbackSnapshot(snap);

  try {
    const db = await openDatabase();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(storeName, 'readwrite');
      const store = tx.objectStore(storeName);
      for (const item of items) {
        store.put(item);
      }
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    activeStorageMode = 'IndexedDB';
  } catch {
    activeStorageMode = fallbackMode;
  }
}

async function dbDelete(storeName: string, key: IDBValidKey): Promise<void> {
  const snap = readFallbackSnapshot();
  const bucket = snap[storeName as keyof FallbackSnapshot] as Record<string, unknown>;
  delete bucket[String(key)];
  const fallbackMode = writeFallbackSnapshot(snap);

  try {
    const db = await openDatabase();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(storeName, 'readwrite');
      tx.objectStore(storeName).delete(key);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    activeStorageMode = 'IndexedDB';
  } catch {
    activeStorageMode = fallbackMode;
  }
}

async function dbClearStore(storeName: string): Promise<void> {
  const snap = readFallbackSnapshot();
  snap[storeName as keyof FallbackSnapshot] = {} as never;
  const fallbackMode = writeFallbackSnapshot(snap);

  try {
    const db = await openDatabase();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(storeName, 'readwrite');
      tx.objectStore(storeName).clear();
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    activeStorageMode = 'IndexedDB';
  } catch {
    activeStorageMode = fallbackMode;
  }
}

async function dbDeleteBankCascade(bankId: string): Promise<void> {
  const allQuestions = await dbGetAll<Question>(STORES.QUESTIONS);
  const bankQuestionIds = new Set(
    allQuestions.filter((q) => q.bankId === bankId).map((q) => q.id)
  );

  const snap = readFallbackSnapshot();
  delete snap.questionBanks[bankId];
  bankQuestionIds.forEach((qId) => {
    delete snap.questions[qId];
    delete snap.bookmarks[qId];
    delete snap.incorrectQuestions[qId];
  });
  const fallbackMode = writeFallbackSnapshot(snap);

  try {
    const db = await openDatabase();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(
        [STORES.BANKS, STORES.QUESTIONS, STORES.BOOKMARKS, STORES.INCORRECT],
        'readwrite'
      );
      tx.objectStore(STORES.BANKS).delete(bankId);
      const qStore = tx.objectStore(STORES.QUESTIONS);
      const bStore = tx.objectStore(STORES.BOOKMARKS);
      const iStore = tx.objectStore(STORES.INCORRECT);

      bankQuestionIds.forEach((qId) => {
        qStore.delete(qId);
        bStore.delete(qId);
        iStore.delete(qId);
      });

      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    activeStorageMode = 'IndexedDB';
  } catch {
    activeStorageMode = fallbackMode;
  }
}

// ============================================================================
// 5. SUBTLE WEB AUDIO SOUND SYNTHESIZER
// ============================================================================

class AcademicSoundEngine {
  private ctx: AudioContext | null = null;
  public enabled = true;
  public volume = 0.35;

  private getContext(): AudioContext | null {
    if (!this.enabled) return null;
    if (typeof window === 'undefined') return null;
    try {
      if (!this.ctx) {
        const AudioCtx =
          window.AudioContext ||
          (window as unknown as { webkitAudioContext: typeof AudioContext }).webkitAudioContext;
        if (AudioCtx) {
          this.ctx = new AudioCtx();
        }
      }
      if (this.ctx && this.ctx.state === 'suspended') {
        this.ctx.resume().catch(() => {});
      }
      return this.ctx;
    } catch {
      return null;
    }
  }

  private playTone(
    freq: number,
    durationSec: number,
    type: OscillatorType = 'sine',
    delaySec = 0,
    gainScale = 1
  ) {
    const ctx = this.getContext();
    if (!ctx || this.volume <= 0) return;

    const now = ctx.currentTime + delaySec;
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.type = type;
    osc.frequency.setValueAtTime(freq, now);

    const peakGain = Math.min(0.25, this.volume * 0.25 * gainScale);
    gain.gain.setValueAtTime(0.0001, now);
    gain.gain.exponentialRampToValueAtTime(peakGain, now + 0.015);
    gain.gain.exponentialRampToValueAtTime(0.0001, now + durationSec);

    osc.connect(gain);
    gain.connect(ctx.destination);
    osc.start(now);
    osc.stop(now + durationSec + 0.02);
  }

  playClick() {
    this.playTone(520, 0.055, 'sine', 0, 0.5);
  }

  playFlip() {
    this.playTone(360, 0.08, 'triangle', 0, 0.6);
    this.playTone(540, 0.09, 'triangle', 0.04, 0.5);
  }

  playCorrect() {
    this.playTone(523.25, 0.14, 'sine', 0, 0.85);
    this.playTone(659.25, 0.18, 'sine', 0.08, 0.95);
  }

  playIncorrect() {
    this.playTone(260, 0.16, 'triangle', 0, 0.8);
    this.playTone(215, 0.22, 'triangle', 0.1, 0.85);
  }

  playSubmit() {
    this.playTone(440, 0.14, 'sine', 0, 0.8);
    this.playTone(554.37, 0.14, 'sine', 0.09, 0.85);
    this.playTone(659.25, 0.26, 'sine', 0.18, 0.95);
  }

  playComplete() {
    this.playTone(523.25, 0.14, 'sine', 0, 0.8);
    this.playTone(659.25, 0.14, 'sine', 0.09, 0.85);
    this.playTone(783.99, 0.16, 'sine', 0.18, 0.9);
    this.playTone(1046.5, 0.32, 'sine', 0.28, 1.0);
  }
}

const soundEngine = new AcademicSoundEngine();

// ============================================================================
// 6. SHARED QUESTION SELECTION & FORMATTING HELPERS
// ============================================================================

const ACADEMIC_QUOTES = [
  '“The roots of education are bitter, but the fruit is sweet.” — Aristotle',
  '“Live as if you were to die tomorrow. Learn as if you were to live forever.” — Mahatma Gandhi',
  '“An investment in knowledge pays the best interest.” — Benjamin Franklin',
  '“Study without desire spoils the memory, and it retains nothing that it takes in.” — Leonardo da Vinci',
  '“Tell me and I forget, teach me and I may remember, involve me and I learn.” — Xunzi'
];

function selectSessionQuestions(
  pool: Question[],
  order: 'sequential' | 'random',
  count: number,
  startQuestionNumber?: number
): { questions: Question[]; error?: string } {
  if (pool.length === 0) {
    return { questions: [], error: 'No questions available in the selected source or topic.' };
  }

  const requestedCount = Math.floor(count);
  if (isNaN(requestedCount) || requestedCount < 1) {
    return { questions: [], error: 'Number of questions must be at least 1.' };
  }

  if (order === 'random') {
    if (requestedCount > pool.length) {
      return {
        questions: [],
        error: `Requested ${requestedCount} questions, but only ${pool.length} questions exist in this selection.`
      };
    }
    const copy = [...pool];
    for (let i = copy.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [copy[i], copy[j]] = [copy[j], copy[i]];
    }
    return { questions: copy.slice(0, requestedCount) };
  }

  const sorted = [...pool].sort((a, b) => a.questionNumber - b.questionNumber);
  const startNum = startQuestionNumber ?? sorted[0].questionNumber;
  const startIndex = sorted.findIndex((q) => q.questionNumber >= startNum);

  if (startIndex === -1) {
    return {
      questions: [],
      error: `Starting question #${startNum} exceeds the highest question number (#${sorted[sorted.length - 1].questionNumber}).`
    };
  }

  const slice = sorted.slice(startIndex, startIndex + requestedCount);
  if (slice.length < requestedCount) {
    return {
      questions: [],
      error: `Starting at #${startNum}, only ${slice.length} questions remain (you requested ${requestedCount}).`
    };
  }

  return { questions: slice };
}

function formatDuration(seconds: number): string {
  const mins = Math.floor(seconds / 60);
  const secs = seconds % 60;
  return `${String(mins).padStart(2, '0')}:${String(secs).padStart(2, '0')}`;
}

// ============================================================================
// 7. IMPORT VERIFICATION & PREVIEW MODAL (8 COLUMNS WITH TOPIC)
// ============================================================================

const ImportPreviewModal: React.FC<{
  preview: ParsedImportPreview | null;
  existingBanks: QuestionBank[];
  onConfirm: (bankName: string, replaceBankId: string | null) => Promise<void>;
  onCancel: () => void;
}> = ({ preview, existingBanks, onConfirm, onCancel }) => {
  const [bankName, setBankName] = useState('');
  const [importMode, setImportMode] = useState<'new' | 'replace'>('new');
  const [replaceTargetId, setReplaceTargetId] = useState<string>('');
  const [isSaving, setIsSaving] = useState(false);

  useEffect(() => {
    if (preview) {
      setBankName(preview.suggestedBankName);
      setImportMode('new');
      setReplaceTargetId(existingBanks[0]?.id || '');
    }
  }, [preview, existingBanks]);

  if (!preview) return null;

  const handleConfirm = async () => {
    if (importMode === 'new' && !bankName.trim()) return;
    if (importMode === 'replace' && !replaceTargetId) return;
    setIsSaving(true);
    try {
      await onConfirm(
        bankName.trim() || preview.suggestedBankName,
        importMode === 'replace' ? replaceTargetId : null
      );
    } finally {
      setIsSaving(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-[#142B4F]/60 backdrop-blur-xs p-4">
      <div className="bg-white border border-[#DCE4EE] rounded-2xl shadow-2xl max-w-6xl w-full max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-6 py-4 bg-[#142B4F] text-white flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-[#285A9F] flex items-center justify-center text-[#D6B76C]">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <div>
              <h2 className="font-serif-academic text-lg font-bold">
                Excel Import Verification & Preview
              </h2>
              <p className="text-xs text-slate-300 mt-0.5">
                File: <span className="text-[#D6B76C] font-medium">{preview.fileName}</span> • Exact 8-Column Mapping (w/ Topic) Verified
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onCancel}
            className="p-2 rounded-lg text-slate-300 hover:text-white hover:bg-white/10 transition-colors"
            aria-label="Close import preview"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-6 bg-[#FAF8F1] border-b border-[#DCE4EE] space-y-4">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div>
              <label className="block text-xs font-semibold uppercase tracking-wider text-[#142B4F] mb-1.5">
                Import Destination
              </label>
              <div className="flex gap-2">
                <button
                  type="button"
                  onClick={() => setImportMode('new')}
                  className={`flex-1 py-2 px-3 rounded-xl text-sm font-medium border transition-colors ${
                    importMode === 'new'
                      ? 'bg-[#142B4F] text-white border-[#142B4F]'
                      : 'bg-white text-[#142B4F] border-[#DCE4EE] hover:bg-[#EAF1F8]'
                  }`}
                >
                  Create New Question Bank
                </button>
                {existingBanks.length > 0 && (
                  <button
                    type="button"
                    onClick={() => setImportMode('replace')}
                    className={`flex-1 py-2 px-3 rounded-xl text-sm font-medium border transition-colors ${
                      importMode === 'replace'
                        ? 'bg-[#142B4F] text-white border-[#142B4F]'
                        : 'bg-white text-[#142B4F] border-[#DCE4EE] hover:bg-[#EAF1F8]'
                    }`}
                  >
                    Replace Existing Bank
                  </button>
                )}
              </div>
            </div>

            {importMode === 'new' ? (
              <div>
                <label className="block text-xs font-semibold uppercase tracking-wider text-[#142B4F] mb-1.5">
                  Question Bank Title
                </label>
                <input
                  type="text"
                  value={bankName}
                  onChange={(e) => setBankName(e.target.value)}
                  placeholder="Enter question bank name..."
                  className="w-full px-3.5 py-2 bg-white border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
                />
              </div>
            ) : (
              <div>
                <label className="block text-xs font-semibold uppercase tracking-wider text-[#142B4F] mb-1.5">
                  Select Bank to Replace
                </label>
                <select
                  value={replaceTargetId}
                  onChange={(e) => setReplaceTargetId(e.target.value)}
                  className="w-full px-3.5 py-2 bg-white border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
                >
                  {existingBanks.map((b) => (
                    <option key={b.id} value={b.id}>
                      {b.name} ({b.questionCount} questions)
                    </option>
                  ))}
                </select>
              </div>
            )}
          </div>

          <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
            <div className="bg-white border border-[#DCE4EE] rounded-xl p-3 flex items-center justify-between">
              <div>
                <p className="text-xs text-slate-500">Total Questions</p>
                <p className="text-xl font-bold text-[#142B4F]">{preview.totalQuestions}</p>
              </div>
              <Layers className="w-5 h-5 text-[#285A9F]" />
            </div>

            <div className="bg-white border border-[#DCE4EE] rounded-xl p-3 flex items-center justify-between">
              <div>
                <p className="text-xs text-slate-500">Detected Topics</p>
                <p className="text-xl font-bold text-[#285A9F]">{preview.uniqueTopics.length}</p>
              </div>
              <Tag className="w-5 h-5 text-[#D6B76C]" />
            </div>

            <div className="bg-white border border-[#DCE4EE] rounded-xl p-3 flex items-center justify-between">
              <div>
                <p className="text-xs text-slate-500">Valid Answer Keys</p>
                <p className="text-xl font-bold text-[#3D956B]">{preview.validAnswerKeyCount}</p>
              </div>
              <CheckCircle2 className="w-5 h-5 text-[#3D956B]" />
            </div>

            <div className="bg-white border border-[#DCE4EE] rounded-xl p-3 flex items-center justify-between">
              <div>
                <p className="text-xs text-slate-500">Rows w/ "No data"</p>
                <p className="text-xl font-bold text-amber-600">{preview.missingOptionQuestionsCount}</p>
              </div>
              <AlertTriangle className="w-5 h-5 text-amber-500" />
            </div>

            <div className="col-span-2 lg:col-span-1 bg-white border border-[#DCE4EE] rounded-xl p-3 flex items-center justify-between">
              <div>
                <p className="text-xs text-slate-500">Invalid / Missing Keys</p>
                <p className="text-xl font-bold text-[#D85B5B]">{preview.invalidAnswerKeyCount}</p>
              </div>
              <HelpCircle className="w-5 h-5 text-[#D85B5B]" />
            </div>
          </div>

          {preview.uniqueTopics.length > 0 && (
            <div className="flex items-center gap-2 flex-wrap pt-0.5">
              <span className="text-xs font-semibold text-slate-500">Topics:</span>
              {preview.uniqueTopics.map((t) => (
                <span
                  key={t}
                  className="px-2.5 py-0.5 rounded-full text-xs font-medium bg-[#EAF1F8] text-[#142B4F] border border-[#DCE4EE]"
                >
                  {t}
                </span>
              ))}
            </div>
          )}
        </div>

        <div className="flex-1 overflow-auto">
          <table className="w-full text-left border-collapse text-sm">
            <thead className="sticky top-0 bg-[#EAF1F8] text-[#142B4F] border-b border-[#DCE4EE] z-10">
              <tr>
                <th className="py-3 px-3 font-semibold w-16">STT</th>
                <th className="py-3 px-3 font-semibold min-w-[220px]">Question (Col B)</th>
                <th className="py-3 px-3 font-semibold min-w-[120px]">A (Col C)</th>
                <th className="py-3 px-3 font-semibold min-w-[120px]">B (Col D)</th>
                <th className="py-3 px-3 font-semibold min-w-[120px]">C (Col E)</th>
                <th className="py-3 px-3 font-semibold min-w-[120px]">D (Col F)</th>
                <th className="py-3 px-3 font-semibold w-24 text-center">Key (Col G)</th>
                <th className="py-3 px-3 font-semibold min-w-[140px]">Topic (Col H)</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#DCE4EE]">
              {preview.questions.map((q) => (
                <tr key={q.id} className="hover:bg-[#FAF8F1]/80 align-top">
                  <td className="py-2.5 px-3 font-semibold text-[#285A9F]">{q.questionNumber}</td>
                  <td className="py-2.5 px-3 text-[#142B4F] leading-snug">{q.question}</td>
                  {(['A', 'B', 'C', 'D'] as AnswerKey[]).map((optKey) => {
                    const val = q.options[optKey];
                    const isNoData = val === 'No data';
                    return (
                      <td key={optKey} className="py-2.5 px-3">
                        {isNoData ? (
                          <span className="inline-flex items-center px-2 py-0.5 rounded text-xs font-medium bg-amber-50 text-amber-700 border border-amber-200">
                            No data
                          </span>
                        ) : (
                          <span className="text-slate-700">{val}</span>
                        )}
                      </td>
                    );
                  })}
                  <td className="py-2.5 px-3 text-center">
                    {q.correctAnswer ? (
                      <span className="inline-flex items-center justify-center w-7 h-7 rounded-lg font-bold text-xs bg-[#3D956B]/15 text-[#3D956B] border border-[#3D956B]/30">
                        {q.correctAnswer}
                      </span>
                    ) : (
                      <span className="inline-flex items-center px-2 py-0.5 rounded text-xs font-medium bg-[#D85B5B]/10 text-[#D85B5B] border border-[#D85B5B]/25">
                        Invalid
                      </span>
                    )}
                  </td>
                  <td className="py-2.5 px-3">
                    <span className="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium bg-[#EAF1F8] text-[#142B4F]">
                      {q.topic}
                    </span>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        <div className="px-6 py-4 bg-white border-t border-[#DCE4EE] flex flex-wrap items-center justify-between gap-3">
          <p className="text-xs text-slate-500">
            {preview.headerSkipped
              ? 'Header row detected and skipped automatically.'
              : 'No header row detected; imported starting from row 1.'}{' '}
            Empty answer cells are preserved as "No data"; empty topics default to "Uncategorized".
          </p>
          <div className="flex items-center gap-3">
            <button
              type="button"
              onClick={onCancel}
              className="px-4 py-2 rounded-xl text-sm font-medium text-slate-600 bg-slate-100 hover:bg-slate-200 transition-colors"
            >
              Cancel Import
            </button>
            <button
              type="button"
              disabled={isSaving}
              onClick={handleConfirm}
              className="px-5 py-2 rounded-xl text-sm font-semibold text-white bg-[#142B4F] hover:bg-[#285A9F] transition-colors flex items-center gap-2 shadow-sm disabled:opacity-50"
            >
              <Check className="w-4 h-4 text-[#D6B76C]" />
              {isSaving ? 'Saving...' : `Confirm & Import ${preview.totalQuestions} Questions`}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

// ============================================================================
// 8. QUESTION ADD / EDIT MODAL (WITH TOPIC SUPPORT)
// ============================================================================

const QuestionEditorModal: React.FC<{
  open: boolean;
  bankId: string;
  initialQuestion?: Question | null;
  nextQuestionNumber: number;
  existingTopics?: string[];
  onSave: (q: Question) => Promise<void>;
  onClose: () => void;
}> = ({ open, bankId, initialQuestion, nextQuestionNumber, existingTopics = [], onSave, onClose }) => {
  const [qNum, setQNum] = useState<number>(initialQuestion?.questionNumber ?? nextQuestionNumber);
  const [prompt, setPrompt] = useState<string>(initialQuestion?.question ?? '');
  const [optA, setOptA] = useState<string>(initialQuestion?.options.A ?? '');
  const [optB, setOptB] = useState<string>(initialQuestion?.options.B ?? '');
  const [optC, setOptC] = useState<string>(initialQuestion?.options.C ?? '');
  const [optD, setOptD] = useState<string>(initialQuestion?.options.D ?? '');
  const [correct, setCorrect] = useState<string>(initialQuestion?.correctAnswer ?? '');
  const [topic, setTopic] = useState<string>(initialQuestion?.topic ?? 'Uncategorized');
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    if (open) {
      setQNum(initialQuestion?.questionNumber ?? nextQuestionNumber);
      setPrompt(initialQuestion?.question ?? '');
      setOptA(initialQuestion?.options.A === 'No data' ? '' : initialQuestion?.options.A ?? '');
      setOptB(initialQuestion?.options.B === 'No data' ? '' : initialQuestion?.options.B ?? '');
      setOptC(initialQuestion?.options.C === 'No data' ? '' : initialQuestion?.options.C ?? '');
      setOptD(initialQuestion?.options.D === 'No data' ? '' : initialQuestion?.options.D ?? '');
      setCorrect(initialQuestion?.correctAnswer ?? '');
      setTopic(initialQuestion?.topic ?? 'Uncategorized');
    }
  }, [open, initialQuestion, nextQuestionNumber]);

  if (!open) return null;

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!prompt.trim()) return;
    setSaving(true);
    try {
      const normalized: Question = {
        id: initialQuestion?.id ?? generateUniqueId('q'),
        bankId,
        questionNumber: Number(qNum) || nextQuestionNumber,
        question: normalizeQuestion(prompt),
        options: {
          A: normalizeOption(optA),
          B: normalizeOption(optB),
          C: normalizeOption(optC),
          D: normalizeOption(optD)
        },
        correctAnswer: normalizeCorrectAnswer(correct),
        topic: normalizeTopic(topic)
      };
      await onSave(normalized);
      onClose();
    } finally {
      setSaving(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-[#142B4F]/55 backdrop-blur-xs p-4">
      <form
        onSubmit={handleSubmit}
        className="bg-white border border-[#DCE4EE] rounded-2xl shadow-xl max-w-2xl w-full overflow-hidden"
      >
        <div className="px-6 py-4 bg-[#142B4F] text-white flex items-center justify-between">
          <h3 className="font-serif-academic text-lg font-bold">
            {initialQuestion ? `Edit Question #${initialQuestion.questionNumber}` : 'Add New Question'}
          </h3>
          <button type="button" onClick={onClose} className="text-slate-300 hover:text-white">
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-6 space-y-4 max-h-[75vh] overflow-y-auto">
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
            <div>
              <label className="block text-xs font-semibold uppercase text-slate-500 mb-1">
                STT (Number)
              </label>
              <input
                type="number"
                min={1}
                value={qNum}
                onChange={(e) => setQNum(Number(e.target.value))}
                className="w-full px-3 py-2 border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold uppercase text-slate-500 mb-1">
                Correct Answer Key
              </label>
              <select
                value={correct}
                onChange={(e) => setCorrect(e.target.value)}
                className="w-full px-3 py-2 border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
              >
                <option value="">None / Unspecified (null)</option>
                <option value="A">A</option>
                <option value="B">B</option>
                <option value="C">C</option>
                <option value="D">D</option>
              </select>
            </div>

            <div>
              <label className="block text-xs font-semibold uppercase text-slate-500 mb-1">
                Topic / Chủ đề (Col H)
              </label>
              <input
                type="text"
                list="existing-topics-datalist"
                value={topic}
                onChange={(e) => setTopic(e.target.value)}
                placeholder="Uncategorized"
                className="w-full px-3 py-2 border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
              />
              <datalist id="existing-topics-datalist">
                {existingTopics.map((t) => (
                  <option key={t} value={t} />
                ))}
              </datalist>
            </div>
          </div>

          <div>
            <label className="block text-xs font-semibold uppercase text-slate-500 mb-1">
              Question Prompt
            </label>
            <textarea
              required
              rows={3}
              value={prompt}
              onChange={(e) => setPrompt(e.target.value)}
              placeholder="Enter full question text..."
              className="w-full px-3.5 py-2.5 border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
            />
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            {[
              { key: 'A', val: optA, set: setOptA },
              { key: 'B', val: optB, set: setOptB },
              { key: 'C', val: optC, set: setOptC },
              { key: 'D', val: optD, set: setOptD }
            ].map((item) => (
              <div key={item.key}>
                <label className="block text-xs font-semibold uppercase text-slate-500 mb-1">
                  Option {item.key}{' '}
                  <span className="font-normal text-slate-400">(blank → "No data")</span>
                </label>
                <input
                  type="text"
                  value={item.val}
                  onChange={(e) => item.set(e.target.value)}
                  placeholder={`Answer ${item.key}...`}
                  className="w-full px-3 py-2 border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
                />
              </div>
            ))}
          </div>
        </div>

        <div className="px-6 py-4 bg-[#FAF8F1] border-t border-[#DCE4EE] flex justify-end gap-3">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 rounded-xl text-sm font-medium text-slate-600 bg-white border border-[#DCE4EE] hover:bg-slate-50"
          >
            Cancel
          </button>
          <button
            type="submit"
            disabled={saving}
            className="px-5 py-2 rounded-xl text-sm font-semibold text-white bg-[#142B4F] hover:bg-[#285A9F]"
          >
            {saving ? 'Saving...' : 'Save Question'}
          </button>
        </div>
      </form>
    </div>
  );
};

// ============================================================================
// 9. MAIN APPLICATION ROOT
// ============================================================================

export function App() {
  const [activeNav, setActiveNav] = useState<NavSection>('dashboard');
  const [sidebarCollapsed, setSidebarCollapsed] = useState<boolean>(false);
  const [mobileMenuOpen, setMobileMenuOpen] = useState<boolean>(false);

  // Core persisted state
  const [isLoadingData, setIsLoadingData] = useState<boolean>(true);
  const [storageBackend, setStorageBackend] = useState<StorageBackendMode>('IndexedDB');
  const [banks, setBanks] = useState<QuestionBank[]>([]);
  const [questions, setQuestions] = useState<Question[]>([]);
  const [bookmarks, setBookmarks] = useState<Map<string, BookmarkRecord>>(new Map());
  const [incorrectRecords, setIncorrectRecords] = useState<Map<string, IncorrectRecord>>(new Map());
  const [sessions, setSessions] = useState<StudySession[]>([]);
  const [settings, setSettings] = useState<UserSettings>(DEFAULT_SETTINGS);

  // Excel import preview state
  const [importPreview, setImportPreview] = useState<ParsedImportPreview | null>(null);
  const [pendingBankId, setPendingBankId] = useState<string>('');
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // Bank deep-link state
  const [openedBankId, setOpenedBankId] = useState<string | null>(null);

  // Pre-selected context when jumping from Dashboard or Banks into Practice/Exam/Flashcards
  const [launchConfig, setLaunchConfig] = useState<{
    bankId?: string;
    scope?: 'all' | 'bookmarked' | 'incorrect';
    topic?: string;
  } | null>(null);

  // Toast notifications
  const [toasts, setToasts] = useState<ToastMessage[]>([]);

  const addToast = useCallback(
    (type: ToastMessage['type'], title: string, description?: string) => {
      const id = generateUniqueId('toast');
      setToasts((prev) => [...prev, { id, type, title, description }]);
      setTimeout(() => {
        setToasts((prev) => prev.filter((t) => t.id !== id));
      }, 4500);
    },
    []
  );

  // Load all data from multi-layer storage on initial mount
  const loadAllFromStorage = useCallback(async () => {
    try {
      const [dbBanks, dbQuestions, dbBookmarks, dbIncorrect, dbSessions, dbSettings] =
        await Promise.all([
          dbGetAll<QuestionBank>(STORES.BANKS),
          dbGetAll<Question>(STORES.QUESTIONS),
          dbGetAll<BookmarkRecord>(STORES.BOOKMARKS),
          dbGetAll<IncorrectRecord>(STORES.INCORRECT),
          dbGetAll<StudySession>(STORES.SESSIONS),
          dbGetAll<{ key: string; value: UserSettings }>(STORES.SETTINGS)
        ]);

      setStorageBackend(activeStorageMode);
      setBanks(dbBanks.sort((a, b) => b.importedAt.localeCompare(a.importedAt)));
      setQuestions(
        dbQuestions.map((q) => ({
          ...q,
          topic: normalizeTopic(q.topic)
        }))
      );

      const bMap = new Map<string, BookmarkRecord>();
      dbBookmarks.forEach((b) => bMap.set(b.questionId, b));
      setBookmarks(bMap);

      const iMap = new Map<string, IncorrectRecord>();
      dbIncorrect.forEach((i) => iMap.set(i.questionId, i));
      setIncorrectRecords(iMap);

      setSessions(dbSessions.sort((a, b) => b.completedAt.localeCompare(a.completedAt)));

      const savedPref = dbSettings.find((s) => s.key === 'user_preferences')?.value;
      if (savedPref) {
        const merged = { ...DEFAULT_SETTINGS, ...savedPref };
        setSettings(merged);
        soundEngine.enabled = merged.soundEnabled;
        soundEngine.volume = merged.soundVolume;
      }
    } catch (err) {
      console.error('Storage load error:', err);
      addToast('error', 'Storage Error', 'Could not read local storage.');
    } finally {
      setIsLoadingData(false);
    }
  }, [addToast]);

  useEffect(() => {
    loadAllFromStorage();
  }, [loadAllFromStorage]);

  // Update settings
  const updateSettings = async (next: UserSettings) => {
    setSettings(next);
    soundEngine.enabled = next.soundEnabled;
    soundEngine.volume = next.soundVolume;
    await dbPut(STORES.SETTINGS, { key: 'user_preferences', value: next });
    setStorageBackend(activeStorageMode);
  };

  // Handle Excel file selection
  const handleExcelUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    e.target.value = '';

    try {
      const tempBankId = generateUniqueId('bank');
      const parsed = await parseExcelFileStrict(file, tempBankId);
      setPendingBankId(tempBankId);
      setImportPreview(parsed);
      soundEngine.playClick();
    } catch (err: unknown) {
      soundEngine.playIncorrect();
      addToast(
        'error',
        'Excel Import Failed',
        err instanceof Error ? err.message : 'Unable to parse spreadsheet.'
      );
    }
  };

  // Confirm Excel Import
  const handleConfirmImport = async (bankName: string, replaceBankId: string | null) => {
    if (!importPreview) return;
    const now = new Date().toISOString();

    if (replaceBankId) {
      const existing = banks.find((b) => b.id === replaceBankId);
      await dbDeleteBankCascade(replaceBankId);

      const remappedQuestions = importPreview.questions.map((q) => ({
        ...q,
        bankId: replaceBankId
      }));

      const updatedBank: QuestionBank = {
        id: replaceBankId,
        name: existing?.name || bankName,
        fileName: importPreview.fileName,
        importedAt: existing?.importedAt || now,
        updatedAt: now,
        questionCount: remappedQuestions.length
      };

      await dbPut(STORES.BANKS, updatedBank);
      await dbPutMany(STORES.QUESTIONS, remappedQuestions);
      setImportPreview(null);
      await loadAllFromStorage();
      soundEngine.playComplete();
      addToast(
        'success',
        'Question Bank Replaced',
        `Updated "${updatedBank.name}" with ${remappedQuestions.length} questions.`
      );
    } else {
      const newBank: QuestionBank = {
        id: pendingBankId,
        name: bankName,
        fileName: importPreview.fileName,
        importedAt: now,
        updatedAt: now,
        questionCount: importPreview.questions.length
      };

      await dbPut(STORES.BANKS, newBank);
      await dbPutMany(STORES.QUESTIONS, importPreview.questions);
      setImportPreview(null);
      await loadAllFromStorage();
      soundEngine.playComplete();
      addToast(
        'success',
        'Question Bank Imported',
        `Imported ${importPreview.questions.length} questions across ${importPreview.uniqueTopics.length} topics into "${newBank.name}".`
      );
    }
  };

  // Toggle Bookmark for a Question
  const toggleBookmark = async (question: Question) => {
    soundEngine.playClick();
    if (bookmarks.has(question.id)) {
      await dbDelete(STORES.BOOKMARKS, question.id);
      setBookmarks((prev) => {
        const next = new Map(prev);
        next.delete(question.id);
        return next;
      });
    } else {
      const record: BookmarkRecord = {
        questionId: question.id,
        bankId: question.bankId,
        createdAt: new Date().toISOString()
      };
      await dbPut(STORES.BOOKMARKS, record);
      setBookmarks((prev) => {
        const next = new Map(prev);
        next.set(question.id, record);
        return next;
      });
    }
    setStorageBackend(activeStorageMode);
  };

  // Record a completed session and update Incorrect Questions tracking
  const recordStudySession = async (session: StudySession) => {
    await dbPut(STORES.SESSIONS, session);

    const updatedIncorrect = new Map(incorrectRecords);
    const toSave: IncorrectRecord[] = [];
    const now = new Date().toISOString();

    for (const res of session.results) {
      if (res.isCorrect === false) {
        const existing = updatedIncorrect.get(res.questionId);
        const rec: IncorrectRecord = {
          questionId: res.questionId,
          bankId: session.bankId,
          incorrectCount: (existing?.incorrectCount ?? 0) + 1,
          resolved: false,
          lastMissedAt: now
        };
        updatedIncorrect.set(res.questionId, rec);
        toSave.push(rec);
      } else if (res.isCorrect === true && updatedIncorrect.has(res.questionId)) {
        const existing = updatedIncorrect.get(res.questionId)!;
        const rec: IncorrectRecord = {
          ...existing,
          resolved: true
        };
        updatedIncorrect.set(res.questionId, rec);
        toSave.push(rec);
      }
    }

    if (toSave.length > 0) {
      await dbPutMany(STORES.INCORRECT, toSave);
      setIncorrectRecords(updatedIncorrect);
    }

    setStorageBackend(activeStorageMode);
    setSessions((prev) => [session, ...prev]);
  };

  // Global derived statistics
  const globalStats = useMemo(() => {
    let totalAttempted = 0;
    let totalCorrect = 0;
    let totalIncorrect = 0;
    const questionStatsMap = new Map<
      string,
      { attempts: number; correct: number; incorrect: number }
    >();

    for (const s of sessions) {
      for (const r of s.results) {
        if (r.selectedAnswer !== null) {
          totalAttempted++;
          const cur = questionStatsMap.get(r.questionId) || {
            attempts: 0,
            correct: 0,
            incorrect: 0
          };
          cur.attempts++;
          if (r.isCorrect === true) {
            totalCorrect++;
            cur.correct++;
          } else if (r.isCorrect === false) {
            totalIncorrect++;
            cur.incorrect++;
          }
          questionStatsMap.set(r.questionId, cur);
        }
      }
    }

    const scorableAttempts = totalCorrect + totalIncorrect;
    const accuracy =
      scorableAttempts > 0 ? Math.round((totalCorrect / scorableAttempts) * 1000) / 10 : 0;

    return {
      totalAttempted,
      totalCorrect,
      totalIncorrect,
      accuracy,
      questionStatsMap
    };
  }, [sessions]);

  const navigateTo = (
    section: NavSection,
    config?: { bankId?: string; scope?: 'all' | 'bookmarked' | 'incorrect'; topic?: string }
  ) => {
    soundEngine.playClick();
    setLaunchConfig(config ?? null);
    setActiveNav(section);
    setMobileMenuOpen(false);
  };

  const navItems: { id: NavSection; label: string; icon: React.ReactNode; badge?: number }[] = [
    { id: 'dashboard', label: 'Dashboard', icon: <LayoutDashboard className="w-5 h-5" /> },
    {
      id: 'banks',
      label: 'My Question Banks',
      icon: <Library className="w-5 h-5" />,
      badge: banks.length > 0 ? banks.length : undefined
    },
    { id: 'practice', label: 'Practice', icon: <BookOpen className="w-5 h-5" /> },
    { id: 'exam', label: 'Exam Simulation', icon: <GraduationCap className="w-5 h-5" /> },
    { id: 'flashcards', label: 'Flashcards', icon: <Layers className="w-5 h-5" /> },
    { id: 'statistics', label: 'Statistics', icon: <BarChart3 className="w-5 h-5" /> },
    { id: 'settings', label: 'Settings', icon: <SettingsIcon className="w-5 h-5" /> }
  ];

  const isSandboxedWarning =
    storageBackend === 'SessionWindow' || storageBackend === 'MemoryOnly';

  return (
    <div className="min-h-screen bg-[#FAF8F1] text-[#142B4F] flex flex-col md:flex-row font-sans">
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Playfair+Display:ital,wght@0,600;0,700;1,500&display=swap');
        .font-serif-academic {
          font-family: 'Playfair Display', Georgia, serif;
        }
        .perspective-1000 {
          perspective: 1200px;
        }
        .transform-style-3d {
          transform-style: preserve-3d;
        }
        .backface-hidden {
          backface-visibility: hidden;
          -webkit-backface-visibility: hidden;
        }
        .rotate-y-180 {
          transform: rotateY(180deg);
        }
      `}</style>

      {/* Hidden File Input for Excel Uploads */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        onChange={handleExcelUpload}
        className="hidden"
      />

      {/* Mobile Header */}
      <div className="md:hidden bg-[#142B4F] text-white px-4 py-3 flex items-center justify-between sticky top-0 z-30 shadow-md">
        <div className="flex items-center gap-2.5">
          <div className="w-8 h-8 rounded-lg bg-[#285A9F] flex items-center justify-center text-[#D6B76C] font-serif-academic font-bold">
            A
          </div>
          <span className="font-serif-academic font-bold text-lg tracking-tight">Athenaeum</span>
        </div>
        <button
          type="button"
          onClick={() => setMobileMenuOpen((v) => !v)}
          className="p-2 rounded-lg hover:bg-white/10"
          aria-label="Toggle Menu"
        >
          {mobileMenuOpen ? <X className="w-5 h-5" /> : <Menu className="w-5 h-5" />}
        </button>
      </div>

      {/* Collapsible Sidebar Navigation */}
      <aside
        className={`${
          mobileMenuOpen ? 'fixed inset-0 z-40 flex' : 'hidden md:flex'
        } flex-col bg-[#142B4F] text-white shrink-0 transition-all duration-300 ${
          sidebarCollapsed ? 'md:w-20' : 'md:w-68'
        } md:sticky md:top-0 md:h-screen border-r border-[#285A9F]/30`}
      >
        <div className="h-16 px-4 flex items-center justify-between border-b border-white/10">
          <div className="flex items-center gap-3 overflow-hidden">
            <div className="w-9 h-9 rounded-xl bg-[#285A9F] border border-[#D6B76C]/40 flex items-center justify-center text-[#D6B76C] font-serif-academic font-bold text-lg shrink-0">
              A
            </div>
            {!sidebarCollapsed && (
              <div className="truncate">
                <span className="font-serif-academic font-bold text-lg tracking-tight block leading-none">
                  Athenaeum
                </span>
                <span className="text-[11px] text-[#D6B76C] uppercase tracking-widest">
                  Academic Suite
                </span>
              </div>
            )}
          </div>
          <button
            type="button"
            onClick={() => {
              soundEngine.playClick();
              if (mobileMenuOpen) setMobileMenuOpen(false);
              else setSidebarCollapsed((c) => !c);
            }}
            className="p-1.5 rounded-lg text-slate-300 hover:text-white hover:bg-white/10 transition-colors"
            title={sidebarCollapsed ? 'Expand Sidebar' : 'Collapse Sidebar'}
          >
            {mobileMenuOpen ? (
              <X className="w-5 h-5" />
            ) : sidebarCollapsed ? (
              <ChevronRight className="w-4 h-4" />
            ) : (
              <ChevronLeft className="w-4 h-4" />
            )}
          </button>
        </div>

        <nav className="flex-1 py-4 px-3 space-y-1.5 overflow-y-auto">
          {navItems.map((item) => {
            const isActive = activeNav === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => {
                  if (item.id === 'banks') setOpenedBankId(null);
                  navigateTo(item.id);
                }}
                title={sidebarCollapsed ? item.label : undefined}
                className={`w-full flex items-center justify-between px-3 py-2.5 rounded-xl text-sm font-medium transition-all ${
                  isActive
                    ? 'bg-[#285A9F] text-white shadow-xs border border-[#D6B76C]/35'
                    : 'text-slate-300 hover:bg-white/8 hover:text-white'
                }`}
              >
                <div className="flex items-center gap-3 min-w-0">
                  <span className={isActive ? 'text-[#D6B76C]' : 'text-slate-400'}>
                    {item.icon}
                  </span>
                  {!sidebarCollapsed && <span className="truncate">{item.label}</span>}
                </div>
                {!sidebarCollapsed && item.badge !== undefined && (
                  <span className="px-2 py-0.5 text-xs font-semibold rounded-full bg-[#D6B76C]/20 text-[#D6B76C]">
                    {item.badge}
                  </span>
                )}
              </button>
            );
          })}
        </nav>

        <div className="p-3 border-t border-white/10">
          <button
            type="button"
            onClick={() => {
              soundEngine.playClick();
              fileInputRef.current?.click();
            }}
            className="w-full py-2.5 px-3 rounded-xl bg-[#D6B76C] hover:bg-[#c9a95c] text-[#142B4F] font-semibold text-sm flex items-center justify-center gap-2 transition-colors shadow-xs"
            title="Import Excel Question Bank"
          >
            <Upload className="w-4 h-4 shrink-0" />
            {!sidebarCollapsed && <span>Import Excel (.xlsx)</span>}
          </button>
        </div>
      </aside>

      {/* Main Content Area */}
      <div className="flex-1 flex flex-col min-w-0">
        {/* Top Utility Header */}
        <header className="h-16 bg-white/90 backdrop-blur-xs border-b border-[#E5E0D5] px-4 sm:px-8 flex items-center justify-between sticky top-0 z-20">
          <div className="flex items-center gap-3">
            <h1 className="font-serif-academic text-lg sm:text-xl font-bold text-[#142B4F] capitalize">
              {navItems.find((n) => n.id === activeNav)?.label}
            </h1>
            <span
              title="Current browser storage persistence layer"
              className={`hidden md:inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-[11px] font-semibold border ${
                isSandboxedWarning
                  ? 'bg-amber-50 text-amber-800 border-amber-200'
                  : 'bg-[#3D956B]/10 text-[#3D956B] border-[#3D956B]/25'
              }`}
            >
              <Database className="w-3 h-3" />
              {storageBackend === 'IndexedDB'
                ? 'Saved Locally (IndexedDB)'
                : storageBackend === 'LocalStorage'
                ? 'Saved Locally (Fallback)'
                : 'Iframe Sandbox Mode — Use JSON Backup'}
            </span>
          </div>

          <div className="flex items-center gap-2.5 sm:gap-3">
            <button
              type="button"
              onClick={() => {
                soundEngine.playClick();
                downloadSampleExcelTemplate();
                addToast(
                  'info',
                  'Sample Template Downloaded',
                  '8-column Excel template (with Topic) saved to your downloads folder.'
                );
              }}
              className="hidden sm:inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium text-[#285A9F] bg-[#EAF1F8] hover:bg-[#dce7f3] border border-[#DCE4EE] transition-colors"
            >
              <Download className="w-3.5 h-3.5" />
              8-Col Template
            </button>

            <button
              type="button"
              onClick={() =>
                updateSettings({ ...settings, soundEnabled: !settings.soundEnabled })
              }
              className="p-2 rounded-xl border border-[#DCE4EE] bg-[#FAF8F1] hover:bg-[#EAF1F8] text-[#142B4F] transition-colors"
              title={settings.soundEnabled ? 'Mute Audio Feedback' : 'Enable Audio Feedback'}
            >
              {settings.soundEnabled ? (
                <Volume2 className="w-4 h-4 text-[#285A9F]" />
              ) : (
                <VolumeX className="w-4 h-4 text-slate-400" />
              )}
            </button>
          </div>
        </header>

        {/* Sandboxed Iframe Warning Banner (e.g. Google Sites Embed Code) */}
        {isSandboxedWarning && (
          <div className="bg-amber-50 border-b border-amber-200 px-4 sm:px-8 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-900">
            <div className="flex items-center gap-2">
              <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
              <span>
                <strong>Iframe Sandbox Detected:</strong> Your browser is restricting permanent disk storage inside this embedded frame (such as Google Sites). Export a JSON backup in{' '}
                <button
                  type="button"
                  onClick={() => navigateTo('settings')}
                  className="underline font-bold text-[#142B4F]"
                >
                  Settings
                </button>{' '}
                or host the page on Vercel/Netlify/GitHub Pages for permanent auto-save.
              </span>
            </div>
          </div>
        )}

        {/* Active View Container */}
        <main className="flex-1 p-4 sm:p-8 max-w-7xl w-full mx-auto">
          {isLoadingData ? (
            <div className="flex flex-col items-center justify-center py-24 text-slate-500 gap-3">
              <div className="w-9 h-9 border-3 border-[#285A9F] border-t-transparent rounded-full animate-spin" />
              <p className="text-sm font-medium">Loading your academic repository...</p>
            </div>
          ) : (
            <>
              {activeNav === 'dashboard' && (
                <DashboardView
                  banks={banks}
                  questions={questions}
                  bookmarks={bookmarks}
                  incorrectRecords={incorrectRecords}
                  sessions={sessions}
                  globalStats={globalStats}
                  onUploadClick={() => fileInputRef.current?.click()}
                  onNavigate={navigateTo}
                  onOpenBank={(bankId) => {
                    setOpenedBankId(bankId);
                    navigateTo('banks');
                  }}
                />
              )}

              {activeNav === 'banks' && (
                <QuestionBanksModule
                  banks={banks}
                  questions={questions}
                  bookmarks={bookmarks}
                  incorrectRecords={incorrectRecords}
                  sessions={sessions}
                  openedBankId={openedBankId}
                  setOpenedBankId={setOpenedBankId}
                  onUploadClick={() => fileInputRef.current?.click()}
                  onToggleBookmark={toggleBookmark}
                  onRefresh={loadAllFromStorage}
                  addToast={addToast}
                  onStartMode={(mode, bankId, topic) =>
                    navigateTo(mode, { bankId, scope: 'all', topic })
                  }
                />
              )}

              {activeNav === 'practice' && (
                <PracticeModule
                  banks={banks}
                  questions={questions}
                  bookmarks={bookmarks}
                  incorrectRecords={incorrectRecords}
                  settings={settings}
                  launchConfig={launchConfig}
                  onToggleBookmark={toggleBookmark}
                  onRecordSession={recordStudySession}
                  onNavigate={navigateTo}
                  onUploadClick={() => fileInputRef.current?.click()}
                />
              )}

              {activeNav === 'exam' && (
                <ExamSimulationModule
                  banks={banks}
                  questions={questions}
                  bookmarks={bookmarks}
                  settings={settings}
                  launchConfig={launchConfig}
                  onToggleBookmark={toggleBookmark}
                  onRecordSession={recordStudySession}
                  onNavigate={navigateTo}
                  onUploadClick={() => fileInputRef.current?.click()}
                />
              )}

              {activeNav === 'flashcards' && (
                <FlashcardsModule
                  banks={banks}
                  questions={questions}
                  bookmarks={bookmarks}
                  incorrectRecords={incorrectRecords}
                  settings={settings}
                  launchConfig={launchConfig}
                  onToggleBookmark={toggleBookmark}
                  onNavigate={navigateTo}
                  onUploadClick={() => fileInputRef.current?.click()}
                />
              )}

              {activeNav === 'statistics' && (
                <StatisticsModule
                  banks={banks}
                  questions={questions}
                  sessions={sessions}
                  incorrectRecords={incorrectRecords}
                  globalStats={globalStats}
                  onNavigate={navigateTo}
                />
              )}

              {activeNav === 'settings' && (
                <SettingsModule
                  settings={settings}
                  storageBackend={storageBackend}
                  onUpdateSettings={updateSettings}
                  onRefreshAll={loadAllFromStorage}
                  addToast={addToast}
                />
              )}
            </>
          )}
        </main>
      </div>

      {/* Excel Import Verification Modal */}
      <ImportPreviewModal
        preview={importPreview}
        existingBanks={banks}
        onConfirm={handleConfirmImport}
        onCancel={() => setImportPreview(null)}
      />

      {/* Toast Notification Stack */}
      <div className="fixed bottom-5 right-5 z-50 flex flex-col gap-2.5 max-w-sm w-full pointer-events-none px-4 sm:px-0">
        {toasts.map((t) => (
          <div
            key={t.id}
            className={`pointer-events-auto p-4 rounded-2xl shadow-lg border bg-white flex items-start gap-3 transition-all ${
              t.type === 'success'
                ? 'border-[#3D956B]/40'
                : t.type === 'error'
                ? 'border-[#D85B5B]/40'
                : 'border-[#DCE4EE]'
            }`}
          >
            {t.type === 'success' && (
              <CheckCircle2 className="w-5 h-5 text-[#3D956B] shrink-0 mt-0.5" />
            )}
            {t.type === 'error' && (
              <XCircle className="w-5 h-5 text-[#D85B5B] shrink-0 mt-0.5" />
            )}
            {(t.type === 'info' || t.type === 'warning') && (
              <Sparkles className="w-5 h-5 text-[#285A9F] shrink-0 mt-0.5" />
            )}
            <div className="flex-1 min-w-0">
              <p className="text-sm font-semibold text-[#142B4F]">{t.title}</p>
              {t.description && (
                <p className="text-xs text-slate-600 mt-0.5 leading-relaxed">{t.description}</p>
              )}
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// ============================================================================
// 10. DASHBOARD VIEW
// ============================================================================

const DashboardView: React.FC<{
  banks: QuestionBank[];
  questions: Question[];
  bookmarks: Map<string, BookmarkRecord>;
  incorrectRecords: Map<string, IncorrectRecord>;
  sessions: StudySession[];
  globalStats: {
    totalAttempted: number;
    totalCorrect: number;
    totalIncorrect: number;
    accuracy: number;
    questionStatsMap: Map<string, { attempts: number; correct: number; incorrect: number }>;
  };
  onUploadClick: () => void;
  onNavigate: (
    section: NavSection,
    config?: { bankId?: string; scope?: 'all' | 'bookmarked' | 'incorrect'; topic?: string }
  ) => void;
  onOpenBank: (bankId: string) => void;
}> = ({
  banks,
  questions,
  bookmarks,
  incorrectRecords,
  sessions,
  globalStats,
  onUploadClick,
  onNavigate,
  onOpenBank
}) => {
  const quote = useMemo(() => {
    const dayIndex = new Date().getDate() % ACADEMIC_QUOTES.length;
    return ACADEMIC_QUOTES[dayIndex];
  }, []);

  const formattedDate = useMemo(() => {
    return new Intl.DateTimeFormat('en-US', {
      weekday: 'long',
      year: 'numeric',
      month: 'long',
      day: 'numeric'
    }).format(new Date());
  }, []);

  const unresolvedIncorrectCount = useMemo(() => {
    let count = 0;
    incorrectRecords.forEach((r) => {
      if (!r.resolved) count++;
    });
    return count;
  }, [incorrectRecords]);

  const weeklyActivity = useMemo(() => {
    const days: { dateKey: string; label: string; completed: number }[] = [];
    for (let i = 6; i >= 0; i--) {
      const d = new Date();
      d.setDate(d.getDate() - i);
      const key = d.toISOString().slice(0, 10);
      const label = d.toLocaleDateString('en-US', { weekday: 'short' });
      days.push({ dateKey: key, label, completed: 0 });
    }
    for (const s of sessions) {
      const key = s.completedAt.slice(0, 10);
      const match = days.find((d) => d.dateKey === key);
      if (match) {
        match.completed += s.answeredCount;
      }
    }
    return days;
  }, [sessions]);

  const topicHighlights = useMemo(() => {
    const qTopicLookup = new Map<string, string>();
    questions.forEach((q) => qTopicLookup.set(q.id, normalizeTopic(q.topic)));

    const stats = new Map<string, { topic: string; correct: number; incorrect: number }>();
    for (const s of sessions) {
      for (const r of s.results) {
        if (r.isCorrect === null || r.selectedAnswer === null) continue;
        const t = r.topic || qTopicLookup.get(r.questionId) || 'Uncategorized';
        const cur = stats.get(t) || { topic: t, correct: 0, incorrect: 0 };
        if (r.isCorrect) cur.correct++;
        else cur.incorrect++;
        stats.set(t, cur);
      }
    }

    const list = Array.from(stats.values()).map((item) => {
      const total = item.correct + item.incorrect;
      return {
        ...item,
        total,
        accuracy: total > 0 ? Math.round((item.correct / total) * 100) : 0
      };
    });

    const sortedByAcc = [...list].sort((a, b) => b.accuracy - a.accuracy);
    const weakest = [...list]
      .filter((x) => x.incorrect > 0)
      .sort((a, b) => a.accuracy - b.accuracy || b.incorrect - a.incorrect)
      .slice(0, 3);

    return {
      strongest: sortedByAcc.slice(0, 3),
      weakest
    };
  }, [questions, sessions]);

  const kpiCards = [
    {
      label: 'Question Banks',
      value: banks.length,
      icon: <Library className="w-5 h-5 text-[#285A9F]" />,
      accent: 'bg-[#EAF1F8]'
    },
    {
      label: 'Available Questions',
      value: questions.length,
      icon: <Layers className="w-5 h-5 text-[#142B4F]" />,
      accent: 'bg-[#D6B76C]/25'
    },
    {
      label: 'Questions Attempted',
      value: globalStats.totalAttempted,
      icon: <Target className="w-5 h-5 text-[#285A9F]" />,
      accent: 'bg-[#EAF1F8]'
    },
    {
      label: 'Overall Accuracy',
      value: `${globalStats.accuracy}%`,
      icon: <Award className="w-5 h-5 text-[#3D956B]" />,
      accent: 'bg-[#3D956B]/15'
    },
    {
      label: 'Study Sessions',
      value: sessions.length,
      icon: <GraduationCap className="w-5 h-5 text-[#142B4F]" />,
      accent: 'bg-[#D6B76C]/25'
    }
  ];

  const unattemptedUniqueCount = Math.max(
    0,
    questions.length - globalStats.questionStatsMap.size
  );

  return (
    <div className="space-y-6">
      <section className="bg-[#142B4F] text-white rounded-2xl p-6 sm:p-8 shadow-sm border border-[#285A9F]/40 relative overflow-hidden">
        <div className="max-w-3xl space-y-3 relative z-10">
          <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-white/10 text-[#D6B76C] text-xs font-medium">
            <span>{formattedDate}</span>
          </div>
          <h2 className="font-serif-academic text-2xl sm:text-3xl font-bold leading-tight">
            Welcome to Your Academic Study Sanctuary
          </h2>
          <p className="text-sm sm:text-base text-slate-200 italic font-serif-academic">
            {quote}
          </p>

          <div className="pt-3 flex flex-wrap gap-2.5">
            <button
              type="button"
              onClick={() => onNavigate('practice')}
              className="px-4 py-2.5 rounded-xl bg-[#D6B76C] hover:bg-[#c8a85a] text-[#142B4F] font-semibold text-sm flex items-center gap-2 transition-colors"
            >
              <Play className="w-4 h-4" />
              Start Practicing
            </button>
            <button
              type="button"
              onClick={() => onNavigate('exam')}
              className="px-4 py-2.5 rounded-xl bg-[#285A9F] hover:bg-[#3168b5] text-white font-semibold text-sm flex items-center gap-2 border border-white/15 transition-colors"
            >
              <GraduationCap className="w-4 h-4 text-[#D6B76C]" />
              Take an Exam
            </button>
            <button
              type="button"
              onClick={() => onNavigate('flashcards')}
              className="px-4 py-2.5 rounded-xl bg-white/10 hover:bg-white/15 text-white font-medium text-sm flex items-center gap-2 border border-white/15 transition-colors"
            >
              <Layers className="w-4 h-4 text-[#D6B76C]" />
              Open Flashcards
            </button>
            <button
              type="button"
              onClick={() => onNavigate('practice', { scope: 'incorrect' })}
              className="px-4 py-2.5 rounded-xl bg-white/10 hover:bg-white/15 text-white font-medium text-sm flex items-center gap-2 border border-white/15 transition-colors"
            >
              <RotateCcw className="w-4 h-4 text-[#D85B5B]" />
              Review Incorrect ({unresolvedIncorrectCount})
            </button>
          </div>
        </div>
      </section>

      {banks.length === 0 && (
        <div className="bg-white border border-[#DCE4EE] rounded-2xl p-8 text-center space-y-4 shadow-xs">
          <div className="w-14 h-14 rounded-2xl bg-[#EAF1F8] text-[#285A9F] flex items-center justify-center mx-auto">
            <FileSpreadsheet className="w-7 h-7" />
          </div>
          <div className="max-w-lg mx-auto">
            <h3 className="font-serif-academic text-xl font-bold text-[#142B4F]">
              Import Your First Academic Question Bank
            </h3>
            <p className="text-sm text-slate-600 mt-1.5 leading-relaxed">
              Upload an Excel (<code className="text-[#285A9F]">.xlsx</code>,{' '}
              <code className="text-[#285A9F]">.xls</code>) or CSV file formatted with our exact 8-column structure (STT, Question, Option A, Option B, Option C, Option D, Correct Answer, Topic).
            </p>
          </div>
          <div className="flex flex-wrap items-center justify-center gap-3 pt-2">
            <button
              type="button"
              onClick={onUploadClick}
              className="px-5 py-2.5 rounded-xl text-sm font-semibold bg-[#142B4F] hover:bg-[#285A9F] text-white flex items-center gap-2 shadow-sm"
            >
              <Upload className="w-4 h-4 text-[#D6B76C]" />
              Upload Excel File
            </button>
            <button
              type="button"
              onClick={() => {
                soundEngine.playClick();
                downloadSampleExcelTemplate();
              }}
              className="px-5 py-2.5 rounded-xl text-sm font-semibold bg-[#FAF8F1] hover:bg-[#EAF1F8] text-[#142B4F] border border-[#DCE4EE] flex items-center gap-2"
            >
              <Download className="w-4 h-4 text-[#285A9F]" />
              Download 8-Column Sample Template
            </button>
          </div>
        </div>
      )}

      <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-4">
        {kpiCards.map((card) => (
          <div
            key={card.label}
            className="bg-white border border-[#E5E0D5] rounded-2xl p-4 sm:p-5 shadow-xs flex flex-col justify-between"
          >
            <div className="flex items-center justify-between">
              <span className="text-xs font-medium text-slate-500">{card.label}</span>
              <div className={`w-9 h-9 rounded-xl ${card.accent} flex items-center justify-center`}>
                {card.icon}
              </div>
            </div>
            <p className="text-2xl sm:text-3xl font-bold text-[#142B4F] mt-3">{card.value}</p>
          </div>
        ))}
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        <div className="lg:col-span-2 bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs">
          <div className="flex items-center justify-between mb-4">
            <div>
              <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
                Weekly Study Activity
              </h3>
              <p className="text-xs text-slate-500">Questions completed over the past 7 days</p>
            </div>
            <span className="px-3 py-1 rounded-full text-xs font-semibold bg-[#EAF1F8] text-[#285A9F]">
              7-Day Window
            </span>
          </div>

          <div className="h-64 w-full">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={weeklyActivity}>
                <CartesianGrid strokeDasharray="3 3" stroke="#E5E0D5" vertical={false} />
                <XAxis dataKey="label" tick={{ fill: '#64748B', fontSize: 12 }} />
                <YAxis allowDecimals={false} tick={{ fill: '#64748B', fontSize: 12 }} />
                <Tooltip
                  contentStyle={{
                    backgroundColor: '#FFFFFF',
                    borderColor: '#DCE4EE',
                    borderRadius: '12px',
                    fontSize: '12px'
                  }}
                />
                <Bar
                  dataKey="completed"
                  name="Questions Completed"
                  fill="#285A9F"
                  radius={[6, 6, 0, 0]}
                />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>

        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs flex flex-col justify-between">
          <div>
            <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
              Performance Overview
            </h3>
            <p className="text-xs text-slate-500 mb-5">Cumulative response distribution</p>

            <div className="space-y-4">
              <div className="p-3.5 rounded-xl bg-[#3D956B]/10 border border-[#3D956B]/20 flex items-center justify-between">
                <div className="flex items-center gap-2.5">
                  <CheckCircle2 className="w-5 h-5 text-[#3D956B]" />
                  <span className="text-sm font-medium text-[#142B4F]">Correct Answers</span>
                </div>
                <span className="text-lg font-bold text-[#3D956B]">
                  {globalStats.totalCorrect}
                </span>
              </div>

              <div className="p-3.5 rounded-xl bg-[#D85B5B]/10 border border-[#D85B5B]/20 flex items-center justify-between">
                <div className="flex items-center gap-2.5">
                  <XCircle className="w-5 h-5 text-[#D85B5B]" />
                  <span className="text-sm font-medium text-[#142B4F]">Incorrect Answers</span>
                </div>
                <span className="text-lg font-bold text-[#D85B5B]">
                  {globalStats.totalIncorrect}
                </span>
              </div>

              <div className="p-3.5 rounded-xl bg-[#EAF1F8] border border-[#DCE4EE] flex items-center justify-between">
                <div className="flex items-center gap-2.5">
                  <HelpCircle className="w-5 h-5 text-[#285A9F]" />
                  <span className="text-sm font-medium text-[#142B4F]">Unattempted Questions</span>
                </div>
                <span className="text-lg font-bold text-[#285A9F]">
                  {unattemptedUniqueCount}
                </span>
              </div>

              <div className="p-3.5 rounded-xl bg-[#D6B76C]/15 border border-[#D6B76C]/30 flex items-center justify-between">
                <div className="flex items-center gap-2.5">
                  <Bookmark className="w-5 h-5 text-[#142B4F]" />
                  <span className="text-sm font-medium text-[#142B4F]">Bookmarked Items</span>
                </div>
                <span className="text-lg font-bold text-[#142B4F]">{bookmarks.size}</span>
              </div>
            </div>
          </div>

          <button
            type="button"
            onClick={() => onNavigate('statistics')}
            className="mt-6 w-full py-2.5 rounded-xl text-sm font-semibold text-[#285A9F] bg-[#FAF8F1] hover:bg-[#EAF1F8] border border-[#E5E0D5] transition-colors flex items-center justify-center gap-1.5"
          >
            View Detailed Analytics <ArrowRight className="w-4 h-4" />
          </button>
        </div>
      </div>

      {(topicHighlights.strongest.length > 0 || topicHighlights.weakest.length > 0) && (
        <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
          <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs space-y-3">
            <div className="flex items-center justify-between">
              <h3 className="font-serif-academic text-base font-bold text-[#142B4F]">
                Top Performing Topics
              </h3>
              <Award className="w-4 h-4 text-[#3D956B]" />
            </div>
            <div className="space-y-2.5">
              {topicHighlights.strongest.map((t) => (
                <div
                  key={t.topic}
                  className="p-3 rounded-xl bg-[#FAF8F1] border border-[#E5E0D5] flex items-center justify-between gap-3"
                >
                  <div className="min-w-0">
                    <p className="text-sm font-semibold text-[#142B4F] truncate">{t.topic}</p>
                    <p className="text-xs text-slate-500">
                      {t.correct} / {t.total} correct
                    </p>
                  </div>
                  <span className="px-2.5 py-1 rounded-lg text-xs font-bold bg-[#3D956B]/15 text-[#3D956B]">
                    {t.accuracy}%
                  </span>
                </div>
              ))}
            </div>
          </div>

          <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs space-y-3">
            <div className="flex items-center justify-between">
              <h3 className="font-serif-academic text-base font-bold text-[#142B4F]">
                Topics Needing Review
              </h3>
              <Target className="w-4 h-4 text-[#D85B5B]" />
            </div>
            {topicHighlights.weakest.length === 0 ? (
              <p className="text-sm text-slate-500 py-4">
                No weak topics identified yet. Keep practicing!
              </p>
            ) : (
              <div className="space-y-2.5">
                {topicHighlights.weakest.map((t) => (
                  <div
                    key={t.topic}
                    className="p-3 rounded-xl bg-[#FAF8F1] border border-[#E5E0D5] flex items-center justify-between gap-3"
                  >
                    <div className="min-w-0">
                      <p className="text-sm font-semibold text-[#142B4F] truncate">{t.topic}</p>
                      <p className="text-xs text-slate-500">
                        {t.accuracy}% accuracy ({t.incorrect} missed)
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => onNavigate('practice', { topic: t.topic })}
                      className="px-3 py-1.5 rounded-lg text-xs font-semibold bg-[#142B4F] text-white hover:bg-[#285A9F] shrink-0"
                    >
                      Practice Topic
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      )}

      <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs">
        <div className="flex items-center justify-between mb-4">
          <div>
            <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
              Recent Question Banks
            </h3>
            <p className="text-xs text-slate-500">
              Your uploaded syllabi and examination archives
            </p>
          </div>
          <button
            type="button"
            onClick={() => onNavigate('banks')}
            className="text-xs font-semibold text-[#285A9F] hover:underline flex items-center gap-1"
          >
            Manage All Banks <ArrowRight className="w-3.5 h-3.5" />
          </button>
        </div>

        {banks.length === 0 ? (
          <p className="text-sm text-slate-500 py-6 text-center">
            No question banks imported yet. Use the "Import Excel (.xlsx)" button to begin.
          </p>
        ) : (
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
            {banks.slice(0, 6).map((bank) => {
              const bankQuestions = questions.filter((q) => q.bankId === bank.id);
              const bankTopicCount = new Set(bankQuestions.map((q) => q.topic)).size;
              const bankSessions = sessions.filter((s) => s.bankId === bank.id);
              const bankAvgAcc =
                bankSessions.length > 0
                  ? Math.round(
                      bankSessions.reduce((acc, s) => acc + s.accuracy, 0) / bankSessions.length
                    )
                  : null;

              return (
                <div
                  key={bank.id}
                  className="p-4 rounded-xl border border-[#DCE4EE] bg-[#FAF8F1]/60 hover:bg-white hover:shadow-sm transition-all flex flex-col justify-between"
                >
                  <div>
                    <div className="flex items-start justify-between gap-2">
                      <h4 className="font-semibold text-[#142B4F] line-clamp-1" title={bank.name}>
                        {bank.name}
                      </h4>
                      <div className="flex items-center gap-1.5 shrink-0">
                        <span className="px-2 py-0.5 rounded-md text-xs font-semibold bg-[#D6B76C]/25 text-[#142B4F]">
                          {bankTopicCount} {bankTopicCount === 1 ? 'Topic' : 'Topics'}
                        </span>
                        <span className="px-2 py-0.5 rounded-md text-xs font-semibold bg-[#EAF1F8] text-[#285A9F]">
                          {bankQuestions.length} Qs
                        </span>
                      </div>
                    </div>
                    <p className="text-xs text-slate-500 mt-1">
                      Imported {new Date(bank.importedAt).toLocaleDateString()}
                      {bankAvgAcc !== null ? ` • Avg Accuracy: ${bankAvgAcc}%` : ''}
                    </p>
                  </div>

                  <div className="mt-4 pt-3 border-t border-[#E5E0D5] flex items-center justify-between gap-2">
                    <button
                      type="button"
                      onClick={() => onOpenBank(bank.id)}
                      className="text-xs font-semibold text-[#142B4F] hover:text-[#285A9F] flex items-center gap-1"
                    >
                      <Eye className="w-3.5 h-3.5" /> Inspect
                    </button>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => onNavigate('practice', { bankId: bank.id })}
                        className="px-2.5 py-1 rounded-lg text-xs font-semibold bg-[#142B4F] text-white hover:bg-[#285A9F]"
                      >
                        Practice
                      </button>
                      <button
                        type="button"
                        onClick={() => onNavigate('exam', { bankId: bank.id })}
                        className="px-2.5 py-1 rounded-lg text-xs font-semibold bg-[#EAF1F8] text-[#142B4F] hover:bg-[#dce7f3]"
                      >
                        Exam
                      </button>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>
    </div>
  );
};

// ============================================================================
// 11. QUESTION BANK MANAGEMENT MODULE (WITH TOPIC FILTERING & BULK RENAME)
// ============================================================================

const QuestionBanksModule: React.FC<{
  banks: QuestionBank[];
  questions: Question[];
  bookmarks: Map<string, BookmarkRecord>;
  incorrectRecords: Map<string, IncorrectRecord>;
  sessions: StudySession[];
  openedBankId: string | null;
  setOpenedBankId: (id: string | null) => void;
  onUploadClick: () => void;
  onToggleBookmark: (q: Question) => Promise<void>;
  onRefresh: () => Promise<void>;
  addToast: (type: ToastMessage['type'], title: string, desc?: string) => void;
  onStartMode: (mode: 'practice' | 'exam' | 'flashcards', bankId: string, topic?: string) => void;
}> = ({
  banks,
  questions,
  bookmarks,
  incorrectRecords,
  sessions,
  openedBankId,
  setOpenedBankId,
  onUploadClick,
  onToggleBookmark,
  onRefresh,
  addToast,
  onStartMode
}) => {
  const [renamingBank, setRenamingBank] = useState<QuestionBank | null>(null);
  const [newNameInput, setNewNameInput] = useState('');
  const [deleteBankTarget, setDeleteBankTarget] = useState<QuestionBank | null>(null);

  const [searchQuery, setSearchQuery] = useState('');
  const [filterTopic, setFilterTopic] = useState<string>('ALL');
  const [filterCorrect, setFilterCorrect] = useState<string>('ALL');
  const [filterStatus, setFilterStatus] = useState<
    'ALL' | 'BOOKMARKED' | 'INCORRECT' | 'NO_DATA'
  >('ALL');
  const [editingQuestion, setEditingQuestion] = useState<Question | null>(null);
  const [isAddingQuestion, setIsAddingQuestion] = useState(false);
  const [deleteQuestionTarget, setDeleteQuestionTarget] = useState<Question | null>(null);
  const [bulkTopicModalOpen, setBulkTopicModalOpen] = useState(false);
  const [bulkSourceTopic, setBulkSourceTopic] = useState<string>('');
  const [bulkTargetTopic, setBulkTargetTopic] = useState<string>('');

  const activeBank = useMemo(
    () => banks.find((b) => b.id === openedBankId) || null,
    [banks, openedBankId]
  );

  const bankQuestions = useMemo(() => {
    if (!activeBank) return [];
    return questions
      .filter((q) => q.bankId === activeBank.id)
      .sort((a, b) => a.questionNumber - b.questionNumber);
  }, [questions, activeBank]);

  const bankTopics = useMemo(() => {
    const counts = new Map<string, number>();
    bankQuestions.forEach((q) => {
      const t = normalizeTopic(q.topic);
      counts.set(t, (counts.get(t) ?? 0) + 1);
    });
    return Array.from(counts.entries()).map(([name, count]) => ({ name, count }));
  }, [bankQuestions]);

  useEffect(() => {
    setFilterTopic('ALL');
  }, [openedBankId]);

  const filteredQuestions = useMemo(() => {
    return bankQuestions.filter((q) => {
      if (filterTopic !== 'ALL' && normalizeTopic(q.topic) !== filterTopic) {
        return false;
      }

      if (searchQuery.trim() !== '') {
        const s = searchQuery.toLowerCase();
        const matchNum = String(q.questionNumber).includes(s);
        const matchText =
          q.question.toLowerCase().includes(s) ||
          q.topic.toLowerCase().includes(s) ||
          q.options.A.toLowerCase().includes(s) ||
          q.options.B.toLowerCase().includes(s) ||
          q.options.C.toLowerCase().includes(s) ||
          q.options.D.toLowerCase().includes(s);
        if (!matchNum && !matchText) return false;
      }

      if (filterCorrect !== 'ALL') {
        if (filterCorrect === 'INVALID') {
          if (q.correctAnswer !== null) return false;
        } else if (q.correctAnswer !== filterCorrect) {
          return false;
        }
      }

      if (filterStatus === 'BOOKMARKED' && !bookmarks.has(q.id)) return false;
      if (filterStatus === 'INCORRECT') {
        const inc = incorrectRecords.get(q.id);
        if (!inc || inc.resolved) return false;
      }
      if (filterStatus === 'NO_DATA') {
        const hasNoData =
          q.options.A === 'No data' ||
          q.options.B === 'No data' ||
          q.options.C === 'No data' ||
          q.options.D === 'No data';
        if (!hasNoData) return false;
      }

      return true;
    });
  }, [
    bankQuestions,
    filterTopic,
    searchQuery,
    filterCorrect,
    filterStatus,
    bookmarks,
    incorrectRecords
  ]);

  const handleRenameSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!renamingBank || !newNameInput.trim()) return;
    await dbPut(STORES.BANKS, {
      ...renamingBank,
      name: newNameInput.trim(),
      updatedAt: new Date().toISOString()
    });
    setRenamingBank(null);
    await onRefresh();
    soundEngine.playClick();
    addToast('success', 'Bank Renamed', `Renamed to "${newNameInput.trim()}".`);
  };

  const handleConfirmDeleteBank = async () => {
    if (!deleteBankTarget) return;
    const name = deleteBankTarget.name;
    await dbDeleteBankCascade(deleteBankTarget.id);
    if (openedBankId === deleteBankTarget.id) setOpenedBankId(null);
    setDeleteBankTarget(null);
    await onRefresh();
    soundEngine.playClick();
    addToast('info', 'Question Bank Deleted', `"${name}" was removed from storage.`);
  };

  const handleSaveSingleQuestion = async (q: Question) => {
    await dbPut(STORES.QUESTIONS, q);
    if (activeBank) {
      const count = bankQuestions.some((item) => item.id === q.id)
        ? bankQuestions.length
        : bankQuestions.length + 1;
      await dbPut(STORES.BANKS, {
        ...activeBank,
        questionCount: count,
        updatedAt: new Date().toISOString()
      });
    }
    await onRefresh();
    soundEngine.playCorrect();
    addToast('success', 'Question Saved', `Question #${q.questionNumber} updated.`);
  };

  const handleDeleteSingleQuestion = async () => {
    if (!deleteQuestionTarget || !activeBank) return;
    await dbDelete(STORES.QUESTIONS, deleteQuestionTarget.id);
    await dbDelete(STORES.BOOKMARKS, deleteQuestionTarget.id);
    await dbDelete(STORES.INCORRECT, deleteQuestionTarget.id);
    await dbPut(STORES.BANKS, {
      ...activeBank,
      questionCount: Math.max(0, bankQuestions.length - 1),
      updatedAt: new Date().toISOString()
    });
    setDeleteQuestionTarget(null);
    await onRefresh();
    soundEngine.playClick();
    addToast('info', 'Question Deleted');
  };

  const handleBulkRenameTopic = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!activeBank || !bulkSourceTopic || !bulkTargetTopic.trim()) return;
    const normalizedNew = normalizeTopic(bulkTargetTopic);
    const affected = bankQuestions.filter((q) => normalizeTopic(q.topic) === bulkSourceTopic);
    if (affected.length === 0) return;

    const updatedItems = affected.map((q) => ({ ...q, topic: normalizedNew }));
    await dbPutMany(STORES.QUESTIONS, updatedItems);
    setBulkTopicModalOpen(false);
    setFilterTopic('ALL');
    await onRefresh();
    soundEngine.playCorrect();
    addToast(
      'success',
      'Topic Reassigned',
      `Updated ${updatedItems.length} questions from "${bulkSourceTopic}" to "${normalizedNew}".`
    );
  };

  if (activeBank) {
    const nextQNum =
      bankQuestions.length > 0
        ? Math.max(...bankQuestions.map((q) => q.questionNumber)) + 1
        : 1;

    return (
      <div className="space-y-6">
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-5 shadow-xs flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div className="space-y-1">
            <button
              type="button"
              onClick={() => {
                soundEngine.playClick();
                setOpenedBankId(null);
              }}
              className="text-xs font-semibold text-[#285A9F] hover:underline flex items-center gap-1"
            >
              <ArrowLeft className="w-3.5 h-3.5" /> Back to All Question Banks
            </button>
            <h2 className="font-serif-academic text-2xl font-bold text-[#142B4F]">
              {activeBank.name}
            </h2>
            <p className="text-xs text-slate-500">
              {bankQuestions.length} total questions • {bankTopics.length} topics • Source:{' '}
              {activeBank.fileName}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            <button
              type="button"
              onClick={() => {
                soundEngine.playClick();
                setIsAddingQuestion(true);
              }}
              className="px-3.5 py-2 rounded-xl text-xs font-semibold bg-[#142B4F] text-white hover:bg-[#285A9F] flex items-center gap-1.5"
            >
              <Plus className="w-4 h-4 text-[#D6B76C]" /> Add Question
            </button>
            {bankTopics.length > 0 && (
              <button
                type="button"
                onClick={() => {
                  soundEngine.playClick();
                  setBulkSourceTopic(bankTopics[0].name);
                  setBulkTargetTopic(bankTopics[0].name);
                  setBulkTopicModalOpen(true);
                }}
                className="px-3.5 py-2 rounded-xl text-xs font-semibold bg-[#FAF8F1] text-[#142B4F] border border-[#DCE4EE] hover:bg-[#EAF1F8] flex items-center gap-1.5"
              >
                <Tag className="w-3.5 h-3.5 text-[#285A9F]" /> Rename Topic
              </button>
            )}
            <button
              type="button"
              onClick={() => {
                soundEngine.playClick();
                exportBankToExcel(activeBank, bankQuestions);
                addToast(
                  'success',
                  'Exported to Excel',
                  `${activeBank.name}.xlsx downloaded (8 columns).`
                );
              }}
              className="px-3.5 py-2 rounded-xl text-xs font-semibold bg-[#EAF1F8] text-[#142B4F] border border-[#DCE4EE] hover:bg-[#dce7f3] flex items-center gap-1.5"
            >
              <Download className="w-4 h-4 text-[#285A9F]" /> Export .xlsx
            </button>
            <button
              type="button"
              onClick={() =>
                onStartMode(
                  'practice',
                  activeBank.id,
                  filterTopic !== 'ALL' ? filterTopic : undefined
                )
              }
              className="px-3.5 py-2 rounded-xl text-xs font-semibold bg-[#3D956B] text-white hover:bg-[#33805b] flex items-center gap-1.5"
            >
              <Play className="w-3.5 h-3.5" /> Practice{filterTopic !== 'ALL' ? ' Topic' : ''}
            </button>
            <button
              type="button"
              onClick={() =>
                onStartMode('exam', activeBank.id, filterTopic !== 'ALL' ? filterTopic : undefined)
              }
              className="px-3.5 py-2 rounded-xl text-xs font-semibold bg-[#285A9F] text-white hover:bg-[#142B4F] flex items-center gap-1.5"
            >
              <GraduationCap className="w-3.5 h-3.5" /> Exam{filterTopic !== 'ALL' ? ' Topic' : ''}
            </button>
          </div>
        </div>

        {bankTopics.length > 0 && (
          <div className="bg-white border border-[#E5E0D5] rounded-2xl p-4 shadow-xs flex items-center gap-2 flex-wrap">
            <span className="text-xs font-semibold uppercase tracking-wider text-slate-500 mr-1 flex items-center gap-1">
              <Tag className="w-3.5 h-3.5 text-[#285A9F]" /> Topics:
            </span>
            <button
              type="button"
              onClick={() => {
                soundEngine.playClick();
                setFilterTopic('ALL');
              }}
              className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-colors ${
                filterTopic === 'ALL'
                  ? 'bg-[#142B4F] text-white'
                  : 'bg-[#FAF8F1] text-slate-600 border border-[#DCE4EE] hover:bg-[#EAF1F8]'
              }`}
            >
              All ({bankQuestions.length})
            </button>
            {bankTopics.map((t) => (
              <button
                key={t.name}
                type="button"
                onClick={() => {
                  soundEngine.playClick();
                  setFilterTopic(t.name);
                }}
                className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition-colors ${
                  filterTopic === t.name
                    ? 'bg-[#285A9F] text-white'
                    : 'bg-[#EAF1F8]/70 text-[#142B4F] border border-[#DCE4EE] hover:bg-[#EAF1F8]'
                }`}
              >
                {t.name} ({t.count})
              </button>
            ))}
          </div>
        )}

        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-4 shadow-xs grid grid-cols-1 md:grid-cols-5 gap-3">
          <div className="md:col-span-2 relative">
            <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Search by STT, prompt, options, or topic..."
              className="w-full pl-10 pr-4 py-2 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
            />
          </div>

          <div>
            <select
              value={filterTopic}
              onChange={(e) => setFilterTopic(e.target.value)}
              className="w-full px-3 py-2 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
            >
              <option value="ALL">All Topics ({bankTopics.length})</option>
              {bankTopics.map((t) => (
                <option key={t.name} value={t.name}>
                  {t.name} ({t.count})
                </option>
              ))}
            </select>
          </div>

          <div>
            <select
              value={filterCorrect}
              onChange={(e) => setFilterCorrect(e.target.value)}
              className="w-full px-3 py-2 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
            >
              <option value="ALL">All Correct Keys</option>
              <option value="A">Key: A</option>
              <option value="B">Key: B</option>
              <option value="C">Key: C</option>
              <option value="D">Key: D</option>
              <option value="INVALID">Invalid / Missing Key</option>
            </select>
          </div>

          <div>
            <select
              value={filterStatus}
              onChange={(e) => setFilterStatus(e.target.value as typeof filterStatus)}
              className="w-full px-3 py-2 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
            >
              <option value="ALL">All Item Statuses</option>
              <option value="BOOKMARKED">Bookmarked Only</option>
              <option value="INCORRECT">Previously Incorrect</option>
              <option value="NO_DATA">Contains "No data" Option</option>
            </select>
          </div>
        </div>

        <div className="space-y-3">
          <p className="text-xs font-medium text-slate-500 px-1">
            Showing {filteredQuestions.length} of {bankQuestions.length} questions
          </p>

          {filteredQuestions.length === 0 ? (
            <div className="bg-white border border-[#DCE4EE] rounded-2xl p-10 text-center text-slate-500 text-sm">
              No questions match your current search or filter criteria.
            </div>
          ) : (
            filteredQuestions.map((q) => {
              const isBookmarked = bookmarks.has(q.id);
              const incRec = incorrectRecords.get(q.id);
              const isUnresolvedIncorrect = incRec && !incRec.resolved;

              return (
                <div
                  key={q.id}
                  className="bg-white border border-[#DCE4EE] rounded-2xl p-5 shadow-xs space-y-3.5"
                >
                  <div className="flex items-start justify-between gap-3">
                    <div className="flex items-center gap-2.5 flex-wrap">
                      <span className="px-2.5 py-1 rounded-lg text-xs font-bold bg-[#142B4F] text-white">
                        STT #{q.questionNumber}
                      </span>
                      <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-semibold bg-[#EAF1F8] text-[#285A9F] border border-[#DCE4EE]">
                        <Tag className="w-3 h-3" /> {q.topic}
                      </span>
                      {q.correctAnswer ? (
                        <span className="px-2.5 py-1 rounded-lg text-xs font-semibold bg-[#3D956B]/12 text-[#3D956B] border border-[#3D956B]/25">
                          Correct Answer: {q.correctAnswer}
                        </span>
                      ) : (
                        <span className="px-2.5 py-1 rounded-lg text-xs font-semibold bg-[#D85B5B]/12 text-[#D85B5B] border border-[#D85B5B]/25">
                          Invalid / Missing Answer Key
                        </span>
                      )}
                      {isUnresolvedIncorrect && (
                        <span className="px-2.5 py-1 rounded-lg text-xs font-medium bg-amber-50 text-amber-700 border border-amber-200">
                          Missed {incRec.incorrectCount}x
                        </span>
                      )}
                    </div>

                    <div className="flex items-center gap-1.5 shrink-0">
                      <button
                        type="button"
                        onClick={() => onToggleBookmark(q)}
                        className={`p-2 rounded-xl border transition-colors ${
                          isBookmarked
                            ? 'bg-[#D6B76C]/20 border-[#D6B76C] text-[#142B4F]'
                            : 'bg-[#FAF8F1] border-[#DCE4EE] text-slate-400 hover:text-[#142B4F]'
                        }`}
                        title={isBookmarked ? 'Remove Bookmark' : 'Bookmark Question'}
                      >
                        {isBookmarked ? (
                          <BookmarkCheck className="w-4 h-4" />
                        ) : (
                          <Bookmark className="w-4 h-4" />
                        )}
                      </button>

                      <button
                        type="button"
                        onClick={() => {
                          soundEngine.playClick();
                          setEditingQuestion(q);
                        }}
                        className="p-2 rounded-xl border border-[#DCE4EE] bg-[#FAF8F1] hover:bg-[#EAF1F8] text-[#285A9F]"
                        title="Edit Question"
                      >
                        <Edit3 className="w-4 h-4" />
                      </button>

                      <button
                        type="button"
                        onClick={() => {
                          soundEngine.playClick();
                          setDeleteQuestionTarget(q);
                        }}
                        className="p-2 rounded-xl border border-[#DCE4EE] bg-[#FAF8F1] hover:bg-[#D85B5B]/10 text-[#D85B5B]"
                        title="Delete Question"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>

                  <p className="text-[#142B4F] font-medium text-base leading-relaxed whitespace-pre-line">
                    {q.question}
                  </p>

                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 pt-1">
                    {(['A', 'B', 'C', 'D'] as AnswerKey[]).map((key) => {
                      const text = q.options[key];
                      const isCorrect = q.correctAnswer === key;
                      const isNoData = text === 'No data';

                      return (
                        <div
                          key={key}
                          className={`px-3.5 py-2.5 rounded-xl border text-sm flex items-start gap-2.5 ${
                            isCorrect
                              ? 'bg-[#3D956B]/10 border-[#3D956B] text-[#142B4F] font-medium'
                              : isNoData
                              ? 'bg-amber-50/60 border-amber-200 text-amber-800 italic'
                              : 'bg-[#FAF8F1] border-[#DCE4EE] text-slate-700'
                          }`}
                        >
                          <span
                            className={`w-6 h-6 rounded-md text-xs font-bold flex items-center justify-center shrink-0 ${
                              isCorrect
                                ? 'bg-[#3D956B] text-white'
                                : 'bg-white border border-[#DCE4EE] text-[#142B4F]'
                            }`}
                          >
                            {key}
                          </span>
                          <span className="leading-snug">{text}</span>
                        </div>
                      );
                    })}
                  </div>
                </div>
              );
            })
          )}
        </div>

        <QuestionEditorModal
          open={isAddingQuestion || editingQuestion !== null}
          bankId={activeBank.id}
          initialQuestion={editingQuestion}
          nextQuestionNumber={nextQNum}
          existingTopics={bankTopics.map((t) => t.name)}
          onSave={handleSaveSingleQuestion}
          onClose={() => {
            setIsAddingQuestion(false);
            setEditingQuestion(null);
          }}
        />

        {bulkTopicModalOpen && (
          <div className="fixed inset-0 z-50 flex items-center justify-center bg-[#142B4F]/50 backdrop-blur-xs p-4">
            <form
              onSubmit={handleBulkRenameTopic}
              className="bg-white border border-[#DCE4EE] rounded-2xl shadow-xl max-w-md w-full p-6 space-y-4"
            >
              <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
                Bulk Reassign / Rename Topic
              </h3>
              <div>
                <label className="block text-xs font-semibold text-slate-500 mb-1">
                  Select Existing Topic
                </label>
                <select
                  value={bulkSourceTopic}
                  onChange={(e) => {
                    setBulkSourceTopic(e.target.value);
                    setBulkTargetTopic(e.target.value);
                  }}
                  className="w-full px-3.5 py-2.5 border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F]"
                >
                  {bankTopics.map((t) => (
                    <option key={t.name} value={t.name}>
                      {t.name} ({t.count} questions)
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-500 mb-1">
                  New Topic Name
                </label>
                <input
                  type="text"
                  required
                  value={bulkTargetTopic}
                  onChange={(e) => setBulkTargetTopic(e.target.value)}
                  className="w-full px-3.5 py-2.5 border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F]"
                />
              </div>
              <div className="flex justify-end gap-2.5 pt-2">
                <button
                  type="button"
                  onClick={() => setBulkTopicModalOpen(false)}
                  className="px-4 py-2 rounded-xl text-sm font-medium bg-slate-100 text-slate-700"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 rounded-xl text-sm font-semibold bg-[#142B4F] text-white"
                >
                  Apply to All Matching
                </button>
              </div>
            </form>
          </div>
        )}

        {deleteQuestionTarget && (
          <div className="fixed inset-0 z-50 flex items-center justify-center bg-[#142B4F]/50 backdrop-blur-xs p-4">
            <div className="bg-white border border-[#DCE4EE] rounded-2xl shadow-xl max-w-md w-full p-6 space-y-4">
              <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
                Delete Question #{deleteQuestionTarget.questionNumber}?
              </h3>
              <p className="text-sm text-slate-600">
                This will permanently remove this question from "{activeBank.name}".
              </p>
              <div className="flex justify-end gap-2.5 pt-2">
                <button
                  type="button"
                  onClick={() => setDeleteQuestionTarget(null)}
                  className="px-4 py-2 rounded-xl text-sm font-medium bg-slate-100 text-slate-700"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  onClick={handleDeleteSingleQuestion}
                  className="px-4 py-2 rounded-xl text-sm font-semibold bg-[#D85B5B] text-white"
                >
                  Delete Question
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    );
  }

  return (
    <div className="space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
        <div>
          <h2 className="font-serif-academic text-2xl font-bold text-[#142B4F]">
            Question Bank Repository
          </h2>
          <p className="text-sm text-slate-600 mt-0.5">
            Import, organize by Topic, edit, and export your structured 8-column examination archives.
          </p>
        </div>

        <div className="flex items-center gap-2.5">
          <button
            type="button"
            onClick={() => {
              soundEngine.playClick();
              downloadSampleExcelTemplate();
            }}
            className="px-4 py-2.5 rounded-xl text-sm font-medium bg-white border border-[#DCE4EE] text-[#142B4F] hover:bg-[#EAF1F8] flex items-center gap-2"
          >
            <Download className="w-4 h-4 text-[#285A9F]" />
            Sample Template
          </button>
          <button
            type="button"
            onClick={onUploadClick}
            className="px-4 py-2.5 rounded-xl text-sm font-semibold bg-[#142B4F] text-white hover:bg-[#285A9F] flex items-center gap-2 shadow-xs"
          >
            <Upload className="w-4 h-4 text-[#D6B76C]" />
            Import Excel
          </button>
        </div>
      </div>

      {banks.length === 0 ? (
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-12 text-center space-y-4">
          <FileSpreadsheet className="w-12 h-12 text-[#285A9F] mx-auto" />
          <h3 className="font-serif-academic text-xl font-bold text-[#142B4F]">
            No Question Banks Available
          </h3>
          <p className="text-sm text-slate-600 max-w-md mx-auto">
            Click "Import Excel" to upload a spreadsheet with columns A–H (STT, Question, A, B, C, D, Correct Answer, Topic).
          </p>
        </div>
      ) : (
        <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
          {banks.map((bank) => {
            const bQuestions = questions.filter((q) => q.bankId === bank.id);
            const uniqueTopics = Array.from(new Set(bQuestions.map((q) => q.topic)));
            const bSessions = sessions.filter((s) => s.bankId === bank.id);
            const attemptedIds = new Set<string>();
            let correctCount = 0;
            let incorrectCount = 0;

            bSessions.forEach((s) => {
              s.results.forEach((r) => {
                if (r.selectedAnswer !== null) attemptedIds.add(r.questionId);
                if (r.isCorrect === true) correctCount++;
                if (r.isCorrect === false) incorrectCount++;
              });
            });

            const totalGraded = correctCount + incorrectCount;
            const accuracy =
              totalGraded > 0 ? Math.round((correctCount / totalGraded) * 100) : null;

            return (
              <div
                key={bank.id}
                className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs hover:shadow-md transition-all flex flex-col justify-between"
              >
                <div>
                  <div className="flex items-start justify-between gap-3">
                    <div>
                      <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
                        {bank.name}
                      </h3>
                      <p className="text-xs text-slate-500 mt-0.5">
                        File: {bank.fileName} • Imported{' '}
                        {new Date(bank.importedAt).toLocaleDateString()}
                      </p>
                    </div>
                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => {
                          soundEngine.playClick();
                          setRenamingBank(bank);
                          setNewNameInput(bank.name);
                        }}
                        className="p-2 rounded-lg text-slate-400 hover:text-[#285A9F] hover:bg-[#EAF1F8]"
                        title="Rename Question Bank"
                      >
                        <Edit3 className="w-4 h-4" />
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          soundEngine.playClick();
                          exportBankToExcel(bank, bQuestions);
                          addToast('success', 'Exported', `${bank.name}.xlsx saved.`);
                        }}
                        className="p-2 rounded-lg text-slate-400 hover:text-[#285A9F] hover:bg-[#EAF1F8]"
                        title="Export to Excel"
                      >
                        <Download className="w-4 h-4" />
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          soundEngine.playClick();
                          setDeleteBankTarget(bank);
                        }}
                        className="p-2 rounded-lg text-slate-400 hover:text-[#D85B5B] hover:bg-[#D85B5B]/10"
                        title="Delete Question Bank"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>
                  </div>

                  <div className="grid grid-cols-4 gap-2.5 mt-4 p-3.5 rounded-xl bg-[#FAF8F1] border border-[#E5E0D5]">
                    <div>
                      <p className="text-[11px] uppercase tracking-wider text-slate-500">Questions</p>
                      <p className="text-base font-bold text-[#142B4F]">{bQuestions.length}</p>
                    </div>
                    <div>
                      <p className="text-[11px] uppercase tracking-wider text-slate-500">Topics</p>
                      <p className="text-base font-bold text-[#142B4F]">{uniqueTopics.length}</p>
                    </div>
                    <div>
                      <p className="text-[11px] uppercase tracking-wider text-slate-500">Attempted</p>
                      <p className="text-base font-bold text-[#285A9F]">
                        {attemptedIds.size} / {bQuestions.length}
                      </p>
                    </div>
                    <div>
                      <p className="text-[11px] uppercase tracking-wider text-slate-500">Accuracy</p>
                      <p className="text-base font-bold text-[#3D956B]">
                        {accuracy !== null ? `${accuracy}%` : '—'}
                      </p>
                    </div>
                  </div>

                  {uniqueTopics.length > 0 && (
                    <div className="mt-3 flex items-center gap-1.5 flex-wrap">
                      {uniqueTopics.slice(0, 4).map((t) => (
                        <span
                          key={t}
                          className="px-2 py-0.5 rounded-md text-[11px] font-medium bg-[#EAF1F8] text-[#285A9F]"
                        >
                          {t}
                        </span>
                      ))}
                      {uniqueTopics.length > 4 && (
                        <span className="text-[11px] text-slate-500 font-medium">
                          +{uniqueTopics.length - 4} more
                        </span>
                      )}
                    </div>
                  )}
                </div>

                <div className="mt-5 pt-4 border-t border-[#E5E0D5] flex flex-wrap items-center justify-between gap-2">
                  <button
                    type="button"
                    onClick={() => {
                      soundEngine.playClick();
                      setOpenedBankId(bank.id);
                    }}
                    className="px-3.5 py-2 rounded-xl text-xs font-semibold bg-[#FAF8F1] hover:bg-[#EAF1F8] text-[#142B4F] border border-[#DCE4EE] flex items-center gap-1.5"
                  >
                    <Eye className="w-3.5 h-3.5 text-[#285A9F]" /> Open & Edit Questions
                  </button>

                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => onStartMode('practice', bank.id)}
                      className="px-3 py-2 rounded-xl text-xs font-semibold bg-[#142B4F] text-white hover:bg-[#285A9F]"
                    >
                      Practice
                    </button>
                    <button
                      type="button"
                      onClick={() => onStartMode('exam', bank.id)}
                      className="px-3 py-2 rounded-xl text-xs font-semibold bg-[#EAF1F8] text-[#142B4F] hover:bg-[#dce7f3]"
                    >
                      Exam
                    </button>
                    <button
                      type="button"
                      onClick={() => onStartMode('flashcards', bank.id)}
                      className="px-3 py-2 rounded-xl text-xs font-semibold bg-[#D6B76C]/25 text-[#142B4F] hover:bg-[#D6B76C]/40"
                    >
                      Cards
                    </button>
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {renamingBank && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-[#142B4F]/50 backdrop-blur-xs p-4">
          <form
            onSubmit={handleRenameSubmit}
            className="bg-white border border-[#DCE4EE] rounded-2xl shadow-xl max-w-md w-full p-6 space-y-4"
          >
            <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
              Rename Question Bank
            </h3>
            <input
              type="text"
              required
              value={newNameInput}
              onChange={(e) => setNewNameInput(e.target.value)}
              className="w-full px-3.5 py-2.5 border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
            />
            <div className="flex justify-end gap-2.5">
              <button
                type="button"
                onClick={() => setRenamingBank(null)}
                className="px-4 py-2 rounded-xl text-sm font-medium bg-slate-100 text-slate-700"
              >
                Cancel
              </button>
              <button
                type="submit"
                className="px-4 py-2 rounded-xl text-sm font-semibold bg-[#142B4F] text-white"
              >
                Save Name
              </button>
            </div>
          </form>
        </div>
      )}

      {deleteBankTarget && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-[#142B4F]/50 backdrop-blur-xs p-4">
          <div className="bg-white border border-[#DCE4EE] rounded-2xl shadow-xl max-w-md w-full p-6 space-y-4">
            <div className="flex items-center gap-3 text-[#D85B5B]">
              <ShieldAlert className="w-6 h-6" />
              <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
                Delete Question Bank?
              </h3>
            </div>
            <p className="text-sm text-slate-600 leading-relaxed">
              Are you sure you want to permanently delete{' '}
              <strong className="text-[#142B4F]">{deleteBankTarget.name}</strong> and all{' '}
              {deleteBankTarget.questionCount} associated questions? This action cannot be undone.
            </p>
            <div className="flex justify-end gap-2.5 pt-2">
              <button
                type="button"
                onClick={() => setDeleteBankTarget(null)}
                className="px-4 py-2 rounded-xl text-sm font-medium bg-slate-100 text-slate-700"
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={handleConfirmDeleteBank}
                className="px-4 py-2 rounded-xl text-sm font-semibold bg-[#D85B5B] text-white"
              >
                Delete Permanently
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

// ============================================================================
// 12. PRACTICE MODE MODULE (WITH MULTI-TOPIC FILTER & TOPIC BREAKDOWN)
// ============================================================================

const PracticeModule: React.FC<{
  banks: QuestionBank[];
  questions: Question[];
  bookmarks: Map<string, BookmarkRecord>;
  incorrectRecords: Map<string, IncorrectRecord>;
  settings: UserSettings;
  launchConfig: {
    bankId?: string;
    scope?: 'all' | 'bookmarked' | 'incorrect';
    topic?: string;
  } | null;
  onToggleBookmark: (q: Question) => Promise<void>;
  onRecordSession: (session: StudySession) => Promise<void>;
  onNavigate: (section: NavSection) => void;
  onUploadClick: () => void;
}> = ({
  banks,
  questions,
  bookmarks,
  incorrectRecords,
  settings,
  launchConfig,
  onToggleBookmark,
  onRecordSession,
  onNavigate,
  onUploadClick
}) => {
  const [sourceId, setSourceId] = useState<string>(
    launchConfig?.scope === 'incorrect'
      ? '__INCORRECT__'
      : launchConfig?.scope === 'bookmarked'
      ? '__BOOKMARKED__'
      : launchConfig?.bankId || (launchConfig?.topic ? '__ALL_BANKS__' : banks[0]?.id || '')
  );
  const [selectedTopics, setSelectedTopics] = useState<string[]>(
    launchConfig?.topic ? [launchConfig.topic] : []
  );
  const [order, setOrder] = useState<'sequential' | 'random'>(settings.defaultOrder);
  const [startStt, setStartStt] = useState<number>(1);
  const [questionCount, setQuestionCount] = useState<number>(settings.defaultQuestionCount);
  const [configError, setConfigError] = useState<string | null>(null);

  const [phase, setPhase] = useState<'config' | 'active' | 'summary'>('config');
  const [sessionQuestions, setSessionQuestions] = useState<Question[]>([]);
  const [currentIndex, setCurrentIndex] = useState<number>(0);
  const [answersMap, setAnswersMap] = useState<Map<string, AnswerKey>>(new Map());
  const [startedAtMs, setStartedAtMs] = useState<number>(0);
  const [completedSession, setCompletedSession] = useState<StudySession | null>(null);

  useEffect(() => {
    if (launchConfig?.scope === 'incorrect') setSourceId('__INCORRECT__');
    else if (launchConfig?.scope === 'bookmarked') setSourceId('__BOOKMARKED__');
    else if (launchConfig?.bankId) setSourceId(launchConfig.bankId);
    else if (launchConfig?.topic) setSourceId('__ALL_BANKS__');
    else if (!sourceId && banks.length > 0) setSourceId(banks[0].id);

    if (launchConfig?.topic) {
      setSelectedTopics([launchConfig.topic]);
    } else if (launchConfig) {
      setSelectedTopics([]);
    }
  }, [launchConfig, banks]);

  const baseSourcePool = useMemo(() => {
    if (sourceId === '__ALL_BANKS__') {
      return questions;
    }
    if (sourceId === '__BOOKMARKED__') {
      return questions.filter((q) => bookmarks.has(q.id));
    }
    if (sourceId === '__INCORRECT__') {
      return questions.filter((q) => {
        const rec = incorrectRecords.get(q.id);
        return rec && !rec.resolved;
      });
    }
    return questions.filter((q) => q.bankId === sourceId);
  }, [sourceId, questions, bookmarks, incorrectRecords]);

  const availableTopicsInSource = useMemo(() => {
    const map = new Map<string, number>();
    baseSourcePool.forEach((q) => {
      const t = normalizeTopic(q.topic);
      map.set(t, (map.get(t) ?? 0) + 1);
    });
    return Array.from(map.entries()).map(([name, count]) => ({ name, count }));
  }, [baseSourcePool]);

  const availablePool = useMemo(() => {
    if (selectedTopics.length === 0) return baseSourcePool;
    const topicSet = new Set(selectedTopics);
    return baseSourcePool.filter((q) => topicSet.has(normalizeTopic(q.topic)));
  }, [baseSourcePool, selectedTopics]);

  const toggleTopicSelection = (topicName: string) => {
    soundEngine.playClick();
    setSelectedTopics((prev) =>
      prev.includes(topicName) ? prev.filter((t) => t !== topicName) : [...prev, topicName]
    );
  };

  useEffect(() => {
    if (availablePool.length > 0) {
      const sorted = [...availablePool].sort((a, b) => a.questionNumber - b.questionNumber);
      setStartStt(sorted[0].questionNumber);
      setQuestionCount((prev) => Math.min(Math.max(1, prev), availablePool.length));
    }
  }, [sourceId, selectedTopics, availablePool]);

  const handleStartPractice = (customSubset?: Question[]) => {
    setConfigError(null);
    if (customSubset && customSubset.length > 0) {
      setSessionQuestions(customSubset);
      setCurrentIndex(0);
      setAnswersMap(new Map());
      setStartedAtMs(Date.now());
      setPhase('active');
      soundEngine.playClick();
      return;
    }

    const selection = selectSessionQuestions(
      availablePool,
      order,
      questionCount,
      order === 'sequential' ? startStt : undefined
    );

    if (selection.error) {
      setConfigError(selection.error);
      soundEngine.playIncorrect();
      return;
    }

    setSessionQuestions(selection.questions);
    setCurrentIndex(0);
    setAnswersMap(new Map());
    setStartedAtMs(Date.now());
    setPhase('active');
    soundEngine.playClick();
  };

  const handleSelectAnswer = (q: Question, choice: AnswerKey) => {
    if (answersMap.has(q.id)) return;
    setAnswersMap((prev) => {
      const next = new Map(prev);
      next.set(q.id, choice);
      return next;
    });

    if (q.correctAnswer === null) {
      soundEngine.playClick();
    } else if (choice === q.correctAnswer) {
      soundEngine.playCorrect();
    } else {
      soundEngine.playIncorrect();
    }
  };

  const handleFinishSession = async () => {
    const durationSeconds = Math.max(1, Math.round((Date.now() - startedAtMs) / 1000));
    let correctCount = 0;
    let incorrectCount = 0;
    let unansweredCount = 0;
    let scorableQuestions = 0;

    const results: SessionQuestionResult[] = sessionQuestions.map((q) => {
      const selected = answersMap.get(q.id) ?? null;
      if (q.correctAnswer !== null) scorableQuestions++;
      if (selected === null) {
        unansweredCount++;
        return {
          questionId: q.id,
          questionNumber: q.questionNumber,
          topic: q.topic,
          selectedAnswer: null,
          correctAnswer: q.correctAnswer,
          isCorrect: null
        };
      }
      if (q.correctAnswer === null) {
        return {
          questionId: q.id,
          questionNumber: q.questionNumber,
          topic: q.topic,
          selectedAnswer: selected,
          correctAnswer: null,
          isCorrect: null
        };
      }
      const isCorrect = selected === q.correctAnswer;
      if (isCorrect) correctCount++;
      else incorrectCount++;
      return {
        questionId: q.id,
        questionNumber: q.questionNumber,
        topic: q.topic,
        selectedAnswer: selected,
        correctAnswer: q.correctAnswer,
        isCorrect
      };
    });

    const denominator = correctCount + incorrectCount;
    const accuracy = denominator > 0 ? Math.round((correctCount / denominator) * 1000) / 10 : 0;

    const bankObj = banks.find((b) => b.id === sourceId);
    const topicSuffix =
      selectedTopics.length === 1
        ? ` — ${selectedTopics[0]}`
        : selectedTopics.length > 1
        ? ` — ${selectedTopics.length} Topics`
        : '';
    const bankName =
      sourceId === '__ALL_BANKS__'
        ? `All Question Banks${topicSuffix}`
        : sourceId === '__BOOKMARKED__'
        ? `Bookmarked Questions${topicSuffix}`
        : sourceId === '__INCORRECT__'
        ? `Incorrect Questions Review${topicSuffix}`
        : `${bankObj?.name || 'Practice Session'}${topicSuffix}`;

    const sessionRecord: StudySession = {
      id: generateUniqueId('prac'),
      mode: 'practice',
      bankId: bankObj?.id || sessionQuestions[0]?.bankId || 'mixed',
      bankName,
      completedAt: new Date().toISOString(),
      durationSeconds,
      totalQuestions: sessionQuestions.length,
      scorableQuestions,
      answeredCount: answersMap.size,
      correctCount,
      incorrectCount,
      unansweredCount,
      accuracy,
      results
    };

    await onRecordSession(sessionRecord);
    setCompletedSession(sessionRecord);
    setPhase('summary');
    soundEngine.playComplete();
  };

  if (banks.length === 0) {
    return (
      <div className="bg-white border border-[#E5E0D5] rounded-2xl p-12 text-center space-y-4">
        <BookOpen className="w-12 h-12 text-[#285A9F] mx-auto" />
        <h2 className="font-serif-academic text-xl font-bold text-[#142B4F]">
          No Question Banks Uploaded
        </h2>
        <p className="text-sm text-slate-600 max-w-md mx-auto">
          Import an Excel question bank first to begin practicing questions.
        </p>
        <button
          type="button"
          onClick={onUploadClick}
          className="px-5 py-2.5 rounded-xl text-sm font-semibold bg-[#142B4F] text-white"
        >
          Import Excel (.xlsx)
        </button>
      </div>
    );
  }

  if (phase === 'config') {
    const unresolvedCount = Array.from(incorrectRecords.values()).filter((r) => !r.resolved).length;

    return (
      <div className="max-w-2xl mx-auto bg-white border border-[#E5E0D5] rounded-2xl p-6 sm:p-8 shadow-xs space-y-6">
        <div>
          <span className="px-3 py-1 rounded-full text-xs font-semibold bg-[#EAF1F8] text-[#285A9F]">
            Interactive Learning Mode
          </span>
          <h2 className="font-serif-academic text-2xl font-bold text-[#142B4F] mt-2">
            Configure Practice Session
          </h2>
          <p className="text-sm text-slate-600 mt-1">
            Filter by Question Bank and Topic/Chủ đề, then receive immediate academic feedback after each choice.
          </p>
        </div>

        <div className="space-y-4">
          <div>
            <label className="block text-xs font-semibold uppercase tracking-wider text-slate-500 mb-1.5">
              1. Select Question Source
            </label>
            <select
              value={sourceId}
              onChange={(e) => {
                setSourceId(e.target.value);
                setSelectedTopics([]);
              }}
              className="w-full px-3.5 py-2.5 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm font-medium text-[#142B4F] focus:outline-none focus:border-[#285A9F]"
            >
              <optgroup label="Uploaded Question Banks">
                {banks.map((b) => (
                  <option key={b.id} value={b.id}>
                    {b.name} ({b.questionCount} questions)
                  </option>
                ))}
                <option value="__ALL_BANKS__">
                  All Question Banks Combined ({questions.length} questions)
                </option>
              </optgroup>
              <optgroup label="Curated Study Collections">
                <option value="__BOOKMARKED__">
                  Bookmarked Questions ({bookmarks.size} available)
                </option>
                <option value="__INCORRECT__">
                  Previously Incorrect Questions ({unresolvedCount} available)
                </option>
              </optgroup>
            </select>
          </div>

          {availableTopicsInSource.length > 0 && (
            <div>
              <div className="flex items-center justify-between mb-1.5">
                <label className="block text-xs font-semibold uppercase tracking-wider text-slate-500">
                  2. Filter by Topic / Chủ đề (
                  {selectedTopics.length === 0 ? 'All Topics' : `${selectedTopics.length} selected`})
                </label>
                {selectedTopics.length > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      soundEngine.playClick();
                      setSelectedTopics([]);
                    }}
                    className="text-xs font-semibold text-[#285A9F] hover:underline"
                  >
                    Reset to All Topics
                  </button>
                )}
              </div>
              <div className="p-3 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl flex flex-wrap gap-2 max-h-40 overflow-y-auto">
                <button
                  type="button"
                  onClick={() => {
                    soundEngine.playClick();
                    setSelectedTopics([]);
                  }}
                  className={`px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors ${
                    selectedTopics.length === 0
                      ? 'bg-[#142B4F] text-white'
                      : 'bg-white text-slate-600 border border-[#DCE4EE] hover:bg-[#EAF1F8]'
                  }`}
                >
                  All Topics ({baseSourcePool.length})
                </button>
                {availableTopicsInSource.map((t) => {
                  const active = selectedTopics.includes(t.name);
                  return (
                    <button
                      key={t.name}
                      type="button"
                      onClick={() => toggleTopicSelection(t.name)}
                      className={`px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors ${
                        active
                          ? 'bg-[#285A9F] text-white'
                          : 'bg-white text-[#142B4F] border border-[#DCE4EE] hover:bg-[#EAF1F8]'
                      }`}
                    >
                      {t.name} ({t.count})
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          <div>
            <label className="block text-xs font-semibold uppercase tracking-wider text-slate-500 mb-1.5">
              3. Question Order
            </label>
            <div className="grid grid-cols-2 gap-3">
              <button
                type="button"
                onClick={() => setOrder('sequential')}
                className={`py-2.5 px-4 rounded-xl text-sm font-semibold border transition-all ${
                  order === 'sequential'
                    ? 'bg-[#142B4F] text-white border-[#142B4F]'
                    : 'bg-[#FAF8F1] text-[#142B4F] border-[#DCE4EE] hover:bg-[#EAF1F8]'
                }`}
              >
                Sequential (By STT)
              </button>
              <button
                type="button"
                onClick={() => setOrder('random')}
                className={`py-2.5 px-4 rounded-xl text-sm font-semibold border transition-all ${
                  order === 'random'
                    ? 'bg-[#142B4F] text-white border-[#142B4F]'
                    : 'bg-[#FAF8F1] text-[#142B4F] border-[#DCE4EE] hover:bg-[#EAF1F8]'
                }`}
              >
                Random (No Duplicates)
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            {order === 'sequential' && (
              <div>
                <label className="block text-xs font-semibold uppercase tracking-wider text-slate-500 mb-1.5">
                  Starting Question # (STT)
                </label>
                <input
                  type="number"
                  min={1}
                  value={startStt}
                  onChange={(e) => setStartStt(Number(e.target.value))}
                  className="w-full px-3.5 py-2.5 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F]"
                />
              </div>
            )}

            <div className={order === 'random' ? 'sm:col-span-2' : ''}>
              <label className="block text-xs font-semibold uppercase tracking-wider text-slate-500 mb-1.5">
                Number of Questions (Max: {availablePool.length})
              </label>
              <input
                type="number"
                min={1}
                max={Math.max(1, availablePool.length)}
                value={questionCount}
                onChange={(e) => setQuestionCount(Number(e.target.value))}
                className="w-full px-3.5 py-2.5 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F]"
              />
            </div>
          </div>

          {configError && (
            <div className="p-3.5 rounded-xl bg-[#D85B5B]/10 border border-[#D85B5B]/30 text-[#D85B5B] text-xs font-medium flex items-center gap-2">
              <AlertTriangle className="w-4 h-4 shrink-0" />
              <span>{configError}</span>
            </div>
          )}
        </div>

        <button
          type="button"
          onClick={() => handleStartPractice()}
          className="w-full py-3 rounded-xl bg-[#142B4F] hover:bg-[#285A9F] text-white font-semibold text-sm flex items-center justify-center gap-2 shadow-sm transition-colors"
        >
          <Play className="w-4 h-4 text-[#D6B76C]" />
          Begin Practice Session ({Math.min(questionCount, availablePool.length)} Questions)
        </button>
      </div>
    );
  }

  if (phase === 'summary' && completedSession) {
    const incorrectQuestionIds = new Set(
      completedSession.results.filter((r) => r.isCorrect === false).map((r) => r.questionId)
    );
    const incorrectQuestions = sessionQuestions.filter((q) => incorrectQuestionIds.has(q.id));

    const topicBreakdownMap = new Map<
      string,
      { topic: string; correct: number; incorrect: number; total: number }
    >();
    completedSession.results.forEach((r) => {
      const t = r.topic || 'Uncategorized';
      const cur = topicBreakdownMap.get(t) || { topic: t, correct: 0, incorrect: 0, total: 0 };
      cur.total++;
      if (r.isCorrect === true) cur.correct++;
      if (r.isCorrect === false) cur.incorrect++;
      topicBreakdownMap.set(t, cur);
    });
    const topicBreakdown = Array.from(topicBreakdownMap.values());

    return (
      <div className="max-w-3xl mx-auto bg-white border border-[#E5E0D5] rounded-2xl p-6 sm:p-8 shadow-xs space-y-6">
        <div className="text-center space-y-2">
          <div className="w-14 h-14 rounded-2xl bg-[#3D956B]/15 text-[#3D956B] flex items-center justify-center mx-auto">
            <Award className="w-7 h-7" />
          </div>
          <h2 className="font-serif-academic text-2xl font-bold text-[#142B4F]">
            Practice Session Complete
          </h2>
          <p className="text-sm text-slate-500">{completedSession.bankName}</p>
        </div>

        <div className="grid grid-cols-2 sm:grid-cols-5 gap-3">
          <div className="p-3.5 rounded-xl bg-[#FAF8F1] border border-[#E5E0D5] text-center">
            <p className="text-xs text-slate-500">Total</p>
            <p className="text-xl font-bold text-[#142B4F]">{completedSession.totalQuestions}</p>
          </div>
          <div className="p-3.5 rounded-xl bg-[#3D956B]/10 border border-[#3D956B]/25 text-center">
            <p className="text-xs text-[#3D956B]">Correct</p>
            <p className="text-xl font-bold text-[#3D956B]">{completedSession.correctCount}</p>
          </div>
          <div className="p-3.5 rounded-xl bg-[#D85B5B]/10 border border-[#D85B5B]/25 text-center">
            <p className="text-xs text-[#D85B5B]">Incorrect</p>
            <p className="text-xl font-bold text-[#D85B5B]">{completedSession.incorrectCount}</p>
          </div>
          <div className="p-3.5 rounded-xl bg-[#EAF1F8] border border-[#DCE4EE] text-center">
            <p className="text-xs text-[#285A9F]">Unanswered</p>
            <p className="text-xl font-bold text-[#285A9F]">{completedSession.unansweredCount}</p>
          </div>
          <div className="col-span-2 sm:col-span-1 p-3.5 rounded-xl bg-[#142B4F] text-white text-center">
            <p className="text-xs text-[#D6B76C]">Accuracy</p>
            <p className="text-xl font-bold">{completedSession.accuracy}%</p>
          </div>
        </div>

        {topicBreakdown.length > 1 && (
          <div className="bg-[#FAF8F1] border border-[#E5E0D5] rounded-xl p-4 space-y-2.5">
            <h3 className="text-xs font-bold uppercase tracking-wider text-slate-500">
              Performance by Topic
            </h3>
            <div className="space-y-2">
              {topicBreakdown.map((tb) => {
                const scorable = tb.correct + tb.incorrect;
                const acc = scorable > 0 ? Math.round((tb.correct / scorable) * 100) : 0;
                return (
                  <div
                    key={tb.topic}
                    className="bg-white border border-[#DCE4EE] rounded-lg px-3.5 py-2 flex items-center justify-between text-xs"
                  >
                    <span className="font-semibold text-[#142B4F]">{tb.topic}</span>
                    <div className="flex items-center gap-3">
                      <span className="text-[#3D956B] font-semibold">{tb.correct} correct</span>
                      <span className="text-[#D85B5B] font-semibold">{tb.incorrect} missed</span>
                      <span className="px-2 py-0.5 rounded bg-[#EAF1F8] text-[#142B4F] font-bold">
                        {acc}%
                      </span>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        <div className="flex flex-wrap items-center justify-center gap-3 pt-2">
          <button
            type="button"
            onClick={() => handleStartPractice(sessionQuestions)}
            className="px-4 py-2.5 rounded-xl text-sm font-semibold bg-[#142B4F] text-white hover:bg-[#285A9F] flex items-center gap-2"
          >
            <RotateCcw className="w-4 h-4" /> Retry Session
          </button>

          {incorrectQuestions.length > 0 && (
            <button
              type="button"
              onClick={() => handleStartPractice(incorrectQuestions)}
              className="px-4 py-2.5 rounded-xl text-sm font-semibold bg-[#D85B5B] text-white hover:bg-[#c04c4c] flex items-center gap-2"
            >
              <AlertTriangle className="w-4 h-4" /> Review Incorrect ({incorrectQuestions.length})
            </button>
          )}

          <button
            type="button"
            onClick={() => onNavigate('dashboard')}
            className="px-4 py-2.5 rounded-xl text-sm font-semibold bg-[#FAF8F1] text-[#142B4F] border border-[#DCE4EE] hover:bg-[#EAF1F8]"
          >
            Return to Dashboard
          </button>
        </div>
      </div>
    );
  }

  const currentQ = sessionQuestions[currentIndex];
  const selectedChoice = answersMap.get(currentQ.id) ?? null;
  const hasAnswered = selectedChoice !== null;
  const isBookmarked = bookmarks.has(currentQ.id);

  let runningCorrect = 0;
  answersMap.forEach((val, qId) => {
    const qObj = sessionQuestions.find((item) => item.id === qId);
    if (qObj && qObj.correctAnswer !== null && val === qObj.correctAnswer) {
      runningCorrect++;
    }
  });

  const progressPct = Math.round(((currentIndex + 1) / sessionQuestions.length) * 100);

  return (
    <div className="max-w-3xl mx-auto space-y-5">
      <div className="bg-white border border-[#E5E0D5] rounded-2xl p-4 sm:p-5 shadow-xs space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 flex-wrap">
            <span className="px-3 py-1 rounded-lg text-xs font-bold bg-[#142B4F] text-white">
              Question {currentIndex + 1} of {sessionQuestions.length}
            </span>
            <span className="px-2.5 py-1 rounded-lg text-xs font-semibold bg-[#EAF1F8] text-[#285A9F]">
              STT #{currentQ.questionNumber}
            </span>
            <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-semibold bg-[#D6B76C]/25 text-[#142B4F]">
              <Tag className="w-3 h-3" /> {currentQ.topic}
            </span>
          </div>

          <div className="flex items-center gap-3">
            <span className="text-xs font-semibold text-[#3D956B] bg-[#3D956B]/10 px-3 py-1 rounded-lg">
              Score: {runningCorrect} / {answersMap.size}
            </span>
            <button
              type="button"
              onClick={() => onToggleBookmark(currentQ)}
              className={`p-2 rounded-xl border transition-colors ${
                isBookmarked
                  ? 'bg-[#D6B76C]/20 border-[#D6B76C] text-[#142B4F]'
                  : 'bg-[#FAF8F1] border-[#DCE4EE] text-slate-400 hover:text-[#142B4F]'
              }`}
              title="Bookmark Question"
            >
              {isBookmarked ? (
                <BookmarkCheck className="w-4 h-4" />
              ) : (
                <Bookmark className="w-4 h-4" />
              )}
            </button>
            <button
              type="button"
              onClick={handleFinishSession}
              className="px-3 py-1.5 rounded-xl text-xs font-semibold text-slate-600 bg-slate-100 hover:bg-slate-200"
            >
              Finish & Exit
            </button>
          </div>
        </div>

        <div className="w-full h-2 bg-[#EAF1F8] rounded-full overflow-hidden">
          <div
            className="h-full bg-[#285A9F] transition-all duration-300"
            style={{ width: `${progressPct}%` }}
          />
        </div>
      </div>

      <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 sm:p-8 shadow-xs space-y-6">
        <h3 className="text-lg sm:text-xl font-semibold text-[#142B4F] leading-relaxed whitespace-pre-line">
          {currentQ.question}
        </h3>

        <div className="space-y-3">
          {(['A', 'B', 'C', 'D'] as AnswerKey[]).map((key) => {
            const optionText = currentQ.options[key];
            const isSelected = selectedChoice === key;
            const isActualCorrect = currentQ.correctAnswer === key;

            let cardStyle =
              'bg-[#FAF8F1] border-[#DCE4EE] hover:border-[#285A9F] hover:bg-[#EAF1F8]/60 text-[#142B4F]';
            let badgeStyle = 'bg-white border border-[#DCE4EE] text-[#142B4F]';

            if (hasAnswered) {
              if (currentQ.correctAnswer === null) {
                if (isSelected) {
                  cardStyle = 'bg-[#EAF1F8] border-[#285A9F] text-[#142B4F]';
                  badgeStyle = 'bg-[#285A9F] text-white';
                } else {
                  cardStyle = 'bg-[#FAF8F1] border-[#DCE4EE] text-slate-500 opacity-75';
                }
              } else if (isActualCorrect) {
                cardStyle = 'bg-[#3D956B]/12 border-[#3D956B] text-[#142B4F] font-medium';
                badgeStyle = 'bg-[#3D956B] text-white';
              } else if (isSelected && !isActualCorrect) {
                cardStyle = 'bg-[#D85B5B]/12 border-[#D85B5B] text-[#142B4F] font-medium';
                badgeStyle = 'bg-[#D85B5B] text-white';
              } else {
                cardStyle = 'bg-[#FAF8F1] border-[#DCE4EE] text-slate-500 opacity-70';
              }
            }

            return (
              <button
                key={key}
                type="button"
                disabled={hasAnswered}
                onClick={() => handleSelectAnswer(currentQ, key)}
                className={`w-full text-left p-4 rounded-xl border-2 transition-all flex items-start gap-3.5 ${cardStyle} ${
                  hasAnswered ? 'cursor-default' : 'cursor-pointer'
                }`}
              >
                <span
                  className={`w-7 h-7 rounded-lg text-xs font-bold flex items-center justify-center shrink-0 mt-0.5 ${badgeStyle}`}
                >
                  {key}
                </span>
                <span className="flex-1 text-sm sm:text-base leading-snug">{optionText}</span>
                {hasAnswered && currentQ.correctAnswer !== null && isActualCorrect && (
                  <CheckCircle2 className="w-5 h-5 text-[#3D956B] shrink-0 mt-0.5" />
                )}
                {hasAnswered &&
                  currentQ.correctAnswer !== null &&
                  isSelected &&
                  !isActualCorrect && (
                    <XCircle className="w-5 h-5 text-[#D85B5B] shrink-0 mt-0.5" />
                  )}
              </button>
            );
          })}
        </div>

        {hasAnswered && (
          <div
            className={`p-4 rounded-xl border flex items-center justify-between gap-3 ${
              currentQ.correctAnswer === null
                ? 'bg-amber-50 border-amber-200 text-amber-800'
                : selectedChoice === currentQ.correctAnswer
                ? 'bg-[#3D956B]/12 border-[#3D956B]/30 text-[#142B4F]'
                : 'bg-[#D85B5B]/12 border-[#D85B5B]/30 text-[#142B4F]'
            }`}
          >
            <div className="flex items-center gap-3">
              {currentQ.correctAnswer === null ? (
                <>
                  <HelpCircle className="w-5 h-5 text-amber-600 shrink-0" />
                  <div>
                    <p className="text-sm font-bold">Answer Key Unavailable</p>
                    <p className="text-xs">
                      This question has no valid answer key in the source spreadsheet and is excluded from accuracy scoring.
                    </p>
                  </div>
                </>
              ) : selectedChoice === currentQ.correctAnswer ? (
                <>
                  <CheckCircle2 className="w-5 h-5 text-[#3D956B] shrink-0" />
                  <div>
                    <p className="text-sm font-bold text-[#3D956B]">Correct!</p>
                    <p className="text-xs text-slate-600">
                      Option {currentQ.correctAnswer} is the verified answer.
                    </p>
                  </div>
                </>
              ) : (
                <>
                  <XCircle className="w-5 h-5 text-[#D85B5B] shrink-0" />
                  <div>
                    <p className="text-sm font-bold text-[#D85B5B]">Incorrect</p>
                    <p className="text-xs text-slate-700">
                      You selected <strong>{selectedChoice}</strong>. The correct answer is{' '}
                      <strong className="text-[#3D956B]">
                        {currentQ.correctAnswer}: {currentQ.options[currentQ.correctAnswer]}
                      </strong>
                    </p>
                  </div>
                </>
              )}
            </div>
          </div>
        )}
      </div>

      <div className="flex items-center justify-between">
        <button
          type="button"
          disabled={currentIndex === 0}
          onClick={() => {
            soundEngine.playClick();
            setCurrentIndex((i) => Math.max(0, i - 1));
          }}
          className="px-4 py-2.5 rounded-xl text-sm font-semibold bg-white border border-[#DCE4EE] text-[#142B4F] hover:bg-[#EAF1F8] disabled:opacity-40 flex items-center gap-1.5"
        >
          <ChevronLeft className="w-4 h-4" /> Previous
        </button>

        {currentIndex < sessionQuestions.length - 1 ? (
          <button
            type="button"
            onClick={() => {
              soundEngine.playClick();
              setCurrentIndex((i) => Math.min(sessionQuestions.length - 1, i + 1));
            }}
            className="px-5 py-2.5 rounded-xl text-sm font-semibold bg-[#142B4F] hover:bg-[#285A9F] text-white flex items-center gap-1.5"
          >
            Next Question <ChevronRight className="w-4 h-4" />
          </button>
        ) : (
          <button
            type="button"
            onClick={handleFinishSession}
            className="px-5 py-2.5 rounded-xl text-sm font-semibold bg-[#3D956B] hover:bg-[#327c58] text-white flex items-center gap-1.5 shadow-xs"
          >
            Complete Session <Check className="w-4 h-4" />
          </button>
        )}
      </div>
    </div>
  );
};

// ============================================================================
// 13. EXAM SIMULATION MODULE (WITH TOPIC SCOPE & POST-EXAM TOPIC BREAKDOWN)
// ============================================================================

const ExamSimulationModule: React.FC<{
  banks: QuestionBank[];
  questions: Question[];
  bookmarks: Map<string, BookmarkRecord>;
  settings: UserSettings;
  launchConfig: {
    bankId?: string;
    scope?: 'all' | 'bookmarked' | 'incorrect';
    topic?: string;
  } | null;
  onToggleBookmark: (q: Question) => Promise<void>;
  onRecordSession: (session: StudySession) => Promise<void>;
  onNavigate: (section: NavSection) => void;
  onUploadClick: () => void;
}> = ({
  banks,
  questions,
  bookmarks,
  settings,
  launchConfig,
  onToggleBookmark,
  onRecordSession,
  onNavigate,
  onUploadClick
}) => {
  const [bankId, setBankId] = useState<string>(launchConfig?.bankId || banks[0]?.id || '');
  const [selectedTopics, setSelectedTopics] = useState<string[]>(
    launchConfig?.topic ? [launchConfig.topic] : []
  );
  const [order, setOrder] = useState<'sequential' | 'random'>(settings.defaultOrder);
  const [startStt, setStartStt] = useState<number>(1);
  const [questionCount, setQuestionCount] = useState<number>(settings.defaultQuestionCount);
  const [durationMinutes, setDurationMinutes] = useState<number>(
    settings.defaultExamDurationMinutes
  );
  const [timerEnabled, setTimerEnabled] = useState<boolean>(true);
  const [configError, setConfigError] = useState<string | null>(null);

  const [phase, setPhase] = useState<'config' | 'exam' | 'results'>('config');
  const [examQuestions, setExamQuestions] = useState<Question[]>([]);
  const [currentIndex, setCurrentIndex] = useState<number>(0);
  const [selectedAnswers, setSelectedAnswers] = useState<Map<string, AnswerKey>>(new Map());
  const [markedForReview, setMarkedForReview] = useState<Set<string>>(new Set());
  const [secondsRemaining, setSecondsRemaining] = useState<number>(0);
  const [examStartedAt, setExamStartedAt] = useState<number>(0);
  const [showSubmitConfirm, setShowSubmitConfirm] = useState<boolean>(false);
  const [completedExam, setCompletedExam] = useState<StudySession | null>(null);
  const [reviewFilter, setReviewFilter] = useState<'ALL' | 'INCORRECT_OR_UNANSWERED'>('ALL');
  const [reviewTopicFilter, setReviewTopicFilter] = useState<string>('ALL');

  useEffect(() => {
    if (launchConfig?.bankId) setBankId(launchConfig.bankId);
    else if (!bankId && banks.length > 0) setBankId(banks[0].id);

    if (launchConfig?.topic) {
      setSelectedTopics([launchConfig.topic]);
    } else if (launchConfig) {
      setSelectedTopics([]);
    }
  }, [launchConfig, banks]);

  const rawBankQuestions = useMemo(
    () =>
      bankId === '__ALL_BANKS__'
        ? questions
        : questions.filter((q) => q.bankId === bankId),
    [questions, bankId]
  );

  const bankTopics = useMemo(() => {
    const map = new Map<string, number>();
    rawBankQuestions.forEach((q) => {
      const t = normalizeTopic(q.topic);
      map.set(t, (map.get(t) ?? 0) + 1);
    });
    return Array.from(map.entries()).map(([name, count]) => ({ name, count }));
  }, [rawBankQuestions]);

  const bankPool = useMemo(() => {
    if (selectedTopics.length === 0) return rawBankQuestions;
    const set = new Set(selectedTopics);
    return rawBankQuestions.filter((q) => set.has(normalizeTopic(q.topic)));
  }, [rawBankQuestions, selectedTopics]);

  const toggleExamTopic = (topicName: string) => {
    soundEngine.playClick();
    setSelectedTopics((prev) =>
      prev.includes(topicName) ? prev.filter((t) => t !== topicName) : [...prev, topicName]
    );
  };

  useEffect(() => {
    if (bankPool.length > 0) {
      const sorted = [...bankPool].sort((a, b) => a.questionNumber - b.questionNumber);
      setStartStt(sorted[0].questionNumber);
      setQuestionCount((prev) => Math.min(Math.max(1, prev), bankPool.length));
    }
  }, [bankId, selectedTopics, bankPool]);

  const submitExam = useCallback(async () => {
    setShowSubmitConfirm(false);
    const timeTakenSeconds = Math.max(1, Math.round((Date.now() - examStartedAt) / 1000));

    let correctCount = 0;
    let incorrectCount = 0;
    let unansweredCount = 0;
    let scorableQuestions = 0;

    const results: SessionQuestionResult[] = examQuestions.map((q) => {
      const selected = selectedAnswers.get(q.id) ?? null;
      if (q.correctAnswer !== null) scorableQuestions++;
      if (selected === null) {
        unansweredCount++;
        return {
          questionId: q.id,
          questionNumber: q.questionNumber,
          topic: q.topic,
          selectedAnswer: null,
          correctAnswer: q.correctAnswer,
          isCorrect: null
        };
      }
      if (q.correctAnswer === null) {
        return {
          questionId: q.id,
          questionNumber: q.questionNumber,
          topic: q.topic,
          selectedAnswer: selected,
          correctAnswer: null,
          isCorrect: null
        };
      }
      const isCorrect = selected === q.correctAnswer;
      if (isCorrect) correctCount++;
      else incorrectCount++;
      return {
        questionId: q.id,
        questionNumber: q.questionNumber,
        topic: q.topic,
        selectedAnswer: selected,
        correctAnswer: q.correctAnswer,
        isCorrect
      };
    });

    const accuracy =
      scorableQuestions > 0 ? Math.round((correctCount / scorableQuestions) * 1000) / 10 : 0;

    const bankObj = banks.find((b) => b.id === bankId);
    const topicSuffix =
      selectedTopics.length === 1
        ? ` — ${selectedTopics[0]}`
        : selectedTopics.length > 1
        ? ` — ${selectedTopics.length} Topics`
        : '';
    const sessionRecord: StudySession = {
      id: generateUniqueId('exam'),
      mode: 'exam',
      bankId: bankId === '__ALL_BANKS__' ? examQuestions[0]?.bankId || 'mixed' : bankId,
      bankName: `${
        bankId === '__ALL_BANKS__'
          ? 'Combined Question Banks'
          : bankObj?.name || 'Examination Simulation'
      }${topicSuffix}`,
      completedAt: new Date().toISOString(),
      durationSeconds: timeTakenSeconds,
      totalQuestions: examQuestions.length,
      scorableQuestions,
      answeredCount: selectedAnswers.size,
      correctCount,
      incorrectCount,
      unansweredCount,
      accuracy,
      results
    };

    await onRecordSession(sessionRecord);
    setCompletedExam(sessionRecord);
    setReviewTopicFilter('ALL');
    setPhase('results');
    soundEngine.playSubmit();
  }, [
    examStartedAt,
    examQuestions,
    selectedAnswers,
    banks,
    bankId,
    selectedTopics,
    onRecordSession
  ]);

  useEffect(() => {
    if (phase !== 'exam' || !timerEnabled) return;
    const interval = setInterval(() => {
      setSecondsRemaining((prev) => {
        if (prev <= 1) {
          clearInterval(interval);
          submitExam();
          return 0;
        }
        return prev - 1;
      });
    }, 1000);
    return () => clearInterval(interval);
  }, [phase, timerEnabled, submitExam]);

  const startExam = (customSet?: Question[]) => {
    setConfigError(null);
    if (customSet && customSet.length > 0) {
      setExamQuestions(customSet);
      setCurrentIndex(0);
      setSelectedAnswers(new Map());
      setMarkedForReview(new Set());
      setSecondsRemaining(durationMinutes * 60);
      setExamStartedAt(Date.now());
      setPhase('exam');
      soundEngine.playClick();
      return;
    }

    const selection = selectSessionQuestions(
      bankPool,
      order,
      questionCount,
      order === 'sequential' ? startStt : undefined
    );

    if (selection.error) {
      setConfigError(selection.error);
      soundEngine.playIncorrect();
      return;
    }

    setExamQuestions(selection.questions);
    setCurrentIndex(0);
    setSelectedAnswers(new Map());
    setMarkedForReview(new Set());
    setSecondsRemaining(Math.max(1, durationMinutes) * 60);
    setExamStartedAt(Date.now());
    setPhase('exam');
    soundEngine.playClick();
  };

  if (banks.length === 0) {
    return (
      <div className="bg-white border border-[#E5E0D5] rounded-2xl p-12 text-center space-y-4">
        <GraduationCap className="w-12 h-12 text-[#285A9F] mx-auto" />
        <h2 className="font-serif-academic text-xl font-bold text-[#142B4F]">
          No Question Banks Uploaded
        </h2>
        <p className="text-sm text-slate-600 max-w-md mx-auto">
          Upload an Excel question bank to simulate timed university examinations.
        </p>
        <button
          type="button"
          onClick={onUploadClick}
          className="px-5 py-2.5 rounded-xl text-sm font-semibold bg-[#142B4F] text-white"
        >
          Import Excel (.xlsx)
        </button>
      </div>
    );
  }

  if (phase === 'config') {
    return (
      <div className="max-w-2xl mx-auto bg-white border border-[#E5E0D5] rounded-2xl p-6 sm:p-8 shadow-xs space-y-6">
        <div>
          <span className="px-3 py-1 rounded-full text-xs font-semibold bg-[#D6B76C]/25 text-[#142B4F]">
            Formal Assessment Environment
          </span>
          <h2 className="font-serif-academic text-2xl font-bold text-[#142B4F] mt-2">
            Exam Simulation Setup
          </h2>
          <p className="text-sm text-slate-600 mt-1">
            Answers remain hidden throughout the examination. Full grading and Topic breakdown appear upon submission.
          </p>
        </div>

        <div className="space-y-4">
          <div>
            <label className="block text-xs font-semibold uppercase tracking-wider text-slate-500 mb-1.5">
              Question Bank
            </label>
            <select
              value={bankId}
              onChange={(e) => {
                setBankId(e.target.value);
                setSelectedTopics([]);
              }}
              className="w-full px-3.5 py-2.5 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm font-medium text-[#142B4F]"
            >
              {banks.map((b) => (
                <option key={b.id} value={b.id}>
                  {b.name} ({b.questionCount} questions)
                </option>
              ))}
              <option value="__ALL_BANKS__">
                All Question Banks Combined ({questions.length} questions)
              </option>
            </select>
          </div>

          {bankTopics.length > 0 && (
            <div>
              <div className="flex items-center justify-between mb-1.5">
                <label className="block text-xs font-semibold uppercase tracking-wider text-slate-500">
                  Topic Scope (
                  {selectedTopics.length === 0 ? 'All Topics' : `${selectedTopics.length} selected`})
                </label>
                {selectedTopics.length > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      soundEngine.playClick();
                      setSelectedTopics([]);
                    }}
                    className="text-xs font-semibold text-[#285A9F] hover:underline"
                  >
                    Include All Topics
                  </button>
                )}
              </div>
              <div className="p-3 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl flex flex-wrap gap-2 max-h-40 overflow-y-auto">
                <button
                  type="button"
                  onClick={() => {
                    soundEngine.playClick();
                    setSelectedTopics([]);
                  }}
                  className={`px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors ${
                    selectedTopics.length === 0
                      ? 'bg-[#142B4F] text-white'
                      : 'bg-white text-slate-600 border border-[#DCE4EE] hover:bg-[#EAF1F8]'
                  }`}
                >
                  All Topics ({rawBankQuestions.length})
                </button>
                {bankTopics.map((t) => {
                  const active = selectedTopics.includes(t.name);
                  return (
                    <button
                      key={t.name}
                      type="button"
                      onClick={() => toggleExamTopic(t.name)}
                      className={`px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors ${
                        active
                          ? 'bg-[#285A9F] text-white'
                          : 'bg-white text-[#142B4F] border border-[#DCE4EE] hover:bg-[#EAF1F8]'
                      }`}
                    >
                      {t.name} ({t.count})
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          <div className="grid grid-cols-2 gap-3">
            <button
              type="button"
              onClick={() => setOrder('sequential')}
              className={`py-2.5 px-4 rounded-xl text-sm font-semibold border ${
                order === 'sequential'
                  ? 'bg-[#142B4F] text-white border-[#142B4F]'
                  : 'bg-[#FAF8F1] text-[#142B4F] border-[#DCE4EE]'
              }`}
            >
              Sequential Order
            </button>
            <button
              type="button"
              onClick={() => setOrder('random')}
              className={`py-2.5 px-4 rounded-xl text-sm font-semibold border ${
                order === 'random'
                  ? 'bg-[#142B4F] text-white border-[#142B4F]'
                  : 'bg-[#FAF8F1] text-[#142B4F] border-[#DCE4EE]'
              }`}
            >
              Randomized Order
            </button>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            {order === 'sequential' && (
              <div>
                <label className="block text-xs font-semibold uppercase tracking-wider text-slate-500 mb-1.5">
                  Starting Question # (STT)
                </label>
                <input
                  type="number"
                  min={1}
                  value={startStt}
                  onChange={(e) => setStartStt(Number(e.target.value))}
                  className="w-full px-3.5 py-2.5 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F]"
                />
              </div>
            )}

            <div className={order === 'random' ? 'sm:col-span-2' : ''}>
              <label className="block text-xs font-semibold uppercase tracking-wider text-slate-500 mb-1.5">
                Number of Questions (Max: {bankPool.length})
              </label>
              <input
                type="number"
                min={1}
                max={Math.max(1, bankPool.length)}
                value={questionCount}
                onChange={(e) => setQuestionCount(Number(e.target.value))}
                className="w-full px-3.5 py-2.5 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F]"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 pt-1">
            <div>
              <label className="block text-xs font-semibold uppercase tracking-wider text-slate-500 mb-1.5">
                Timer Mode
              </label>
              <button
                type="button"
                onClick={() => setTimerEnabled((v) => !v)}
                className={`w-full py-2.5 px-4 rounded-xl text-sm font-semibold border flex items-center justify-center gap-2 ${
                  timerEnabled
                    ? 'bg-[#EAF1F8] border-[#285A9F] text-[#142B4F]'
                    : 'bg-[#FAF8F1] border-[#DCE4EE] text-slate-500'
                }`}
              >
                <Clock className="w-4 h-4 text-[#285A9F]" />
                {timerEnabled ? 'Countdown Timer: ON' : 'Countdown Timer: OFF'}
              </button>
            </div>

            {timerEnabled && (
              <div>
                <label className="block text-xs font-semibold uppercase tracking-wider text-slate-500 mb-1.5">
                  Exam Duration (Minutes)
                </label>
                <input
                  type="number"
                  min={1}
                  max={300}
                  value={durationMinutes}
                  onChange={(e) => setDurationMinutes(Number(e.target.value))}
                  className="w-full px-3.5 py-2.5 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F]"
                />
              </div>
            )}
          </div>

          {configError && (
            <div className="p-3.5 rounded-xl bg-[#D85B5B]/10 border border-[#D85B5B]/30 text-[#D85B5B] text-xs font-medium flex items-center gap-2">
              <AlertTriangle className="w-4 h-4 shrink-0" />
              <span>{configError}</span>
            </div>
          )}
        </div>

        <button
          type="button"
          onClick={() => startExam()}
          className="w-full py-3 rounded-xl bg-[#142B4F] hover:bg-[#285A9F] text-white font-semibold text-sm flex items-center justify-center gap-2 shadow-sm"
        >
          <GraduationCap className="w-4 h-4 text-[#D6B76C]" />
          Start Examination
        </button>
      </div>
    );
  }

  if (phase === 'results' && completedExam) {
    const missedQuestions = examQuestions.filter((q) => {
      const r = completedExam.results.find((item) => item.questionId === q.id);
      return r && r.isCorrect === false;
    });

    const displayedResults = completedExam.results.filter((r) => {
      if (reviewTopicFilter !== 'ALL' && (r.topic || 'Uncategorized') !== reviewTopicFilter) {
        return false;
      }
      if (reviewFilter === 'INCORRECT_OR_UNANSWERED') {
        return r.isCorrect === false || r.selectedAnswer === null;
      }
      return true;
    });

    const examTopicMap = new Map<
      string,
      { topic: string; correct: number; incorrect: number; total: number }
    >();
    completedExam.results.forEach((r) => {
      const t = r.topic || 'Uncategorized';
      const cur = examTopicMap.get(t) || { topic: t, correct: 0, incorrect: 0, total: 0 };
      cur.total++;
      if (r.isCorrect === true) cur.correct++;
      if (r.isCorrect === false) cur.incorrect++;
      examTopicMap.set(t, cur);
    });
    const examTopicBreakdown = Array.from(examTopicMap.values());

    return (
      <div className="space-y-6">
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 sm:p-8 shadow-xs space-y-6">
          <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 border-b border-[#E5E0D5] pb-5">
            <div>
              <span className="px-3 py-1 rounded-full text-xs font-semibold bg-[#142B4F] text-[#D6B76C]">
                Official Examination Transcript
              </span>
              <h2 className="font-serif-academic text-2xl font-bold text-[#142B4F] mt-2">
                {completedExam.bankName}
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Time Taken: {formatDuration(completedExam.durationSeconds)} • Completed{' '}
                {new Date(completedExam.completedAt).toLocaleString()}
              </p>
            </div>

            <div className="flex flex-wrap gap-2.5">
              {missedQuestions.length > 0 && (
                <button
                  type="button"
                  onClick={() => startExam(missedQuestions)}
                  className="px-4 py-2 rounded-xl text-xs font-semibold bg-[#D85B5B] text-white hover:bg-[#c24b4b]"
                >
                  Re-examine Missed ({missedQuestions.length})
                </button>
              )}
              <button
                type="button"
                onClick={() => startExam(examQuestions)}
                className="px-4 py-2 rounded-xl text-xs font-semibold bg-[#142B4F] text-white hover:bg-[#285A9F]"
              >
                Retry Exam
              </button>
              <button
                type="button"
                onClick={() => onNavigate('dashboard')}
                className="px-4 py-2 rounded-xl text-xs font-semibold bg-[#FAF8F1] border border-[#DCE4EE] text-[#142B4F]"
              >
                Dashboard
              </button>
            </div>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-5 gap-3.5">
            <div className="p-4 rounded-xl bg-[#142B4F] text-white">
              <p className="text-xs text-[#D6B76C]">Final Score / Accuracy</p>
              <p className="text-2xl font-bold mt-1">{completedExam.accuracy}%</p>
            </div>
            <div className="p-4 rounded-xl bg-[#3D956B]/10 border border-[#3D956B]/25">
              <p className="text-xs text-[#3D956B] font-semibold">Correct Answers</p>
              <p className="text-2xl font-bold text-[#3D956B] mt-1">
                {completedExam.correctCount}
              </p>
            </div>
            <div className="p-4 rounded-xl bg-[#D85B5B]/10 border border-[#D85B5B]/25">
              <p className="text-xs text-[#D85B5B] font-semibold">Incorrect Answers</p>
              <p className="text-2xl font-bold text-[#D85B5B] mt-1">
                {completedExam.incorrectCount}
              </p>
            </div>
            <div className="p-4 rounded-xl bg-[#FAF8F1] border border-[#E5E0D5]">
              <p className="text-xs text-slate-500 font-semibold">Unanswered</p>
              <p className="text-2xl font-bold text-[#142B4F] mt-1">
                {completedExam.unansweredCount}
              </p>
            </div>
            <div className="col-span-2 sm:col-span-1 p-4 rounded-xl bg-[#EAF1F8] border border-[#DCE4EE]">
              <p className="text-xs text-[#285A9F] font-semibold">Total Items</p>
              <p className="text-2xl font-bold text-[#142B4F] mt-1">
                {completedExam.totalQuestions}
              </p>
            </div>
          </div>

          {examTopicBreakdown.length > 0 && (
            <div className="pt-2 space-y-2.5">
              <h3 className="text-xs font-bold uppercase tracking-wider text-slate-500">
                Performance Breakdown by Topic
              </h3>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                {examTopicBreakdown.map((tb) => {
                  const scorable = tb.correct + tb.incorrect;
                  const acc = scorable > 0 ? Math.round((tb.correct / scorable) * 100) : 0;
                  return (
                    <div
                      key={tb.topic}
                      className="p-3.5 rounded-xl bg-[#FAF8F1] border border-[#E5E0D5] flex items-center justify-between gap-2"
                    >
                      <div className="min-w-0">
                        <p className="text-xs font-bold text-[#142B4F] truncate" title={tb.topic}>
                          {tb.topic}
                        </p>
                        <p className="text-[11px] text-slate-500 mt-0.5">
                          {tb.correct} / {tb.total} items correct
                        </p>
                      </div>
                      <span
                        className={`px-2.5 py-1 rounded-lg text-xs font-bold shrink-0 ${
                          acc >= 75
                            ? 'bg-[#3D956B]/15 text-[#3D956B]'
                            : acc >= 50
                            ? 'bg-amber-100 text-amber-800'
                            : 'bg-[#D85B5B]/15 text-[#D85B5B]'
                        }`}
                      >
                        {acc}%
                      </span>
                    </div>
                  );
                })}
              </div>
            </div>
          )}
        </div>

        <div className="space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <h3 className="font-serif-academic text-xl font-bold text-[#142B4F]">
              Detailed Answer Review
            </h3>
            <div className="flex flex-wrap items-center gap-2">
              {examTopicBreakdown.length > 1 && (
                <select
                  value={reviewTopicFilter}
                  onChange={(e) => setReviewTopicFilter(e.target.value)}
                  className="px-3 py-1.5 rounded-xl text-xs font-semibold bg-white border border-[#DCE4EE] text-[#142B4F]"
                >
                  <option value="ALL">All Topics</option>
                  {examTopicBreakdown.map((tb) => (
                    <option key={tb.topic} value={tb.topic}>
                      {tb.topic} ({tb.total})
                    </option>
                  ))}
                </select>
              )}
              <button
                type="button"
                onClick={() => setReviewFilter('ALL')}
                className={`px-3 py-1.5 rounded-xl text-xs font-semibold ${
                  reviewFilter === 'ALL'
                    ? 'bg-[#142B4F] text-white'
                    : 'bg-white border border-[#DCE4EE] text-slate-600'
                }`}
              >
                All Questions ({completedExam.results.length})
              </button>
              <button
                type="button"
                onClick={() => setReviewFilter('INCORRECT_OR_UNANSWERED')}
                className={`px-3 py-1.5 rounded-xl text-xs font-semibold ${
                  reviewFilter === 'INCORRECT_OR_UNANSWERED'
                    ? 'bg-[#D85B5B] text-white'
                    : 'bg-white border border-[#DCE4EE] text-slate-600'
                }`}
              >
                Incorrect & Unanswered
              </button>
            </div>
          </div>

          {displayedResults.map((res) => {
            const q = examQuestions.find((item) => item.id === res.questionId);
            if (!q) return null;
            const isBookmarked = bookmarks.has(q.id);

            return (
              <div
                key={q.id}
                className="bg-white border border-[#DCE4EE] rounded-2xl p-5 shadow-xs space-y-4"
              >
                <div className="flex items-center justify-between gap-3 flex-wrap">
                  <div className="flex items-center gap-2.5 flex-wrap">
                    <span className="px-2.5 py-1 rounded-lg text-xs font-bold bg-[#142B4F] text-white">
                      STT #{q.questionNumber}
                    </span>
                    <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-semibold bg-[#EAF1F8] text-[#285A9F]">
                      <Tag className="w-3 h-3" /> {q.topic}
                    </span>
                    {res.selectedAnswer === null ? (
                      <span className="px-2.5 py-1 rounded-lg text-xs font-semibold bg-slate-100 text-slate-600">
                        Unanswered
                      </span>
                    ) : res.correctAnswer === null ? (
                      <span className="px-2.5 py-1 rounded-lg text-xs font-semibold bg-amber-50 text-amber-700">
                        Unscored (Invalid Key)
                      </span>
                    ) : res.isCorrect ? (
                      <span className="px-2.5 py-1 rounded-lg text-xs font-semibold bg-[#3D956B]/15 text-[#3D956B]">
                        Correct
                      </span>
                    ) : (
                      <span className="px-2.5 py-1 rounded-lg text-xs font-semibold bg-[#D85B5B]/15 text-[#D85B5B]">
                        Incorrect (Selected {res.selectedAnswer})
                      </span>
                    )}
                  </div>

                  <button
                    type="button"
                    onClick={() => onToggleBookmark(q)}
                    className={`p-1.5 rounded-lg border ${
                      isBookmarked
                        ? 'bg-[#D6B76C]/20 border-[#D6B76C] text-[#142B4F]'
                        : 'border-[#DCE4EE] text-slate-400'
                    }`}
                  >
                    {isBookmarked ? (
                      <BookmarkCheck className="w-4 h-4" />
                    ) : (
                      <Bookmark className="w-4 h-4" />
                    )}
                  </button>
                </div>

                <p className="text-[#142B4F] font-medium leading-relaxed whitespace-pre-line">
                  {q.question}
                </p>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                  {(['A', 'B', 'C', 'D'] as AnswerKey[]).map((key) => {
                    const isUserChoice = res.selectedAnswer === key;
                    const isKeyCorrect = q.correctAnswer === key;

                    let style = 'bg-[#FAF8F1] border-[#DCE4EE] text-slate-700';
                    if (isKeyCorrect) {
                      style = 'bg-[#3D956B]/12 border-[#3D956B] text-[#142B4F] font-semibold';
                    } else if (isUserChoice && !isKeyCorrect) {
                      style = 'bg-[#D85B5B]/12 border-[#D85B5B] text-[#142B4F] font-semibold';
                    }

                    return (
                      <div
                        key={key}
                        className={`px-3.5 py-2.5 rounded-xl border text-sm flex items-start gap-2.5 ${style}`}
                      >
                        <span className="font-bold text-xs px-2 py-0.5 rounded bg-white border border-[#DCE4EE]">
                          {key}
                        </span>
                        <span className="flex-1">{q.options[key]}</span>
                      </div>
                    );
                  })}
                </div>
              </div>
            );
          })}
        </div>
      </div>
    );
  }

  const currentQ = examQuestions[currentIndex];
  const userChoice = selectedAnswers.get(currentQ.id) ?? null;
  const isFlagged = markedForReview.has(currentQ.id);

  const toggleFlagReview = () => {
    soundEngine.playClick();
    setMarkedForReview((prev) => {
      const next = new Set(prev);
      if (next.has(currentQ.id)) next.delete(currentQ.id);
      else next.add(currentQ.id);
      return next;
    });
  };

  const selectExamOption = (choice: AnswerKey) => {
    soundEngine.playClick();
    setSelectedAnswers((prev) => {
      const next = new Map(prev);
      next.set(currentQ.id, choice);
      return next;
    });
  };

  return (
    <div className="grid grid-cols-1 lg:grid-cols-4 gap-6">
      <div className="lg:col-span-3 space-y-5">
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-4 sm:p-5 shadow-xs flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 flex-wrap">
            <span className="px-3 py-1 rounded-lg text-xs font-bold bg-[#142B4F] text-white">
              Item {currentIndex + 1} / {examQuestions.length}
            </span>
            <span className="text-xs font-medium text-slate-500">
              STT #{currentQ.questionNumber}
            </span>
            <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-semibold bg-[#EAF1F8] text-[#285A9F]">
              <Tag className="w-3 h-3" /> {currentQ.topic}
            </span>
          </div>

          <div className="flex items-center gap-2.5">
            {timerEnabled && (
              <div
                className={`px-3.5 py-1.5 rounded-xl text-xs font-bold flex items-center gap-1.5 ${
                  secondsRemaining <= 60
                    ? 'bg-[#D85B5B]/15 text-[#D85B5B] border border-[#D85B5B]/30'
                    : 'bg-[#EAF1F8] text-[#142B4F]'
                }`}
              >
                <Clock className="w-3.5 h-3.5" />
                {formatDuration(secondsRemaining)}
              </div>
            )}

            <button
              type="button"
              onClick={toggleFlagReview}
              className={`px-3 py-1.5 rounded-xl text-xs font-semibold border flex items-center gap-1.5 transition-colors ${
                isFlagged
                  ? 'bg-[#D6B76C]/25 border-[#D6B76C] text-[#142B4F]'
                  : 'bg-[#FAF8F1] border-[#DCE4EE] text-slate-600 hover:bg-[#EAF1F8]'
              }`}
            >
              <Flag className="w-3.5 h-3.5" />
              {isFlagged ? 'Marked for Review' : 'Mark for Review'}
            </button>
          </div>
        </div>

        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 sm:p-8 shadow-xs space-y-6">
          <h3 className="text-lg sm:text-xl font-semibold text-[#142B4F] leading-relaxed whitespace-pre-line">
            {currentQ.question}
          </h3>

          <div className="space-y-3">
            {(['A', 'B', 'C', 'D'] as AnswerKey[]).map((key) => {
              const isSelected = userChoice === key;
              return (
                <button
                  key={key}
                  type="button"
                  onClick={() => selectExamOption(key)}
                  className={`w-full text-left p-4 rounded-xl border-2 transition-all flex items-start gap-3.5 ${
                    isSelected
                      ? 'bg-[#EAF1F8] border-[#285A9F] text-[#142B4F] font-medium'
                      : 'bg-[#FAF8F1] border-[#DCE4EE] hover:border-[#285A9F]/50 text-[#142B4F]'
                  }`}
                >
                  <span
                    className={`w-7 h-7 rounded-lg text-xs font-bold flex items-center justify-center shrink-0 mt-0.5 ${
                      isSelected
                        ? 'bg-[#285A9F] text-white'
                        : 'bg-white border border-[#DCE4EE] text-[#142B4F]'
                    }`}
                  >
                    {key}
                  </span>
                  <span className="flex-1 text-sm sm:text-base leading-snug">
                    {currentQ.options[key]}
                  </span>
                </button>
              );
            })}
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3">
          <button
            type="button"
            disabled={currentIndex === 0}
            onClick={() => {
              soundEngine.playClick();
              setCurrentIndex((i) => Math.max(0, i - 1));
            }}
            className="px-4 py-2.5 rounded-xl text-sm font-semibold bg-white border border-[#DCE4EE] text-[#142B4F] disabled:opacity-40 flex items-center gap-1.5"
          >
            <ChevronLeft className="w-4 h-4" /> Previous
          </button>

          {userChoice !== null && (
            <button
              type="button"
              onClick={() => {
                soundEngine.playClick();
                setSelectedAnswers((prev) => {
                  const next = new Map(prev);
                  next.delete(currentQ.id);
                  return next;
                });
              }}
              className="text-xs font-medium text-slate-500 hover:text-[#D85B5B]"
            >
              Clear Selection
            </button>
          )}

          {currentIndex < examQuestions.length - 1 ? (
            <button
              type="button"
              onClick={() => {
                soundEngine.playClick();
                setCurrentIndex((i) => Math.min(examQuestions.length - 1, i + 1));
              }}
              className="px-5 py-2.5 rounded-xl text-sm font-semibold bg-[#142B4F] text-white hover:bg-[#285A9F] flex items-center gap-1.5"
            >
              Next <ChevronRight className="w-4 h-4" />
            </button>
          ) : (
            <button
              type="button"
              onClick={() => setShowSubmitConfirm(true)}
              className="px-5 py-2.5 rounded-xl text-sm font-semibold bg-[#3D956B] text-white hover:bg-[#327c58]"
            >
              Submit Examination
            </button>
          )}
        </div>
      </div>

      <div className="bg-white border border-[#E5E0D5] rounded-2xl p-5 shadow-xs flex flex-col justify-between space-y-5 h-fit">
        <div className="space-y-4">
          <div>
            <h4 className="font-serif-academic font-bold text-[#142B4F]">Question Navigator</h4>
            <p className="text-xs text-slate-500 mt-0.5">
              {selectedAnswers.size} of {examQuestions.length} answered
            </p>
          </div>

          <div className="grid grid-cols-5 gap-2 max-h-80 overflow-y-auto pr-1">
            {examQuestions.map((q, idx) => {
              const answered = selectedAnswers.has(q.id);
              const flagged = markedForReview.has(q.id);
              const isCurrent = idx === currentIndex;

              let btnStyle = 'bg-[#FAF8F1] border-[#DCE4EE] text-slate-600';
              if (answered) btnStyle = 'bg-[#285A9F] border-[#285A9F] text-white';
              if (isCurrent) btnStyle += ' ring-2 ring-[#D6B76C] ring-offset-1';

              return (
                <button
                  key={q.id}
                  type="button"
                  onClick={() => {
                    soundEngine.playClick();
                    setCurrentIndex(idx);
                  }}
                  className={`relative h-9 rounded-lg border text-xs font-bold flex items-center justify-center transition-all ${btnStyle}`}
                >
                  {idx + 1}
                  {flagged && (
                    <span className="w-2 h-2 rounded-full bg-[#D6B76C] absolute -top-0.5 -right-0.5" />
                  )}
                </button>
              );
            })}
          </div>

          <div className="text-[11px] text-slate-500 space-y-1 pt-2 border-t border-[#E5E0D5]">
            <div className="flex items-center gap-2">
              <span className="w-3 h-3 rounded bg-[#285A9F]" /> Answered
            </div>
            <div className="flex items-center gap-2">
              <span className="w-3 h-3 rounded bg-[#FAF8F1] border border-[#DCE4EE]" /> Unanswered
            </div>
            <div className="flex items-center gap-2">
              <span className="w-3 h-3 rounded-full bg-[#D6B76C]" /> Marked for Review
            </div>
          </div>
        </div>

        <button
          type="button"
          onClick={() => setShowSubmitConfirm(true)}
          className="w-full py-2.5 rounded-xl text-sm font-semibold bg-[#142B4F] hover:bg-[#285A9F] text-white shadow-xs"
        >
          Submit Exam
        </button>
      </div>

      {showSubmitConfirm && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-[#142B4F]/55 backdrop-blur-xs p-4">
          <div className="bg-white border border-[#DCE4EE] rounded-2xl shadow-xl max-w-md w-full p-6 space-y-5">
            <h3 className="font-serif-academic text-xl font-bold text-[#142B4F]">
              Confirm Exam Submission
            </h3>
            <div className="bg-[#FAF8F1] border border-[#E5E0D5] rounded-xl p-4 space-y-2.5 text-sm">
              <div className="flex justify-between">
                <span className="text-slate-600">Total Questions:</span>
                <span className="font-bold text-[#142B4F]">{examQuestions.length}</span>
              </div>
              <div className="flex justify-between">
                <span className="text-slate-600">Answered Questions:</span>
                <span className="font-bold text-[#3D956B]">{selectedAnswers.size}</span>
              </div>
              <div className="flex justify-between">
                <span className="text-slate-600">Unanswered Questions:</span>
                <span className="font-bold text-[#D85B5B]">
                  {examQuestions.length - selectedAnswers.size}
                </span>
              </div>
              <div className="flex justify-between">
                <span className="text-slate-600">Marked for Review:</span>
                <span className="font-bold text-[#285A9F]">{markedForReview.size}</span>
              </div>
            </div>

            <div className="flex justify-end gap-3">
              <button
                type="button"
                onClick={() => setShowSubmitConfirm(false)}
                className="px-4 py-2 rounded-xl text-sm font-medium bg-slate-100 text-slate-700"
              >
                Continue Exam
              </button>
              <button
                type="button"
                onClick={submitExam}
                className="px-5 py-2 rounded-xl text-sm font-semibold bg-[#142B4F] text-white hover:bg-[#285A9F]"
              >
                Confirm & Grade
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

// ============================================================================
// 14. FLASHCARD STUDY MODULE (WITH TOPIC FILTERING & KEYBOARD SHORTCUTS)
// ============================================================================

const FlashcardsModule: React.FC<{
  banks: QuestionBank[];
  questions: Question[];
  bookmarks: Map<string, BookmarkRecord>;
  incorrectRecords: Map<string, IncorrectRecord>;
  settings: UserSettings;
  launchConfig: {
    bankId?: string;
    scope?: 'all' | 'bookmarked' | 'incorrect';
    topic?: string;
  } | null;
  onToggleBookmark: (q: Question) => Promise<void>;
  onNavigate: (section: NavSection) => void;
  onUploadClick: () => void;
}> = ({
  banks,
  questions,
  bookmarks,
  incorrectRecords,
  settings,
  launchConfig,
  onToggleBookmark,
  onUploadClick
}) => {
  const [selectedBankId, setSelectedBankId] = useState<string>(
    launchConfig?.bankId || (launchConfig?.topic ? 'ALL' : banks[0]?.id || 'ALL')
  );
  const [selectedTopic, setSelectedTopic] = useState<string>(launchConfig?.topic || 'ALL');
  const [scope, setScope] = useState<'all' | 'bookmarked' | 'incorrect' | 'need_practice'>(
    launchConfig?.scope || 'all'
  );
  const [deck, setDeck] = useState<Question[]>([]);
  const [cardIndex, setCardIndex] = useState<number>(0);
  const [isFlipped, setIsFlipped] = useState<boolean>(false);
  const [knownIds, setKnownIds] = useState<Set<string>>(new Set());
  const [needPracticeIds, setNeedPracticeIds] = useState<Set<string>>(new Set());

  useEffect(() => {
    if (launchConfig?.bankId) setSelectedBankId(launchConfig.bankId);
    else if (launchConfig?.topic) setSelectedBankId('ALL');
    if (launchConfig?.topic) setSelectedTopic(launchConfig.topic);
    if (launchConfig?.scope) setScope(launchConfig.scope);
  }, [launchConfig]);

  const availableTopics = useMemo(() => {
    const bankFiltered =
      selectedBankId === 'ALL'
        ? questions
        : questions.filter((q) => q.bankId === selectedBankId);
    const map = new Map<string, number>();
    bankFiltered.forEach((q) => {
      const t = normalizeTopic(q.topic);
      map.set(t, (map.get(t) ?? 0) + 1);
    });
    return Array.from(map.entries()).map(([name, count]) => ({ name, count }));
  }, [selectedBankId, questions]);

  const buildDeck = useCallback(() => {
    let pool =
      selectedBankId === 'ALL'
        ? [...questions]
        : questions.filter((q) => q.bankId === selectedBankId);

    if (selectedTopic !== 'ALL') {
      pool = pool.filter((q) => normalizeTopic(q.topic) === selectedTopic);
    }

    if (scope === 'bookmarked') {
      pool = pool.filter((q) => bookmarks.has(q.id));
    } else if (scope === 'incorrect') {
      pool = pool.filter((q) => {
        const rec = incorrectRecords.get(q.id);
        return rec && !rec.resolved;
      });
    } else if (scope === 'need_practice') {
      pool = pool.filter((q) => needPracticeIds.has(q.id));
    }

    pool.sort((a, b) => a.questionNumber - b.questionNumber);
    setDeck(pool);
    setCardIndex(0);
    setIsFlipped(false);
  }, [
    selectedBankId,
    selectedTopic,
    scope,
    questions,
    bookmarks,
    incorrectRecords,
    needPracticeIds
  ]);

  useEffect(() => {
    buildDeck();
  }, [selectedBankId, selectedTopic, scope, questions]);

  const currentCard = deck[cardIndex] || null;

  const handleFlip = useCallback(() => {
    if (!currentCard) return;
    soundEngine.playFlip();
    setIsFlipped((f) => !f);
  }, [currentCard]);

  const handleNext = useCallback(() => {
    if (deck.length === 0) return;
    soundEngine.playClick();
    setIsFlipped(false);
    setCardIndex((i) => (i + 1) % deck.length);
  }, [deck.length]);

  const handlePrev = useCallback(() => {
    if (deck.length === 0) return;
    soundEngine.playClick();
    setIsFlipped(false);
    setCardIndex((i) => (i - 1 + deck.length) % deck.length);
  }, [deck.length]);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      if (target && ['INPUT', 'TEXTAREA', 'SELECT'].includes(target.tagName)) return;
      if (e.code === 'Space') {
        e.preventDefault();
        handleFlip();
      } else if (e.code === 'ArrowRight') {
        e.preventDefault();
        handleNext();
      } else if (e.code === 'ArrowLeft') {
        e.preventDefault();
        handlePrev();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [handleFlip, handleNext, handlePrev]);

  const handleShuffle = () => {
    soundEngine.playClick();
    setDeck((prev) => {
      const copy = [...prev];
      for (let i = copy.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [copy[i], copy[j]] = [copy[j], copy[i]];
      }
      return copy;
    });
    setCardIndex(0);
    setIsFlipped(false);
  };

  if (banks.length === 0) {
    return (
      <div className="bg-white border border-[#E5E0D5] rounded-2xl p-12 text-center space-y-4">
        <Layers className="w-12 h-12 text-[#285A9F] mx-auto" />
        <h2 className="font-serif-academic text-xl font-bold text-[#142B4F]">
          No Flashcards Available
        </h2>
        <p className="text-sm text-slate-600 max-w-md mx-auto">
          Import an Excel question bank to study active-recall flashcards.
        </p>
        <button
          type="button"
          onClick={onUploadClick}
          className="px-5 py-2.5 rounded-xl text-sm font-semibold bg-[#142B4F] text-white"
        >
          Import Excel (.xlsx)
        </button>
      </div>
    );
  }

  return (
    <div className="max-w-3xl mx-auto space-y-6">
      <div className="bg-white border border-[#E5E0D5] rounded-2xl p-4 sm:p-5 shadow-xs flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div className="flex flex-wrap items-center gap-3">
          <select
            value={selectedBankId}
            onChange={(e) => {
              setSelectedBankId(e.target.value);
              setSelectedTopic('ALL');
            }}
            className="px-3.5 py-2 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm font-medium text-[#142B4F]"
          >
            <option value="ALL">All Question Banks</option>
            {banks.map((b) => (
              <option key={b.id} value={b.id}>
                {b.name}
              </option>
            ))}
          </select>

          <select
            value={selectedTopic}
            onChange={(e) => setSelectedTopic(e.target.value)}
            className="px-3.5 py-2 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm font-medium text-[#142B4F]"
          >
            <option value="ALL">All Topics ({availableTopics.length})</option>
            {availableTopics.map((t) => (
              <option key={t.name} value={t.name}>
                {t.name} ({t.count})
              </option>
            ))}
          </select>

          <select
            value={scope}
            onChange={(e) => setScope(e.target.value as typeof scope)}
            className="px-3.5 py-2 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm font-medium text-[#142B4F]"
          >
            <option value="all">All Questions</option>
            <option value="bookmarked">Bookmarked Only</option>
            <option value="incorrect">Previously Incorrect</option>
            <option value="need_practice">
              Need More Practice ({needPracticeIds.size})
            </option>
          </select>
        </div>

        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={handleShuffle}
            className="px-3.5 py-2 rounded-xl text-xs font-semibold bg-[#EAF1F8] text-[#142B4F] hover:bg-[#dce7f3] flex items-center gap-1.5"
          >
            <Shuffle className="w-3.5 h-3.5" /> Shuffle
          </button>
          <span className="px-3 py-2 rounded-xl text-xs font-semibold bg-[#3D956B]/12 text-[#3D956B]">
            Known: {knownIds.size}
          </span>
          <span className="px-3 py-2 rounded-xl text-xs font-semibold bg-amber-50 text-amber-700 border border-amber-200">
            Practice: {needPracticeIds.size}
          </span>
        </div>
      </div>

      {!currentCard ? (
        <div className="bg-white border border-[#DCE4EE] rounded-2xl p-12 text-center space-y-3">
          <p className="font-serif-academic text-lg font-bold text-[#142B4F]">
            No Cards Match Selected Filter
          </p>
          <p className="text-sm text-slate-500">
            Switch to "All Questions" / "All Topics" or select another question bank.
          </p>
          <button
            type="button"
            onClick={() => {
              setScope('all');
              setSelectedTopic('ALL');
            }}
            className="px-4 py-2 rounded-xl text-xs font-semibold bg-[#142B4F] text-white"
          >
            Show All Questions
          </button>
        </div>
      ) : (
        <>
          <div className="flex items-center justify-between text-xs font-semibold text-slate-600 px-1">
            <span>
              Card {cardIndex + 1} of {deck.length}
            </span>
            <span>Shortcuts: Space (Flip) • ← / → (Navigate)</span>
          </div>

          <div
            onClick={handleFlip}
            className="perspective-1000 cursor-pointer select-none h-80 sm:h-96 w-full"
          >
            <div
              className={`relative w-full h-full transform-style-3d ${
                settings.reducedMotion ? '' : 'transition-transform duration-500'
              } ${isFlipped ? 'rotate-y-180' : ''}`}
            >
              <div className="absolute inset-0 backface-hidden bg-white border-2 border-[#DCE4EE] rounded-3xl p-6 sm:p-10 shadow-sm flex flex-col justify-between">
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-2 flex-wrap">
                    <span className="px-3 py-1 rounded-lg text-xs font-bold bg-[#142B4F] text-white">
                      Question #{currentCard.questionNumber}
                    </span>
                    <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-semibold bg-[#EAF1F8] text-[#285A9F]">
                      <Tag className="w-3 h-3" /> {currentCard.topic}
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      onToggleBookmark(currentCard);
                    }}
                    className={`p-2 rounded-xl border ${
                      bookmarks.has(currentCard.id)
                        ? 'bg-[#D6B76C]/20 border-[#D6B76C] text-[#142B4F]'
                        : 'border-[#DCE4EE] text-slate-400'
                    }`}
                  >
                    {bookmarks.has(currentCard.id) ? (
                      <BookmarkCheck className="w-4 h-4" />
                    ) : (
                      <Bookmark className="w-4 h-4" />
                    )}
                  </button>
                </div>

                <div className="my-auto text-center px-2 overflow-y-auto max-h-56">
                  <p className="font-serif-academic text-lg sm:text-2xl font-normal text-[#142B4F] leading-relaxed whitespace-pre-line">
                    {currentCard.question}
                  </p>
                </div>

                <p className="text-center text-xs font-medium text-slate-400">
                  Click card or press Space to reveal answer
                </p>
              </div>

              <div className="absolute inset-0 backface-hidden rotate-y-180 bg-[#142B4F] text-white border-2 border-[#D6B76C]/50 rounded-3xl p-6 sm:p-10 shadow-md flex flex-col justify-between">
                <div className="flex items-center justify-between gap-2 flex-wrap">
                  <span className="px-3 py-1 rounded-lg text-xs font-bold bg-[#D6B76C] text-[#142B4F]">
                    Verified Answer • STT #{currentCard.questionNumber}
                  </span>
                  <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-medium bg-white/10 text-[#D6B76C]">
                    <Tag className="w-3 h-3" /> {currentCard.topic}
                  </span>
                </div>

                <div className="my-auto text-center space-y-3 px-2 overflow-y-auto max-h-56">
                  {currentCard.correctAnswer ? (
                    <>
                      <p className="text-sm uppercase tracking-widest text-[#D6B76C] font-semibold">
                        Correct Answer: {currentCard.correctAnswer}
                      </p>
                      <p className="font-serif-academic text-xl sm:text-2xl font-bold text-white leading-relaxed">
                        {currentCard.options[currentCard.correctAnswer]}
                      </p>
                    </>
                  ) : (
                    <div className="space-y-1">
                      <p className="text-lg font-bold text-amber-300">Answer unavailable</p>
                      <p className="text-xs text-slate-300">
                        This row did not contain a valid A/B/C/D key in Column G.
                      </p>
                    </div>
                  )}
                </div>

                <p className="text-center text-xs text-slate-300">
                  Click card to return to question
                </p>
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-3">
            <button
              type="button"
              onClick={handlePrev}
              className="px-4 py-2.5 rounded-xl text-sm font-semibold bg-white border border-[#DCE4EE] text-[#142B4F] hover:bg-[#EAF1F8] flex items-center gap-1.5"
            >
              <ChevronLeft className="w-4 h-4" /> Previous
            </button>

            <div className="flex items-center gap-2.5">
              <button
                type="button"
                onClick={() => {
                  soundEngine.playIncorrect();
                  setNeedPracticeIds((prev) => new Set(prev).add(currentCard.id));
                  setKnownIds((prev) => {
                    const next = new Set(prev);
                    next.delete(currentCard.id);
                    return next;
                  });
                  handleNext();
                }}
                className="px-4 py-2.5 rounded-xl text-xs font-semibold bg-amber-50 border border-amber-300 text-amber-800 hover:bg-amber-100"
              >
                Need More Practice
              </button>

              <button
                type="button"
                onClick={() => {
                  soundEngine.playCorrect();
                  setKnownIds((prev) => new Set(prev).add(currentCard.id));
                  setNeedPracticeIds((prev) => {
                    const next = new Set(prev);
                    next.delete(currentCard.id);
                    return next;
                  });
                  handleNext();
                }}
                className="px-4 py-2.5 rounded-xl text-xs font-semibold bg-[#3D956B] text-white hover:bg-[#327d59]"
              >
                Mark as Known
              </button>
            </div>

            <button
              type="button"
              onClick={handleNext}
              className="px-4 py-2.5 rounded-xl text-sm font-semibold bg-[#142B4F] text-white hover:bg-[#285A9F] flex items-center gap-1.5"
            >
              Next <ChevronRight className="w-4 h-4" />
            </button>
          </div>
        </>
      )}
    </div>
  );
};

// ============================================================================
// 15. STATISTICS & LEARNING ANALYTICS MODULE (WITH TOPIC MASTERY)
// ============================================================================

const StatisticsModule: React.FC<{
  banks: QuestionBank[];
  questions: Question[];
  sessions: StudySession[];
  incorrectRecords: Map<string, IncorrectRecord>;
  globalStats: {
    totalAttempted: number;
    totalCorrect: number;
    totalIncorrect: number;
    accuracy: number;
    questionStatsMap: Map<string, { attempts: number; correct: number; incorrect: number }>;
  };
  onNavigate: (
    section: NavSection,
    config?: { bankId?: string; scope?: 'all' | 'bookmarked' | 'incorrect'; topic?: string }
  ) => void;
}> = ({ banks, questions, sessions, incorrectRecords, globalStats, onNavigate }) => {
  const practiceSessions = sessions.filter((s) => s.mode === 'practice');
  const examSessions = sessions.filter((s) => s.mode === 'exam');

  const avgExamScore =
    examSessions.length > 0
      ? Math.round(
          (examSessions.reduce((sum, s) => sum + s.accuracy, 0) / examSessions.length) * 10
        ) / 10
      : 0;

  const accuracyOverTime = useMemo(() => {
    return [...sessions]
      .reverse()
      .slice(-15)
      .map((s, idx) => ({
        sessionLabel: `#${idx + 1}`,
        date: new Date(s.completedAt).toLocaleDateString(),
        accuracy: s.accuracy,
        mode: s.mode === 'exam' ? 'Exam' : 'Practice'
      }));
  }, [sessions]);

  const bankPerformanceData = useMemo(() => {
    return banks.map((b) => {
      const bSessions = sessions.filter((s) => s.bankId === b.id);
      let c = 0;
      let inc = 0;
      bSessions.forEach((s) => {
        c += s.correctCount;
        inc += s.incorrectCount;
      });
      const total = c + inc;
      return {
        name: b.name.length > 18 ? `${b.name.slice(0, 18)}…` : b.name,
        accuracy: total > 0 ? Math.round((c / total) * 100) : 0,
        attempts: total
      };
    });
  }, [banks, sessions]);

  const pieData = [
    { name: 'Correct', value: globalStats.totalCorrect, color: '#3D956B' },
    { name: 'Incorrect', value: globalStats.totalIncorrect, color: '#D85B5B' }
  ];

  const topicPerformanceData = useMemo(() => {
    const qTopicMap = new Map<string, string>();
    questions.forEach((q) => qTopicMap.set(q.id, normalizeTopic(q.topic)));

    const stats = new Map<string, { topic: string; correct: number; incorrect: number }>();
    for (const s of sessions) {
      for (const r of s.results) {
        if (r.isCorrect === null || r.selectedAnswer === null) continue;
        const t = r.topic || qTopicMap.get(r.questionId) || 'Uncategorized';
        const cur = stats.get(t) || { topic: t, correct: 0, incorrect: 0 };
        if (r.isCorrect) cur.correct++;
        else cur.incorrect++;
        stats.set(t, cur);
      }
    }

    return Array.from(stats.values())
      .map((item) => {
        const total = item.correct + item.incorrect;
        return {
          topic: item.topic,
          shortTopic: item.topic.length > 20 ? `${item.topic.slice(0, 20)}…` : item.topic,
          accuracy: total > 0 ? Math.round((item.correct / total) * 100) : 0,
          correct: item.correct,
          incorrect: item.incorrect,
          total
        };
      })
      .sort((a, b) => a.accuracy - b.accuracy);
  }, [questions, sessions]);

  const mostMissed = useMemo(() => {
    return Array.from(incorrectRecords.values())
      .filter((r) => !r.resolved)
      .sort((a, b) => b.incorrectCount - a.incorrectCount)
      .slice(0, 5)
      .map((r) => ({
        rec: r,
        question: questions.find((q) => q.id === r.questionId)
      }))
      .filter((item) => item.question !== undefined);
  }, [incorrectRecords, questions]);

  const consistentlyCorrect = useMemo(() => {
    return questions
      .filter((q) => {
        const st = globalStats.questionStatsMap.get(q.id);
        return st && st.attempts >= 2 && st.incorrect === 0;
      })
      .slice(0, 5);
  }, [questions, globalStats.questionStatsMap]);

  const neverAttemptedCount = questions.filter(
    (q) => !globalStats.questionStatsMap.has(q.id)
  ).length;

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-4">
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-4">
          <p className="text-xs text-slate-500">Total Attempted</p>
          <p className="text-2xl font-bold text-[#142B4F] mt-1">{globalStats.totalAttempted}</p>
        </div>
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-4">
          <p className="text-xs text-slate-500">Correct Answers</p>
          <p className="text-2xl font-bold text-[#3D956B] mt-1">{globalStats.totalCorrect}</p>
        </div>
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-4">
          <p className="text-xs text-slate-500">Incorrect Answers</p>
          <p className="text-2xl font-bold text-[#D85B5B] mt-1">{globalStats.totalIncorrect}</p>
        </div>
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-4">
          <p className="text-xs text-slate-500">Overall Accuracy</p>
          <p className="text-2xl font-bold text-[#285A9F] mt-1">{globalStats.accuracy}%</p>
        </div>
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-4">
          <p className="text-xs text-slate-500">Avg Exam Score</p>
          <p className="text-2xl font-bold text-[#142B4F] mt-1">{avgExamScore}%</p>
        </div>
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-4">
          <p className="text-xs text-slate-500">Practice / Exams</p>
          <p className="text-2xl font-bold text-[#142B4F] mt-1">
            {practiceSessions.length} / {examSessions.length}
          </p>
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        <div className="lg:col-span-2 bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs">
          <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
            Accuracy Trajectory Over Time
          </h3>
          <p className="text-xs text-slate-500 mb-4">
            Percentage accuracy across your recent study & examination sessions
          </p>

          {accuracyOverTime.length === 0 ? (
            <div className="h-64 flex items-center justify-center text-sm text-slate-400">
              Complete a Practice or Exam session to generate your trajectory chart.
            </div>
          ) : (
            <div className="h-64">
              <ResponsiveContainer width="100%" height="100%">
                <LineChart data={accuracyOverTime}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#E5E0D5" />
                  <XAxis dataKey="sessionLabel" tick={{ fontSize: 12, fill: '#64748B' }} />
                  <YAxis domain={[0, 100]} tick={{ fontSize: 12, fill: '#64748B' }} />
                  <Tooltip />
                  <Line
                    type="monotone"
                    dataKey="accuracy"
                    name="Accuracy %"
                    stroke="#285A9F"
                    strokeWidth={3}
                    dot={{ r: 4, fill: '#142B4F' }}
                  />
                </LineChart>
              </ResponsiveContainer>
            </div>
          )}
        </div>

        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs">
          <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
            Correct vs. Incorrect
          </h3>
          <p className="text-xs text-slate-500 mb-4">All graded question responses</p>

          {globalStats.totalCorrect + globalStats.totalIncorrect === 0 ? (
            <div className="h-64 flex items-center justify-center text-sm text-slate-400">
              No graded responses recorded yet.
            </div>
          ) : (
            <div className="h-64">
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie
                    data={pieData}
                    dataKey="value"
                    nameKey="name"
                    cx="50%"
                    cy="50%"
                    innerRadius={52}
                    outerRadius={82}
                    paddingAngle={4}
                  >
                    {pieData.map((entry) => (
                      <Cell key={entry.name} fill={entry.color} />
                    ))}
                  </Pie>
                  <Tooltip />
                </PieChart>
              </ResponsiveContainer>
            </div>
          )}
        </div>
      </div>

      {bankPerformanceData.length > 0 && (
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs">
          <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
            Accuracy by Question Bank (%)
          </h3>
          <div className="h-64 mt-4">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={bankPerformanceData}>
                <CartesianGrid strokeDasharray="3 3" stroke="#E5E0D5" vertical={false} />
                <XAxis dataKey="name" tick={{ fontSize: 12, fill: '#64748B' }} />
                <YAxis domain={[0, 100]} tick={{ fontSize: 12, fill: '#64748B' }} />
                <Tooltip />
                <Bar dataKey="accuracy" name="Accuracy %" fill="#142B4F" radius={[6, 6, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
      )}

      {topicPerformanceData.length > 0 && (
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
                Mastery & Accuracy by Topic / Chủ đề (%)
              </h3>
              <p className="text-xs text-slate-500">
                Sorted from lowest accuracy to highest so you can target weak topics directly
              </p>
            </div>
            {topicPerformanceData[0] && (
              <button
                type="button"
                onClick={() => onNavigate('practice', { topic: topicPerformanceData[0].topic })}
                className="px-3.5 py-2 rounded-xl text-xs font-semibold bg-[#142B4F] text-white hover:bg-[#285A9F]"
              >
                Practice Weakest Topic: {topicPerformanceData[0].shortTopic}
              </button>
            )}
          </div>

          <div className="h-72">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart
                data={topicPerformanceData}
                layout="vertical"
                margin={{ left: 16, right: 24 }}
              >
                <CartesianGrid strokeDasharray="3 3" stroke="#E5E0D5" horizontal={false} />
                <XAxis type="number" domain={[0, 100]} tick={{ fontSize: 12, fill: '#64748B' }} />
                <YAxis
                  type="category"
                  dataKey="shortTopic"
                  width={140}
                  tick={{ fontSize: 12, fill: '#142B4F' }}
                />
                <Tooltip />
                <Bar dataKey="accuracy" name="Accuracy %" fill="#285A9F" radius={[0, 6, 6, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
      )}

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs space-y-4">
          <div className="flex items-center justify-between">
            <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
              Requiring Focused Review
            </h3>
            {mostMissed.length > 0 && (
              <button
                type="button"
                onClick={() => onNavigate('practice', { scope: 'incorrect' })}
                className="text-xs font-semibold text-[#D85B5B] hover:underline"
              >
                Practice All Missed →
              </button>
            )}
          </div>

          {mostMissed.length === 0 ? (
            <p className="text-sm text-slate-500 py-4">
              No unresolved incorrect questions on record.
            </p>
          ) : (
            <div className="space-y-2.5">
              {mostMissed.map(({ rec, question }) => (
                <div
                  key={rec.questionId}
                  className="p-3.5 rounded-xl bg-[#FAF8F1] border border-[#E5E0D5] flex items-start justify-between gap-3"
                >
                  <div className="min-w-0">
                    <p className="text-xs font-bold text-[#142B4F]">
                      STT #{question!.questionNumber} •{' '}
                      <span className="text-[#285A9F]">{question!.topic}</span>
                    </p>
                    <p className="text-sm text-slate-700 line-clamp-2 mt-0.5">
                      {question!.question}
                    </p>
                  </div>
                  <span className="px-2.5 py-1 rounded-lg text-xs font-bold bg-[#D85B5B]/15 text-[#D85B5B] shrink-0">
                    Missed {rec.incorrectCount}x
                  </span>
                </div>
              ))}
            </div>
          )}
        </div>

        <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs space-y-4">
          <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
            Syllabus Coverage & Mastery
          </h3>

          <div className="grid grid-cols-2 gap-3">
            <div className="p-3.5 rounded-xl bg-[#EAF1F8] border border-[#DCE4EE]">
              <p className="text-xs text-[#285A9F] font-semibold">Never Attempted</p>
              <p className="text-xl font-bold text-[#142B4F] mt-0.5">
                {neverAttemptedCount} questions
              </p>
            </div>
            <div className="p-3.5 rounded-xl bg-[#3D956B]/10 border border-[#3D956B]/25">
              <p className="text-xs text-[#3D956B] font-semibold">Consistently Mastered</p>
              <p className="text-xl font-bold text-[#3D956B] mt-0.5">
                {consistentlyCorrect.length} items
              </p>
            </div>
          </div>

          {consistentlyCorrect.length > 0 && (
            <div className="space-y-2 pt-1">
              <p className="text-xs font-semibold uppercase tracking-wider text-slate-500">
                Sample Mastered Questions (2+ Correct Attempts)
              </p>
              {consistentlyCorrect.map((q) => (
                <div
                  key={q.id}
                  className="p-3 rounded-xl bg-[#FAF8F1] border border-[#E5E0D5] text-xs text-slate-700 line-clamp-1"
                >
                  <strong className="text-[#3D956B]">#{q.questionNumber}</strong> ({q.topic}):{' '}
                  {q.question}
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

// ============================================================================
// 16. SETTINGS & BACKUP MODULE
// ============================================================================

const SettingsModule: React.FC<{
  settings: UserSettings;
  storageBackend: StorageBackendMode;
  onUpdateSettings: (next: UserSettings) => Promise<void>;
  onRefreshAll: () => Promise<void>;
  addToast: (type: ToastMessage['type'], title: string, desc?: string) => void;
}> = ({ settings, storageBackend, onUpdateSettings, onRefreshAll, addToast }) => {
  const [confirmResetStats, setConfirmResetStats] = useState(false);
  const backupInputRef = useRef<HTMLInputElement | null>(null);

  const handleExportAllBackup = async () => {
    soundEngine.playClick();
    const [banks, questions, bookmarks, incorrect, sessions] = await Promise.all([
      dbGetAll<QuestionBank>(STORES.BANKS),
      dbGetAll<Question>(STORES.QUESTIONS),
      dbGetAll<BookmarkRecord>(STORES.BOOKMARKS),
      dbGetAll<IncorrectRecord>(STORES.INCORRECT),
      dbGetAll<StudySession>(STORES.SESSIONS)
    ]);

    const payload = {
      version: 2,
      exportedAt: new Date().toISOString(),
      banks,
      questions,
      bookmarks,
      incorrect,
      sessions,
      settings
    };

    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Athenaeum_Backup_${new Date().toISOString().slice(0, 10)}.json`;
    a.click();
    URL.revokeObjectURL(url);
    addToast(
      'success',
      'Backup Exported',
      'Complete JSON repository archive saved to your device.'
    );
  };

  const handleImportBackup = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    e.target.value = '';

    try {
      const text = await file.text();
      const parsed = JSON.parse(text);
      if (!Array.isArray(parsed.banks) || !Array.isArray(parsed.questions)) {
        throw new Error('Invalid backup file format.');
      }

      const normalizedQuestions: Question[] = parsed.questions.map((q: Question) => ({
        ...q,
        topic: normalizeTopic(q.topic)
      }));

      await dbPutMany(STORES.BANKS, parsed.banks);
      await dbPutMany(STORES.QUESTIONS, normalizedQuestions);
      if (Array.isArray(parsed.bookmarks)) await dbPutMany(STORES.BOOKMARKS, parsed.bookmarks);
      if (Array.isArray(parsed.incorrect)) await dbPutMany(STORES.INCORRECT, parsed.incorrect);
      if (Array.isArray(parsed.sessions)) await dbPutMany(STORES.SESSIONS, parsed.sessions);
      if (parsed.settings) await onUpdateSettings({ ...DEFAULT_SETTINGS, ...parsed.settings });

      await onRefreshAll();
      soundEngine.playComplete();
      addToast(
        'success',
        'Backup Restored',
        `Restored ${parsed.banks.length} banks and ${normalizedQuestions.length} questions.`
      );
    } catch (err: unknown) {
      soundEngine.playIncorrect();
      addToast(
        'error',
        'Backup Restore Failed',
        err instanceof Error ? err.message : 'Unable to read JSON backup.'
      );
    }
  };

  const handleResetStatistics = async () => {
    await dbClearStore(STORES.SESSIONS);
    await dbClearStore(STORES.INCORRECT);
    setConfirmResetStats(false);
    await onRefreshAll();
    soundEngine.playClick();
    addToast(
      'info',
      'Learning Statistics Reset',
      'Session history and incorrect answer logs have been cleared.'
    );
  };

  return (
    <div className="max-w-3xl mx-auto space-y-6">
      <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs space-y-5">
        <div>
          <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
            Audio & Interface Preferences
          </h3>
          <p className="text-xs text-slate-500">
            Customize subtle acoustic feedback and visual transitions
          </p>
        </div>

        <div className="space-y-4">
          <div className="flex items-center justify-between py-2 border-b border-[#E5E0D5]">
            <div>
              <p className="text-sm font-semibold text-[#142B4F]">Subtle Sound Effects</p>
              <p className="text-xs text-slate-500">
                Play gentle chimes on answer verification, card flips, and completion
              </p>
            </div>
            <button
              type="button"
              onClick={() => {
                const next = !settings.soundEnabled;
                onUpdateSettings({ ...settings, soundEnabled: next });
                if (next) soundEngine.playCorrect();
              }}
              className={`px-4 py-2 rounded-xl text-xs font-bold transition-colors ${
                settings.soundEnabled
                  ? 'bg-[#3D956B] text-white'
                  : 'bg-slate-200 text-slate-600'
              }`}
            >
              {settings.soundEnabled ? 'SOUND ON' : 'SOUND OFF'}
            </button>
          </div>

          <div className="flex items-center justify-between gap-4 py-2 border-b border-[#E5E0D5]">
            <div>
              <p className="text-sm font-semibold text-[#142B4F]">Sound Volume</p>
              <p className="text-xs text-slate-500">
                Adjust acoustic output level ({Math.round(settings.soundVolume * 100)}%)
              </p>
            </div>
            <input
              type="range"
              min={0}
              max={1}
              step={0.05}
              disabled={!settings.soundEnabled}
              value={settings.soundVolume}
              onChange={(e) =>
                onUpdateSettings({ ...settings, soundVolume: Number(e.target.value) })
              }
              onMouseUp={() => soundEngine.playClick()}
              className="w-40 accent-[#285A9F]"
            />
          </div>

          <div className="flex items-center justify-between py-2">
            <div>
              <p className="text-sm font-semibold text-[#142B4F]">Reduced Motion</p>
              <p className="text-xs text-slate-500">
                Disable 3D flashcard flip transitions for instant switching
              </p>
            </div>
            <button
              type="button"
              onClick={() =>
                onUpdateSettings({ ...settings, reducedMotion: !settings.reducedMotion })
              }
              className={`px-4 py-2 rounded-xl text-xs font-bold ${
                settings.reducedMotion
                  ? 'bg-[#142B4F] text-white'
                  : 'bg-[#FAF8F1] border border-[#DCE4EE] text-slate-600'
              }`}
            >
              {settings.reducedMotion ? 'ENABLED' : 'STANDARD'}
            </button>
          </div>
        </div>
      </div>

      <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs space-y-5">
        <div>
          <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
            Default Study & Examination Defaults
          </h3>
          <p className="text-xs text-slate-500">
            Pre-populate configuration values when launching new sessions
          </p>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
          <div>
            <label className="block text-xs font-semibold text-slate-500 mb-1.5">
              Default Question Order
            </label>
            <select
              value={settings.defaultOrder}
              onChange={(e) =>
                onUpdateSettings({
                  ...settings,
                  defaultOrder: e.target.value as 'sequential' | 'random'
                })
              }
              className="w-full px-3.5 py-2.5 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F]"
            >
              <option value="sequential">Sequential</option>
              <option value="random">Random</option>
            </select>
          </div>

          <div>
            <label className="block text-xs font-semibold text-slate-500 mb-1.5">
              Default Question Count
            </label>
            <input
              type="number"
              min={1}
              max={500}
              value={settings.defaultQuestionCount}
              onChange={(e) =>
                onUpdateSettings({
                  ...settings,
                  defaultQuestionCount: Math.max(1, Number(e.target.value))
                })
              }
              className="w-full px-3.5 py-2.5 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F]"
            />
          </div>

          <div>
            <label className="block text-xs font-semibold text-slate-500 mb-1.5">
              Default Exam Duration (Mins)
            </label>
            <input
              type="number"
              min={1}
              max={300}
              value={settings.defaultExamDurationMinutes}
              onChange={(e) =>
                onUpdateSettings({
                  ...settings,
                  defaultExamDurationMinutes: Math.max(1, Number(e.target.value))
                })
              }
              className="w-full px-3.5 py-2.5 bg-[#FAF8F1] border border-[#DCE4EE] rounded-xl text-sm text-[#142B4F]"
            />
          </div>
        </div>
      </div>

      <div className="bg-white border border-[#E5E0D5] rounded-2xl p-6 shadow-xs space-y-5">
        <div className="flex items-center justify-between flex-wrap gap-2">
          <div className="flex items-center gap-2.5">
            <Database className="w-5 h-5 text-[#285A9F]" />
            <div>
              <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
                Local Repository & Backup Management
              </h3>
              <p className="text-xs text-slate-500">
                Active Storage Engine: <strong>{storageBackend}</strong>
              </p>
            </div>
          </div>
        </div>

        <input
          ref={backupInputRef}
          type="file"
          accept=".json"
          onChange={handleImportBackup}
          className="hidden"
        />

        <div className="flex flex-wrap gap-3">
          <button
            type="button"
            onClick={handleExportAllBackup}
            className="px-4 py-2.5 rounded-xl text-xs font-semibold bg-[#142B4F] text-white hover:bg-[#285A9F] flex items-center gap-2"
          >
            <Download className="w-4 h-4 text-[#D6B76C]" /> Export Full JSON Backup
          </button>

          <button
            type="button"
            onClick={() => backupInputRef.current?.click()}
            className="px-4 py-2.5 rounded-xl text-xs font-semibold bg-[#EAF1F8] text-[#142B4F] border border-[#DCE4EE] hover:bg-[#dce7f3] flex items-center gap-2"
          >
            <Upload className="w-4 h-4 text-[#285A9F]" /> Restore Backup (.json)
          </button>

          <button
            type="button"
            onClick={() => setConfirmResetStats(true)}
            className="px-4 py-2.5 rounded-xl text-xs font-semibold bg-[#D85B5B]/10 text-[#D85B5B] border border-[#D85B5B]/30 hover:bg-[#D85B5B]/20 flex items-center gap-2"
          >
            <Trash2 className="w-4 h-4" /> Reset Learning Statistics
          </button>
        </div>
      </div>

      {confirmResetStats && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-[#142B4F]/55 backdrop-blur-xs p-4">
          <div className="bg-white border border-[#DCE4EE] rounded-2xl shadow-xl max-w-md w-full p-6 space-y-4">
            <div className="flex items-center gap-2.5 text-[#D85B5B]">
              <ShieldAlert className="w-6 h-6" />
              <h3 className="font-serif-academic text-lg font-bold text-[#142B4F]">
                Reset All Learning Statistics?
              </h3>
            </div>
            <p className="text-sm text-slate-600 leading-relaxed">
              This will permanently erase all saved practice sessions, exam transcripts, and incorrect-question history. Your uploaded question banks and bookmarks will remain intact.
            </p>
            <div className="flex justify-end gap-2.5 pt-2">
              <button
                type="button"
                onClick={() => setConfirmResetStats(false)}
                className="px-4 py-2 rounded-xl text-sm font-medium bg-slate-100 text-slate-700"
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={handleResetStatistics}
                className="px-4 py-2 rounded-xl text-sm font-semibold bg-[#D85B5B] text-white"
              >
                Confirm Reset
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default App;
