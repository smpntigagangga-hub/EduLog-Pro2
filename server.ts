import 'dotenv/config';
import crypto from 'crypto';
import express from 'express';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { GoogleGenAI } from '@google/genai';
import mammoth from 'mammoth';
import * as XLSX from 'xlsx';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

type AiAssistTask =
  | 'analyze_cp'
  | 'suggest_tp'
  | 'suggest_atp_order'
  | 'draft_rpp'
  | 'suggest_questions'
  | 'suggest_assessment';

const TASK_PROMPTS: Record<AiAssistTask, string> = {
  analyze_cp:
    'Analisis teks Capaian Pembelajaran (CP) yang diberikan menjadi: (1) Elemen utama, (2) Konsep/pengetahuan inti, (3) Keterampilan yang ditargetkan, dan (4) Saran ruang lingkup materi. Jangan mengubah teks sumber CP resmi.',
  suggest_tp:
    'Berdasarkan CP dan mata pelajaran yang diberikan, susun 3–5 usulan rumusan Tujuan Pembelajaran (TP) yang ringkas, menggunakan kata kerja operasional (KKO) yang terukur, dan siap diinput ke buku nilai.',
  suggest_atp_order:
    'Urutkan daftar Tujuan Pembelajaran (TP) dari konsep dasar menuju kompleks, disertai alasan pedagogis singkat dan estimasi alokasi JP per TP.',
  draft_rpp:
    'Susun draf langkah pembelajaran modular yang rapi terdiri dari: Kegiatan Pembukaan, Kegiatan Inti, Kegiatan Penutup, dan Asesmen Formatif singkat sesuai konteks TP dan model belajar.',
  suggest_questions:
    'Buat 3 pertanyaan pemantik kontekstual yang mendorong penalaran kritis dan rasa ingin tahu peserta didik.',
  suggest_assessment:
    'Susun usulan asesmen formatif & sumatif sederhana beserta bentuk tindak lanjut remedial dan pengayaan.',
};

const VALID_TASKS = new Set<string>(Object.keys(TASK_PROMPTS));

const ALLOWED_EXTS = new Set(['pdf', 'docx', 'xlsx', 'xls', 'csv', 'jpg', 'jpeg', 'png']);
const MAX_UPLOAD_BYTES = 10 * 1024 * 1024; // 10 MB

const CALENDAR_DETAIL_CATEGORIES = [
  'hari_belajar_efektif',
  'libur_nasional',
  'libur_keagamaan',
  'libur_daerah',
  'libur_sekolah',
  'asesmen',
  'ujian',
  'kegiatan_sekolah',
  'pembagian_rapor',
  'kegiatan_lainnya',
] as const;

const CALENDAR_ANALYSIS_SCHEMA = {
  type: 'object',
  properties: {
    issuerName: { type: 'string', description: 'Nama instansi penerbit dokumen bila tertulis' },
    region: { type: 'string', description: 'Wilayah/daerah pemberlakuan bila tertulis' },
    academicYear: { type: 'string', description: 'Contoh: 2026/2027' },
    schoolYearStart: { type: 'string', description: 'Tanggal YYYY-MM-DD atau string kosong jika tidak tertulis' },
    schoolYearEnd: { type: 'string', description: 'Tanggal YYYY-MM-DD atau string kosong jika tidak tertulis' },
    pageCount: { type: 'integer', description: 'Perkiraan jumlah halaman atau sheet yang terbaca' },
    summary: { type: 'string', description: 'Ringkasan singkat isi kalender pendidikan yang terbaca' },
    semesters: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          semester: { type: 'string', enum: ['Ganjil', 'Genap'] },
          startDate: { type: 'string', description: 'YYYY-MM-DD atau kosong' },
          endDate: { type: 'string', description: 'YYYY-MM-DD atau kosong' },
        },
        required: ['semester', 'startDate', 'endDate'],
      },
    },
    events: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          name: { type: 'string' },
          startDate: { type: 'string', description: 'YYYY-MM-DD atau string kosong jika tidak terbaca' },
          endDate: { type: 'string', description: 'YYYY-MM-DD atau string kosong jika tidak terbaca' },
          category: { type: 'string', enum: [...CALENDAR_DETAIL_CATEGORIES] },
          description: { type: 'string' },
          semester: { type: 'string', enum: ['Ganjil', 'Genap', 'Tahunan'] },
          sourcePage: { type: 'integer', description: 'Nomor halaman atau sheet (1-indexed), 0 jika tidak diketahui' },
          sourceQuote: { type: 'string', description: 'Kutipan singkat baris asli dari dokumen sebagai bukti' },
          confidence: { type: 'number', description: 'Tingkat keyakinan 0 sampai 1' },
          impactLevel: { type: 'string', enum: ['none', 'partial', 'full'] },
          verificationStatus: { type: 'string', enum: ['ok', 'needs_verification', 'conflict'] },
        },
        required: [
          'name',
          'startDate',
          'endDate',
          'category',
          'semester',
          'sourcePage',
          'confidence',
          'impactLevel',
          'verificationStatus',
        ],
      },
    },
    conflicts: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          message: { type: 'string' },
          sourcePage: { type: 'integer' },
        },
        required: ['message'],
      },
    },
    warnings: {
      type: 'array',
      items: { type: 'string' },
    },
  },
  required: ['academicYear', 'summary', 'semesters', 'events', 'conflicts', 'warnings'],
};

function createAiClient(): GoogleGenAI | null {
  const apiKey = process.env.GEMINI_API_KEY?.trim();
  if (!apiKey) return null;
  return new GoogleGenAI({
    apiKey,
    httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
  });
}

function getFileExt(fileName: string): string {
  const parts = fileName.toLowerCase().split('.');
  return parts.length > 1 ? parts[parts.length - 1] : '';
}

function isValidYmd(v: unknown): string {
  if (typeof v !== 'string') return '';
  const trimmed = v.trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(trimmed) ? trimmed : '';
}

async function extractSpreadsheetText(buffer: Buffer): Promise<{ text: string; sheetCount: number }> {
  const workbook = XLSX.read(buffer, { type: 'buffer', cellDates: true });
  const sections: string[] = [];
  workbook.SheetNames.forEach((sheetName, idx) => {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) return;
    const csv = XLSX.utils.sheet_to_csv(sheet, { dateNF: 'yyyy-mm-dd', blankrows: false });
    if (csv.trim()) {
      sections.push(`=== SHEET ${idx + 1}: ${sheetName} ===\n${csv.slice(0, 12000)}`);
    }
  });
  return {
    text: sections.join('\n\n').slice(0, 48000),
    sheetCount: workbook.SheetNames.length,
  };
}

interface CalendarAnalysisPayload {
  fileName: string;
  mimeType: string;
  base64Data: string;
  academicYearHint: string;
  semesterHint: string;
}

type CalendarJobResult =
  | { ok: true; statusCode: 200; data: Record<string, unknown> }
  | { ok: false; statusCode: number; error: string };

interface CalendarJobRecord {
  id: string;
  status: 'processing' | 'done' | 'error';
  createdAt: number;
  finishedAt?: number;
  statusCode?: number;
  data?: Record<string, unknown>;
  error?: string;
}

const CALENDAR_JOBS = new Map<string, CalendarJobRecord>();
const CALENDAR_JOB_TTL_MS = 15 * 60 * 1000;
const MAX_CALENDAR_JOBS = 30;

function pruneCalendarJobs() {
  const now = Date.now();
  for (const [id, job] of CALENDAR_JOBS.entries()) {
    if (now - job.createdAt > CALENDAR_JOB_TTL_MS) {
      CALENDAR_JOBS.delete(id);
    }
  }
  if (CALENDAR_JOBS.size > MAX_CALENDAR_JOBS) {
    const oldest = Array.from(CALENDAR_JOBS.entries()).sort(
      (a, b) => a[1].createdAt - b[1].createdAt,
    );
    while (CALENDAR_JOBS.size > MAX_CALENDAR_JOBS && oldest.length > 0) {
      const [removeId] = oldest.shift()!;
      CALENDAR_JOBS.delete(removeId);
    }
  }
}

function parseCalendarRequestBody(body: Record<string, unknown>): {
  ok: true;
  payload: CalendarAnalysisPayload;
  rawBuffer: Buffer;
  ext: string;
} | { ok: false; statusCode: number; error: string } {
  const fileName = String(body.fileName ?? '').trim().slice(0, 200);
  const mimeType = String(body.mimeType ?? '').trim().slice(0, 120);
  const base64Data =
    typeof body.base64Data === 'string' && body.base64Data.trim()
      ? body.base64Data.trim()
      : typeof body.fileBase64 === 'string'
        ? body.fileBase64.trim()
        : '';
  const academicYearHint = String(body.academicYearHint ?? '').trim().slice(0, 20);
  const semesterHint = String(body.semesterHint ?? '').trim().slice(0, 20);

  if (!fileName || !base64Data) {
    return {
      ok: false,
      statusCode: 400,
      error: 'Dokumen tidak lengkap. Silakan pilih ulang file Kalender Pendidikan.',
    };
  }

  const ext = getFileExt(fileName);
  if (!ALLOWED_EXTS.has(ext)) {
    return {
      ok: false,
      statusCode: 415,
      error: `Format file ".${ext || '?'}" tidak didukung. Gunakan PDF, DOCX, XLSX, XLS, CSV, JPG, atau PNG.`,
    };
  }

  const rawBuffer = Buffer.from(base64Data, 'base64');
  if (rawBuffer.length === 0) {
    return {
      ok: false,
      statusCode: 400,
      error: 'Isi file kosong atau rusak. Silakan unggah ulang dokumen.',
    };
  }
  if (rawBuffer.length > MAX_UPLOAD_BYTES) {
    return {
      ok: false,
      statusCode: 413,
      error: 'Ukuran file melebihi batas maksimal 10 MB.',
    };
  }

  return {
    ok: true,
    payload: { fileName, mimeType, base64Data, academicYearHint, semesterHint },
    rawBuffer,
    ext,
  };
}

async function executeCalendarAnalysis(
  ai: GoogleGenAI,
  payload: CalendarAnalysisPayload,
  rawBuffer: Buffer,
  ext: string,
): Promise<CalendarJobResult> {
  const { fileName, mimeType, base64Data, academicYearHint, semesterHint } = payload;

  const systemInstruction = [
    'Anda adalah AI Calendar Analyzer untuk EduLog Pro (Kurikulum Merdeka Indonesia).',
    'Tugas Anda HANYA membaca, mengekstrak, mengklasifikasikan tanggal/kegiatan, menandai konflik, dan menyebutkan bukti halaman/sheet sumber.',
    'DILARANG KERAS mengarang tanggal libur nasional, awal/akhir semester, atau kegiatan yang tidak tertulis di dokumen.',
    'Jika suatu tanggal tidak terbaca atau ambigu, kosongkan startDate/endDate ("") dan beri verificationStatus="needs_verification".',
    'Jika terdapat dua informasi tanggal yang saling bertentangan, beri verificationStatus="conflict" dan cantumkan di array conflicts.',
    'Gunakan impactLevel: "full" untuk libur penuh/ujian penuh yang meniadakan KBM reguler, "partial" untuk kegiatan sebagian hari, "none" untuk kegiatan yang tidak mengurangi JP.',
    'Jangan melakukan penghitungan jumlah minggu efektif atau total JP — perhitungan aritmetika dilakukan oleh mesin aplikasi.',
    'Seluruh deskripsi, ringkasan, konflik, dan peringatan wajib dalam Bahasa Indonesia baku dan ringkas.',
  ].join('\n');

  const basePrompt = [
    `Dokumen: ${fileName}`,
    academicYearHint ? `Petunjuk Tahun Pelajaran dari Admin: ${academicYearHint}` : '',
    semesterHint ? `Petunjuk Semester dari Admin: ${semesterHint}` : '',
    'Ekstrak seluruh informasi kalender pendidikan resmi dari dokumen ini ke dalam format JSON sesuai skema: instansi penerbit, wilayah, tahun pelajaran, rentang semester ganjil/genap, seluruh kegiatan (hari pertama masuk, hari belajar efektif, libur nasional, libur keagamaan, libur daerah, libur sekolah/semester, asesmen, ujian, kegiatan sekolah, pembagian rapor, kegiatan lainnya), konflik data, dan peringatan keterbacaan.',
  ]
    .filter(Boolean)
    .join('\n');

  type InputBlock =
    | { type: 'text'; text: string }
    | { type: 'image'; mime_type: string; data: string }
    | { type: 'document'; mime_type: string; data: string };

  const inputBlocks: InputBlock[] = [];
  let detectedPageCount = 0;

  if (ext === 'pdf') {
    inputBlocks.push({
      type: 'document',
      mime_type: 'application/pdf',
      data: base64Data,
    });
    inputBlocks.push({
      type: 'text',
      text: `${basePrompt}\nCatatan: PDF dapat berupa teks digital maupun hasil scan/gambar. Baca seluruh halaman secara visual dan cantumkan sourcePage (1-indexed).`,
    });
  } else if (ext === 'jpg' || ext === 'jpeg' || ext === 'png') {
    const imgMime = ext === 'png' ? 'image/png' : 'image/jpeg';
    detectedPageCount = 1;
    inputBlocks.push({
      type: 'image',
      mime_type: mimeType.startsWith('image/') ? mimeType : imgMime,
      data: base64Data,
    });
    inputBlocks.push({
      type: 'text',
      text: `${basePrompt}\nCatatan: Dokumen adalah gambar kalender pendidikan. Lakukan OCR teliti dan isi sourcePage = 1.`,
    });
  } else if (ext === 'docx') {
    const extracted = await mammoth.extractRawText({ buffer: rawBuffer });
    const text = (extracted.value || '').trim().slice(0, 48000);
    if (!text) {
      return {
        ok: false,
        statusCode: 422,
        error:
          'Dokumen DOCX tidak memiliki teks yang dapat dibaca (kemungkinan berisi gambar scan). Konversi ke PDF atau JPG lalu unggah ulang.',
      };
    }
    detectedPageCount = 1;
    inputBlocks.push({
      type: 'text',
      text: `${basePrompt}\n\n=== ISI TEKS DOKUMEN DOCX ===\n${text}`,
    });
  } else if (ext === 'xlsx' || ext === 'xls') {
    const sheetRes = await extractSpreadsheetText(rawBuffer);
    if (!sheetRes.text.trim()) {
      return {
        ok: false,
        statusCode: 422,
        error: 'File spreadsheet tidak memiliki sel teks/tanggal yang dapat dibaca.',
      };
    }
    detectedPageCount = sheetRes.sheetCount;
    inputBlocks.push({
      type: 'text',
      text: `${basePrompt}\nCatatan: Gunakan nomor urut sheet (1..${sheetRes.sheetCount}) sebagai nilai sourcePage.\n\n${sheetRes.text}`,
    });
  } else if (ext === 'csv') {
    const csvText = rawBuffer.toString('utf-8').trim().slice(0, 48000);
    if (!csvText) {
      return {
        ok: false,
        statusCode: 422,
        error: 'File CSV kosong atau tidak terbaca.',
      };
    }
    detectedPageCount = 1;
    inputBlocks.push({
      type: 'text',
      text: `${basePrompt}\n\n=== ISI CSV ===\n${csvText}`,
    });
  }

  // Use gemini-3.5-flash-lite for fast structured extraction & OCR (~5–15s vs 50–109s on default high thinking)
  const interaction = await ai.interactions.create({
    model: 'gemini-3.5-flash-lite',
    system_instruction: systemInstruction,
    input: inputBlocks,
    store: false,
    response_format: {
      type: 'text',
      mime_type: 'application/json',
      schema: CALENDAR_ANALYSIS_SCHEMA,
    },
  });

  const rawJson = (interaction.output_text || '').trim();
  if (!rawJson) {
    return {
      ok: false,
      statusCode: 502,
      error:
        'AI tidak mengembalikan hasil analisis. Silakan coba lagi atau periksa kualitas dokumen.',
    };
  }

  let parsed: Record<string, unknown>;
  try {
    parsed = JSON.parse(rawJson) as Record<string, unknown>;
  } catch {
    return {
      ok: false,
      statusCode: 502,
      error:
        'Respons AI tidak dalam format struktur yang valid. Silakan coba analisis ulang.',
    };
  }

  const rawEvents = Array.isArray(parsed.events) ? parsed.events : [];
  const validCatSet = new Set<string>(CALENDAR_DETAIL_CATEGORIES);
  const nowStamp = Date.now().toString(36);
  const events = rawEvents.slice(0, 150).map((item, idx) => {
    const e = (item || {}) as Record<string, unknown>;
    const startDate = isValidYmd(e.startDate);
    const endDate = isValidYmd(e.endDate) || startDate;
    const catRaw = String(e.category ?? 'kegiatan_lainnya');
    const category = validCatSet.has(catRaw) ? catRaw : 'kegiatan_lainnya';
    const impactRaw = String(e.impactLevel ?? 'none');
    const impactLevel =
      impactRaw === 'full' || impactRaw === 'partial' ? impactRaw : 'none';
    const verifRaw = String(e.verificationStatus ?? 'needs_verification');
    const verificationStatus = !startDate
      ? 'needs_verification'
      : verifRaw === 'ok' || verifRaw === 'conflict' || verifRaw === 'needs_verification'
        ? verifRaw
        : 'needs_verification';
    const confNum = Number(e.confidence);
    const confidence = Number.isFinite(confNum)
      ? Math.max(0, Math.min(1, confNum))
      : 0.5;
    const pageNum = Number(e.sourcePage);
    const semRaw = String(e.semester ?? 'Tahunan');
    const semester =
      semRaw === 'Ganjil' || semRaw === 'Genap' ? semRaw : 'Tahunan';
    return {
      id: `ev_ai_${nowStamp}_${idx}`,
      name:
        String(e.name ?? `Kegiatan ${idx + 1}`).trim().slice(0, 140) ||
        `Kegiatan ${idx + 1}`,
      startDate,
      endDate: endDate && startDate && endDate < startDate ? startDate : endDate,
      category,
      description: String(e.description ?? '').trim().slice(0, 300),
      semester,
      sourcePage: Number.isFinite(pageNum) && pageNum > 0 ? Math.round(pageNum) : 0,
      sourceQuote: String(e.sourceQuote ?? '').trim().slice(0, 220),
      confidence,
      impactLevel,
      verificationStatus:
        confidence < 0.65 && verificationStatus === 'ok'
          ? 'needs_verification'
          : verificationStatus,
    };
  });

  const rawSemesters = Array.isArray(parsed.semesters) ? parsed.semesters : [];
  const semesters = rawSemesters
    .map((item) => {
      const s = (item || {}) as Record<string, unknown>;
      const sem = s.semester === 'Genap' ? 'Genap' : 'Ganjil';
      return {
        semester: sem,
        startDate: isValidYmd(s.startDate),
        endDate: isValidYmd(s.endDate),
      };
    })
    .filter((s) => s.startDate || s.endDate);

  const rawConflicts = Array.isArray(parsed.conflicts) ? parsed.conflicts : [];
  const conflicts = rawConflicts
    .slice(0, 30)
    .map((c, idx) => {
      const obj = (c || {}) as Record<string, unknown>;
      return {
        id: `cnf_${nowStamp}_${idx}`,
        message: String(obj.message ?? '').trim().slice(0, 300),
        eventIds: [] as string[],
        sourcePage: Number.isFinite(Number(obj.sourcePage))
          ? Math.round(Number(obj.sourcePage))
          : undefined,
      };
    })
    .filter((c) => c.message.length > 0);

  const rawWarnings = Array.isArray(parsed.warnings) ? parsed.warnings : [];
  const warnings = rawWarnings
    .map((w) => String(w ?? '').trim().slice(0, 250))
    .filter(Boolean)
    .slice(0, 25);

  return {
    ok: true,
    statusCode: 200,
    data: {
      issuerName: String(parsed.issuerName ?? '').trim().slice(0, 160),
      region: String(parsed.region ?? '').trim().slice(0, 120),
      academicYear: String(parsed.academicYear ?? academicYearHint).trim().slice(0, 20),
      schoolYearStart: isValidYmd(parsed.schoolYearStart),
      schoolYearEnd: isValidYmd(parsed.schoolYearEnd),
      pageCount:
        detectedPageCount ||
        (Number.isFinite(Number(parsed.pageCount)) && Number(parsed.pageCount) > 0
          ? Math.round(Number(parsed.pageCount))
          : 1),
      summary: String(parsed.summary ?? '').trim().slice(0, 1200),
      semesters,
      semesterSpans: semesters,
      events,
      conflicts,
      warnings,
    },
  };
}

async function startServer() {
  const app = express();
  const port = Number(process.env.PORT) || 3000;

  // Explicit CORS allowlist for cross-origin static frontend (e.g. GitHub Pages)
  const extraOrigins = String(process.env.ALLOWED_ORIGINS || '')
    .split(',')
    .map((o) => o.trim().replace(/\/+$/, ''))
    .filter(Boolean);
  const allowedOrigins = new Set<string>([
    'https://smpntigagangga-hub.github.io',
    ...extraOrigins,
  ]);
  app.use('/api', (req, res, next) => {
    const origin = String(req.headers.origin || '').replace(/\/+$/, '');
    if (origin && allowedOrigins.has(origin)) {
      res.setHeader('Access-Control-Allow-Origin', origin);
      res.setHeader('Vary', 'Origin');
      res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
      res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
    }
    if (req.method === 'OPTIONS') {
      res.status(204).end();
      return;
    }
    next();
  });

  // Async background job start (prevents HTTP 504 on large/scanned PDFs behind reverse proxies)
  app.post(
    '/api/calendar/analyze/start',
    express.json({ limit: '16mb' }),
    (req, res) => {
      const ai = createAiClient();
      if (!ai) {
        res.status(503).json({
          error:
            'Layanan AI Calendar Analyzer belum dikonfigurasi pada server ini (GEMINI_API_KEY belum tersedia). Anda tetap dapat memasukkan dan menghitung kalender secara manual.',
        });
        return;
      }

      const parsedReq = parseCalendarRequestBody((req.body || {}) as Record<string, unknown>);
      if (!parsedReq.ok) {
        res.status(parsedReq.statusCode).json({ error: parsedReq.error });
        return;
      }

      pruneCalendarJobs();
      const jobId = crypto.randomUUID();
      const job: CalendarJobRecord = {
        id: jobId,
        status: 'processing',
        createdAt: Date.now(),
      };
      CALENDAR_JOBS.set(jobId, job);

      res.status(202).json({ jobId, status: 'processing' });

      // Run analysis asynchronously after sending HTTP 202
      executeCalendarAnalysis(ai, parsedReq.payload, parsedReq.rawBuffer, parsedReq.ext)
        .then((result) => {
          const current = CALENDAR_JOBS.get(jobId);
          if (!current) return;
          current.finishedAt = Date.now();
          if (result.ok) {
            current.status = 'done';
            current.statusCode = 200;
            current.data = result.data;
          } else {
            current.status = 'error';
            current.statusCode = result.statusCode;
            current.error = result.error;
          }
        })
        .catch((err) => {
          console.error('Calendar analyze background error:', err);
          const current = CALENDAR_JOBS.get(jobId);
          if (!current) return;
          current.finishedAt = Date.now();
          current.status = 'error';
          current.statusCode = 500;
          current.error =
            'Gagal menganalisis dokumen kalender dengan AI. Pastikan koneksi stabil dan file tidak rusak, lalu coba kembali.';
        });
    },
  );

  // Fast status polling endpoint (responds in <10ms)
  app.get('/api/calendar/analyze/status/:jobId', (req, res) => {
    pruneCalendarJobs();
    const job = CALENDAR_JOBS.get(req.params.jobId);
    if (!job) {
      res.status(404).json({
        error: 'Sesi analisis tidak ditemukan atau telah kedaluwarsa. Silakan ulangi analisis.',
      });
      return;
    }
    const elapsedMs = (job.finishedAt || Date.now()) - job.createdAt;
    if (job.status === 'processing') {
      res.json({ status: 'processing', elapsedMs });
      return;
    }
    if (job.status === 'done') {
      res.json({ status: 'done', elapsedMs, result: job.data });
      return;
    }
    res.json({
      status: 'error',
      elapsedMs,
      statusCode: job.statusCode || 500,
      error: job.error || 'Gagal menganalisis dokumen kalender.',
    });
  });

  // Synchronous endpoint kept for compatibility (now also using fast gemini-3.5-flash-lite)
  app.post(
    '/api/calendar/analyze',
    express.json({ limit: '16mb' }),
    async (req, res) => {
      try {
        const ai = createAiClient();
        if (!ai) {
          res.status(503).json({
            error:
              'Layanan AI Calendar Analyzer belum dikonfigurasi pada server ini (GEMINI_API_KEY belum tersedia). Anda tetap dapat memasukkan dan menghitung kalender secara manual.',
          });
          return;
        }

        const parsedReq = parseCalendarRequestBody((req.body || {}) as Record<string, unknown>);
        if (!parsedReq.ok) {
          res.status(parsedReq.statusCode).json({ error: parsedReq.error });
          return;
        }

        const result = await executeCalendarAnalysis(
          ai,
          parsedReq.payload,
          parsedReq.rawBuffer,
          parsedReq.ext,
        );
        if (result.ok) {
          res.status(200).json(result.data);
        } else {
          res.status(result.statusCode).json({ error: result.error });
        }
      } catch (err) {
        console.error('Calendar analyze error:', err);
        res.status(500).json({
          error:
            'Gagal menganalisis dokumen kalender dengan AI. Pastikan koneksi stabil dan file tidak rusak, lalu coba kembali.',
        });
      }
    },
  );

  // ===== AI TP–ATP Mapper (Async HTTP 202 + Schema-Validated Gemini Interactions API) =====
  const TP_ELEMENT_MAP_SCHEMA = {
    type: 'object',
    properties: {
      mappings: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            tpId: { type: 'string', description: 'HARUS sama persis dengan tpId input' },
            primaryElementId: { type: 'string', description: 'HARUS sama persis dengan salah satu id elemen input, atau string kosong jika TP tidak relevan dengan CP/elemen' },
            isRelevantToCp: { type: 'boolean', description: 'false jika substansi TP benar-benar tidak sesuai dengan rumusan CP dan elemen yang diberikan guru' },
            secondaryElementIds: { type: 'array', items: { type: 'string' } },
            mainCompetency: { type: 'string', description: 'Kompetensi utama yang dituju' },
            dominantActivity: { type: 'string', description: 'Aktivitas belajar/berbahasa dominan' },
            objectMaterial: { type: 'string', description: 'Objek atau materi yang dipelajari' },
            expectedProduct: { type: 'string', description: 'Produk atau performa peserta didik' },
            indicatorSummary: { type: 'string', description: 'Ringkasan indikator ketercapaian' },
            cpAlignment: { type: 'string', description: 'Hubungan TP dengan rumusan CP' },
            rationale: { type: 'string', description: 'Alasan pedagogis substansial penempatan elemen (bukan sekadar pencocokan kata kunci)' },
            confidenceLevel: { type: 'string', enum: ['tinggi', 'sedang', 'rendah'] },
            confidenceNote: { type: 'string', description: 'Wajib dijelaskan bila keyakinan sedang atau rendah' },
            issues: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  type: {
                    type: 'string',
                    enum: ['unmapped', 'possible_wrong_element', 'too_general', 'dual_competency', 'overlap', 'duplicate', 'weak_cp_link'],
                  },
                  severity: { type: 'string', enum: ['info', 'warning'] },
                  message: { type: 'string' },
                },
                required: ['type', 'severity', 'message'],
              },
            },
          },
          required: ['tpId', 'primaryElementId', 'isRelevantToCp', 'secondaryElementIds', 'mainCompetency', 'dominantActivity', 'rationale', 'confidenceLevel', 'issues'],
        },
      },
      diagnostics: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            type: {
              type: 'string',
              enum: ['unmapped', 'possible_wrong_element', 'too_general', 'dual_competency', 'overlap', 'duplicate', 'weak_cp_link', 'element_empty', 'imbalanced_distribution'],
            },
            severity: { type: 'string', enum: ['info', 'warning'] },
            message: { type: 'string' },
          },
          required: ['type', 'severity', 'message'],
        },
      },
    },
    required: ['mappings', 'diagnostics'],
  };

  const ATP_GENERATE_SCHEMA = {
    type: 'object',
    properties: {
      atpItems: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            elementId: { type: 'string', description: 'HARUS sama persis dengan id elemen input' },
            sourceTpIds: { type: 'array', items: { type: 'string' }, description: 'Array tpId acuan (HARUS berasal dari daftar input)' },
            formulation: { type: 'string', description: 'Rumusan ATP alami, operasional, mengalir, dan TIDAK menyalin kalimat TP mentah' },
            pedagogicalRationale: { type: 'string', description: 'Alasan penempatan urutan & keterkaitan perkembangan belajar' },
            crossElementLink: { type: 'string', description: 'Opsional: rekomendasi keterkaitan lintas elemen tanpa mengubah pemetaan utama' },
            estimatedJp: { type: 'integer', description: 'Estimasi jam pelajaran yang wajar (0 jika tidak yakin)' },
          },
          required: ['elementId', 'sourceTpIds', 'formulation', 'pedagogicalRationale'],
        },
      },
    },
    required: ['atpItems'],
  };

  const ATP_SINGLE_REGEN_SCHEMA = {
    type: 'object',
    properties: {
      formulation: { type: 'string' },
      pedagogicalRationale: { type: 'string' },
      crossElementLink: { type: 'string' },
      estimatedJp: { type: 'integer' },
    },
    required: ['formulation', 'pedagogicalRationale'],
  };

  const ATP_VALIDATE_SCHEMA = {
    type: 'object',
    properties: {
      summary: { type: 'string' },
      checks: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            key: { type: 'string' },
            label: { type: 'string' },
            status: { type: 'string', enum: ['ok', 'warning'] },
            detail: { type: 'string' },
          },
          required: ['key', 'label', 'status', 'detail'],
        },
      },
      recommendations: {
        type: 'array',
        items: { type: 'string' },
      },
    },
    required: ['summary', 'checks', 'recommendations'],
  };

  const MATRIX_ATP_SCHEMA = {
    type: 'object',
    properties: {
      steps: {
        type: 'array',
        description:
          'Daftar 4 sampai 8 langkah ATP mendalam yang mengacu kuat pada seluruh TP dan indikator, diurutkan secara logis dari mudah ke sulit (C1–C2 fondasi -> C3–C4 penerapan/analisis -> C5–C6 evaluasi/kreasi/simpulan), diawali langsung kata kerja operasional aktif tanpa nomor urut dan tanpa frasa "Peserta didik mampu".',
        items: { type: 'string' },
      },
    },
    required: ['steps'],
  };

  const MATRIX_TP_FILTER_SCHEMA = {
    type: 'object',
    properties: {
      summary: {
        type: 'string',
        description: 'Ringkasan singkat (1 kalimat) hasil pemilihan TP yang sesuai elemen pada baris ini.',
      },
      evaluations: {
        type: 'array',
        description: 'Evaluasi untuk SETIAP tpId input tanpa ada yang terlewat.',
        items: {
          type: 'object',
          properties: {
            tpId: { type: 'string', description: 'HARUS persis sama dengan id TP pada input.' },
            isMatch: {
              type: 'boolean',
              description: 'true jika kompetensi utama/aktivitas dominan TP benar-benar sesuai dengan elemen dan CP pada baris ini; false jika lebih cocok ke elemen lain atau tidak relevan.',
            },
            reason: {
              type: 'string',
              description: 'Alasan singkat (maksimal 15 kata) mengapa TP cocok atau tidak cocok dengan elemen.',
            },
          },
          required: ['tpId', 'isMatch', 'reason'],
        },
      },
    },
    required: ['summary', 'evaluations'],
  };

  const ELEMENT_TP_GENERATE_SCHEMA = {
    type: 'object',
    properties: {
      summary: {
        type: 'string',
        description: 'Ringkasan singkat (1 kalimat) TP baru yang dirumuskan AI untuk mengisi kekosongan elemen.',
      },
      generatedTps: {
        type: 'array',
        description: 'Daftar 1 sampai 2 Tujuan Pembelajaran (TP) yang mendalam, spesifik sesuai Elemen, CP, dan Materi Esensial.',
        items: {
          type: 'object',
          properties: {
            description: {
              type: 'string',
              description: 'Rumusan TP lengkap Kurikulum Merdeka (diawali "Peserta didik mampu..."), operasional, terukur, mendalam, dan sesuai persis dengan elemen target (maksimal 500 karakter).',
            },
            indicators: {
              type: 'string',
              description: '2 sampai 3 indikator ketercapaian TP konkret dipisahkan tanda titik koma (;) dari yang mudah ke sulit (maksimal 800 karakter).',
            },
            rationale: {
              type: 'string',
              description: 'Alasan singkat (maksimal 20 kata) mengapa TP ini tepat untuk elemen dan CP baris ini.',
            },
          },
          required: ['description', 'indicators', 'rationale'],
        },
      },
    },
    required: ['summary', 'generatedTps'],
  };

  const LEFTOVER_TP_ASSIGN_SCHEMA = {
    type: 'object',
    properties: {
      summary: {
        type: 'string',
        description: 'Ringkasan singkat (1 kalimat) hasil analisis penempatan sisa TP ke elemen yang paling mendekati.',
      },
      assignments: {
        type: 'array',
        description: 'Rekomendasi elemen paling mendekati untuk setiap TP sisa yang dianalisis.',
        items: {
          type: 'object',
          properties: {
            tpId: {
              type: 'string',
              description: 'Salin persis `id` TP sisa dari input.',
            },
            targetRowId: {
              type: 'string',
              description: 'Salin persis `rowId` baris tabel elemen yang paling mendekati kompetensi TP ini.',
            },
            confidence: {
              type: 'string',
              enum: ['tinggi', 'sedang', 'rendah'],
              description: 'Tingkat kedekatan kompetensi TP dengan elemen tujuan.',
            },
            reason: {
              type: 'string',
              description: 'Alasan pedagogis mendalam dan spesifik (1–2 kalimat, Bahasa Indonesia) mengapa TP ini paling mendekati elemen dan CP tersebut.',
            },
          },
          required: ['tpId', 'targetRowId', 'confidence', 'reason'],
        },
      },
    },
    required: ['summary', 'assignments'],
  };

  const TP_ATP_JOBS = new Map<string, CalendarJobRecord>();
  const pruneTpAtpJobs = () => {
    const now = Date.now();
    for (const [id, job] of TP_ATP_JOBS.entries()) {
      if (now - job.createdAt > CALENDAR_JOB_TTL_MS) {
        TP_ATP_JOBS.delete(id);
      }
    }
    if (TP_ATP_JOBS.size > MAX_CALENDAR_JOBS) {
      const oldest = Array.from(TP_ATP_JOBS.entries()).sort((a, b) => a[1].createdAt - b[1].createdAt);
      while (TP_ATP_JOBS.size > MAX_CALENDAR_JOBS && oldest.length > 0) {
        const [rem] = oldest.shift()!;
        TP_ATP_JOBS.delete(rem);
      }
    }
  };

  const AI_DEEP_MODEL = 'gemini-helium' as const;
  const AI_DEEP_THINKING_CONFIG = { thinking_level: 'high' as const };
  const HUMAN_INDONESIAN_STYLE_RULE = [
    'GAYA BAHASA MANUSIAWI & ANTI-TEMPLATE (WAJIB):',
    '- Tulis seperti guru SMP/MTs Indonesia berpengalaman yang merancang perangkat ajar sungguhan untuk kelasnya sendiri: hangat, jernih, membumi, praktis, dan langsung bisa dipakai di ruang kelas.',
    '- DILARANG menggunakan kalimat klise atau pembuka template AI seperti: "Di era digital saat ini...", "Pada kesempatan kali ini...", "Mari kita bersama-sama...", "Sebagai langkah awal yang sangat penting...", "Dengan penuh semangat...", "memahami secara mendalam", "secara komprehensif", atau paragraf seragam yang bisa ditempel ke materi lain.',
    '- Variasikan struktur kalimat, panjang paragraf, pilihan kata kerja, analogi, dan contoh nyata sehari-hari siswa (lingkungan sekolah, rumah, pergaulan remaja, tradisi/kehidupan lokal Indonesia).',
    '- Setiap butir WAJIB terikat erat pada materi spesifik, kode/deskripsi TP, indikator, mata pelajaran, dan kelas pada input. Jika suatu kalimat masih terdengar cocok bila nama materinya diganti topik lain, tulis ulang sampai benar-benar khas untuk materi ini.',
  ].join('\n');

  const startTpAtpJob = (
    res: express.Response,
    runner: (ai: GoogleGenAI) => Promise<CalendarJobResult>,
  ) => {
    const ai = createAiClient();
    if (!ai) {
      res.status(503).json({
        error:
          'Layanan AI TP–ATP Mapper belum dikonfigurasi pada server ini (GEMINI_API_KEY belum tersedia). Anda tetap dapat memetakan TP dan menyusun ATP secara manual.',
      });
      return;
    }
    pruneTpAtpJobs();
    const jobId = crypto.randomUUID();
    TP_ATP_JOBS.set(jobId, { id: jobId, status: 'processing', createdAt: Date.now() });
    res.status(202).json({ jobId, status: 'processing' });

    runner(ai)
      .then((result) => {
        const current = TP_ATP_JOBS.get(jobId);
        if (!current) return;
        current.finishedAt = Date.now();
        if (result.ok) {
          current.status = 'done';
          current.statusCode = 200;
          current.data = result.data;
        } else {
          current.status = 'error';
          current.statusCode = result.statusCode;
          current.error = result.error;
        }
      })
      .catch((err) => {
        console.error('TP-ATP AI job error:', err);
        const current = TP_ATP_JOBS.get(jobId);
        if (!current) return;
        current.finishedAt = Date.now();
        current.status = 'error';
        current.statusCode = 500;
        current.error = 'Terjadi gangguan saat memproses analisis AI TP–ATP. Silakan coba lagi atau lanjutkan secara manual.';
      });
  };

  app.get('/api/tp-atp/job/:jobId', (req, res) => {
    pruneTpAtpJobs();
    const job = TP_ATP_JOBS.get(req.params.jobId);
    if (!job) {
      res.status(404).json({ error: 'Sesi pemrosesan AI tidak ditemukan atau telah kedaluwarsa. Silakan ulangi.' });
      return;
    }
    const elapsedMs = (job.finishedAt || Date.now()) - job.createdAt;
    if (job.status === 'processing') {
      res.json({ status: 'processing', elapsedMs });
      return;
    }
    if (job.status === 'done') {
      res.json({ status: 'done', elapsedMs, result: job.data });
      return;
    }
    res.json({
      status: 'error',
      elapsedMs,
      statusCode: job.statusCode || 500,
      error: job.error || 'Gagal menjalankan analisis AI TP–ATP.',
    });
  });

  app.post('/api/tp-atp/analyze-elements/start', express.json({ limit: '1mb' }), (req, res) => {
    const body = (req.body || {}) as Record<string, unknown>;
    const subject = String(body.subject ?? 'Umum').trim().slice(0, 120);
    const phase = String(body.phase ?? '').trim().slice(0, 20);
    const className = String(body.className ?? '').trim().slice(0, 80);
    const materialName = String(body.materialName ?? '').trim().slice(0, 200);
    const materialDescription = String(body.materialDescription ?? '').trim().slice(0, 1500);
    const cpText = String(body.cpText ?? '').trim().slice(0, 8000);
    const rawElements = Array.isArray(body.elements) ? body.elements : [];
    const rawTps = Array.isArray(body.tps) ? body.tps : [];

    const elements = rawElements
      .slice(0, 20)
      .map((e) => {
        const obj = (e || {}) as Record<string, unknown>;
        return {
          id: String(obj.id ?? '').trim().slice(0, 160),
          name: String(obj.name ?? '').trim().slice(0, 120),
          description: String(obj.description ?? '').trim().slice(0, 800),
          cpExcerpt: String(obj.cpExcerpt ?? '').trim().slice(0, 600),
        };
      })
      .filter((e) => e.id && e.name);

    const tps = rawTps
      .slice(0, 100)
      .map((t) => {
        const obj = (t || {}) as Record<string, unknown>;
        return {
          id: String(obj.id ?? '').trim().slice(0, 160),
          code: String(obj.code ?? '').trim().slice(0, 40),
          description: String(obj.description ?? '').trim().slice(0, 600),
          material: String(obj.material ?? '').trim().slice(0, 300),
          indicators: String(obj.indicators ?? '').trim().slice(0, 800),
        };
      })
      .filter((t) => t.id && t.description);

    if (elements.length === 0) {
      res.status(400).json({ error: 'Tambahkan minimal 1 elemen CP terlebih dahulu sebelum analisis.' });
      return;
    }
    if (tps.length === 0) {
      res.status(400).json({ error: 'Tidak ada TP yang dipilih untuk dianalisis.' });
      return;
    }

    const allowedElementIds = new Set(elements.map((e) => e.id));
    const allowedTpIds = new Set(tps.map((t) => t.id));

    startTpAtpJob(res, async (ai) => {
      const systemInstruction = [
        'Anda adalah AI TP Element Mapper untuk EduLog Pro, ahli Kurikulum Merdeka Indonesia.',
        'Analisis SUBSTANSI setiap Tujuan Pembelajaran (TP) satu per satu berdasarkan CP dan daftar elemen dinamis yang diberikan guru — DILARANG mengklasifikasikan hanya berdasarkan kecocokan kata kunci!',
        'Pahami: (1) kompetensi utama, (2) aktivitas dominan, (3) objek/materi, (4) produk/performa, (5) indikator ketercapaian, (6) hubungan dengan CP, (7) elemen paling tepat.',
        'Panduan khusus Bahasa Indonesia (jika relevan dengan mata pelajaran & elemen input):',
        '- Menyimak: memahami/mengidentifikasi/menafsirkan/menganalisis/mengevaluasi informasi dari tuturan, diskusi, wawancara, atau sumber lisan.',
        '- Membaca dan Memirsa: memahami informasi tersurat/tersirat, menyimpulkan, menganalisis struktur/kebahasaan, mengevaluasi teks tertulis, gambar, infografik, video, atau teks multimodal.',
        '- Berbicara dan Mempresentasikan: menyampaikan gagasan secara lisan, berpendapat, menceritakan kembali, berdiskusi, berargumentasi, presentasi, menanggapi.',
        '- Menulis: menyusun gagasan tertulis, mengembangkan paragraf, menulis teks sesuai struktur/kaidah, menyunting, merevisi karya tulis.',
        'PENTING: Kata "menganalisis" pada tuturan lisan lebih tepat ke Menyimak, bukan otomatis Membaca! Jika TP memuat >1 keterampilan, pilih SATU elemen utama berdasarkan fokus penilaian dan catat sisanya di secondaryElementIds tanpa menggandakan TP.',
        'Gunakan confidenceLevel: "tinggi" (jelas), "sedang" (terkait >1 elemen — wajib isi confidenceNote), "rendah" (ambigu/kurang jelas — wajib isi confidenceNote). JANGAN cantumkan persentase akurasi palsu.',
        'ATURAN RELEVANSI KETAT (ANTI-PEMAKSAAN):',
        '- JANGAN memaksakan TP masuk ke elemen/CP jika kompetensi TP tidak benar-benar didukung oleh CP dan elemen yang diberikan guru!',
        '- Jika TP tidak relevan dengan CP atau elemen tersebut, set isRelevantToCp: false, primaryElementId: "", tambahkan issue type "weak_cp_link", dan jelaskan alasan objektifnya.',
        '- Jika tidak yakin antara dua elemen, set confidenceLevel: "rendah" atau "sedang", isi confidenceNote, agar guru memverifikasi.',
        'Deteksi masalah: TP terlalu umum, kompetensi ganda tak jelas, tumpang tindih, duplikat, kaitan CP lemah, elemen tanpa TP (jangan buat TP baru!). Jangan memaksa jumlah TP setiap elemen harus sama.',
        'HARUS gunakan tpId dan elementId PERSIS seperti input. DILARANG mengarang CP, mengubah teks TP asli, membuat ID TP baru, atau ID elemen baru.',
        'Seluruh teks dalam Bahasa Indonesia yang alami, jelas, objektif, dan profesional—tanpa kalimat template.',
        HUMAN_INDONESIAN_STYLE_RULE,
      ].join('\n');

      const prompt = JSON.stringify({
        materiPembelajaran: materialName || '(Tidak spesifik)',
        deskripsiMateri: materialDescription || undefined,
        mataPelajaran: subject,
        fase: phase,
        kelas: className,
        cpResmiGuru: cpText || '(Guru belum menempelkan teks CP lengkap)',
        daftarElemen: elements,
        daftarTpYangDianalisis: tps,
      });

      const interaction = await ai.interactions.create({
        model: AI_DEEP_MODEL,
        system_instruction: systemInstruction,
        input: `Analisis mendalam dan petakan seluruh TP berikut ke elemen yang paling tepat:\n${prompt}`,
        generation_config: AI_DEEP_THINKING_CONFIG,
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: TP_ELEMENT_MAP_SCHEMA,
        },
      });

      const rawJson = (interaction.output_text || '').trim();
      if (!rawJson) return { ok: false, statusCode: 502, error: 'AI tidak mengembalikan hasil pemetaan.' };
      let parsed: Record<string, unknown>;
      try {
        parsed = JSON.parse(rawJson) as Record<string, unknown>;
      } catch {
        return { ok: false, statusCode: 502, error: 'Format respons AI tidak valid. Silakan coba analisis ulang.' };
      }

      const rawMappings = Array.isArray(parsed.mappings) ? parsed.mappings : [];
      const mappings = rawMappings
        .map((m) => {
          const obj = (m || {}) as Record<string, unknown>;
          const tpId = String(obj.tpId ?? '').trim();
          if (!allowedTpIds.has(tpId)) return null;
          const isRelevantRaw = obj.isRelevantToCp !== false;
          const primaryRaw = String(obj.primaryElementId ?? '').trim();
          const primaryElementId = isRelevantRaw && allowedElementIds.has(primaryRaw) ? primaryRaw : '';
          const isRelevantToCp = isRelevantRaw && Boolean(primaryElementId);
          const secIds = Array.isArray(obj.secondaryElementIds)
            ? Array.from(
                new Set(
                  obj.secondaryElementIds
                    .map((s) => String(s ?? '').trim())
                    .filter((s) => allowedElementIds.has(s) && s !== primaryElementId),
                ),
              ).slice(0, 5)
            : [];
          const confRaw = String(obj.confidenceLevel ?? 'sedang');
          const confidenceLevel =
            !primaryElementId
              ? 'rendah'
              : confRaw === 'tinggi' || confRaw === 'sedang' || confRaw === 'rendah'
                ? confRaw
                : 'sedang';
          const issues = Array.isArray(obj.issues) ? obj.issues.slice(0, 8) : [];
          return {
            tpId,
            primaryElementId,
            isRelevantToCp,
            secondaryElementIds: secIds,
            mainCompetency: String(obj.mainCompetency ?? '').trim().slice(0, 240),
            dominantActivity: String(obj.dominantActivity ?? '').trim().slice(0, 240),
            objectMaterial: String(obj.objectMaterial ?? '').trim().slice(0, 240),
            expectedProduct: String(obj.expectedProduct ?? '').trim().slice(0, 240),
            indicatorSummary: String(obj.indicatorSummary ?? '').trim().slice(0, 300),
            cpAlignment: String(obj.cpAlignment ?? '').trim().slice(0, 300),
            rationale: String(obj.rationale ?? '').trim().slice(0, 700),
            confidenceLevel,
            confidenceNote: String(obj.confidenceNote ?? '').trim().slice(0, 350),
            issues,
          };
        })
        .filter((x): x is NonNullable<typeof x> => Boolean(x));

      const rawDiagnostics = Array.isArray(parsed.diagnostics) ? parsed.diagnostics : [];
      const diagnostics = rawDiagnostics
        .slice(0, 30)
        .map((d, idx) => {
          const obj = (d || {}) as Record<string, unknown>;
          return {
            id: `diag_ai_${Date.now().toString(36)}_${idx}`,
            type: String(obj.type ?? 'too_general'),
            severity: obj.severity === 'warning' ? 'warning' : 'info',
            message: String(obj.message ?? '').trim().slice(0, 350),
          };
        })
        .filter((d) => d.message.length > 0);

      return { ok: true, statusCode: 200, data: { mappings, diagnostics } };
    });
  });

  app.post('/api/tp-atp/generate-atp/start', express.json({ limit: '1mb' }), (req, res) => {
    const body = (req.body || {}) as Record<string, unknown>;
    const subject = String(body.subject ?? 'Umum').trim().slice(0, 120);
    const phase = String(body.phase ?? '').trim().slice(0, 20);
    const className = String(body.className ?? '').trim().slice(0, 80);
    const materialName = String(body.materialName ?? '').trim().slice(0, 200);
    const materialDescription = String(body.materialDescription ?? '').trim().slice(0, 1500);
    const cpText = String(body.cpText ?? '').trim().slice(0, 8000);
    const scope = String(body.scope ?? 'all').trim().slice(0, 160);
    const depthLevel = String(body.depthLevel ?? 'standar');
    const languageStyle = String(body.languageStyle ?? 'operasional');
    const rawElements = Array.isArray(body.elements) ? body.elements : [];
    const rawMappedTps = Array.isArray(body.mappedTps) ? body.mappedTps : [];

    const elements = rawElements
      .slice(0, 20)
      .map((e) => {
        const obj = (e || {}) as Record<string, unknown>;
        return {
          id: String(obj.id ?? '').trim().slice(0, 160),
          name: String(obj.name ?? '').trim().slice(0, 120),
          description: String(obj.description ?? '').trim().slice(0, 600),
        };
      })
      .filter((e) => e.id && e.name);

    const mappedTps = rawMappedTps
      .slice(0, 100)
      .map((t) => {
        const obj = (t || {}) as Record<string, unknown>;
        return {
          tpId: String(obj.tpId ?? '').trim().slice(0, 160),
          tpCode: String(obj.tpCode ?? '').trim().slice(0, 40),
          tpDescription: String(obj.tpDescription ?? '').trim().slice(0, 600),
          primaryElementId: String(obj.primaryElementId ?? '').trim().slice(0, 160),
          mainCompetency: String(obj.mainCompetency ?? '').trim().slice(0, 200),
          timeAllocation: Number(obj.timeAllocation) || 0,
        };
      })
      .filter((t) => t.tpId && t.tpDescription && t.primaryElementId);

    const targetTps = scope === 'all' ? mappedTps : mappedTps.filter((t) => t.primaryElementId === scope);
    if (targetTps.length === 0) {
      res.status(400).json({ error: 'Tidak ada TP yang sudah dipetakan pada elemen yang dipilih.' });
      return;
    }

    const allowedElementIds = new Set(elements.map((e) => e.id));
    const elNameMap = new Map(elements.map((e) => [e.id, e.name]));
    const allowedTpMap = new Map(targetTps.map((t) => [t.tpId, t]));

    startTpAtpJob(res, async (ai) => {
      const styleGuide =
        languageStyle === 'sederhana'
          ? 'Bahasa sederhana, lugas, mudah dipahami guru maupun siswa.'
          : languageStyle === 'formal_akademik'
            ? 'Bahasa formal-akademik Kurikulum Merdeka yang tetap jernih dan tidak bertele-tele.'
            : 'Bahasa operasional yang mengalir, berorientasi proses kompetensi nyata peserta didik.';
      const depthGuide =
        depthLevel === 'ringkas'
          ? 'Rumusan ringkas (1 kalimat padat per alur).'
          : depthLevel === 'mendalam'
            ? 'Rumusan mendalam yang menampakkan konteks, proses berpikir, dan koneksi kompetensi (1–2 kalimat kaya).'
            : 'Rumusan standar (1–2 kalimat jernih dan seimbang).';

      const systemInstruction = [
        'Anda adalah AI ATP Generator untuk EduLog Pro, pakar penyusunan Alur Tujuan Pembelajaran Kurikulum Merdeka.',
        'Susun ATP yang mendalam, mengacu kuat pada setiap TP sumber, dan berurutan secara logis dari MUDAH ke SULIT (LOTS → MOTS → HOTS / Taksonomi Bloom revisi C1–C2 → C3–C4 → C5–C6).',
        'PRINSIP MUTLAK:',
        '1. Setiap TP yang dipetakan harus terwakili substansi, objek materi, dan tingkat kompetensinya secara nyata. Jangan melenceng atau mengabaikan TP tertentu.',
        '2. Urutkan alur secara progresif dan logis: mulai dari pengenalan konsep/pemahaman dasar (C1–C2), lanjut ke penerapan atau analisis unsur/hubungan/bukti (C3–C4), hingga evaluasi, penyimpulan mendalam, atau penciptaan/presentasi karya (C5–C6).',
        '3. Olah kalimat secara mendalam, alami, dan berorientasi PROSES — gambarkan aktivitas belajar, aspek materi spesifik yang ditelaah, dan bentuk penalaran atau hasil belajar peserta didik (bukan salinan mentah kalimat TP).',
        '4. Contoh mutu: Jika TP berbunyi "Peserta didik mampu mengidentifikasi informasi tersurat dan tersirat dalam teks deskripsi", rumusan ATP mengarah pada proses seperti: "Peserta didik menelusuri gagasan dan detail penting dalam teks deskripsi, membedakan informasi tersurat dari makna tersirat berdasarkan petunjuk konteks, lalu merangkum gambaran utuh objek yang dideskripsikan."',
        '5. Hindari pengulangan kata kerja yang monoton dan hindari melompat langsung ke tugas sulit tanpa tahapan prasyarat yang jelas.',
        '6. Pertahankan makna dan kompetensi utama TP; DILARANG menambah kompetensi di luar dukungan CP/TP.',
        '7. Anda BOLEH memecah 1 TP kompleks menjadi 2 tahap alur berurutan (mudah/prasyarat → sulit/puncak) dengan tpId sumber yang sama, atau menggabungkan 2 TP yang erat bila logis secara pedagogis.',
        '8. Setiap item wajib mencantumkan elementId & sourceTpIds PERSIS dari input. JANGAN buat TP baru.',
        '9. Rekomendasi lintas elemen dicatat di crossElementLink tanpa mengubah pemetaan utama TP.',
        `Gaya bahasa: ${styleGuide}`,
        `Kedalaman: ${depthGuide}`,
        HUMAN_INDONESIAN_STYLE_RULE,
      ].join('\n');

      const prompt = JSON.stringify({
        materiPembelajaran: materialName || '(Tidak spesifik)',
        deskripsiMateri: materialDescription || undefined,
        mataPelajaran: subject,
        fase: phase,
        kelas: className,
        cpResmiGuru: cpText,
        elemen: scope === 'all' ? elements : elements.filter((e) => e.id === scope),
        tpTerpetakan: targetTps,
      });

      const interaction = await ai.interactions.create({
        model: AI_DEEP_MODEL,
        system_instruction: systemInstruction,
        input: `Susun Alur Tujuan Pembelajaran (ATP) yang runtut, alami, tidak template, dan operasional berdasarkan data berikut:\n${prompt}`,
        generation_config: AI_DEEP_THINKING_CONFIG,
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: ATP_GENERATE_SCHEMA,
        },
      });

      const rawJson = (interaction.output_text || '').trim();
      if (!rawJson) return { ok: false, statusCode: 502, error: 'AI tidak mengembalikan rumusan ATP.' };
      let parsed: Record<string, unknown>;
      try {
        parsed = JSON.parse(rawJson) as Record<string, unknown>;
      } catch {
        return { ok: false, statusCode: 502, error: 'Respons ATP dari AI tidak valid. Silakan coba lagi.' };
      }

      const rawItems = Array.isArray(parsed.atpItems) ? parsed.atpItems : [];
      const atpItems = rawItems
        .slice(0, 120)
        .map((it) => {
          const obj = (it || {}) as Record<string, unknown>;
          const srcIds = Array.isArray(obj.sourceTpIds)
            ? Array.from(new Set(obj.sourceTpIds.map((id) => String(id).trim()).filter((id) => allowedTpMap.has(id))))
            : [];
          if (srcIds.length === 0) return null;
          const fallbackEl = allowedTpMap.get(srcIds[0])!.primaryElementId;
          const rawEl = String(obj.elementId ?? '').trim();
          const elementId = allowedElementIds.has(rawEl) ? rawEl : fallbackEl;
          const formulation = String(obj.formulation ?? '').trim().slice(0, 1000);
          if (!formulation) return null;
          const jpNum = Number(obj.estimatedJp);
          return {
            elementId,
            elementName: elNameMap.get(elementId) || 'Elemen',
            sourceTpIds: srcIds,
            sourceTpCodes: srcIds.map((id) => allowedTpMap.get(id)!.tpCode),
            formulation,
            pedagogicalRationale: String(obj.pedagogicalRationale ?? '').trim().slice(0, 600),
            crossElementLink: String(obj.crossElementLink ?? '').trim().slice(0, 300),
            estimatedJp: Number.isFinite(jpNum) && jpNum > 0 ? Math.min(200, Math.round(jpNum)) : undefined,
          };
        })
        .filter((x): x is NonNullable<typeof x> => Boolean(x));

      if (atpItems.length === 0) {
        return { ok: false, statusCode: 502, error: 'AI tidak menghasilkan butir ATP yang valid dengan referensi TP sumber.' };
      }
      return { ok: true, statusCode: 200, data: { atpItems } };
    });
  });

  app.post('/api/tp-atp/regenerate-single-atp/start', express.json({ limit: '512kb' }), (req, res) => {
    const body = (req.body || {}) as Record<string, unknown>;
    const subject = String(body.subject ?? '').trim().slice(0, 120);
    const phase = String(body.phase ?? '').trim().slice(0, 20);
    const cpText = String(body.cpText ?? '').trim().slice(0, 6000);
    const elementName = String(body.elementName ?? '').trim().slice(0, 120);
    const materialName = String(body.materialName ?? '').trim().slice(0, 200);
    const sourceTps = Array.isArray(body.sourceTps) ? body.sourceTps.slice(0, 10) : [];
    const currentFormulation = String(body.currentFormulation ?? '').trim().slice(0, 1000);
    const languageStyle = String(body.languageStyle ?? 'operasional');
    const depthLevel = String(body.depthLevel ?? 'standar');
    const note = String(body.note ?? '').trim().slice(0, 400);

    if (sourceTps.length === 0) {
      res.status(400).json({ error: 'Butir ATP harus memiliki minimal satu TP acuan.' });
      return;
    }

    startTpAtpJob(res, async (ai) => {
      const interaction = await ai.interactions.create({
        model: AI_DEEP_MODEL,
        system_instruction: [
          'Perbarui SATU rumusan ATP agar lugas, alami, jelas, berorientasi pada PROSES pembelajaran peserta didik, dan TIDAK sekadar menyalin atau mengganti sinonim kalimat TP sumber. Pertahankan kompetensi utama TP dan kesetiaan pada CP serta materi.',
          HUMAN_INDONESIAN_STYLE_RULE,
        ].join('\n'),
        input: JSON.stringify({
          materiPembelajaran: materialName || undefined,
          mataPelajaran: subject,
          fase: phase,
          elemen: elementName,
          cp: cpText,
          tpSumber: sourceTps,
          rumusanSebelumnya: currentFormulation,
          gayaBahasa: languageStyle,
          kedalaman: depthLevel,
          arahanGuru: note,
        }),
        generation_config: AI_DEEP_THINKING_CONFIG,
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: ATP_SINGLE_REGEN_SCHEMA,
        },
      });
      const rawJson = (interaction.output_text || '').trim();
      if (!rawJson) return { ok: false, statusCode: 502, error: 'AI tidak mengembalikan pembaruan rumusan ATP.' };
      try {
        const parsed = JSON.parse(rawJson) as Record<string, unknown>;
        return {
          ok: true,
          statusCode: 200,
          data: {
            formulation: String(parsed.formulation ?? '').trim().slice(0, 1000),
            pedagogicalRationale: String(parsed.pedagogicalRationale ?? '').trim().slice(0, 600),
            crossElementLink: String(parsed.crossElementLink ?? '').trim().slice(0, 300),
            estimatedJp: Number.isFinite(Number(parsed.estimatedJp)) && Number(parsed.estimatedJp) > 0
              ? Math.min(200, Math.round(Number(parsed.estimatedJp)))
              : undefined,
          },
        };
      } catch {
        return { ok: false, statusCode: 502, error: 'Respons AI tidak valid.' };
      }
    });
  });

  app.post('/api/tp-atp/validate-atp/start', express.json({ limit: '1mb' }), (req, res) => {
    const body = (req.body || {}) as Record<string, unknown>;
    const subject = String(body.subject ?? '').trim().slice(0, 120);
    const phase = String(body.phase ?? '').trim().slice(0, 20);
    const cpText = String(body.cpText ?? '').trim().slice(0, 8000);
    const elements = Array.isArray(body.elements) ? body.elements.slice(0, 20) : [];
    const tpMappings = Array.isArray(body.tpMappings) ? body.tpMappings.slice(0, 100) : [];
    const atpItems = Array.isArray(body.atpItems) ? body.atpItems.slice(0, 120) : [];

    if (atpItems.length === 0) {
      res.status(400).json({ error: 'Belum ada butir ATP untuk diperiksa.' });
      return;
    }

    startTpAtpJob(res, async (ai) => {
      const systemInstruction = [
        'Anda adalah validator kualitas Alur Tujuan Pembelajaran (ATP) Kurikulum Merdeka untuk EduLog Pro.',
        'Lakukan TEPAT 10 pemeriksaan berikut:',
        '1. cp_alignment — Kesesuaian dengan CP',
        '2. tp_link — Keterkaitan dengan TP sumber',
        '3. element_fit — Ketepatan elemen',
        '4. sequence_logic — Kelogisan urutan',
        '5. continuity — Kesinambungan antartujuan',
        '6. clarity — Kejelasan kompetensi',
        '7. measurability — Keterukuran pencapaian',
        '8. complexity — Kewajaran kompleksitas',
        '9. redundancy — Tidak ada pengulangan yang tidak diperlukan',
        '10. no_unsupported — Tidak ada kompetensi baru tanpa dasar CP/TP',
        'JANGAN pernah menyatakan ATP sudah "100% sempurna" atau "resmi" — tekankan bahwa keputusan akhir tetap berada pada guru.',
        'Gunakan Bahasa Indonesia yang jernih, objektif, membumi, dan konstruktif—sebutkan contoh nyata dari butir ATP yang dinilai.',
        HUMAN_INDONESIAN_STYLE_RULE,
      ].join('\n');

      const interaction = await ai.interactions.create({
        model: AI_DEEP_MODEL,
        system_instruction: systemInstruction,
        input: JSON.stringify({
          mataPelajaran: subject,
          fase: phase,
          cp: cpText,
          elemen: elements,
          tpSumber: tpMappings,
          daftarAtp: atpItems,
        }),
        generation_config: AI_DEEP_THINKING_CONFIG,
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: ATP_VALIDATE_SCHEMA,
        },
      });

      const rawJson = (interaction.output_text || '').trim();
      if (!rawJson) return { ok: false, statusCode: 502, error: 'AI tidak mengembalikan laporan validasi ATP.' };
      try {
        const parsed = JSON.parse(rawJson) as Record<string, unknown>;
        const checks = Array.isArray(parsed.checks)
          ? parsed.checks.slice(0, 12).map((c) => {
              const obj = (c || {}) as Record<string, unknown>;
              return {
                key: String(obj.key ?? 'check').slice(0, 40),
                label: String(obj.label ?? 'Pemeriksaan').slice(0, 120),
                status: obj.status === 'ok' ? 'ok' : 'warning',
                detail: String(obj.detail ?? '').slice(0, 400),
              };
            })
          : [];
        const recommendations = Array.isArray(parsed.recommendations)
          ? parsed.recommendations.map((r) => String(r ?? '').trim().slice(0, 300)).filter(Boolean).slice(0, 10)
          : [];
        return {
          ok: true,
          statusCode: 200,
          data: {
            checkedAt: new Date().toISOString(),
            summary: String(parsed.summary ?? '').trim().slice(0, 600),
            checks,
            recommendations,
          },
        };
      } catch {
        return { ok: false, statusCode: 502, error: 'Respons validasi AI tidak valid.' };
      }
    });
  });

  app.post('/api/tp-atp/generate-matrix-atp/start', express.json({ limit: '512kb' }), (req, res) => {
    const body = (req.body || {}) as Record<string, unknown>;
    const subject = String(body.subject ?? 'Umum').trim().slice(0, 120);
    const phase = String(body.phase ?? '').trim().slice(0, 20);
    const className = String(body.className ?? '').trim().slice(0, 80);
    const element = String(body.element ?? '').trim().slice(0, 160);
    const cpText = String(body.cpText ?? '').trim().slice(0, 4000);
    const materialNames = Array.isArray(body.materialNames)
      ? body.materialNames.map((m) => String(m ?? '').trim().slice(0, 200)).filter(Boolean).slice(0, 20)
      : [];
    const materialDescriptions = Array.isArray(body.materialDescriptions)
      ? body.materialDescriptions.map((m) => String(m ?? '').trim().slice(0, 800)).filter(Boolean).slice(0, 10)
      : [];
    const rawTps = Array.isArray(body.tps) ? body.tps : [];
    const tps = rawTps
      .slice(0, 40)
      .map((t) => {
        const obj = (t || {}) as Record<string, unknown>;
        return {
          code: String(obj.code ?? '').trim().slice(0, 40),
          description: String(obj.description ?? '').trim().slice(0, 600),
          indicators: String(obj.indicators ?? '').trim().slice(0, 400),
        };
      })
      .filter((t) => t.description.length > 0);
    const desiredCountRaw = Number(body.desiredCount);
    const desiredCount = Number.isFinite(desiredCountRaw)
      ? Math.max(3, Math.min(10, Math.round(desiredCountRaw)))
      : Math.max(4, Math.min(8, tps.length > 0 ? tps.length + 3 : 5));

    if (!element && !cpText && materialNames.length === 0 && tps.length === 0) {
      res.status(400).json({ error: 'Isi Elemen, CP, Materi Esensial, atau TP terlebih dahulu sebelum menghasilkan ATP.' });
      return;
    }

    startTpAtpJob(res, async (ai) => {
      const systemInstruction = [
        'Anda adalah pakar penyusunan Alur Tujuan Pembelajaran (ATP) Kurikulum Merdeka untuk aplikasi EduLog Pro.',
        'Tugas Anda: menyusun langkah-langkah ATP pada SATU baris tabel CP–TP–ATP dengan pembagian peran yang TEGAS:',
        '1. ACUAN ISI = SELURUH TP TERPILIH (`tpTerkait`) beserta indikatornya — BUKAN mengarang kompetensi baru di luar TP terpilih.',
        '2. URUTAN = LOGIS DARI YANG TERMUDAH KE YANG TERSULIT (scaffolding Taksonomi Bloom revisi: LOTS → MOTS → HOTS / C1–C2 → C3–C4 → C5–C6).',
        '3. BAHASA PROSES = DISESUAIKAN DENGAN `elemen` baris ini (modalitas, media, dan bentuk aktivitas belajar proses mengikuti karakter Elemen!).',
        'ATURAN WAJIB:',
        `1. Hasilkan sekitar ${desiredCount} langkah berurutan (rentang 4–10 langkah sesuai jumlah dan keluasan TP terpilih). Pastikan SELURUH substansi, objek materi, dan indikator dari setiap TP di \`tpTerkait\` terakomodasi tanpa ada yang terlewat.`,
        '2. URUTAN WAJIB DARI MUDAH KE SULIT:',
        '   - Tahap Awal (C1–C2 · Mudah / Fondasi): mengenali konteks, memahami konsep dasar, fungsi, struktur, atau menemukan informasi tersurat/eksplisit dari materi pada TP.',
        '   - Tahap Tengah (C3–C4 · Sedang / Pendalaman): menerapkan konsep, mengklasifikasikan, membandingkan, menghubungkan antarunsur, menelaah struktur/kaidah/argumen/data sesuai tuntutan TP.',
        '   - Tahap Akhir (C5–C6 · Sulit / Penguasaan): mengevaluasi secara kritis, menyimpulkan pesan/makna tersirat, merumuskan gagasan utuh, atau menghasilkan/menyunting/mempresentasikan sesuai puncak tuntutan TP terpilih.',
        '   Jika suatu TP langsung menuntut level tinggi (C4–C6), pecah menjadi langkah prasyarat yang lebih mudah terlebih dahulu baru naik menuju puncak kompetensi TP tersebut.',
        '3. BAHASA MENGARAH KE PROSES & SESUAI ELEMEN:',
        '   - Jangan menyalin kalimat TP mentah kata per kata! Ubah menjadi kalimat PROSES belajar aktif yang teramati (~15–28 kata, diakhiri tanda titik): (a) kata kerja proses aktif yang meningkat kesulitannya, (b) objek materi spesifik yang diambil dari TP terpilih, dan (c) cara/aktivitas belajar sesuai `elemen` beserta hasil penalaran/bukti pemahamannya.',
        '   - Penyesuaian proses terhadap `elemen` (wajib terasa jelas di setiap langkah):',
        '     * Bahasa Indonesia — Menyimak: proses berpusat pada menyimak tuturan/rekaman/audio/pembacaan, mencatat poin penting, membandingkan pandangan pembicara, menyimpulkan isi simakan.',
        '     * Bahasa Indonesia — Membaca dan Memirsa: proses berpusat pada membaca teks tulis/digital atau memirsa gambar/infografik/video, menandai gagasan, menelaah struktur & kebahasaan, menyimpulkan makna tersurat-tersirat.',
        '     * Bahasa Indonesia — Berbicara dan Mempresentasikan: proses berpusat pada menyusun poin lisan, berlatih pelafalan/intonasi, berdiskusi, berargumentasi, mempresentasikan di hadapan audiens, menanggapi pertanyaan secara santun.',
        '     * Bahasa Indonesia — Menulis: proses berpusat pada merancang kerangka, mengumpulkan data/ide, menulis draf sesuai struktur & kaidah, menyunting ejaan/kohesi, merevisi, dan memfinalisasi karya tulis.',
        '     * Mata pelajaran lain (Matematika, IPA, IPS, Informatika, Bahasa Inggris, dll.): sesuaikan proses, alat/media, dan aktivitas belajarnya dengan karakter khas nama `elemen` pada input.',
        '4. DILARANG mengawali langkah dengan "Peserta didik mampu", "Siswa dapat", atau nomor urut (1., 2., -, •). Awali LANGSUNG dengan kata kerja operasional aktif yang bervariasi.',
        '5. Jangan memaksakan kompetensi di luar TP terpilih; gunakan `cp` hanya sebagai pagar konteks agar tidak melenceng.',
        'CONTOH MUTU (TP: mengidentifikasi & menyimpulkan argumen teks diskusi; Elemen: Menyimak; Mudah → Sulit):',
        '- Mengenal tujuan komunikatif, ciri umum, serta isu yang lazim diangkat dalam teks diskusi lisan sebelum mulai menyimak.',
        '- Menyimak teks diskusi berbentuk rekaman/pembacaan untuk menangkap topik utama, fakta penting, dan gagasan pokok pembicara.',
        '- Mengelompokkan pendapat pro dan kontra yang muncul selama menyimak beserta alasan pendukung masing-masing pihak.',
        '- Membandingkan kelogisan argumen pendukung dan sanggahan yang terdengar untuk menemukan bagian yang kuat dan kurang berbukti.',
        '- Mengevaluasi keberimbangan sudut pandang pembicara lalu menyimpulkan pesan serta sikap moderat dari keseluruhan simakan teks diskusi.',
        HUMAN_INDONESIAN_STYLE_RULE,
      ].join('\n');

      const prompt = JSON.stringify({
        mataPelajaran: subject,
        fase: phase || undefined,
        kelas: className || undefined,
        elemenPenyesuaianProses: element || '(Belum diisi)',
        cpKonteks: cpText || '(Belum diisi)',
        materiEsensial: materialNames,
        deskripsiMateri: materialDescriptions.length > 0 ? materialDescriptions : undefined,
        tpTerpilihAcuanUtama: tps.map((t) => ({
          code: t.code || undefined,
          description: t.description,
          indicators: t.indicators || undefined,
        })),
      });

      const interaction = await ai.interactions.create({
        model: AI_DEEP_MODEL,
        system_instruction: systemInstruction,
        input: `Susun alur langkah ATP yang logis dari termudah ke tersulit (LOTS -> MOTS -> HOTS), mengacu UTAMA pada tpTerpilihAcuanUtama, dengan bahasa yang mengarah ke PROSES belajar dan disesuaikan dengan elemenPenyesuaianProses:\n${prompt}`,
        generation_config: AI_DEEP_THINKING_CONFIG,
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: MATRIX_ATP_SCHEMA,
        },
      });

      const rawJson = (interaction.output_text || '').trim();
      if (!rawJson) {
        return { ok: false, statusCode: 502, error: 'AI tidak mengembalikan langkah ATP.' };
      }
      let parsed: Record<string, unknown>;
      try {
        parsed = JSON.parse(rawJson) as Record<string, unknown>;
      } catch {
        return { ok: false, statusCode: 502, error: 'Respons langkah ATP dari AI tidak valid. Silakan coba lagi.' };
      }

      const rawSteps = Array.isArray(parsed.steps) ? parsed.steps : [];
      const steps = rawSteps
        .map((s) =>
          String(s ?? '')
            .trim()
            .replace(/^(?:\d+[.)]\s*|[-•*]\s*)/, '')
            .replace(/\s+/g, ' ')
            .trim()
            .slice(0, 480),
        )
        .filter((s) => s.length >= 6)
        .slice(0, 12);

      if (steps.length === 0) {
        return { ok: false, statusCode: 502, error: 'AI belum menghasilkan langkah ATP yang valid. Silakan coba lagi.' };
      }

      return { ok: true, statusCode: 200, data: { steps } };
    });
  });

  app.post('/api/tp-atp/filter-matrix-tps/start', express.json({ limit: '512kb' }), (req, res) => {
    const body = (req.body || {}) as Record<string, unknown>;
    const subject = String(body.subject ?? 'Umum').trim().slice(0, 120);
    const phase = String(body.phase ?? '').trim().slice(0, 20);
    const className = String(body.className ?? '').trim().slice(0, 80);
    const element = String(body.element ?? '').trim().slice(0, 160);
    const cpText = String(body.cpText ?? '').trim().slice(0, 4000);
    const materialNames = Array.isArray(body.materialNames)
      ? body.materialNames.map((m) => String(m ?? '').trim().slice(0, 200)).filter(Boolean).slice(0, 20)
      : [];
    const rawTps = Array.isArray(body.tps) ? body.tps : [];
    const tps = rawTps
      .slice(0, 60)
      .map((t) => {
        const obj = (t || {}) as Record<string, unknown>;
        return {
          id: String(obj.id ?? '').trim().slice(0, 160),
          code: String(obj.code ?? '').trim().slice(0, 40),
          description: String(obj.description ?? '').trim().slice(0, 600),
          indicators: String(obj.indicators ?? '').trim().slice(0, 400),
        };
      })
      .filter((t) => t.id && t.description);

    if (!element && !cpText) {
      res.status(400).json({ error: 'Isi kolom Elemen atau CP terlebih dahulu agar AI dapat menyaring TP yang sesuai.' });
      return;
    }
    if (tps.length === 0) {
      res.status(400).json({ error: 'Belum ada TP yang terhubung dengan materi esensial yang dipilih.' });
      return;
    }

    const allowedIds = new Set(tps.map((t) => t.id));

    startTpAtpJob(res, async (ai) => {
      const systemInstruction = [
        'Anda adalah analis kesesuaian Tujuan Pembelajaran (TP) terhadap Capaian Pembelajaran (CP) Kurikulum Merdeka untuk aplikasi EduLog Pro.',
        'ATURAN UTAMA MUTLAK: Penentuan TP yang dipakai pada baris tabel CP–TP–ATP ini WAJIB MENGACU KEPADA RUMUSAN `cpTarget` (CAPAIAN PEMBELAJARAN), BUKAN MENGACU PADA LABEL `elemenKonteks`!',
        'Selama `cpTarget` terisi, abaikan asumsi generik dari nama Elemen dan bedah TEKS `cpTarget` secara sangat detail.',
        'TAHAP ANALISIS KATA KUNCI CP (WAJIB DILAKUKAN DALAM PENALARAN ANDA):',
        '1. Pecah `cpTarget` menjadi daftar kata kunci & frasa inti:',
        '   a) Kata kerja kompetensi / proses berpikir (misal: memahami, mengidentifikasi, menganalisis, mengevaluasi, menginterpretasi, membandingkan, mengungkapkan, mempresentasikan, menulis, merancang, menyimpulkan, dsb.).',
        '   b) Objek / jenis teks / konten / konsep / modalitas yang secara eksplisit tertulis di `cpTarget` (misal: gagasan/pikiran/pandangan/arahan/pesan, teks aural/monolog/dialog/siniar, teks tulis/visual/audiovisual/infografik, teks sastra/fiksi/nonfiksi, fakta dan opini, struktur, unsur intrinsik, kaidah kebahasaan, konteks sosial/budaya, bilangan/aljabar/data/eksperimen, dsb.).',
        '   c) Konteks, tujuan, atau standar kualitas capaian yang tertulis di `cpTarget` (misal: akurat, kritis, reflektif, logis, santun, kreatif, efektif, bermakna, berbagai tipe teks, dsb.).',
        '2. Bandingkan SETIAP TP pada `daftarTp` satu per satu terhadap kata kunci & substansi spesifik `cpTarget` tersebut:',
        '   - Beri `isMatch = true` HANYA bila kompetensi inti (KKO) dan/atau objek/modalitas/tujuan TP benar-benar didukung oleh kata kunci eksplisit maupun makna substantif di dalam `cpTarget`.',
        '   - Beri `isMatch = false` bila TP menuntut kompetensi, objek, atau modalitas yang TIDAK tercakup oleh kata kunci di `cpTarget` — meskipun nama elemennya tampak sama atau mirip!',
        '   - Sebaliknya, bila suatu TP sangat cocok dengan kata kunci spesifik di dalam `cpTarget`, beri `isMatch = true` meski sekilas terlihat lintas-elemen.',
        '3. HANYA jika `cpTarget` benar-benar kosong (`"(Tidak diisi)"`), barulah gunakan `elemenKonteks` sebagai acuan sementara.',
        '4. SANGAT WAJIB: Tidak semua TP harus cocok! Bisa saja hanya 1, 2, sebagian, atau 0 TP yang cocok dengan kata kunci CP baris ini. Jangan memaksakan TP yang tidak didukung `cpTarget`.',
        '5. Evaluasi SELURUH `tpId` tanpa terlewat satu pun. Pada `reason` (maksimal ~20 kata), SEBUTKAN KATA KUNCI SPESIFIK DARI `cpTarget` yang cocok atau yang tidak ditemukan/berbeda dengan TP tersebut dalam Bahasa Indonesia alami.',
        '6. Pada `summary`, ringkas kata kunci utama CP yang menjadi dasar penyaringan serta jumlah TP yang sesuai.',
      ].join('\n');

      const prompt = JSON.stringify({
        mataPelajaran: subject,
        fase: phase || undefined,
        kelas: className || undefined,
        cpTargetAcuanUtama: cpText || '(Tidak diisi)',
        elemenKonteksHanyaBilaCpKosong: element || '(Tidak diisi)',
        materiEsensial: materialNames,
        daftarTp: tps,
      });

      const interaction = await ai.interactions.create({
        model: AI_DEEP_MODEL,
        system_instruction: systemInstruction,
        input: `Bedah secara teliti setiap kata kunci pada cpTargetAcuanUtama (BUKAN sekadar nama elemen), lalu saring daftarTp yang benar-benar sesuai dengan kata kunci dan substansi CP tersebut:\n${prompt}`,
        generation_config: AI_DEEP_THINKING_CONFIG,
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: MATRIX_TP_FILTER_SCHEMA,
        },
      });

      const rawJson = (interaction.output_text || '').trim();
      if (!rawJson) {
        return { ok: false, statusCode: 502, error: 'AI tidak mengembalikan hasil analisis kesesuaian TP.' };
      }
      let parsed: Record<string, unknown>;
      try {
        parsed = JSON.parse(rawJson) as Record<string, unknown>;
      } catch {
        return { ok: false, statusCode: 502, error: 'Respons analisis TP dari AI tidak valid. Silakan coba lagi.' };
      }

      const rawEvals = Array.isArray(parsed.evaluations) ? parsed.evaluations : [];
      const seen = new Set<string>();
      const evaluations = rawEvals
        .map((item) => {
          const obj = (item || {}) as Record<string, unknown>;
          const tpId = String(obj.tpId ?? '').trim();
          if (!allowedIds.has(tpId) || seen.has(tpId)) return null;
          seen.add(tpId);
          return {
            tpId,
            isMatch: Boolean(obj.isMatch),
            reason: String(obj.reason ?? '').trim().slice(0, 240),
          };
        })
        .filter((x): x is NonNullable<typeof x> => Boolean(x));

      if (evaluations.length === 0) {
        return { ok: false, statusCode: 502, error: 'AI tidak menghasilkan evaluasi TP yang valid.' };
      }

      // Ensure every input TP has an evaluation entry
      tps.forEach((tp) => {
        if (!seen.has(tp.id)) {
          evaluations.push({
            tpId: tp.id,
            isMatch: false,
            reason: 'Belum dinilai sesuai kata kunci CP oleh AI; periksa manual jika relevan.',
          });
        }
      });

      const matchedIds = evaluations.filter((e) => e.isMatch).map((e) => e.tpId);
      const summary =
        String(parsed.summary ?? '').trim().slice(0, 320) ||
        `${matchedIds.length} dari ${tps.length} TP dinilai sesuai dengan kata kunci CP pada baris ini.`;

      return { ok: true, statusCode: 200, data: { summary, matchedIds, evaluations } };
    });
  });

  app.post('/api/tp-atp/generate-element-tp/start', express.json({ limit: '512kb' }), (req, res) => {
    const body = (req.body || {}) as Record<string, unknown>;
    const subject = String(body.subject ?? 'Umum').trim().slice(0, 120);
    const phase = String(body.phase ?? '').trim().slice(0, 20);
    const className = String(body.className ?? '').trim().slice(0, 80);
    const element = String(body.element ?? '').trim().slice(0, 160);
    const cpText = String(body.cpText ?? '').trim().slice(0, 4000);
    const materialNames = Array.isArray(body.materialNames)
      ? body.materialNames.map((m) => String(m ?? '').trim().slice(0, 200)).filter(Boolean).slice(0, 20)
      : [];
    const materialDescriptions = Array.isArray(body.materialDescriptions)
      ? body.materialDescriptions.map((m) => String(m ?? '').trim().slice(0, 800)).filter(Boolean).slice(0, 10)
      : [];
    const existingTps = (Array.isArray(body.existingTps) ? body.existingTps : [])
      .slice(0, 40)
      .map((t) => {
        const obj = (t || {}) as Record<string, unknown>;
        return {
          code: String(obj.code ?? '').trim().slice(0, 40),
          description: String(obj.description ?? '').trim().slice(0, 400),
        };
      })
      .filter((t) => t.description);
    const desiredCountRaw = Number(body.desiredCount);
    const desiredCount = Number.isFinite(desiredCountRaw)
      ? Math.max(1, Math.min(2, Math.round(desiredCountRaw)))
      : 1;

    if (!element && !cpText) {
      res.status(400).json({ error: 'Isi kolom Elemen atau CP terlebih dahulu agar AI dapat membuatkan TP.' });
      return;
    }

    startTpAtpJob(res, async (ai) => {
      const systemInstruction = [
        'Anda adalah pakar perumusan Tujuan Pembelajaran (TP) Kurikulum Merdeka untuk aplikasi EduLog Pro.',
        'KONDISI: Pada materi esensial yang dipilih guru, belum ada TP yang sesuai dengan kata kunci pada RUMUSAN CP (`cpTargetAcuanUtama`) di baris ini.',
        `TUGAS: Rumuskan ${desiredCount} Tujuan Pembelajaran (TP) BARU yang MENDALAM, spesifik, terukur, dan diturunkan LANGSUNG dari kata kunci pada \`cpTargetAcuanUtama\` (BUKAN sekadar mengacu label \`elemenKonteks\`) dipadukan dengan \`materiEsensial\`.`,
        'ATURAN MUTLAK:',
        '1. Bedah terlebih dahulu kata kunci penting di `cpTargetAcuanUtama`: (a) kata kerja kompetensi/kognitif, (b) objek/jenis informasi/teks/modalitas, dan (c) konteks/tujuan/kualitas capaian.',
        '2. Turunkan kata kunci CP tersebut secara nyata ke dalam rumusan TP baru yang diawali "Peserta didik mampu..." — gunakan KKO yang setia dengan tuntutan CP (jangan mengarang kompetensi di luar CP dan jangan hanya menulis kalimat generik berdasarkan nama elemen!).',
        '3. HANYA bila `cpTargetAcuanUtama` benar-benar kosong (`"(Belum diisi)"`), barulah gunakan `elemenKonteks` sebagai acuan sementara.',
        '4. Padukan lingkup materi spesifik dari `materiEsensial` dan `deskripsiMateri` agar TP konkret dan siap langsung dipakai mengajar serta dinilai.',
        '5. Sertakan 2–3 `indicators` konkret yang dipisahkan tanda titik koma (;), tersusun logis dari MUDAH ke SULIT, dan mengarah langsung pada penguasaan kata kunci CP tersebut.',
        '6. Pada `rationale`, sebutkan secara eksplisit kata kunci dari `cpTargetAcuanUtama` yang menjadi dasar perumusan TP ini.',
        '7. DILARANG mengulang substansi TP yang sudah ada di `existingTpsYangBelumSesuaiCp`.',
        '8. Jaga agar `description` padat, alami, dan jelas (sekitar 18–35 kata, maksimal 500 karakter) untuk masuk ke Kelola TP & buku nilai.',
        HUMAN_INDONESIAN_STYLE_RULE,
      ].join('\n');

      const prompt = JSON.stringify({
        mataPelajaran: subject,
        fase: phase || undefined,
        kelas: className || undefined,
        cpTargetAcuanUtama: cpText || '(Belum diisi)',
        elemenKonteksHanyaBilaCpKosong: element || '(Belum diisi)',
        materiEsensial: materialNames,
        deskripsiMateri: materialDescriptions.length > 0 ? materialDescriptions : undefined,
        existingTpsYangBelumSesuaiCp: existingTps,
      });

      const interaction = await ai.interactions.create({
        model: AI_DEEP_MODEL,
        system_instruction: systemInstruction,
        input: `Bedah kata kunci pada cpTargetAcuanUtama (BUKAN sekadar nama elemen), lalu buatkan ${desiredCount} TP baru yang mendalam, operasional, alami, dan diturunkan langsung dari kata kunci CP serta materiEsensial berikut:\n${prompt}`,
        generation_config: AI_DEEP_THINKING_CONFIG,
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: ELEMENT_TP_GENERATE_SCHEMA,
        },
      });

      const rawJson = (interaction.output_text || '').trim();
      if (!rawJson) {
        return { ok: false, statusCode: 502, error: 'AI tidak mengembalikan rumusan TP baru.' };
      }
      let parsed: Record<string, unknown>;
      try {
        parsed = JSON.parse(rawJson) as Record<string, unknown>;
      } catch {
        return { ok: false, statusCode: 502, error: 'Respons rumusan TP dari AI tidak valid. Silakan coba lagi.' };
      }

      const rawList = Array.isArray(parsed.generatedTps) ? parsed.generatedTps : [];
      const generatedTps = rawList
        .map((item) => {
          const obj = (item || {}) as Record<string, unknown>;
          const description = String(obj.description ?? '').trim().slice(0, 560);
          if (description.length < 12) return null;
          return {
            description,
            indicators: String(obj.indicators ?? '').trim().slice(0, 900),
            rationale: String(obj.rationale ?? '').trim().slice(0, 220),
          };
        })
        .filter((x): x is NonNullable<typeof x> => Boolean(x))
        .slice(0, 2);

      if (generatedTps.length === 0) {
        return { ok: false, statusCode: 502, error: 'AI belum berhasil menghasilkan TP baru yang valid.' };
      }

      const summary =
        String(parsed.summary ?? '').trim().slice(0, 300) ||
        `AI merumuskan ${generatedTps.length} TP baru yang sesuai elemen "${element || 'target'}".`;

      return { ok: true, statusCode: 200, data: { summary, generatedTps } };
    });
  });

  app.post('/api/tp-atp/assign-leftover-tps/start', express.json({ limit: '512kb' }), (req, res) => {
    const body = (req.body || {}) as Record<string, unknown>;
    const subject = String(body.subject ?? 'Umum').trim().slice(0, 120);
    const phase = String(body.phase ?? '').trim().slice(0, 20);
    const className = String(body.className ?? '').trim().slice(0, 80);
    const rows = (Array.isArray(body.rows) ? body.rows : [])
      .slice(0, 40)
      .map((r) => {
        const obj = (r || {}) as Record<string, unknown>;
        return {
          rowId: String(obj.rowId ?? '').trim().slice(0, 120),
          element: String(obj.element ?? '').trim().slice(0, 160),
          cpText: String(obj.cpText ?? '').trim().slice(0, 2000),
          materialNames: Array.isArray(obj.materialNames)
            ? obj.materialNames.map((m) => String(m ?? '').trim().slice(0, 180)).filter(Boolean).slice(0, 15)
            : [],
        };
      })
      .filter((r) => r.rowId && (r.element || r.cpText));

    const leftoverTps = (Array.isArray(body.leftoverTps) ? body.leftoverTps : [])
      .slice(0, 60)
      .map((t) => {
        const obj = (t || {}) as Record<string, unknown>;
        return {
          id: String(obj.id ?? '').trim().slice(0, 120),
          code: String(obj.code ?? '').trim().slice(0, 40),
          description: String(obj.description ?? '').trim().slice(0, 600),
          indicators: String(obj.indicators ?? '').trim().slice(0, 600),
          materialNames: Array.isArray(obj.materialNames)
            ? obj.materialNames.map((m) => String(m ?? '').trim().slice(0, 160)).filter(Boolean).slice(0, 10)
            : [],
          rejectedReasons: Array.isArray(obj.rejectedReasons)
            ? obj.rejectedReasons.map((x) => String(x ?? '').trim().slice(0, 240)).filter(Boolean).slice(0, 8)
            : [],
        };
      })
      .filter((t) => t.id && t.description);

    if (rows.length === 0) {
      res.status(400).json({ error: 'Belum ada baris elemen/CP pada Tabel CP–TP–ATP sebagai tujuan penempatan.' });
      return;
    }
    if (leftoverTps.length === 0) {
      res.status(400).json({ error: 'Tidak ada Sisa TP untuk dianalisis.' });
      return;
    }

    startTpAtpJob(res, async (ai) => {
      const validRowIds = new Set(rows.map((r) => r.rowId));
      const validTpIds = new Set(leftoverTps.map((t) => t.id));
      const systemInstruction = [
        'Anda adalah pakar kurikulum & pedagogi Kurikulum Merdeka untuk aplikasi EduLog Pro.',
        'KONDISI: Terdapat beberapa Tujuan Pembelajaran (TP) di daftar `sisaTp` yang sebelumnya TIDAK masuk ke dalam baris tabel CP–TP–ATP karena tidak cocok secara ketat atau belum terhubung.',
        'TUGAS: Analisis secara mendalam setiap TP sisa (kata kerja operasional/KKO, aktivitas utama siswa, modalitas/media belajar, lingkup materi, dan indikator), lalu rekomendasikan SATU `targetRowId` dari `daftarBarisElemen` yang PALING MENDEKATI secara substansi dan pedagogis.',
        'ATURAN ANALISIS MENDALAM:',
        '1. Setiap TP sisa di `sisaTp` WAJIB mendapatkan tepat 1 rekomendasi `targetRowId` yang PERSIS sama dengan salah satu `rowId` di `daftarBarisElemen`.',
        '2. Prioritaskan AKTIVITAS UTAMA/KOMPETENSI INTI siswa (KKO utama), bukan sekadar kesamaan nama materi:',
        '   - Bahasa Indonesia: teks aural/didengar/dibacakan -> Menyimak; teks tulis/grafis/visual/video/memirsa -> Membaca dan Memirsa; lisan/diskusi/presentasi/berargumentasi -> Berbicara dan Mempresentasikan; merancang/menulis/menyunting/merevisi teks -> Menulis.',
        '   - Mata pelajaran lain: cocokan dengan fokus konsep/keterampilan pada `element` dan `cpText` masing-masing baris.',
        '3. Jika sebuah TP bersifat lintas-elemen atau ambigu, pilih elemen dengan dominasi KKO dan tujuan akhir yang paling dekat, lalu beri `confidence`:',
        '   - "tinggi": KKO & fokus sangat selaras dengan elemen tujuan.',
        '   - "sedang": ada keterkaitan substansi yang kuat namun bisa berkaitan dengan >1 elemen atau perlu sedikit penyesuaian redaksi.',
        '   - "rendah": kedekatan paling memungkinkan dari opsi yang ada, namun guru perlu meninjau kembali.',
        '4. Tulis `reason` secara mendalam, konkret, dan jelas (1–2 kalimat Bahasa Indonesia alami) yang menyebut KKO/aktivitas inti TP tersebut serta bagaimana ia terhubung ke elemen & CP tujuan.',
        HUMAN_INDONESIAN_STYLE_RULE,
      ].join('\n');

      const prompt = JSON.stringify({
        mataPelajaran: subject,
        fase: phase || undefined,
        kelas: className || undefined,
        daftarBarisElemen: rows,
        sisaTp: leftoverTps,
      });

      const interaction = await ai.interactions.create({
        model: AI_DEEP_MODEL,
        system_instruction: systemInstruction,
        input: `Analisis secara mendalam dan tempatkan setiap Sisa TP ke baris elemen yang paling mendekati:\n${prompt}`,
        generation_config: AI_DEEP_THINKING_CONFIG,
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: LEFTOVER_TP_ASSIGN_SCHEMA,
        },
      });

      const rawJson = (interaction.output_text || '').trim();
      if (!rawJson) {
        return { ok: false, statusCode: 502, error: 'AI tidak mengembalikan hasil analisis Sisa TP.' };
      }
      let parsed: Record<string, unknown>;
      try {
        parsed = JSON.parse(rawJson) as Record<string, unknown>;
      } catch {
        return { ok: false, statusCode: 502, error: 'Respons analisis Sisa TP dari AI tidak valid. Silakan coba lagi.' };
      }

      const rawList = Array.isArray(parsed.assignments) ? parsed.assignments : [];
      const seenTp = new Set<string>();
      const assignments: Array<{
        tpId: string;
        targetRowId: string;
        confidence: 'tinggi' | 'sedang' | 'rendah';
        reason: string;
      }> = [];

      for (const item of rawList) {
        const obj = (item || {}) as Record<string, unknown>;
        const tpId = String(obj.tpId ?? '').trim();
        const targetRowId = String(obj.targetRowId ?? '').trim();
        if (!validTpIds.has(tpId) || !validRowIds.has(targetRowId) || seenTp.has(tpId)) continue;
        seenTp.add(tpId);
        const confRaw = String(obj.confidence ?? '').toLowerCase();
        const confidence: 'tinggi' | 'sedang' | 'rendah' =
          confRaw === 'tinggi' ? 'tinggi' : confRaw === 'rendah' ? 'rendah' : 'sedang';
        assignments.push({
          tpId,
          targetRowId,
          confidence,
          reason:
            String(obj.reason ?? '').trim().slice(0, 320) ||
            'Paling mendekati fokus kompetensi dan CP pada elemen tujuan.',
        });
      }

      if (assignments.length === 0) {
        return { ok: false, statusCode: 502, error: 'AI belum berhasil memetakan Sisa TP ke baris elemen yang tersedia.' };
      }

      const summary =
        String(parsed.summary ?? '').trim().slice(0, 320) ||
        `AI merekomendasikan elemen terdekat untuk ${assignments.length} dari ${leftoverTps.length} Sisa TP.`;

      return { ok: true, statusCode: 200, data: { summary, assignments } };
    });
  });

  // ---------------------------------------------------------------------------
  // Modular AI RPP/RPM Generator (async job polling via /api/tp-atp/job/:jobId)
  // ---------------------------------------------------------------------------
  const RPP_VALID_MODULES = new Set([
    'design',
    'experience',
    'assessment',
    'lkpd',
    'rubric',
    'alignment',
  ]);

  const RPP_SCHEMAS: Record<string, Record<string, unknown>> = {
    design: {
      type: 'object',
      properties: {
        modelFitStatus: { type: 'string', enum: ['sesuai', 'perlu_penyesuaian'] },
        modelRationale: { type: 'string' },
        modelWarning: { type: 'string' },
        suggestedAlternativeModel: { type: 'string' },
        pedagogicalStrategy: { type: 'string' },
        methodDetail: { type: 'string' },
        partnership: { type: 'string' },
        learningEnvironment: { type: 'string' },
        digitalUtilization: { type: 'string' },
        mediaResources: { type: 'string' },
        differentiation: { type: 'string' },
        essentialQuestions: { type: 'string' },
        initialKnowledge: { type: 'string' },
        recommendedDimensions: { type: 'array', items: { type: 'string' } },
        dimensionRecommendationReason: { type: 'string' },
      },
      required: [
        'modelFitStatus',
        'modelRationale',
        'pedagogicalStrategy',
        'methodDetail',
        'partnership',
        'learningEnvironment',
        'digitalUtilization',
        'mediaResources',
        'differentiation',
        'essentialQuestions',
        'initialKnowledge',
        'recommendedDimensions',
        'dimensionRecommendationReason',
      ],
    },
    experience: {
      type: 'object',
      properties: {
        memahami: {
          type: 'object',
          properties: {
            steps: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  syntaxLabel: { type: 'string' },
                  teacherActivity: { type: 'string' },
                  studentActivity: { type: 'string' },
                  mediaResource: { type: 'string' },
                  durationMinutes: { type: 'number' },
                  tpLink: { type: 'string' },
                  assessmentLink: { type: 'string' },
                  principleTag: { type: 'string' },
                  specialNote: { type: 'string' },
                },
                required: ['syntaxLabel', 'teacherActivity', 'studentActivity', 'mediaResource', 'durationMinutes', 'tpLink', 'assessmentLink', 'principleTag'],
              },
            },
          },
          required: ['steps'],
        },
        mengaplikasi: {
          type: 'object',
          properties: {
            steps: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  syntaxLabel: { type: 'string' },
                  teacherActivity: { type: 'string' },
                  studentActivity: { type: 'string' },
                  mediaResource: { type: 'string' },
                  durationMinutes: { type: 'number' },
                  tpLink: { type: 'string' },
                  assessmentLink: { type: 'string' },
                  principleTag: { type: 'string' },
                  specialNote: { type: 'string' },
                },
                required: ['syntaxLabel', 'teacherActivity', 'studentActivity', 'mediaResource', 'durationMinutes', 'tpLink', 'assessmentLink', 'principleTag'],
              },
            },
          },
          required: ['steps'],
        },
        merefleksi: {
          type: 'object',
          properties: {
            steps: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  syntaxLabel: { type: 'string' },
                  teacherActivity: { type: 'string' },
                  studentActivity: { type: 'string' },
                  mediaResource: { type: 'string' },
                  durationMinutes: { type: 'number' },
                  tpLink: { type: 'string' },
                  assessmentLink: { type: 'string' },
                  principleTag: { type: 'string' },
                  specialNote: { type: 'string' },
                },
                required: ['syntaxLabel', 'teacherActivity', 'studentActivity', 'mediaResource', 'durationMinutes', 'tpLink', 'assessmentLink', 'principleTag'],
              },
            },
          },
          required: ['steps'],
        },
        teacherReflection: { type: 'string' },
        remedialEnrichment: { type: 'string' },
      },
      required: ['memahami', 'mengaplikasi', 'merefleksi', 'teacherReflection', 'remedialEnrichment'],
    },
    assessment: {
      type: 'object',
      properties: {
        tpAnalyses: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              tpCode: { type: 'string' },
              tpDescription: { type: 'string' },
              competency: { type: 'string' },
              materialObject: { type: 'string' },
              activityType: { type: 'string' },
              expectedProductOrPerformance: { type: 'string' },
              indicators: { type: 'array', items: { type: 'string' } },
              recommendedSummativeType: { type: 'string' },
            },
            required: ['tpCode', 'tpDescription', 'competency', 'materialObject', 'activityType', 'expectedProductOrPerformance', 'indicators', 'recommendedSummativeType'],
          },
        },
        diagnostic: {
          type: 'object',
          properties: {
            summary: { type: 'string' },
            questions: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  question: { type: 'string' },
                  purpose: { type: 'string' },
                  observedAspect: { type: 'string' },
                  interpretation: { type: 'string' },
                },
                required: ['question', 'purpose', 'observedAspect', 'interpretation'],
              },
            },
          },
          required: ['summary', 'questions'],
        },
        formative: {
          type: 'object',
          properties: {
            summary: { type: 'string' },
            technique: { type: 'string' },
            observations: {
              type: 'array',
              items: {
                type: 'object',
                properties: {
                  aspect: { type: 'string' },
                  indicator: { type: 'string' },
                  technique: { type: 'string' },
                  evidenceExample: { type: 'string' },
                  followUpAction: { type: 'string' },
                },
                required: ['aspect', 'indicator', 'technique', 'evidenceExample', 'followUpAction'],
              },
            },
          },
          required: ['summary', 'technique', 'observations'],
        },
        summative: {
          type: 'object',
          properties: {
            alignedType: { type: 'string' },
            rationale: { type: 'string' },
            instrumentTitle: { type: 'string' },
            instructions: { type: 'string' },
            tasks: { type: 'array', items: { type: 'string' } },
            expectedProduct: { type: 'string' },
            answerKeyOrCriteria: { type: 'string' },
          },
          required: ['alignedType', 'rationale', 'instrumentTitle', 'instructions', 'tasks', 'expectedProduct', 'answerKeyOrCriteria'],
        },
      },
      required: ['tpAnalyses', 'diagnostic', 'formative', 'summative'],
    },
    lkpd: {
      type: 'object',
      properties: {
        title: { type: 'string' },
        subtitle: { type: 'string' },
        objective: { type: 'string' },
        studentInstructions: { type: 'array', items: { type: 'string' } },
        toolsAndMaterials: { type: 'array', items: { type: 'string' } },
        stimulusText: { type: 'string' },
        activitySteps: { type: 'array', items: { type: 'string' } },
        tasks: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              number: { type: 'number' },
              prompt: { type: 'string' },
              responseHint: { type: 'string' },
            },
            required: ['number', 'prompt'],
          },
        },
        workspaceTable: {
          type: 'object',
          properties: {
            title: { type: 'string' },
            columns: { type: 'array', items: { type: 'string' } },
            rows: { type: 'array', items: { type: 'array', items: { type: 'string' } } },
          },
          required: ['title', 'columns', 'rows'],
        },
        expectedProduct: { type: 'string' },
        studentReflection: { type: 'array', items: { type: 'string' } },
      },
      required: [
        'title',
        'objective',
        'studentInstructions',
        'toolsAndMaterials',
        'stimulusText',
        'activitySteps',
        'tasks',
        'workspaceTable',
        'expectedProduct',
        'studentReflection',
      ],
    },
    rubric: {
      type: 'object',
      properties: {
        scoreFormulaNote: { type: 'string' },
        lkpdRubricTitle: { type: 'string' },
        lkpdCriteria: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              aspect: { type: 'string' },
              indicator: { type: 'string' },
              tpLink: { type: 'string' },
              weightPercent: { type: 'number' },
              level1: { type: 'string' },
              level2: { type: 'string' },
              level3: { type: 'string' },
              level4: { type: 'string' },
            },
            required: ['aspect', 'indicator', 'tpLink', 'weightPercent', 'level1', 'level2', 'level3', 'level4'],
          },
        },
        includePresentationRubric: { type: 'boolean' },
        presentationRationale: { type: 'string' },
        presentationCriteria: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              aspect: { type: 'string' },
              indicator: { type: 'string' },
              tpLink: { type: 'string' },
              weightPercent: { type: 'number' },
              level1: { type: 'string' },
              level2: { type: 'string' },
              level3: { type: 'string' },
              level4: { type: 'string' },
            },
            required: ['aspect', 'indicator', 'tpLink', 'weightPercent', 'level1', 'level2', 'level3', 'level4'],
          },
        },
        teacherScoringNotes: { type: 'string' },
      },
      required: ['scoreFormulaNote', 'lkpdRubricTitle', 'lkpdCriteria', 'includePresentationRubric', 'presentationRationale', 'presentationCriteria'],
    },
    alignment: {
      type: 'object',
      properties: {
        overallStatus: { type: 'string', enum: ['Sesuai', 'Perlu perbaikan', 'Belum terukur'] },
        overallScorePercent: { type: 'number' },
        summary: { type: 'string' },
        checks: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              dimension: { type: 'string' },
              sourceRef: { type: 'string' },
              targetRef: { type: 'string' },
              status: { type: 'string', enum: ['Sesuai', 'Perlu perbaikan', 'Belum terukur'] },
              finding: { type: 'string' },
              recommendation: { type: 'string' },
            },
            required: ['dimension', 'sourceRef', 'targetRef', 'status', 'finding', 'recommendation'],
          },
        },
      },
      required: ['overallStatus', 'overallScorePercent', 'summary', 'checks'],
    },
  };

  function normalizePrincipleTag(raw: unknown): string {
    const s = String(raw ?? '').toLowerCase();
    const hasM = s.includes('mindful');
    const hasMe = s.includes('meaningful');
    const hasJ = s.includes('joyful');
    if (hasM && hasMe) return 'Mindful & Meaningful';
    if (hasMe && hasJ) return 'Meaningful & Joyful';
    if (hasM && hasJ) return 'Mindful & Joyful';
    if (hasJ) return 'Joyful';
    if (hasM) return 'Mindful';
    return 'Meaningful';
  }

  function normalizeStepDurationsToTotal(
    phases: Record<'memahami' | 'mengaplikasi' | 'merefleksi', Array<Record<string, unknown>>>,
    targetMinutes: number,
  ) {
    const target = Math.max(20, Math.round(targetMinutes || 80));
    const keys: Array<'memahami' | 'mengaplikasi' | 'merefleksi'> = ['memahami', 'mengaplikasi', 'merefleksi'];
    const refs: Array<{ key: 'memahami' | 'mengaplikasi' | 'merefleksi'; idx: number; raw: number }> = [];
    for (const key of keys) {
      phases[key].forEach((step, idx) => {
        refs.push({ key, idx, raw: Math.max(2, Number(step.durationMinutes) || 5) });
      });
    }
    if (refs.length === 0) return;
    const rawSum = refs.reduce((a, r) => a + r.raw, 0);
    const minStep = target >= refs.length * 3 ? 3 : 1;
    const scaled = refs.map((r) => Math.max(minStep, Math.round((r.raw / rawSum) * target)));
    let delta = target - scaled.reduce((a, v) => a + v, 0);
    const order = refs
      .map((r, i) => ({ i, key: r.key, v: scaled[i] }))
      .sort((a, b) => {
        if (a.key === 'mengaplikasi' && b.key !== 'mengaplikasi') return -1;
        if (b.key === 'mengaplikasi' && a.key !== 'mengaplikasi') return 1;
        return b.v - a.v;
      });
    let g = 0;
    while (delta !== 0 && g < 200) {
      const p = order[g % order.length];
      if (delta > 0) {
        scaled[p.i] += 1;
        delta -= 1;
      } else if (scaled[p.i] > minStep) {
        scaled[p.i] -= 1;
        delta += 1;
      }
      g += 1;
    }
    refs.forEach((r, i) => {
      phases[r.key][r.idx].durationMinutes = scaled[i];
    });
  }

  function normalizeRubricWeightsTo100(criteria: Array<Record<string, unknown>>) {
    if (criteria.length === 0) return;
    const raw = criteria.map((c) => Math.max(1, Math.round(Number(c.weightPercent) || 0)));
    const sum = raw.reduce((a, v) => a + v, 0);
    const scaled = raw.map((v) => Math.max(5, Math.round((v / sum) * 100)));
    let delta = 100 - scaled.reduce((a, v) => a + v, 0);
    let idx = 0;
    while (delta !== 0 && idx < 100) {
      const pos = idx % scaled.length;
      if (delta > 0) {
        scaled[pos] += 1;
        delta -= 1;
      } else if (scaled[pos] > 5) {
        scaled[pos] -= 1;
        delta += 1;
      }
      idx += 1;
    }
    criteria.forEach((c, i) => {
      c.weightPercent = scaled[i];
    });
  }

  const RPP_STIMULUS_SCHEMA = {
    type: 'object',
    properties: {
      title: { type: 'string' },
      stimulusText: { type: 'string' },
      keyTakeaways: {
        type: 'array',
        items: { type: 'string' },
      },
    },
    required: ['title', 'stimulusText', 'keyTakeaways'],
  };

  function countStimulusWords(text: string): number {
    return String(text ?? '')
      .trim()
      .split(/\s+/)
      .filter(Boolean).length;
  }

  app.post('/api/rpp/generate-stimulus/start', express.json({ limit: '512kb' }), (req, res) => {
    const body = (req.body || {}) as Record<string, unknown>;
    const subject = String(body.subject ?? '').trim().slice(0, 120);
    const phase = String(body.phase ?? '').trim().slice(0, 40);
    const className = String(body.className ?? '').trim().slice(0, 80);
    const element = String(body.element ?? '').trim().slice(0, 160);
    const cpText = String(body.cpText ?? '').trim().slice(0, 2000);
    const stimulusType = String(body.stimulusType ?? 'Cerita / Teks Bacaan Kontekstual').trim().slice(0, 140);
    const teacherBrief = String(body.teacherBrief ?? '').trim().slice(0, 2000);
    const materialDescription = String(body.materialDescription ?? '').trim().slice(0, 2000);
    const materialNames = (Array.isArray(body.materialNames) ? body.materialNames : [])
      .map((m) => String(m ?? '').trim().slice(0, 200))
      .filter(Boolean)
      .slice(0, 10);
    const tps = (Array.isArray(body.tps) ? body.tps : [])
      .slice(0, 15)
      .map((t) => {
        const o = (t || {}) as Record<string, unknown>;
        return {
          code: String(o.code ?? '').trim().slice(0, 40),
          description: String(o.description ?? '').trim().slice(0, 600),
          indicators: String(o.indicators ?? '').trim().slice(0, 600),
        };
      })
      .filter((t) => t.description);

    if (materialNames.length === 0 && tps.length === 0 && !teacherBrief) {
      res.status(400).json({
        error: 'Pilih materi/TP atau isi keinginan penyusun terlebih dahulu sebelum membuat stimulus.',
      });
      return;
    }

    startTpAtpJob(res, async (ai) => {
      const systemInstruction = [
        'Anda adalah guru penulis bahan ajar Indonesia berpengalaman yang mahir menyusun STIMULUS PEMBELAJARAN bermutu tinggi, hidup, otentik, dan kaya rincian.',
        'Tugas: Tulis satu teks stimulus pembelajaran utuh sesuai JENIS STIMULUS dan KEINGINAN/ARAHAN PENYUSUN, serta benar-benar relevan dengan mata pelajaran, jenjang/kelas, materi, dan Tujuan Pembelajaran (TP).',
        'SYARAT MUTLAK PANJANG TEKS:',
        '- `stimulusText` WAJIB MINIMAL 300 KATA (target ideal: 360–460 kata, terbagi rapi dalam 4–6 paragraf atau rangkaian dialog yang enak dibaca).',
        '- Jangan mengisi panjang teks dengan pengulangan kalimat hambar atau basa-basi. Perkaya dengan latar tempat/suasana nyata di Indonesia, tokoh/situasi konkret, data/fakta ilustratif yang masuk akal, konflik atau dilema kecil, dialog singkat, atau rincian pengamatan yang memantik siswa berpikir kritis (C3–C6).',
        '- Jangan cantumkan label seperti "(350 kata)", instruksi untuk guru, soal latihan, atau kunci jawaban di dalam `stimulusText`. Tulis murni teks stimulus yang siap dibaca siswa.',
        '- `title`: judul stimulus yang menarik, membumi, dan memancing rasa ingin tahu (bukan "Stimulus Pembelajaran Materi X").',
        '- `keyTakeaways`: 3 poin ringkas gagasan/unsur penting yang terkandung dalam stimulus untuk memudahkan guru mengaitkannya ke kegiatan kelas & asesmen.',
        HUMAN_INDONESIAN_STYLE_RULE,
      ].join('\n');

      const basePayload = JSON.stringify({
        subject,
        phase,
        className,
        element,
        cpText: cpText || undefined,
        materialNames,
        materialDescription: materialDescription || undefined,
        tps,
        stimulusType,
        teacherBrief: teacherBrief || '(Tidak ada arahan khusus — sesuaikan paling alami dengan materi & TP di atas.)',
      });

      const callModel = async (inputPrompt: string) => {
        const interaction = await ai.interactions.create({
          model: AI_DEEP_MODEL,
          system_instruction: systemInstruction,
          input: inputPrompt,
          generation_config: AI_DEEP_THINKING_CONFIG,
          store: false,
          response_format: {
            type: 'text',
            mime_type: 'application/json',
            schema: RPP_STIMULUS_SCHEMA,
          },
        });
        const raw = (interaction.output_text || '').trim();
        if (!raw) return null;
        try {
          return JSON.parse(raw) as Record<string, unknown>;
        } catch {
          return null;
        }
      };

      let parsed = await callModel(
        [
          `Susun stimulus berjenis "${stimulusType}" dengan panjang WAJIB minimal 300 kata (target 360–460 kata).`,
          teacherBrief ? `Prioritaskan keinginan/arahan penyusun berikut: ${teacherBrief}` : '',
          `Data pembelajaran:\n${basePayload}`,
        ]
          .filter(Boolean)
          .join('\n\n'),
      );

      if (!parsed || !String(parsed.stimulusText ?? '').trim()) {
        return {
          ok: false,
          statusCode: 502,
          error: 'AI tidak mengembalikan teks stimulus yang valid. Silakan coba ulang.',
        };
      }

      let title = String(parsed.title ?? '').trim();
      let stimulusText = String(parsed.stimulusText ?? '').trim();
      let keyTakeaways = Array.isArray(parsed.keyTakeaways)
        ? parsed.keyTakeaways.map((k) => String(k ?? '').trim()).filter(Boolean).slice(0, 5)
        : [];
      let wordCount = countStimulusWords(stimulusText);

      // Automatic single expansion retry if the first draft is below the 300-word requirement
      if (wordCount < 300) {
        const expanded = await callModel(
          [
            `Draf stimulus sebelumnya baru terdiri dari ${wordCount} kata dan belum mencapai syarat WAJIB minimal 300 kata.`,
            `Kembangkan draf tersebut menjadi 380–480 kata yang utuh, lebih hidup, dan mendalam (tambahkan detail suasana, percakapan/sudut pandang, contoh nyata, atau data kontekstual yang relevan — bukan pengulangan kalimat!). Pertahankan judul, alur utama, jenis "${stimulusType}", dan keinginan penyusun.`,
            teacherBrief ? `Keinginan penyusun: ${teacherBrief}` : '',
            `Draf sebelumnya (${wordCount} kata):\nJudul: ${title}\n\n${stimulusText}`,
            `Konteks materi & TP:\n${basePayload}`,
          ]
            .filter(Boolean)
            .join('\n\n'),
        );
        if (expanded && String(expanded.stimulusText ?? '').trim()) {
          const expText = String(expanded.stimulusText ?? '').trim();
          const expCount = countStimulusWords(expText);
          if (expCount > wordCount) {
            title = String(expanded.title ?? title).trim() || title;
            stimulusText = expText;
            wordCount = expCount;
            if (Array.isArray(expanded.keyTakeaways) && expanded.keyTakeaways.length > 0) {
              keyTakeaways = expanded.keyTakeaways
                .map((k) => String(k ?? '').trim())
                .filter(Boolean)
                .slice(0, 5);
            }
          }
        }
      }

      return {
        ok: true,
        statusCode: 200,
        data: {
          title,
          stimulusText,
          wordCount,
          keyTakeaways,
        },
      };
    });
  });

  app.post('/api/rpp/generate-module/start', express.json({ limit: '512kb' }), (req, res) => {
    const body = (req.body || {}) as Record<string, unknown>;
    const moduleKey = String(body.module ?? '').trim();
    if (!RPP_VALID_MODULES.has(moduleKey)) {
      res.status(400).json({ error: 'Modul RPP/RPM tidak valid.' });
      return;
    }
    const ctx = ((body.context || {}) as Record<string, unknown>);
    const selectedModel = String(ctx.selectedModel ?? 'PBL').trim().slice(0, 80);
    const customModelName = String(ctx.customModelName ?? '').trim().slice(0, 100);
    const modelSyntax = (Array.isArray(ctx.modelSyntax) ? ctx.modelSyntax : [])
      .map((x) => String(x ?? '').trim().slice(0, 140))
      .filter(Boolean)
      .slice(0, 10);
    const totalMinutes = Math.max(20, Math.min(2000, Math.round(Number(ctx.totalMinutes) || 80)));

    const tps = (Array.isArray(ctx.tps) ? ctx.tps : [])
      .slice(0, 20)
      .map((t) => {
        const o = (t || {}) as Record<string, unknown>;
        return {
          id: String(o.id ?? '').trim().slice(0, 120),
          code: String(o.code ?? '').trim().slice(0, 40),
          description: String(o.description ?? '').trim().slice(0, 600),
          indicators: String(o.indicators ?? '').trim().slice(0, 600),
        };
      })
      .filter((t) => t.description);

    if (tps.length === 0) {
      res.status(400).json({ error: 'Pilih minimal 1 Tujuan Pembelajaran (TP) terlebih dahulu.' });
      return;
    }

    startTpAtpJob(res, async (ai) => {
      const materialLabel = (Array.isArray(ctx.materialNames) ? ctx.materialNames : [])
        .map((m) => String(m ?? '').trim())
        .filter(Boolean)
        .join(', ');
      const activeModelLabel = selectedModel === 'Lainnya' ? customModelName || 'Model Kustom' : selectedModel;

      const teacherStimulusText = String(ctx.stimulusText ?? '').trim();
      const teacherStimulusRule = teacherStimulusText
        ? `\nCATATAN STIMULUS PENYUSUN (WAJIB DIGUNAKAN): Guru sudah menyiapkan teks stimulus khusus (${countStimulusWords(teacherStimulusText)} kata) pada kolom \`stimulusText\`. Jadikan stimulus ini sebagai jangkar utama—rujuk detail, tokoh, situasi, data, atau kutipannya secara konkret di dalam kegiatan, pertanyaan, tugas, maupun observasi (jangan mengabaikannya atau mengganti dengan contoh generik lain!).`
        : '';

      const moduleInstructions: Record<string, string> = {
        design: [
          'Anda adalah guru senior sekaligus perancang pembelajaran Kurikulum Merdeka dan Pembelajaran Mendalam (Deep Learning).',
          'Tugas: Susun modul DESAIN PEMBELAJARAN yang BENAR-BENAR KHAS untuk materi, kelas, elemen, dan TP pada input — bukan salinan desain umum yang bisa dipakai di materi lain.',
          'ATURAN KETAT:',
          '1. Nilai secara jujur apakah `selectedModel` cocok dengan kata kerja operasional (KKO) dan produk akhir pada `tps`. Jika kurang pas, isi `modelFitStatus: "perlu_penyesuaian"`, jelaskan alasannya di `modelWarning`, dan usulkan alternatif di `suggestedAlternativeModel`.',
          '2. `pedagogicalStrategy` & `methodDetail`: jelaskan mengapa strategi dan metode tersebut efektif khusus untuk karakteristik materi ini (misal kesalahan umum siswa pada topik ini atau tantangan konkret yang dijumpai di kelas).',
          '3. `partnership`, `learningEnvironment`, `mediaResources`: sebutkan contoh konkret yang realistis di sekolah Indonesia (bukan frase kabur seperti "sumber autentik" atau "media relevan" — sebut jenis teks/benda/kasus/situasi nyata yang pas dengan materi!).',
          '4. `digitalUtilization`: opsional dan membumi (rencana tetap berjalan mulus bila proyektor/internet padam).',
          '5. `differentiation`: tulis konkret 3 lapis (Konten, Proses, Produk) yang menyebut langsung topik materi & jenis dukungan scaffolding nyata bagi siswa yang masih kesulitan vs tantangan bagi yang sudah mahir.',
          '6. `essentialQuestions`: 3 pertanyaan pemantik bernada obrolan manusiawi yang memancing rasa ingin tahu remaja SMP/SD/SMA terhadap fenomena nyata terkait materi (bukan pertanyaan hafalan "Apa pengertian...?").',
          '7. `initialKnowledge`: rumuskan secara realistis bekal awal sekaligus miskonsepsi yang sering dibawa siswa tentang materi ini.',
          '8. Gunakan istilah resmi 8 Dimensi Profil Lulusan: "Keimanan dan Ketakwaan terhadap Tuhan YME", "Kewargaan", "Penalaran Kritis", "Kreativitas", "Kolaborasi", "Kemandirian", "Kesehatan", "Komunikasi". Pilih 2–4 yang paling relevan saja.',
          HUMAN_INDONESIAN_STYLE_RULE,
          teacherStimulusRule,
        ].join('\n'),
        experience: [
          'Anda adalah guru praktisi Pembelajaran Mendalam (Mindful, Meaningful, Joyful) yang merancang skenario pertemuan nyata di kelas.',
          'Tugas: Susun modul PENGALAMAN BELAJAR yang hidup, spesifik, dan terasa ditulis langsung oleh guru yang akan mengajar besok pagi—dalam 3 fase wajib: `memahami` (Pendahuluan), `mengaplikasi` (Kegiatan Inti), dan `merefleksi` (Penutup).',
          `ATURAN SINTAKS: Fase \`mengaplikasi\` WAJIB mengikuti urutan sintaks model "${activeModelLabel}" pada \`modelSyntax\` secara PERSIS (satu step per sintaks).`,
          `ATURAN WAKTU: Total \`durationMinutes\` seluruh step di \`memahami\` + \`mengaplikasi\` + \`merefleksi\` HARUS tepat ${totalMinutes} menit dan proporsional (kegiatan inti paling besar).`,
          'ATURAN KEDALAMAN & KEASLIAN (ANTI-TEMPLATE):',
          '- Setiap `teacherActivity` harus memuat aksi nyata guru + contoh kalimat pendek/pertanyaan lisan alami yang benar-benar akan diucapkan di kelas sesuai materi & TP.',
          '- Setiap `studentActivity` harus menggambarkan aksi konkret yang bisa dilihat/didengar (menandai kata kunci pada teks X, membandingkan kasus Y, menulis argumen Z, berdiskusi berpasangan, memberi komentar membangun) — bukan kalimat hambar "melaksanakan tahap secara aktif".',
          '- `mediaResource`: sebut media spesifik yang sesuai materi (misalnya potongan berita lokal, contoh paragraf/diagram khusus topik ini, kartu kasus).',
          '- Integrasikan Mindful (fokus/kesadaran), Meaningful (alasan nyata/manfaat bagi siswa), dan Joyful (rasa senang/apresiasi/tantangan ringan yang alami) tanpa terkesan tempelan.',
          '- Cantumkan `tpLink` (kode TP) dan `assessmentLink` yang cocok dengan tahap tersebut.',
          '- `teacherReflection`: 3 pertanyaan evaluasi diri guru yang spesifik terhadap keberhasilan langkah dan potensi hambatan pada materi ini.',
          '- `remedialEnrichment`: langkah remedial konkret (misal untuk miskonsepsi spesifik di materi ini) dan pengayaan menantang bagi siswa yang tuntas cepat.',
          HUMAN_INDONESIAN_STYLE_RULE,
          teacherStimulusRule,
        ].join('\n'),
        assessment: [
          'Anda adalah perancang asesmen autentik Kurikulum Merdeka yang sangat teliti dan praktis.',
          'Tugas: Susun paket ASESMEN MENDALAM yang siap langsung dipakai guru di kelas (bukan ringkasan umum!).',
          '1. `tpAnalyses`: bedah setiap TP secara jujur (kompetensi inti/KKO, objek materi spesifik, jenis aktivitas, produk/unjuk kerja konkret, 2–4 indikator ketercapaian yang teramati dan berjenjang, serta bentuk sumatif yang paling tepat).',
          '2. `diagnostic` (Asesmen Awal): susun TEPAT 3 pertanyaan diagnostik kontekstual (lisan/tulis singkat 3–5 menit) untuk memetakan bekal awal sekaligus menangkap miskonsepsi khas pada materi ini. Untuk tiap pertanyaan isi lengkap `purpose`, `observedAspect`, dan `interpretation` (tindak lanjut guru nyata bila jawaban siswa masih keliru vs sudah tepat).',
          '3. `formative` (Asesmen Formatif): buat 4 baris observasi proses yang terkait erat dengan momen kegiatan pada `existingExperience` (jika tersedia) dan indikator TP. Tulis `evidenceExample` berupa contoh ucapan/tulisan/perilaku siswa yang nyata di kelas, serta `followUpAction` berupa umpan balik langsung guru (bukan kalimat umum "berikan bimbingan").',
          '4. `summative` (Asesmen Sumatif MENDALAM): WAJIB selaras dengan kompetensi dominan TP (Menulis→karya tertulis autentik, Berbicara→unjuk kerja lisan/presentasi, Menyimak→pemahaman simakan berbasis rekaman/pembacaan guru, Membaca/Memirsa→analisis teks/visual berbasis bukti; jangan otomatis memilih presentasi jika TP bukan berbicara).',
          '   - `instrumentTitle`: judul asesmen yang spesifik dan membumi.',
          '   - `instructions`: petunjuk pengerjaan lengkap dan ramah bagi siswa (durasi, aturan, format jawaban, kriteria singkat).',
          '   - `tasks`: susun 4–6 butir soal/tugas BERBASIS STIMULUS yang mendalam dan berjenjang dari penerapan (C3) hingga analisis, evaluasi, atau penciptaan (C4–C6). Sertakan mini-stimulus/kasus/kutipan konkret langsung di dalam butir soal bila diperlukan — jangan pernah menulis soal pendek kabur seperti "Jelaskan materi yang telah dipelajari!".',
          '   - `expectedProduct`: deskripsi rinci hasil akhir yang harus dikumpulkan/ditampilkan siswa.',
          '   - `answerKeyOrCriteria`: kunci jawaban konkret atau acuan jawaban tiap butir tugas, rincian skor per nomor (total 100), panduan konversi nilai, serta catatan tindak lanjut remedial & pengayaan spesifik per kompetensi.',
          HUMAN_INDONESIAN_STYLE_RULE,
          teacherStimulusRule,
        ].join('\n'),
        lkpd: [
          'Anda adalah guru kreatif perancang Lembar Kerja Peserta Didik (LKPD) cetak yang benar-benar disukai siswa—hangat, membumi, interaktif, dan SANGAT BERBEDA suasananya dari teks RPP.',
          'Tugas: Susun LKPD lengkap 11 komponen yang siap dicetak dan langsung dikerjakan siswa tanpa guru harus menjelaskan ulang kalimat membingungkan:',
          '- `title` & `subtitle`: judul yang menarik, dekat dengan dunia siswa, dan khas untuk materi ini (hindari judul kering "LKPD Materi X").',
          '- `objective`: tulis dalam sudut pandang siswa yang hangat ("Setelah mengerjakan lembar ini, kamu bisa...").',
          '- `studentInstructions`: 4–5 petunjuk kerja yang jelas, ramah, dan langsung membimbing siswa (gunakan sapaan "kamu/kalian").',
          '- `toolsAndMaterials`: daftar alat/bahan nyata yang benar-benar digunakan dalam lembar kerja ini.',
          teacherStimulusText
            ? `- \`stimulusText\`: WAJIB salin utuh teks \`stimulusText\` milik penyusun (${countStimulusWords(teacherStimulusText)} kata) tanpa meringkas, memotong, atau menggantinya! Seluruh langkah, pertanyaan di \`tasks\`, dan \`workspaceTable\` harus mengacu langsung pada detail isi stimulus tersebut.`
            : '- `stimulusText`: WAJIB buat STIMULUS ASLI & KAYA (minimal 300 kata, ideal 320–420 kata) yang ditulis khusus untuk materi ini—boleh berupa kutipan teks autentik, kisah pendek keseharian remaja Indonesia, dialog situasi nyata, kasus sekolah/masyarakat, atau ringkasan data/perbandingan konkret. Stimulus ini HARUS benar-benar dirujuk oleh pertanyaan di `tasks`!',
          '- `activitySteps`: 4–6 langkah belajar berjenjang yang alami (membaca/mengamati stimulus → menandai & bertanya → mendiskusikan/menganalisis → merancang/menyusun hasil → saling memeriksa), menyebut langsung unsur pada `stimulusText`.',
          '- `tasks`: 4–6 tugas bertahap dari mudah (C2: menemukan informasi dari stimulus) → sedang (C3–C4: membandingkan, mengelompokkan, atau menganalisis bukti dari stimulus) → menantang/HOTS (C5–C6: memberi alasan kritis, memperbaiki, atau menciptakan gagasan/produk asli). Setiap tugas memiliki `responseHint` sebagai pancingan berpikir siswa (bukan bocoran jawaban).',
          '- `workspaceTable`: tabel kerja siap cetak dengan `title`, `columns` yang spesifik untuk topik (bukan kolom generik "No | Aspek | Keterangan"), dan 3–5 `rows` berisi pemandu baris di kolom pertama serta ruang kosong/petunjuk singkat di kolom lain untuk diisi siswa.',
          '- `expectedProduct`: gambaran nyata hasil akhir yang bisa dibanggakan siswa.',
          '- `studentReflection`: 3 pertanyaan refleksi diri bernada akrab dan jujur yang menyentuh keterampilan spesifik materi ini, bagian yang paling menantang, dan hubungannya dengan kehidupan sehari-hari siswa.',
          'Selaraskan substansi dengan TP, materi, model pembelajaran, dan (bila tersedia) `existingDesign` & `existingExperience`, TETAP gunakan suara penulisan LKPD yang segar dan berbeda dari RPP.',
          HUMAN_INDONESIAN_STYLE_RULE,
        ].join('\n'),
        rubric: [
          'Anda adalah pakar penilaian rubrik autentik Kurikulum Merdeka.',
          'Tugas: Susun RUBRIK PENILAIAN skala 1–4 yang spesifik, teramati secara kasat mata, dan adil bagi siswa (1 = Mulai Berkembang, 2 = Cukup Berkembang, 3 = Berkembang Sesuai Harapan, 4 = Sangat Berkembang).',
          'ATURAN KETAT:',
          '1. Buat 4–5 kriteria `lkpdCriteria` yang mengacu langsung pada TP dan tugas/produk spesifik di `existingLkpd` (jika tersedia). Deskriptor level 1–4 harus memuat bukti teramati yang jelas perbedaannya (misal ketepatan bukti/argumen, kelengkapan unsur, orisinalitas, struktur/kaidah nyata materi ini) — DILARANG menggunakan kata malas seperti "cukup baik/baik/sangat baik" tanpa kriteria pembeda.',
          '2. Total `weightPercent` di `lkpdCriteria` wajib berjumlah 100.',
          '3. Set `includePresentationRubric: true` dan isi `presentationCriteria` (bobot total 100) HANYA jika TP secara eksplisit menuntut keterampilan berbicara/presentasi/unjuk kerja lisan. Jika tidak, set `false` dan `presentationCriteria: []` lalu jelaskan alasannya di `presentationRationale`.',
          '4. Cantumkan rumus transparan: "Nilai akhir = (Skor perolehan / Skor maksimal) × 100" di `scoreFormulaNote`, serta catatan praktis penskoran untuk guru di `teacherScoringNotes` (cara memberi umpan balik manusiawi tanpa menjatuhkan kepercayaan diri siswa).',
          HUMAN_INDONESIAN_STYLE_RULE,
          teacherStimulusRule,
        ].join('\n'),
        alignment: [
          'Anda adalah auditor kualitas perangkat ajar (Learning Alignment Checker) yang jujur, teliti, dan berpihak pada guru.',
          'Tugas: Periksa secara KRITIS keselarasan antara:',
          '1. TP → Desain & Model Pembelajaran',
          '2. Alokasi Waktu → Langkah Pembelajaran',
          '3. TP → Langkah Pengalaman Belajar',
          '4. TP → LKPD (termasuk apakah stimulus & tugas LKPD benar-benar menagih KKO pada TP)',
          '5. TP → Indikator Asesmen (Awal, Formatif, Sumatif)',
          '6. Asesmen & LKPD → Rubrik Penilaian',
          'ATURAN KEJUJURAN: Beri status "Sesuai" | "Perlu perbaikan" | "Belum terukur". JANGAN pernah memberi "Sesuai" bila komponen kosong, terlalu umum/template, KKO TP tidak muncul di asesmen/rubrik, atau alokasi waktu tidak realistis. Tulis temuan dan rekomendasi perbaikan yang spesifik dan mudah ditindaklanjuti guru.',
          HUMAN_INDONESIAN_STYLE_RULE,
          teacherStimulusRule,
        ].join('\n'),
      };

      const promptPayload = JSON.stringify({
        ...ctx,
        tps,
        modelSyntax: modelSyntax.length > 0 ? modelSyntax : undefined,
        totalMinutes,
      });

      const interaction = await ai.interactions.create({
        model: AI_DEEP_MODEL,
        system_instruction: moduleInstructions[moduleKey],
        input: [
          `Susun modul "${moduleKey}" yang MENDALAM, otentik, tidak template, dan siap langsung dipakai guru.`,
          materialLabel ? `Fokus materi utama: ${materialLabel}.` : '',
          `Pastikan setiap kalimat, contoh, stimulus, pertanyaan, dan tugas khas untuk materi/TP/kelas berikut:`,
          promptPayload,
        ]
          .filter(Boolean)
          .join('\n'),
        generation_config: AI_DEEP_THINKING_CONFIG,
        store: false,
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: RPP_SCHEMAS[moduleKey],
        },
      });

      const rawJson = (interaction.output_text || '').trim();
      if (!rawJson) {
        return { ok: false, statusCode: 502, error: 'AI tidak mengembalikan data modul. Silakan coba ulang.' };
      }

      let parsed: Record<string, unknown>;
      try {
        parsed = JSON.parse(rawJson) as Record<string, unknown>;
      } catch {
        return { ok: false, statusCode: 502, error: 'Respons AI tidak dalam format JSON yang valid. Silakan coba lagi.' };
      }

      const makeId = (prefix: string, idx: number) => `${prefix}-${Date.now().toString(36)}-${idx}`;

      if (moduleKey === 'design') {
        return {
          ok: true,
          statusCode: 200,
          data: {
            selectedModel: selectedModel as string,
            customModelName: customModelName || undefined,
            modelFitStatus: parsed.modelFitStatus === 'perlu_penyesuaian' ? 'perlu_penyesuaian' : 'sesuai',
            modelRationale: String(parsed.modelRationale ?? '').trim(),
            modelWarning: String(parsed.modelWarning ?? '').trim() || undefined,
            suggestedAlternativeModel: String(parsed.suggestedAlternativeModel ?? '').trim() || undefined,
            pedagogicalStrategy: String(parsed.pedagogicalStrategy ?? '').trim(),
            methodDetail: String(parsed.methodDetail ?? '').trim(),
            partnership: String(parsed.partnership ?? '').trim(),
            learningEnvironment: String(parsed.learningEnvironment ?? '').trim(),
            digitalUtilization: String(parsed.digitalUtilization ?? '').trim(),
            mediaResources: String(parsed.mediaResources ?? '').trim(),
            differentiation: String(parsed.differentiation ?? '').trim(),
            essentialQuestions: String(parsed.essentialQuestions ?? '').trim(),
            initialKnowledge: String(parsed.initialKnowledge ?? '').trim(),
            recommendedDimensions: Array.isArray(parsed.recommendedDimensions)
              ? parsed.recommendedDimensions.map((d) => String(d ?? '').trim()).filter(Boolean).slice(0, 5)
              : [],
            dimensionRecommendationReason: String(parsed.dimensionRecommendationReason ?? '').trim(),
            cpTextSnapshot: String(ctx.cpText ?? '').trim(),
          },
        };
      }

      if (moduleKey === 'experience') {
        const mapSteps = (phaseObj: unknown, prefix: string) => {
          const steps = Array.isArray((phaseObj as Record<string, unknown>)?.steps)
            ? ((phaseObj as Record<string, unknown>).steps as Array<Record<string, unknown>>)
            : [];
          return steps.slice(0, 10).map((s, idx) => ({
            id: makeId(prefix, idx),
            syntaxLabel: String(s.syntaxLabel ?? `Langkah ${idx + 1}`).trim(),
            teacherActivity: String(s.teacherActivity ?? '').trim(),
            studentActivity: String(s.studentActivity ?? '').trim(),
            mediaResource: String(s.mediaResource ?? 'LKPD & buku teks').trim(),
            durationMinutes: Math.max(2, Math.round(Number(s.durationMinutes) || 10)),
            tpLink: String(s.tpLink ?? tps[0]?.code ?? 'TP').trim(),
            assessmentLink: String(s.assessmentLink ?? 'Observasi Formatif').trim(),
            principleTag: normalizePrincipleTag(s.principleTag),
            specialNote: String(s.specialNote ?? '').trim() || undefined,
          }));
        };
        const rawPhases = {
          memahami: mapSteps(parsed.memahami, 'mem'),
          mengaplikasi: mapSteps(parsed.mengaplikasi, 'apl'),
          merefleksi: mapSteps(parsed.merefleksi, 'ref'),
        };
        normalizeStepDurationsToTotal(rawPhases, totalMinutes);
        return {
          ok: true,
          statusCode: 200,
          data: {
            memahami: {
              title: 'Memahami (Pendahuluan)',
              subtitle: 'Menghadirkan kesadaran penuh, koneksi bermakna, dan kesiapan belajar',
              principleFocus: 'Mindful & Meaningful',
              steps: rawPhases.memahami,
            },
            mengaplikasi: {
              title: 'Mengaplikasi (Kegiatan Inti)',
              subtitle: `Sintaks ${selectedModel === 'Lainnya' ? customModelName || 'Model Kustom' : selectedModel}`,
              principleFocus: 'Meaningful & Joyful',
              steps: rawPhases.mengaplikasi,
            },
            merefleksi: {
              title: 'Merefleksi (Penutup)',
              subtitle: 'Penguatan makna, refleksi diri, apresiasi, dan tindak lanjut',
              principleFocus: 'Mindful & Joyful',
              steps: rawPhases.merefleksi,
            },
            teacherReflection: String(parsed.teacherReflection ?? '').trim(),
            remedialEnrichment: String(parsed.remedialEnrichment ?? '').trim(),
          },
        };
      }

      if (moduleKey === 'rubric') {
        const mapCriteria = (list: unknown, prefix: string) =>
          (Array.isArray(list) ? list : []).slice(0, 8).map((c, idx) => {
            const o = (c || {}) as Record<string, unknown>;
            return {
              id: makeId(prefix, idx),
              aspect: String(o.aspect ?? `Aspek ${idx + 1}`).trim(),
              indicator: String(o.indicator ?? '').trim(),
              tpLink: String(o.tpLink ?? tps[0]?.code ?? 'TP').trim(),
              weightPercent: Math.max(5, Math.round(Number(o.weightPercent) || 25)),
              level1: String(o.level1 ?? '').trim(),
              level2: String(o.level2 ?? '').trim(),
              level3: String(o.level3 ?? '').trim(),
              level4: String(o.level4 ?? '').trim(),
            };
          });
        const lkpdCriteria = mapCriteria(parsed.lkpdCriteria, 'rlk');
        normalizeRubricWeightsTo100(lkpdCriteria);
        const tpCombinedText = tps.map((t) => `${t.description} ${t.indicators}`).join(' ').toLowerCase();
        const tpNeedsPresentation =
          /(berbicara|mempresentasi|menyajikan secara lisan|berargumen|pidato|wawancara|ceramah|debat|diskusi lisan|unjuk kerja lisan)/.test(
            tpCombinedText,
          );
        const includePres = Boolean(parsed.includePresentationRubric) && tpNeedsPresentation;
        const presCriteria = includePres ? mapCriteria(parsed.presentationCriteria, 'rpr') : [];
        if (presCriteria.length > 0) normalizeRubricWeightsTo100(presCriteria);
        return {
          ok: true,
          statusCode: 200,
          data: {
            scoreFormulaNote:
              String(parsed.scoreFormulaNote ?? '').trim() ||
              'Nilai akhir = (Skor perolehan / Skor maksimal) × 100. Total bobot kriteria = 100%.',
            lkpdRubricTitle: String(parsed.lkpdRubricTitle ?? 'Rubrik Penilaian LKPD').trim(),
            lkpdCriteria,
            includePresentationRubric: includePres && presCriteria.length > 0,
            presentationRationale:
              includePres && presCriteria.length > 0
                ? String(parsed.presentationRationale ?? '').trim()
                : 'Rubrik presentasi tidak diaktifkan karena TP yang dipilih tidak secara eksplisit menuntut keterampilan berbicara/presentasi lisan.',
            presentationCriteria: presCriteria,
            teacherScoringNotes: String(parsed.teacherScoringNotes ?? '').trim() || undefined,
          },
        };
      }

      if (moduleKey === 'alignment') {
        const checks = (Array.isArray(parsed.checks) ? parsed.checks : []).slice(0, 10).map((item) => {
          const o = (item || {}) as Record<string, unknown>;
          const st = String(o.status ?? '');
          const status =
            st === 'Sesuai' || st === 'Perlu perbaikan' || st === 'Belum terukur' ? st : 'Perlu perbaikan';
          return {
            dimension: String(o.dimension ?? '').trim(),
            sourceRef: String(o.sourceRef ?? '').trim(),
            targetRef: String(o.targetRef ?? '').trim(),
            status,
            finding: String(o.finding ?? '').trim(),
            recommendation: String(o.recommendation ?? '').trim(),
          };
        });
        const sesuaiCount = checks.filter((c) => c.status === 'Sesuai').length;
        const hasUnmeasured = checks.some((c) => c.status === 'Belum terukur');
        const score = checks.length > 0 ? Math.round((sesuaiCount / checks.length) * 100) : 0;
        const overallStatus = hasUnmeasured
          ? 'Belum terukur'
          : sesuaiCount === checks.length && checks.length > 0
            ? 'Sesuai'
            : 'Perlu perbaikan';
        return {
          ok: true,
          statusCode: 200,
          data: {
            overallStatus,
            overallScorePercent: score,
            summary: String(parsed.summary ?? '').trim(),
            checks,
            checkedAt: new Date().toISOString(),
            engine: 'ai',
          },
        };
      }

      // Preserve teacher-provided stimulus verbatim in LKPD output so it stays >= 300 words
      if (moduleKey === 'lkpd' && teacherStimulusText) {
        parsed.stimulusText = teacherStimulusText;
      }

      // Normalize LKPD table rows into Firestore-safe objects ({ cells: string[] }[])
      if (
        moduleKey === 'lkpd' &&
        parsed.workspaceTable &&
        typeof parsed.workspaceTable === 'object'
      ) {
        const wt = parsed.workspaceTable as Record<string, unknown>;
        if (Array.isArray(wt.rows)) {
          wt.rows = wt.rows.map((row) =>
            Array.isArray(row)
              ? { cells: row.map((cell) => String(cell ?? '')) }
              : row && typeof row === 'object' && Array.isArray((row as { cells?: unknown }).cells)
                ? { cells: (row as { cells: unknown[] }).cells.map((cell) => String(cell ?? '')) }
                : { cells: [] },
          );
        }
      }

      // assessment & lkpd return structured JSON directly matching schema
      return { ok: true, statusCode: 200, data: parsed };
    });
  });

  app.use(express.json({ limit: '128kb' }));

  app.post('/api/ai/assist', async (req, res) => {
    try {
      const body = (req.body || {}) as Record<string, unknown>;
      const task = typeof body.task === 'string' ? body.task : '';
      if (!VALID_TASKS.has(task)) {
        res.status(400).json({ error: 'Jenis tugas asisten tidak valid.' });
        return;
      }

      const ai = createAiClient();
      if (!ai) {
        res.status(503).json({
          error:
            'Layanan asisten belum dikonfigurasi pada server ini (GEMINI_API_KEY belum tersedia). Seluruh fitur administrasi manual tetap dapat digunakan sepenuhnya.',
        });
        return;
      }

      const subject = String(body.subject ?? 'Umum').trim().slice(0, 100);
      const phase = String(body.phase ?? '').trim().slice(0, 40);
      const context = String(body.context ?? '').trim().slice(0, 3500);
      const extraInstruction = String(body.extraInstruction ?? '').trim().slice(0, 600);

      const promptParts = [
        `Tugas: ${TASK_PROMPTS[task as AiAssistTask]}`,
        `Mata Pelajaran: ${subject}${phase ? ` | Fase: ${phase}` : ''}`,
        context ? `Konteks Dokumen:\n${context}` : 'Konteks Dokumen: (belum diisi)',
      ];
      if (extraInstruction) {
        promptParts.push(`Arahan Tambahan Guru:\n${extraInstruction}`);
      }

      const interaction = await ai.interactions.create({
        model: AI_DEEP_MODEL,
        system_instruction: [
          'Anda adalah guru senior sekaligus konsultan penyusunan administrasi Kurikulum Merdeka Indonesia.',
          'Berikan draf saran yang ringkas, terstruktur, praktis, dan siap ditinjau guru dalam Bahasa Indonesia yang alami dan sopan—tidak kaku seperti template AI.',
          'Jangan pernah mengarang tanggal libur nasional resmi atau menyertakan identitas pribadi siswa.',
          HUMAN_INDONESIAN_STYLE_RULE,
        ].join('\n'),
        input: promptParts.join('\n\n'),
        generation_config: AI_DEEP_THINKING_CONFIG,
        store: false,
      });

      const text = (interaction.output_text || '').trim();
      if (!text) {
        res.status(502).json({
          error: 'Asisten tidak mengembalikan teks saran. Silakan coba lagi atau isi secara manual.',
        });
        return;
      }

      res.json({ text });
    } catch (err) {
      console.error('AI assist error:', err);
      res.status(500).json({
        error:
          'Gagal menghubungi layanan asisten saat ini. Anda tetap dapat melanjutkan pekerjaan secara manual.',
      });
    }
  });

  app.get('/api/tp-atp/status', (_req, res) => {
    res.json({
      ok: true,
      aiConfigured: Boolean(process.env.GEMINI_API_KEY?.trim()),
    });
  });

  app.use('/api', (_req, res) => {
    res.status(404).json({ error: 'Endpoint API tidak ditemukan pada server ini.' });
  });

  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    if (fs.existsSync(distDir)) {
      app.use(express.static(distDir));
      app.get('*', (_req, res) => {
        res.sendFile(path.join(distDir, 'index.html'));
      });
    }
  }

  app.listen(port, '0.0.0.0', () => {
    console.log(`EduLog Pro server listening on http://0.0.0.0:${port}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
