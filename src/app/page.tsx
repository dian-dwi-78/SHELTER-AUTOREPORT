'use client';

import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { signIn, signOut, useSession } from 'next-auth/react';
import UploadModal from '@/components/UploadModal';
import HistoryModal from '@/components/HistoryModal';
import type {
  AiNarrativeResponse,
  PhotoItem,
  PptSlide,
  RawFileAttachment,
  ReportMeta,
  SendEmailPayload,
} from '@/types/report';
import {
  SHELTER_LOGO_BASE64,
  buildCleanReportHtml,
  buildEmailInlineHtml,
  compressImage,
  dateKey,
  fileToBase64,
  fmtDateFull,
  fmtDateListCompact,
  fmtDateMed,
  fmtDateShort,
  fmtNum,
  parseExcelDate,
  stripEmoji,
  toProperCase,
} from '@/lib/reportUtils';

type ExcelRow = Record<string, unknown>;

type EditableSubmateri = {
  topik: string;
  format: 'poin' | 'paragraf';
  uraianParagraf: string;
  uraianPoin: string[];
};

type EditableAnalisis = {
  judul: string;
  isi: string;
};

type EmailRecipientForm = {
  id: string;
  recipient: string;
  to: string;
  cc: string;
  bcc: string;
  subject: string;
  replyTo: string;
  pemateri: string;
};

type SessionWithAuthError = {
  user?: {
    name?: string | null;
    email?: string | null;
    image?: string | null;
  };
  error?: 'RefreshTokenError';
};

const TOP_STRIP_COLORS = [
  '#0a0e52', '#0d165c', '#122070', '#172b81', '#1b368f', '#20419e',
  '#2851b0', '#3564c3', '#4777d4', '#5e8cdf', '#80aae9', '#aed0f5',
];

const EDIT_INPUT_CLS =
  'w-full rounded-md border border-dashed border-[#3157b5] bg-blue-50/60 px-2.5 py-1.5 text-slate-800 focus:border-[#132879] focus:bg-white focus:outline-none';

export default function TrainingReportPage() {
  const { data: rawSession, status: sessionStatus } = useSession();
  const session = rawSession as SessionWithAuthError | null;
  const isLoggedIn = Boolean(session?.user?.email);
  const hasTokenError = session?.error === 'RefreshTokenError';
  const senderProfileName = session?.user?.name?.trim() || session?.user?.email || 'Tim Training';
  const reportRef = useRef<HTMLDivElement>(null);

  const [meta, setMeta] = useState<ReportMeta>({
    entitas: 'PT Shelter Indonesia',
    site: '',
    namaTraining: '',
    targetPeserta: '',
    metode: 'Offline',
    pemateri: '',
    waktuSesi: '',
    ttd: '',
    tujuan: '',
  });

  const [absensiRows, setAbsensiRows] = useState<ExcelRow[]>([]);
  const [testRows, setTestRows] = useState<ExcelRow[]>([]);
  const [pptSlides, setPptSlides] = useState<PptSlide[]>([]);
  const [photos, setPhotos] = useState<PhotoItem[]>([]);
  const [rawExcelFiles, setRawExcelFiles] = useState<RawFileAttachment[]>([]);
  const [rawPptFile, setRawPptFile] = useState<RawFileAttachment | null>(null);
  const [aiData, setAiData] = useState<AiNarrativeResponse | null>(null);

  // ============================================================================
  // INLINE EDIT MODE & OVERRIDE STATES (TERMASUK INFORMASI PELAKSANAAN)
  // ============================================================================
  const [isEditMode, setIsEditMode] = useState(false);
  const [customRecipient, setCustomRecipient] = useState<string | null>(null);
  const [customSite, setCustomSite] = useState<string | null>(null);
  const [customJudul, setCustomJudul] = useState<string | null>(null);
  const [customHariTanggal, setCustomHariTanggal] = useState<string | null>(null);
  const [customJumlahSesi, setCustomJumlahSesi] = useState<string | null>(null);
  const [customWaktuSesi, setCustomWaktuSesi] = useState<string | null>(null);
  const [customEvaluasi, setCustomEvaluasi] = useState<string | null>(null);

  const [customSummary, setCustomSummary] = useState<string | null>(null);
  const [customGoals, setCustomGoals] = useState<string[] | null>(null);
  const [customSubmateri, setCustomSubmateri] = useState<EditableSubmateri[] | null>(null);
  const [customAnalisis, setCustomAnalisis] = useState<EditableAnalisis[] | null>(null);
  const [customKesimpulan, setCustomKesimpulan] = useState<string | null>(null);
  const [customClosing, setCustomClosing] = useState<string | null>(null);
  const [customAttendanceNames, setCustomAttendanceNames] = useState<Record<string, string>>({});

  // Process & Status indicators
  const [status, setStatus] = useState<{ msg: string; type: '' | 'ok' | 'err' }>({
    msg: 'Siap. Mulai dengan klik "1. Upload File" untuk menyusun laporan.',
    type: '',
  });
  const [isReadingFile, setIsReadingFile] = useState(false);
  const [isAiLoading, setIsAiLoading] = useState(false);
  const [isSendingEmail, setIsSendingEmail] = useState(false);
  const [sendingProgress, setSendingProgress] = useState('');

  // Modal & Dropdown states
  const [uploadModalOpen, setUploadModalOpen] = useState(false);
  const [uploadModalError, setUploadModalError] = useState<string | null>(null);
  const [historyModalOpen, setHistoryModalOpen] = useState(false);
  const [downloadMenuOpen, setDownloadMenuOpen] = useState(false);

  // Multi-form penerima email
  const [emailModalOpen, setEmailModalOpen] = useState(false);
  const [emailForms, setEmailForms] = useState<EmailRecipientForm[]>([]);

  // ============================================================================
  // AUTO-LOGOUT SAAT REFRESH TOKEN GOOGLE GAGAL / HABIS
  // ============================================================================
  useEffect(() => {
    if (hasTokenError) {
      setStatus({
        msg: 'Sesi Google telah berakhir. Anda otomatis keluar—silakan klik LOGIN GOOGLE kembali.',
        type: 'err',
      });
      signOut({ redirect: false });
    }
  }, [hasTokenError]);

  // ============================================================================
  // 1. PARSE EXCEL, PPTX, FOTO
  // ============================================================================
  async function handleExcelUpload(e: React.ChangeEvent<HTMLInputElement>) {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    setIsReadingFile(true);
    setUploadModalError(null);
    setStatus({ msg: `Membaca ${files.length} file Excel...`, type: '' });

    try {
      const newAbsensi: ExcelRow[] = [];
      const newTests: ExcelRow[] = [];
      const newRaw: RawFileAttachment[] = [];

      for (const file of files) {
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(new Uint8Array(buf), { type: 'array' });

        wb.SheetNames.forEach((sheetName) => {
          const rows = XLSX.utils.sheet_to_json<ExcelRow>(wb.Sheets[sheetName], { defval: null });
          if (!rows.length) return;
          const cols = Object.keys(rows[0]).map((c) => c.trim().toLowerCase());

          if (cols.includes('jenis tes') && cols.some((c) => c.includes('skor'))) {
            newTests.push(...rows);
          } else if (cols.includes('judul meeting') || cols.includes('nama') || cols.includes('penempatan')) {
            newAbsensi.push(...rows);
          }
        });

        const base64 = await fileToBase64(file);
        newRaw.push({
          name: file.name,
          mimeType: file.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          base64,
        });
      }

      setAbsensiRows((prev) => [...prev, ...newAbsensi]);
      setTestRows((prev) => [...prev, ...newTests]);
      setRawExcelFiles((prev) => [...prev, ...newRaw]);
      setStatus({ msg: `Berhasil memuat ${files.length} file Excel.`, type: 'ok' });
    } catch (err: unknown) {
      const msg = `Gagal membaca Excel: ${err instanceof Error ? err.message : err}`;
      setStatus({ msg, type: 'err' });
      setUploadModalError(msg);
    } finally {
      setIsReadingFile(false);
      e.target.value = '';
    }
  }

  async function handlePptUpload(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    setIsReadingFile(true);
    setUploadModalError(null);
    setStatus({ msg: `Mengekstrak materi dari ${file.name}...`, type: '' });

    try {
      const zip = await JSZip.loadAsync(file);
      const slideFiles = Object.keys(zip.files)
        .filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p))
        .sort((a, b) => {
          const na = parseInt(a.match(/slide(\d+)\.xml/)?.[1] || '0', 10);
          const nb = parseInt(b.match(/slide(\d+)\.xml/)?.[1] || '0', 10);
          return na - nb;
        });

      const parser = new DOMParser();
      const slides: PptSlide[] = [];

      for (const sf of slideFiles) {
        const xmlText = await zip.files[sf].async('string');
        const doc = parser.parseFromString(xmlText, 'application/xml');
        const paragraphs = Array.from(doc.getElementsByTagName('a:p'));
        const lines = paragraphs
          .map((p) =>
            Array.from(p.getElementsByTagName('a:t'))
              .map((t) => t.textContent)
              .join('')
              .trim()
          )
          .filter(Boolean);

        if (lines.length) {
          slides.push({ title: lines[0], body: lines.slice(1) });
        }
      }

      setPptSlides(slides);
      setAiData(null);
      if (slides.length) {
        setMeta((prev) => ({
          ...prev,
          namaTraining: prev.namaTraining || toProperCase(slides[0].title),
          targetPeserta: prev.targetPeserta || (slides[0].body.length ? toProperCase(slides[0].body.join(' · ')) : ''),
        }));
      }

      const base64 = await fileToBase64(file);
      setRawPptFile({
        name: file.name,
        mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        base64,
      });

      setStatus({
        msg: `Materi PPT berhasil diekstrak (${slides.length} slide). Klik "Simpan" untuk merapikan dengan AI.`,
        type: 'ok',
      });
    } catch (err: unknown) {
      const msg = `Gagal membaca PPTX: ${err instanceof Error ? err.message : err}`;
      setStatus({ msg, type: 'err' });
      setUploadModalError(msg);
    } finally {
      setIsReadingFile(false);
      e.target.value = '';
    }
  }

  async function handlePhotoUpload(e: React.ChangeEvent<HTMLInputElement>) {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    setIsReadingFile(true);
    setUploadModalError(null);
    setStatus({ msg: `Mengompresi ${files.length} foto dokumentasi...`, type: '' });

    try {
      const added: PhotoItem[] = [];
      for (let i = 0; i < files.length; i++) {
        const src = await compressImage(files[i], 1000, 0.75);
        added.push({ src, caption: `Dokumentasi ${photos.length + i + 1}` });
      }
      setPhotos((prev) => [...prev, ...added]);
      setStatus({ msg: `Berhasil menambahkan ${files.length} foto (terkompresi).`, type: 'ok' });
    } catch (err: unknown) {
      const msg = `Gagal memproses foto: ${err instanceof Error ? err.message : err}`;
      setStatus({ msg, type: 'err' });
      setUploadModalError(msg);
    } finally {
      setIsReadingFile(false);
      e.target.value = '';
    }
  }

  // ============================================================================
  // 2. KALKULASI DATA LAPORAN (CLIENT-SIDE PRESISI)
  // ============================================================================
  const computed = useMemo(() => {
    const judul =
      meta.namaTraining ||
      (absensiRows[0] && toProperCase(absensiRows[0]['Judul Meeting'])) ||
      (pptSlides[0] && toProperCase(pptSlides[0].title)) ||
      '-';

    const sites = Array.from(
      new Set(
        absensiRows
          .map((r) => r['Penempatan'])
          .filter(Boolean)
          .map((s) => String(s).trim())
      )
    );
    const site = meta.site || (sites.length ? sites.slice(0, 3).join(', ') : '-');
    const entitas = meta.entitas || 'PT Shelter Indonesia';

    const byNik = new Map<
      string,
      { nik: string; nama: string; pre: number | null; post: number | null; preNull: boolean; date: string }
    >();
    const byDateScore: Record<string, { pre: number[]; post: number[] }> = {};
    let jumlahSoal = 20;

    testRows.forEach((r) => {
      const nik = String(r['NIK'] || r['Nama Karyawan'] || '').trim();
      if (!nik) return;
      const jenis = String(r['Jenis Tes'] || '').toLowerCase();
      const skor = Number(r['Skor (0-100)']);
      const dk = dateKey(parseExcelDate(r['Waktu']));

      if (r['Benar'] && String(r['Benar']).includes('/')) {
        const q = parseInt(String(r['Benar']).split('/')[1], 10);
        if (!isNaN(q)) jumlahSoal = q;
      }

      let hasNull = false;
      if (r['Detail Jawaban']) {
        try {
          const arr = JSON.parse(String(r['Detail Jawaban']));
          if (Array.isArray(arr) && arr.some((x) => x === null)) hasNull = true;
        } catch {}
      }

      if (!byNik.has(nik)) {
        byNik.set(nik, { nik, nama: String(r['Nama Karyawan'] || '').trim(), pre: null, post: null, preNull: false, date: dk });
      }
      const item = byNik.get(nik)!;
      if (jenis.includes('pre')) {
        item.pre = isNaN(skor) ? null : skor;
        item.preNull = hasNull;
        if (dk) item.date = dk;
      } else if (jenis.includes('post')) {
        item.post = isNaN(skor) ? null : skor;
        if (!item.date && dk) item.date = dk;
      }

      if (dk && !isNaN(skor)) {
        if (!byDateScore[dk]) byDateScore[dk] = { pre: [], post: [] };
        if (jenis.includes('pre')) byDateScore[dk].pre.push(skor);
        else if (jenis.includes('post')) byDateScore[dk].post.push(skor);
      }
    });

    if (!testRows.length && absensiRows.length) {
      absensiRows.forEach((r, idx) => {
        const pv = r['Nilai Post-test'];
        if (pv !== null && pv !== '' && !isNaN(Number(pv))) {
          const dk = dateKey(parseExcelDate(r['Tanggal Meeting'] || r['Timestamp']));
          byNik.set(`abs-${idx}`, {
            nik: String(r['NIK KTP'] || idx),
            nama: String(r['Nama'] || ''),
            pre: null,
            post: Number(pv),
            preNull: false,
            date: dk,
          });
          if (dk) {
            if (!byDateScore[dk]) byDateScore[dk] = { pre: [], post: [] };
            byDateScore[dk].post.push(Number(pv));
          }
        }
      });
    }

    const evalList = Array.from(byNik.values());
    const totalEval = evalList.length;
    const preScores = evalList.map((x) => x.pre).filter((x): x is number => x !== null);
    const postScores = evalList.map((x) => x.post).filter((x): x is number => x !== null);

    const avgPre = preScores.length ? preScores.reduce((a, b) => a + b, 0) / preScores.length : null;
    const avgPost = postScores.length ? postScores.reduce((a, b) => a + b, 0) / postScores.length : null;
    const delta = avgPre !== null && avgPost !== null ? avgPost - avgPre : null;

    let naik = 0, tetap = 0, turun = 0, postMin80 = 0, post100 = 0, postBawah70 = 0, preTidakLengkap = 0;
    evalList.forEach((p) => {
      if (p.pre !== null && p.post !== null) {
        if (p.post > p.pre) naik++;
        else if (p.post < p.pre) turun++;
        else tetap++;
      }
      if (p.post !== null) {
        if (p.post >= 80) postMin80++;
        if (p.post === 100) post100++;
        if (p.post < 70) postBawah70++;
      }
      if (p.pre !== null && p.preNull) preTidakLengkap++;
    });

    const sesiMap: Record<string, string[]> = {};
    if (absensiRows.length) {
      absensiRows.forEach((r) => {
        const dk = dateKey(parseExcelDate(r['Tanggal Meeting'] || r['Timestamp'])) || 'Tanpa Tanggal';
        if (!sesiMap[dk]) sesiMap[dk] = [];
        sesiMap[dk].push(String(r['Nama'] || r['NIK KTP'] || '-').trim());
      });
    } else if (evalList.length) {
      evalList.forEach((p) => {
        const dk = p.date || 'Tanpa Tanggal';
        if (!sesiMap[dk]) sesiMap[dk] = [];
        sesiMap[dk].push(p.nama || p.nik);
      });
    }

    const sesiKeys = Object.keys(sesiMap).sort();
    const validDates = sesiKeys.filter((k) => k !== 'Tanpa Tanggal');
    const tanggalRingkas = fmtDateListCompact(validDates);
    const hariTanggal = validDates.length ? validDates.map(fmtDateFull).join(' dan ') : '-';

    const contentSlides = pptSlides.slice(1).filter((s) => !/^terima kasih$/i.test(stripEmoji(s.title)));

    return {
      judul, site, entitas, totalEval, preScores, postScores, avgPre, avgPost, delta,
      naik, tetap, turun, postMin80, post100, postBawah70, preTidakLengkap,
      jumlahSoal, byDateScore, sesiMap, sesiKeys, tanggalRingkas, hariTanggal, contentSlides,
    };
  }, [meta, absensiRows, testRows, pptSlides]);

  // ============================================================================
  // 2B. NILAI EFEKTIF (AUTO-SYNC DEFAULT VS CUSTOM EDIT USER)
  // ============================================================================
  const effectiveSite = customSite !== null ? customSite : computed.site;
  const effectiveJudul = customJudul !== null ? customJudul : computed.judul;
  const effectiveHariTanggal = customHariTanggal !== null ? customHariTanggal : computed.hariTanggal;

  const defaultJumlahSesi = computed.sesiKeys.length ? `${computed.sesiKeys.length} sesi` : '-';
  const effectiveJumlahSesi = customJumlahSesi !== null ? customJumlahSesi : defaultJumlahSesi;

  const defaultWaktuSesi = meta.waktuSesi || computed.tanggalRingkas;
  const effectiveWaktuSesi = customWaktuSesi !== null ? customWaktuSesi : defaultWaktuSesi;

  const defaultEvaluasi = testRows.length
    ? `Pre-test dan post-test, masing-masing ${computed.jumlahSoal} soal`
    : computed.postScores.length
    ? 'Post-test'
    : '-';
  const effectiveEvaluasi = customEvaluasi !== null ? customEvaluasi : defaultEvaluasi;

  const hasInfoOverrides =
    customSite !== null ||
    customJudul !== null ||
    customHariTanggal !== null ||
    customJumlahSesi !== null ||
    customWaktuSesi !== null ||
    customEvaluasi !== null;

  const defaultRecipient = effectiveSite && effectiveSite !== '-' ? `Manajemen ${effectiveSite}` : 'Manajemen';
  const effectiveRecipient = customRecipient !== null ? customRecipient : defaultRecipient;

  const defaultSummary = aiData?.ringkasanFokus
    ? stripEmoji(aiData.ringkasanFokus)
    : meta.tujuan
    ? stripEmoji(meta.tujuan)
    : effectiveJudul && effectiveJudul !== '-'
    ? `Program berfokus pada materi ${effectiveJudul} dalam pekerjaan operasional beserta penguatan standar kerja personel.`
    : 'Belum ada ringkasan materi. Unggah file PPT materi melalui tombol 1. Upload File atau ubah langsung lewat 2. Mode Edit.';
  const effectiveSummary = customSummary !== null ? customSummary : defaultSummary;

  const defaultGoals: string[] = useMemo(() => {
    if (aiData?.tujuan?.length) return aiData.tujuan.map((t) => stripEmoji(t));
    if (computed.contentSlides.length > 0) {
      return computed.contentSlides.slice(0, 4).map((s) => `Memahami dan menerapkan materi ${toProperCase(s.title)}.`);
    }
    return [];
  }, [aiData, computed.contentSlides]);
  const effectiveGoals = customGoals !== null ? customGoals : defaultGoals;

  const defaultSubmateri: EditableSubmateri[] = useMemo(() => {
    if (aiData?.submateri?.length) {
      return aiData.submateri.map((m) => ({
        topik: toProperCase(m.topik),
        format: m.format === 'poin' ? 'poin' : 'paragraf',
        uraianParagraf: stripEmoji(m.uraianParagraf || ''),
        uraianPoin: (m.uraianPoin || []).map((p) => stripEmoji(p)),
      }));
    }
    if (computed.contentSlides.length > 0) {
      return computed.contentSlides.map((s) => {
        const cleanBody = s.body.map(stripEmoji).filter(Boolean).slice(0, 5).map(toProperCase);
        return {
          topik: toProperCase(s.title),
          format: cleanBody.length > 0 ? 'poin' : 'paragraf',
          uraianParagraf: cleanBody.length > 0 ? '' : '-',
          uraianPoin: cleanBody,
        };
      });
    }
    return [];
  }, [aiData, computed.contentSlides]);
  const effectiveSubmateri = customSubmateri !== null ? customSubmateri : defaultSubmateri;

  const defaultAnalisis: EditableAnalisis[] = useMemo(() => {
    if (aiData?.analisis?.length) {
      return aiData.analisis.map((a) => ({
        judul: stripEmoji(a.judul),
        isi: stripEmoji(a.isi),
      }));
    }
    if (computed.totalEval > 0) {
      return [
        {
          judul: 'Hasil akhir evaluasi peserta.',
          isi: `Sebanyak ${computed.postMin80} dari ${computed.totalEval} peserta evaluasi (${Math.round(
            (computed.postMin80 / computed.totalEval) * 100
          )}%) memperoleh nilai post-test minimal 80 dan ${computed.post100} peserta mencapai nilai 100.`,
        },
        {
          judul: 'Tindak lanjut.',
          isi: `Direkomendasikan pembinaan kepada ${computed.postBawah70} peserta dengan skor post-test di bawah 70${
            computed.preScores.length ? ` serta peninjauan untuk ${computed.turun} peserta yang mengalami penurunan nilai` : ''
          }.`,
        },
      ];
    }
    return [];
  }, [aiData, computed]);
  const effectiveAnalisis = customAnalisis !== null ? customAnalisis : defaultAnalisis;

  const defaultKesimpulan = aiData?.kesimpulan
    ? stripEmoji(aiData.kesimpulan)
    : `Training ${effectiveJudul || '-'} telah terdokumentasi dalam ${computed.sesiKeys.length || 1} sesi pada ${computed.tanggalRingkas}.${
        computed.totalEval
          ? ` Hasil evaluasi menunjukkan ${computed.postMin80} dari ${computed.totalEval} peserta mencapai nilai akhir minimal 80.`
          : ''
      }`;
  const effectiveKesimpulan = customKesimpulan !== null ? customKesimpulan : defaultKesimpulan;

  const defaultClosing =
    'Demikian laporan ini disampaikan sebagai dokumentasi kegiatan training dan bahan tindak lanjut pembinaan personel.';
  const effectiveClosing = customClosing !== null ? customClosing : defaultClosing;

  // Helper update list edit
  function updateGoalAt(idx: number, val: string) {
    const next = [...effectiveGoals];
    next[idx] = val;
    setCustomGoals(next);
  }
  function removeGoalAt(idx: number) {
    setCustomGoals(effectiveGoals.filter((_, i) => i !== idx));
  }
  function addGoal() {
    setCustomGoals([...effectiveGoals, '']);
  }

  function updateSubmateriAt(idx: number, patch: Partial<EditableSubmateri>) {
    const next = effectiveSubmateri.map((item, i) => (i === idx ? { ...item, ...patch } : item));
    setCustomSubmateri(next);
  }
  function removeSubmateriAt(idx: number) {
    setCustomSubmateri(effectiveSubmateri.filter((_, i) => i !== idx));
  }
  function addSubmateri() {
    setCustomSubmateri([
      ...effectiveSubmateri,
      { topik: 'Topik Baru', format: 'paragraf', uraianParagraf: '', uraianPoin: [] },
    ]);
  }

  function updateAnalisisAt(idx: number, patch: Partial<EditableAnalisis>) {
    const next = effectiveAnalisis.map((item, i) => (i === idx ? { ...item, ...patch } : item));
    setCustomAnalisis(next);
  }
  function removeAnalisisAt(idx: number) {
    setCustomAnalisis(effectiveAnalisis.filter((_, i) => i !== idx));
  }
  function addAnalisis() {
    setCustomAnalisis([...effectiveAnalisis, { judul: 'Catatan Tambahan.', isi: '' }]);
  }

  function getAttendanceName(dk: string, idx: number, fallback: string) {
    const key = `${dk}::${idx}`;
    return key in customAttendanceNames ? customAttendanceNames[key] : fallback;
  }
  function setAttendanceName(dk: string, idx: number, val: string) {
    const key = `${dk}::${idx}`;
    setCustomAttendanceNames((prev) => ({ ...prev, [key]: val }));
  }

  // ============================================================================
  // 2C. HELPER MULTI-FORM PENERIMA EMAIL
  // ============================================================================
  function openEmailDialog() {
    if (isEditMode) return;
    const defaultSubject = `Laporan Giat Training ${effectiveJudul || '-'} – ${effectiveSite || '-'}`;
    setEmailForms((prev) => {
      if (prev.length === 0) {
        return [
          {
            id: `rec-${Date.now()}`,
            recipient: effectiveRecipient,
            to: '',
            cc: '',
            bcc: '',
            subject: defaultSubject,
            replyTo: '',
            pemateri: meta.pemateri || '',
          },
        ];
      }
      // Sinkronkan Kartu #1 dengan HTML terbaru
      return prev.map((f, idx) =>
        idx === 0
          ? {
              ...f,
              recipient: effectiveRecipient,
              pemateri: meta.pemateri || '',
              subject: f.subject || defaultSubject,
            }
          : f
      );
    });
    setEmailModalOpen(true);
  }

  function updateEmailFormAt(idx: number, patch: Partial<EmailRecipientForm>) {
    setEmailForms((prev) => prev.map((f, i) => (i === idx ? { ...f, ...patch } : f)));
    // Sinkronisasi 2 arah Kartu #1 -> HTML & meta
    if (idx === 0) {
      if (patch.recipient !== undefined) setCustomRecipient(patch.recipient);
      if (patch.pemateri !== undefined) setMeta((prev) => ({ ...prev, pemateri: patch.pemateri ?? '' }));
    }
  }

  function addEmailRecipientForm() {
    setEmailForms((prev) => {
      const base = prev[0] ?? {
        recipient: effectiveRecipient,
        cc: '',
        bcc: '',
        subject: `Laporan Giat Training ${effectiveJudul || '-'} – ${effectiveSite || '-'}`,
        replyTo: '',
        pemateri: meta.pemateri || '',
      };
      // Otomatis salin template dari Penerima #1 (termasuk CC, BCC, Subjek, Reply-To, & Pemateri)
      return [
        ...prev,
        {
          id: `rec-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          recipient: base.recipient,
          to: '',
          cc: base.cc,
          bcc: base.bcc,
          subject: base.subject,
          replyTo: base.replyTo,
          pemateri: base.pemateri,
        },
      ];
    });
  }

  function removeEmailRecipientForm(idx: number) {
    if (idx === 0) return;
    setEmailForms((prev) => prev.filter((_, i) => i !== idx));
  }

  // ============================================================================
  // 3. CALL API GEMINI & PENGIRIMAN EMAIL TERPISAH PER KARTU
  // ============================================================================
  async function handleSaveUploadAndRefine() {
    setUploadModalError(null);

    if (!pptSlides.length && !absensiRows.length && !testRows.length) {
      if (photos.length > 0) {
        setUploadModalOpen(false);
        setStatus({ msg: `${photos.length} foto dokumentasi tersimpan ke laporan.`, type: 'ok' });
        return;
      }
      setUploadModalError('Unggah minimal satu file sebelum menekan Simpan.');
      return;
    }

    setIsAiLoading(true);
    setStatus({ msg: 'Menghubungi Gemini AI untuk merapikan materi & analisis...', type: '' });

    try {
      const res = await fetch('/api/ai-refine', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          metaEksisting: {
            namaTraining: effectiveJudul,
            perusahaanSite: effectiveSite,
            tanggal: effectiveHariTanggal,
            jumlahSesi: effectiveJumlahSesi,
          },
          ringkasanEvaluasi: {
            totalPesertaEvaluasi: computed.totalEval,
            rataRataPreTest: fmtNum(computed.avgPre),
            rataRataPostTest: fmtNum(computed.avgPost),
            kenaikanPoin: computed.delta !== null ? fmtNum(computed.delta) : '-',
            meningkat: computed.naik,
            tetap: computed.tetap,
            menurun: computed.turun,
            postMin80: computed.postMin80,
            postBawah70: computed.postBawah70,
          },
          slidePptMentah: pptSlides,
        }),
      });

      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Gagal memproses AI');

      setAiData(data);
      setCustomJudul(null);
      setCustomSite(null);
      setCustomSummary(null);
      setCustomGoals(null);
      setCustomSubmateri(null);
      setCustomAnalisis(null);
      setCustomKesimpulan(null);

      setMeta((prev) => ({
        ...prev,
        namaTraining: data.namaTraining ? toProperCase(data.namaTraining) : prev.namaTraining,
        targetPeserta: data.targetPeserta && data.targetPeserta !== '-' ? toProperCase(data.targetPeserta) : prev.targetPeserta,
        site: data.perusahaanSite && data.perusahaanSite !== '-' ? stripEmoji(data.perusahaanSite) : prev.site,
        tujuan: data.ringkasanFokus ? stripEmoji(data.ringkasanFokus) : prev.tujuan,
      }));

      setStatus({ msg: 'Laporan berhasil dirapikan dengan Gemini AI.', type: 'ok' });
      setUploadModalOpen(false);
    } catch (err: unknown) {
      const message = err instanceof Error ? err.message : 'Error tidak diketahui';
      setStatus({ msg: `Gagal memproses AI: ${message}`, type: 'err' });
      setUploadModalError(`Gagal memproses AI: ${message}`);
    } finally {
      setIsAiLoading(false);
    }
  }

  function handleDownloadHtml() {
    if (!reportRef.current || isEditMode) return;
    const html = buildCleanReportHtml(reportRef.current, effectiveJudul || 'Training');
    const nama = (effectiveJudul || 'Training').replace(/[^a-zA-Z0-9]+/g, '_');
    const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `Laporan_Training_${nama}.html`;
    a.click();
    URL.revokeObjectURL(a.href);
    setDownloadMenuOpen(false);
    setStatus({ msg: `File Laporan_Training_${nama}.html berhasil diunduh.`, type: 'ok' });
  }

  async function handleSendAllEmails() {
    if (!session?.user?.email) {
      alert('Silakan login dengan akun Google terlebih dahulu sebelum mengirim email.');
      return;
    }
    if (hasTokenError) {
      signOut({ redirect: false });
      alert('Sesi akses Gmail sudah berakhir. Silakan klik LOGIN GOOGLE kembali.');
      return;
    }
    if (!reportRef.current || emailForms.length === 0) return;

    // Validasi seluruh kartu sebelum mulai kirim
    for (let i = 0; i < emailForms.length; i++) {
      const f = emailForms[i];
      if (!f.to.trim() || !f.subject.trim()) {
        alert(`Mohon lengkapi alamat email tujuan (To) dan Subjek pada Penerima #${i + 1}.`);
        return;
      }
    }

    setIsSendingEmail(true);
    const cleanNama = (effectiveJudul || 'Training').replace(/[^a-zA-Z0-9]+/g, '_');
    const fullCleanHtml = buildCleanReportHtml(reportRef.current, effectiveJudul || 'Training');
    const inlinePhotos = [
      { cid: 'shelter_logo', base64: SHELTER_LOGO_BASE64 },
      ...photos.map((p, idx) => ({
        cid: `foto_${idx}`,
        base64: String(p.src || '').split(',')[1] || '',
      })),
    ];

    const succeeded: string[] = [];
    const failedItems: { form: EmailRecipientForm; error: string }[] = [];
    let authExpired = false;

    try {
      for (let i = 0; i < emailForms.length; i++) {
        const form = emailForms[i];
        const progressText = `Mengirim ${i + 1} dari ${emailForms.length} (${form.to.trim()})...`;
        setSendingProgress(progressText);
        setStatus({ msg: progressText, type: '' });

        const plainTextBody = `Yth. ${form.recipient},\n\nBersama email ini kami sampaikan Laporan Giat Training "${effectiveJudul || '-'}" yang dilaksanakan pada ${effectiveHariTanggal || '-'}.\n\nHormat kami,\n${senderProfileName}\nPT Shelter Indonesia`;

        const payload: SendEmailPayload & { trainingName: string; siteName: string } = {
          to: form.to.trim(),
          cc: form.cc.trim(),
          bcc: form.bcc.trim(),
          senderName: senderProfileName,
          replyTo: form.replyTo.trim(),
          subject: form.subject.trim(),
          body: plainTextBody,
          emailHtmlBody: buildEmailInlineHtml(reportRef.current, photos, {
            recipient: form.recipient,
            pemateri: form.pemateri,
          }),
          inlinePhotos,
          attachHtml: false,
          htmlFileName: `Laporan_Training_${cleanNama}.html`,
          htmlContent: fullCleanHtml,
          extraAttachments: [],
          trainingName: effectiveJudul || '-',
          siteName: effectiveSite || '-',
        };

        try {
          const res = await fetch('/api/send-email', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(payload),
          });
          const data = await res.json();

          if (!res.ok) {
            if (res.status === 401 || String(data.error || '').includes('401')) {
              authExpired = true;
              break;
            }
            failedItems.push({ form, error: data.error || 'Gagal mengirim email' });
          } else {
            succeeded.push(form.to.trim());
          }
        } catch (err: unknown) {
          failedItems.push({
            form,
            error: err instanceof Error ? err.message : String(err),
          });
        }
      }

      if (authExpired) {
        setEmailModalOpen(false);
        await signOut({ redirect: false });
        const msg = 'Sesi akses Gmail sudah kedaluwarsa. Anda telah otomatis keluar—silakan LOGIN GOOGLE kembali.';
        setStatus({ msg, type: 'err' });
        alert(msg);
        return;
      }

      if (failedItems.length === 0) {
        const msg =
          succeeded.length === 1
            ? `Email laporan berhasil dikirim ke ${succeeded[0]}.`
            : `${succeeded.length} email laporan berhasil dikirim secara terpisah (${succeeded.join(', ')}).`;
        setEmailModalOpen(false);
        setStatus({ msg, type: 'ok' });
        alert(msg);
      } else {
        // Sisakan hanya kartu yang gagal agar user bisa perbaiki & kirim ulang tanpa dobel
        setEmailForms(failedItems.map((x) => x.form));
        const failDetail = failedItems.map((x) => `- ${x.form.to}: ${x.error}`).join('\n');
        const summaryMsg = `Terkirim: ${succeeded.length} email. Gagal: ${failedItems.length} email.\n\nDetail gagal:\n${failDetail}`;
        setStatus({
          msg: `Terkirim ${succeeded.length}, gagal ${failedItems.length} email. Periksa kartu yang tersisa.`,
          type: 'err',
        });
        alert(summaryMsg);
      }
    } finally {
      setIsSendingEmail(false);
      setSendingProgress('');
    }
  }

  const isAnyProcessRunning = isReadingFile || isAiLoading || isSendingEmail;

  // Baris Bagian 1: Informasi Pelaksanaan (semua bisa diedit langsung di Mode Edit)
  const infoRows: {
    label: string;
    value: string;
    placeholder: string;
    onChange: (val: string) => void;
    isPemateri?: boolean;
  }[] = [
    {
      label: 'Perusahaan / Site',
      value: effectiveSite,
      placeholder: 'Nama Perusahaan / Site',
      onChange: (v) => setCustomSite(v),
    },
    {
      label: 'Entitas Pengelola',
      value: meta.entitas,
      placeholder: 'PT Shelter Indonesia',
      onChange: (v) => setMeta((prev) => ({ ...prev, entitas: v })),
    },
    {
      label: 'Hari & Tanggal',
      value: effectiveHariTanggal,
      placeholder: 'Contoh: Rabu, 21 Oktober 2026',
      onChange: (v) => setCustomHariTanggal(v),
    },
    {
      label: 'Nama Training',
      value: effectiveJudul,
      placeholder: 'Judul / Nama Training',
      onChange: (v) => setCustomJudul(v),
    },
    {
      label: 'Target Peserta',
      value: meta.targetPeserta,
      placeholder: 'Contoh: Site Coordinator / Security',
      onChange: (v) => setMeta((prev) => ({ ...prev, targetPeserta: v })),
    },
    {
      label: 'Metode',
      value: meta.metode,
      placeholder: 'Offline / Online / Hybrid',
      onChange: (v) => setMeta((prev) => ({ ...prev, metode: v })),
    },
    {
      label: 'Jumlah Sesi',
      value: effectiveJumlahSesi,
      placeholder: 'Contoh: 2 sesi',
      onChange: (v) => setCustomJumlahSesi(v),
    },
    {
      label: 'Pelaksanaan Sesi',
      value: effectiveWaktuSesi,
      placeholder: 'Contoh: 21 & 23 Oktober 2026 atau 09.00 - 12.00 WIB',
      onChange: (v) => setCustomWaktuSesi(v),
    },
    {
      label: 'Evaluasi',
      value: effectiveEvaluasi,
      placeholder: 'Contoh: Pre-test dan post-test, masing-masing 20 soal',
      onChange: (v) => setCustomEvaluasi(v),
    },
    {
      label: 'Pemateri',
      value: meta.pemateri,
      placeholder: 'Nama Pemateri',
      onChange: (v) => setMeta((prev) => ({ ...prev, pemateri: v })),
      isPemateri: true,
    },
  ];

  // ============================================================================
  // 4. RENDER UI
  // ============================================================================
  return (
    <div className="min-h-screen bg-[#f1f4f8] text-[#1f2937]" style={{ fontFamily: 'Arial, Helvetica, sans-serif' }}>
      {/* HEADER & TOOLBAR USER-FRIENDLY (TIDAK IKUT TERCETAK) */}
      <header className="sticky top-0 z-30 bg-[#080b52] text-white shadow-md print:hidden">
        <div className="mx-auto max-w-5xl px-4 py-3">
          {/* Baris Atas: Brand + Profil Akun */}
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-3">
              <img
                src={`data:image/png;base64,${SHELTER_LOGO_BASE64}`}
                alt="SHELTER"
                className="h-5 w-auto"
              />
              <span className="hidden h-4 w-px bg-white/25 sm:inline-block" />
              <span className="text-sm font-extrabold tracking-wide text-white">
                Training Report Generator
              </span>
            </div>

            {sessionStatus === 'loading' ? (
              <span className="rounded-lg bg-white/15 px-3.5 py-1.5 text-xs font-semibold text-blue-100">
                Memeriksa sesi...
              </span>
            ) : isLoggedIn ? (
              <div className="flex items-center gap-2">
                <div className="flex flex-col text-right leading-tight">
                  <span className="text-xs font-bold text-white">{senderProfileName}</span>
                  <span className="text-[11px] text-blue-200">{session?.user?.email}</span>
                </div>
                <button
                  type="button"
                  onClick={() => signOut()}
                  className="rounded-lg border border-white/25 bg-white/10 px-3 py-1.5 text-xs font-semibold text-white transition-colors hover:border-rose-500 hover:bg-rose-600"
                  title="Keluar dari akun Google"
                >
                  Logout
                </button>
              </div>
            ) : (
              <button
                type="button"
                onClick={() => signIn('google')}
                className="rounded-lg bg-white px-5 py-2 text-xs font-extrabold tracking-wide text-[#080b52] shadow-sm transition-colors hover:bg-blue-50"
              >
                LOGIN GOOGLE
              </button>
            )}
          </div>

          {/* Baris Bawah: Toolbar Alur Kerja 3 Langkah (HANYA TAMPIL SETELAH LOGIN) */}
          {isLoggedIn && (
            <div className="mt-3 flex flex-wrap items-center gap-2 border-t border-white/15 pt-2.5">
              {/* Grup 1: Input & Koreksi */}
              <button
                type="button"
                onClick={() => {
                  setUploadModalError(null);
                  setUploadModalOpen(true);
                }}
                className="rounded-lg bg-[#2755b8] px-3.5 py-1.5 text-xs font-bold text-white shadow-sm transition-colors hover:bg-[#3564c3]"
              >
                1. Upload File
              </button>

              <button
                type="button"
                onClick={() => {
                  setDownloadMenuOpen(false);
                  setIsEditMode((prev) => {
                    const next = !prev;
                    setStatus({
                      msg: next
                        ? 'Mode Edit aktif. Edit informasi & isi laporan di kotak bergaris putus-putus, lalu klik "✓ Selesai Edit".'
                        : 'Perubahan teks tersimpan. Laporan siap diunduh atau dikirim.',
                      type: next ? '' : 'ok',
                    });
                    return next;
                  });
                }}
                className={`rounded-lg px-3.5 py-1.5 text-xs font-bold text-white shadow-sm transition-colors ${
                  isEditMode
                    ? 'bg-amber-500 ring-2 ring-amber-300 hover:bg-amber-400'
                    : 'bg-white/15 hover:bg-white/25'
                }`}
              >
                {isEditMode ? '✓ Selesai Edit' : '2. Mode Edit'}
              </button>

              <span className="mx-0.5 hidden h-5 w-px bg-white/20 sm:inline-block" />

              {/* Grup 2: Ekspor & Kirim */}
              <div className="relative">
                <button
                  type="button"
                  disabled={isEditMode}
                  title={isEditMode ? 'Klik Selesai Edit terlebih dahulu' : ''}
                  onClick={() => setDownloadMenuOpen((prev) => !prev)}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-white/15 px-3.5 py-1.5 text-xs font-bold text-white transition-colors hover:bg-white/25 disabled:cursor-not-allowed disabled:opacity-45"
                >
                  Unduh PDF/HTML
                  <span className="text-[10px]">▾</span>
                </button>
                {downloadMenuOpen && !isEditMode && (
                  <>
                    <div className="fixed inset-0 z-10" onClick={() => setDownloadMenuOpen(false)} />
                    <div className="absolute left-0 z-20 mt-1.5 w-48 overflow-hidden rounded-xl border border-slate-200 bg-white py-1 text-xs text-slate-700 shadow-xl">
                      <button
                        type="button"
                        onClick={() => {
                          setDownloadMenuOpen(false);
                          window.print();
                        }}
                        className="block w-full px-3.5 py-2.5 text-left font-semibold hover:bg-slate-100"
                      >
                        Cetak / Simpan PDF
                      </button>
                      <button
                        type="button"
                        onClick={handleDownloadHtml}
                        className="block w-full px-3.5 py-2.5 text-left font-semibold hover:bg-slate-100"
                      >
                        Unduh File HTML (.html)
                      </button>
                    </div>
                  </>
                )}
              </div>

              <button
                type="button"
                disabled={isEditMode}
                title={isEditMode ? 'Klik Selesai Edit terlebih dahulu' : ''}
                onClick={openEmailDialog}
                className="rounded-lg bg-emerald-600 px-4 py-1.5 text-xs font-bold text-white shadow-sm transition-colors hover:bg-emerald-500 disabled:cursor-not-allowed disabled:opacity-45"
              >
                3. Kirim Email
              </button>

              <button
                type="button"
                onClick={() => setHistoryModalOpen(true)}
                className="ml-auto rounded-lg border border-white/20 bg-white/10 px-3.5 py-1.5 text-xs font-bold text-white transition-colors hover:bg-white/20"
              >
                Riwayat
              </button>
            </div>
          )}
        </div>

        {/* STATUS BAR */}
        <div
          className={`border-t border-white/10 px-4 py-1.5 ${
            isEditMode ? 'bg-amber-600 text-white' : 'bg-[#05083a]'
          }`}
        >
          <div className="mx-auto flex max-w-5xl items-center gap-2 text-[11px] font-medium">
            {!isLoggedIn ? (
              <span className={status.type === 'err' ? 'text-rose-300' : 'text-amber-300'}>
                ●{' '}
                {status.type === 'err'
                  ? status.msg
                  : 'Klik LOGIN GOOGLE di kanan atas untuk mulai menyusun dan mengirim laporan training.'}
              </span>
            ) : isEditMode ? (
              <span className="font-semibold text-white">
                ✎ MODE EDIT AKTIF — Klik kotak bergaris putus-putus untuk memperbaiki informasi & teks laporan. Klik "✓ Selesai Edit" sebelum mengunduh atau mengirim email.
              </span>
            ) : (
              <>
                {isAnyProcessRunning ? (
                  <span className="inline-block h-3 w-3 shrink-0 animate-spin rounded-full border-2 border-sky-400 border-t-transparent" />
                ) : (
                  <span
                    className={`inline-block h-2 w-2 shrink-0 rounded-full ${
                      status.type === 'ok'
                        ? 'bg-emerald-400'
                        : status.type === 'err'
                        ? 'bg-rose-400'
                        : 'bg-sky-400'
                    }`}
                  />
                )}
                <span
                  className={
                    status.type === 'ok'
                      ? 'text-emerald-300'
                      : status.type === 'err'
                      ? 'text-rose-300'
                      : 'text-slate-200'
                  }
                >
                  {status.msg}
                </span>
              </>
            )}
          </div>
        </div>
      </header>

      {/* ========================================================================
          CONTAINER LAPORAN UTAMA (TEMPLATE SHELTER)
      ======================================================================== */}
      <div className="wrapper px-3 py-6" ref={reportRef} style={{ background: '#f1f4f8' }}>
        <div
          className="v9-page mx-auto overflow-hidden bg-white text-left"
          style={{ maxWidth: '860px', border: '1px solid #e2e8f0', borderRadius: '22px' }}
        >
          {/* STRIP GRADASI 12 BLOK ATAS */}
          <table
            cellPadding={0}
            cellSpacing={0}
            role="presentation"
            width="100%"
            style={{ borderCollapse: 'collapse', tableLayout: 'fixed' }}
          >
            <tbody>
              <tr>
                {TOP_STRIP_COLORS.map((hex) => (
                  <td
                    key={hex}
                    height={5}
                    style={{
                      background: hex,
                      width: '8.333%',
                      height: '5px',
                      fontSize: 0,
                      lineHeight: '5px',
                    }}
                  >
                     
                  </td>
                ))}
              </tr>
            </tbody>
          </table>

          {/* KOP HEADER SHELTER */}
          <div
            className="v9-header"
            style={{
              background: '#080b52',
              backgroundImage: 'linear-gradient(112deg, #080b52 0%, #122476 52%, #2755b8 100%)',
              padding: '30px 34px',
              color: '#ffffff',
            }}
          >
            <div>
              <img
                src={`data:image/png;base64,${SHELTER_LOGO_BASE64}`}
                alt="SHELTER"
                data-shelter-logo="true"
                width={205}
                height={26}
                style={{ display: 'block', width: '205px', maxWidth: '100%', height: 'auto', border: 0 }}
              />
              <div style={{ fontSize: '13.5px', color: '#cbd6f7', marginTop: '10px' }}>
                Where Human and Technology Converge
              </div>
            </div>

            <div style={{ borderTop: '2px solid #4b69bc', margin: '22px 0 20px' }} />

            <table cellPadding={0} cellSpacing={0} className="v9-header-info" role="presentation" width="100%">
              <tbody>
                <tr>
                  <td style={{ verticalAlign: 'middle', paddingRight: '16px' }}>
                    <div
                      style={{
                        color: '#b7c6f6',
                        letterSpacing: '1.5px',
                        fontSize: '12px',
                        fontWeight: 700,
                      }}
                    >
                      LAPORAN GIAT TRAINING
                    </div>
                    <div
                      style={{
                        fontSize: '25px',
                        lineHeight: '31px',
                        color: '#ffffff',
                        fontWeight: 800,
                        marginTop: '6px',
                      }}
                    >
                      {(effectiveJudul || '-').toUpperCase()}
                    </div>
                    <div style={{ fontSize: '14px', color: '#cbd6f7', marginTop: '6px', fontWeight: 600 }}>
                      {effectiveSite || '-'}
                    </div>
                  </td>
                  <td style={{ textAlign: 'right', verticalAlign: 'middle', whiteSpace: 'nowrap' }}>
                    <div
                      style={{
                        display: 'inline-block',
                        border: '1px solid #5673c0',
                        borderRadius: '14px',
                        padding: '12px 16px',
                        background: '#162b86',
                        textAlign: 'left',
                      }}
                    >
                      <div style={{ color: '#bfc9f3', fontSize: '11px', letterSpacing: '1px', fontWeight: 700 }}>
                        TANGGAL PELAKSANAAN
                      </div>
                      <div
                        style={{
                          color: '#ffffff',
                          fontSize: '18px',
                          lineHeight: '24px',
                          fontWeight: 800,
                          marginTop: '4px',
                        }}
                      >
                        {computed.tanggalRingkas}
                      </div>
                    </div>
                  </td>
                </tr>
              </tbody>
            </table>
          </div>

          {/* KONTEN LAPORAN BERSEGMEN CARD */}
          <div className="v9-content" style={{ padding: '22px 24px 28px', background: '#ffffff' }}>
            {/* CARD PEMBUKA (Yth. TERKUNCI + PENERIMA SINKRON 2 ARAH + PENGANTAR OTOMATIS NON-EDITABLE) */}
            <div
              className="v9-card-soft"
              style={{
                background: '#f8faff',
                border: '1px solid #dfe8f6',
                borderRadius: '14px',
                padding: '18px 22px',
              }}
            >
              {isEditMode ? (
                <div className="mb-2.5 flex flex-wrap items-center gap-2">
                  <span style={{ fontSize: '17px', fontWeight: 800, color: '#122476' }}>Yth.</span>
                  <input
                    type="text"
                    value={effectiveRecipient}
                    onChange={(e) => setCustomRecipient(e.target.value)}
                    placeholder="Nama / Jabatan Penerima (misal: Manajemen Site)"
                    className={`${EDIT_INPUT_CLS} max-w-md flex-1 text-base font-bold text-[#122476]`}
                  />
                  <span style={{ fontSize: '17px', fontWeight: 800, color: '#122476' }}>,</span>
                  {customRecipient !== null && (
                    <button
                      type="button"
                      onClick={() => setCustomRecipient(null)}
                      className="rounded bg-slate-200 px-2 py-1 text-[11px] font-semibold text-slate-700 hover:bg-slate-300"
                    >
                      Reset
                    </button>
                  )}
                </div>
              ) : (
                <div
                  data-email-recipient="true"
                  style={{ fontSize: '17px', fontWeight: 800, color: '#122476', marginBottom: '8px' }}
                >
                  Yth. {effectiveRecipient},
                </div>
              )}

              <div style={{ fontSize: '14.5px', lineHeight: '22px', color: '#475569', textAlign: 'justify' }}>
                Bersama email ini kami sampaikan Laporan Giat Training{' '}
                <strong style={{ color: '#132879' }}>"{effectiveJudul || '-'}"</strong> yang dilaksanakan pada{' '}
                <strong style={{ color: '#132879' }}>{effectiveHariTanggal || '-'}</strong>.
              </div>
            </div>

            {/* CARD OVERVIEW METRIK EVALUASI */}
            <div
              className="v9-overview"
              style={{
                background: '#f3f7ff',
                border: '1px solid #d7e3f6',
                borderRadius: '14px',
                padding: '14px',
                marginTop: '14px',
              }}
            >
              <div
                className="v9-overview-title"
                style={{
                  fontSize: '17px',
                  fontWeight: 800,
                  color: '#132879',
                  borderBottom: '1px solid #e3e8f0',
                  padding: '0 0 9px',
                  marginBottom: '11px',
                }}
              >
                Overview Evaluasi
              </div>
              <table
                cellPadding={0}
                cellSpacing={0}
                role="presentation"
                width="100%"
                style={{ tableLayout: 'fixed', borderCollapse: 'collapse' }}
              >
                <tbody>
                  <tr>
                    <td style={{ padding: '0 5px 0 0', verticalAlign: 'top' }} width="33.33%">
                      <div
                        style={{
                          border: '1px solid #dce6f5',
                          background: '#ffffff',
                          borderRadius: '12px',
                          padding: '14px 10px',
                          textAlign: 'center',
                        }}
                      >
                        <div
                          style={{
                            height: '4px',
                            width: '35px',
                            background: '#3157b5',
                            fontSize: 0,
                            margin: '0 auto 10px',
                            borderRadius: '6px',
                          }}
                        >
                           
                        </div>
                        <div
                          style={{
                            fontSize: '11.5px',
                            letterSpacing: '0.4px',
                            fontWeight: 800,
                            color: '#64748b',
                            textTransform: 'uppercase',
                          }}
                        >
                          Peserta Evaluasi
                        </div>
                        <div style={{ fontSize: '26px', fontWeight: 800, color: '#132879', marginTop: '6px' }}>
                          {computed.totalEval || '-'}
                        </div>
                        <div style={{ fontSize: '12px', color: '#65748c', marginTop: '2px' }}>orang</div>
                      </div>
                    </td>
                    <td style={{ padding: '0 5px', verticalAlign: 'top' }} width="33.33%">
                      <div
                        style={{
                          border: '1px solid #dce6f5',
                          background: '#ffffff',
                          borderRadius: '12px',
                          padding: '14px 10px',
                          textAlign: 'center',
                        }}
                      >
                        <div
                          style={{
                            height: '4px',
                            width: '35px',
                            background: '#087b4b',
                            fontSize: 0,
                            margin: '0 auto 10px',
                            borderRadius: '6px',
                          }}
                        >
                           
                        </div>
                        <div
                          style={{
                            fontSize: '11.5px',
                            letterSpacing: '0.4px',
                            fontWeight: 800,
                            color: '#64748b',
                            textTransform: 'uppercase',
                          }}
                        >
                          Rata-rata Post-Test
                        </div>
                        <div style={{ fontSize: '26px', fontWeight: 800, color: '#087b4b', marginTop: '6px' }}>
                          {fmtNum(computed.avgPost)}
                        </div>
                        <div style={{ fontSize: '12px', color: '#65748c', marginTop: '2px' }}>dari 100</div>
                      </div>
                    </td>
                    <td style={{ padding: '0 0 0 5px', verticalAlign: 'top' }} width="33.33%">
                      <div
                        style={{
                          border: '1px solid #dce6f5',
                          background: '#ffffff',
                          borderRadius: '12px',
                          padding: '14px 10px',
                          textAlign: 'center',
                        }}
                      >
                        <div
                          style={{
                            height: '4px',
                            width: '35px',
                            background: '#d97706',
                            fontSize: 0,
                            margin: '0 auto 10px',
                            borderRadius: '6px',
                          }}
                        >
                           
                        </div>
                        <div
                          style={{
                            fontSize: '11.5px',
                            letterSpacing: '0.4px',
                            fontWeight: 800,
                            color: '#64748b',
                            textTransform: 'uppercase',
                          }}
                        >
                          Kenaikan Pre → Post
                        </div>
                        <div style={{ fontSize: '26px', fontWeight: 800, color: '#d97706', marginTop: '6px' }}>
                          {computed.delta !== null ? `${computed.delta >= 0 ? '+' : ''}${fmtNum(computed.delta)}` : '-'}
                        </div>
                        <div style={{ fontSize: '12px', color: '#65748c', marginTop: '2px' }}>poin</div>
                      </div>
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>

            {/* SEGMEN 1. INFORMASI PELAKSANAAN (SEMUA BARIS BISA DIEDIT DI MODE EDIT) */}
            <div
              className="v9-card"
              style={{
                background: '#ffffff',
                border: '1px solid #e1e7f0',
                borderRadius: '15px',
                padding: '18px 20px',
                marginTop: '14px',
              }}
            >
              <div className="mb-3 flex items-center justify-between">
                <div className="v9-section-title" style={{ fontSize: '18px', fontWeight: 800, color: '#132879', margin: 0 }}>
                  1. Informasi Pelaksanaan
                </div>
                {isEditMode && hasInfoOverrides && (
                  <button
                    type="button"
                    onClick={() => {
                      setCustomSite(null);
                      setCustomJudul(null);
                      setCustomHariTanggal(null);
                      setCustomJumlahSesi(null);
                      setCustomWaktuSesi(null);
                      setCustomEvaluasi(null);
                    }}
                    className="rounded bg-slate-200 px-2.5 py-1 text-[11px] font-semibold text-slate-700 hover:bg-slate-300"
                  >
                    Reset Default
                  </button>
                )}
              </div>

              <table className="v9-keyrows" cellPadding={0} cellSpacing={0} role="presentation" width="100%">
                <tbody>
                  {infoRows.map((row, idx) => (
                    <tr key={row.label}>
                      <th
                        style={{
                          borderTop: idx === 0 ? 0 : '1px solid #e7ebf2',
                          padding: isEditMode ? '9px 10px 9px 0' : '8px 8px 8px 0',
                          color: '#67768f',
                          fontSize: '14px',
                          fontWeight: 600,
                          textAlign: 'left',
                          verticalAlign: isEditMode ? 'middle' : 'top',
                          width: '35%',
                        }}
                      >
                        {row.label}
                      </th>
                      <td
                        data-email-pemateri={row.isPemateri ? 'true' : undefined}
                        style={{
                          borderTop: idx === 0 ? 0 : '1px solid #e7ebf2',
                          padding: isEditMode ? '5px 0' : '8px 0',
                          color: '#25344d',
                          fontSize: '14px',
                          fontWeight: 700,
                          textAlign: 'left',
                          verticalAlign: 'top',
                        }}
                      >
                        {isEditMode ? (
                          <input
                            type="text"
                            value={row.value === '-' ? '' : row.value}
                            onChange={(e) => row.onChange(e.target.value)}
                            placeholder={row.placeholder}
                            className={`${EDIT_INPUT_CLS} py-1 text-sm font-bold text-[#25344d]`}
                          />
                        ) : (
                          row.value.trim() || '-'
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            {/* SEGMEN 2. TUJUAN & FOKUS TRAINING */}
            <div
              className="v9-card"
              style={{
                background: '#ffffff',
                border: '1px solid #e1e7f0',
                borderRadius: '15px',
                padding: '18px 20px',
                marginTop: '14px',
              }}
            >
              <div className="v9-section-title" style={{ fontSize: '18px', fontWeight: 800, color: '#132879', marginBottom: '12px' }}>
                2. Tujuan & Fokus Training
              </div>

              {isEditMode ? (
                <div className="space-y-3">
                  <div className="summary-strip">
                    <div className="mb-1 flex items-center justify-between">
                      <span className="text-[11px] font-bold text-[#132879]">Ringkasan Fokus</span>
                      {customSummary !== null && (
                        <button
                          type="button"
                          onClick={() => setCustomSummary(null)}
                          className="rounded bg-white px-2 py-0.5 text-[11px] font-semibold text-slate-600 hover:bg-slate-100"
                        >
                          Reset
                        </button>
                      )}
                    </div>
                    <textarea
                      rows={3}
                      value={effectiveSummary}
                      onChange={(e) => setCustomSummary(e.target.value)}
                      className={`${EDIT_INPUT_CLS} text-sm`}
                    />
                  </div>

                  {/* Edit Poin Tujuan */}
                  <div className="rounded-xl border border-slate-200 bg-slate-50/60 p-3">
                    <div className="mb-2 flex items-center justify-between">
                      <span className="text-xs font-bold text-[#132879]">Poin Tujuan Training</span>
                      <button
                        type="button"
                        onClick={addGoal}
                        className="rounded-md bg-[#2755b8] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#1b368f]"
                      >
                        + Tambah Tujuan
                      </button>
                    </div>
                    <div className="space-y-1.5">
                      {effectiveGoals.map((g, i) => (
                        <div key={i} className="flex items-center gap-1.5">
                          <input
                            type="text"
                            value={g}
                            onChange={(e) => updateGoalAt(i, e.target.value)}
                            className={`${EDIT_INPUT_CLS} text-xs`}
                          />
                          <button
                            type="button"
                            onClick={() => removeGoalAt(i)}
                            className="rounded bg-rose-100 px-2 py-1 text-xs font-bold text-rose-700 hover:bg-rose-200"
                            title="Hapus poin"
                          >
                            ✕
                          </button>
                        </div>
                      ))}
                    </div>
                  </div>

                  {/* Edit Tabel Submateri */}
                  <div className="rounded-xl border border-slate-200 bg-slate-50/60 p-3">
                    <div className="mb-2 flex items-center justify-between">
                      <span className="text-xs font-bold text-[#132879]">Tabel Submateri</span>
                      <button
                        type="button"
                        onClick={addSubmateri}
                        className="rounded-md bg-[#2755b8] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#1b368f]"
                      >
                        + Tambah Submateri
                      </button>
                    </div>
                    <div className="space-y-2.5">
                      {effectiveSubmateri.map((m, i) => (
                        <div key={i} className="rounded-lg border border-slate-200 bg-white p-2.5 text-xs">
                          <div className="mb-1.5 flex flex-wrap items-center gap-2">
                            <input
                              type="text"
                              value={m.topik}
                              onChange={(e) => updateSubmateriAt(i, { topik: e.target.value })}
                              placeholder="Nama Topik / Submateri"
                              className={`${EDIT_INPUT_CLS} flex-1 font-bold text-[#132879]`}
                            />
                            <select
                              value={m.format}
                              onChange={(e) => {
                                const nextFmt = e.target.value === 'poin' ? 'poin' : 'paragraf';
                                updateSubmateriAt(i, {
                                  format: nextFmt,
                                  uraianPoin:
                                    nextFmt === 'poin' && m.uraianPoin.length === 0 && m.uraianParagraf
                                      ? [m.uraianParagraf]
                                      : m.uraianPoin,
                                  uraianParagraf:
                                    nextFmt === 'paragraf' && !m.uraianParagraf && m.uraianPoin.length > 0
                                      ? m.uraianPoin.join(' ')
                                      : m.uraianParagraf,
                                });
                              }}
                              className="rounded border border-slate-300 bg-white px-2 py-1 text-[11px] font-semibold"
                            >
                              <option value="poin">Format Poin (1 baris = 1 poin)</option>
                              <option value="paragraf">Format Paragraf</option>
                            </select>
                            <button
                              type="button"
                              onClick={() => removeSubmateriAt(i)}
                              className="rounded bg-rose-100 px-2 py-1 font-bold text-rose-700 hover:bg-rose-200"
                            >
                              ✕
                            </button>
                          </div>
                          {m.format === 'poin' ? (
                            <textarea
                              rows={Math.max(2, m.uraianPoin.length)}
                              value={m.uraianPoin.join('\n')}
                              onChange={(e) => updateSubmateriAt(i, { uraianPoin: e.target.value.split('\n') })}
                              placeholder="Tulis tiap poin di baris baru..."
                              className={`${EDIT_INPUT_CLS} text-xs`}
                            />
                          ) : (
                            <textarea
                              rows={2}
                              value={m.uraianParagraf}
                              onChange={(e) => updateSubmateriAt(i, { uraianParagraf: e.target.value })}
                              placeholder="Uraian paragraf submateri..."
                              className={`${EDIT_INPUT_CLS} text-xs`}
                            />
                          )}
                        </div>
                      ))}
                    </div>
                  </div>
                </div>
              ) : (
                <>
                  <div
                    className="summary-strip mb-3 whitespace-pre-line"
                    style={{
                      background: '#f8faff',
                      border: '1px solid #dfe8f6',
                      borderLeft: '4px solid #3157b5',
                      padding: '12px 16px',
                      borderRadius: '10px',
                      fontSize: '14px',
                      color: '#334155',
                    }}
                  >
                    {effectiveSummary}
                  </div>

                  {effectiveGoals.filter((g) => g.trim()).length > 0 && (
                    <ul className="goals mb-4 list-disc space-y-1 pl-5 text-sm text-slate-700">
                      {effectiveGoals
                        .filter((g) => g.trim())
                        .map((t, i) => (
                          <li key={i}>{t}</li>
                        ))}
                    </ul>
                  )}

                  {effectiveSubmateri.length > 0 && (
                    <table className="material w-full border-collapse text-sm">
                      <tbody>
                        {effectiveSubmateri.map((m, i) => {
                          const cleanPoin = m.uraianPoin.filter((p) => p.trim());
                          return (
                            <tr key={i}>
                              <th className="w-[30%] border border-[#e1e7f0] bg-[#f8faff] px-3 py-2 text-left font-bold text-[#132879]">
                                {m.topik}
                              </th>
                              <td className="border border-[#e1e7f0] px-3 py-2 text-slate-700">
                                {m.format === 'poin' && cleanPoin.length > 0 ? (
                                  <ul className="list-disc space-y-0.5 pl-5">
                                    {cleanPoin.map((p, pi) => (
                                      <li key={pi}>{p}</li>
                                    ))}
                                  </ul>
                                ) : (
                                  <span className="whitespace-pre-line">{m.uraianParagraf || '-'}</span>
                                )}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  )}
                </>
              )}
            </div>

            {/* SEGMEN 3. HASIL EVALUASI */}
            <div
              className="v9-card"
              style={{
                background: '#ffffff',
                border: '1px solid #e1e7f0',
                borderRadius: '15px',
                padding: '18px 20px',
                marginTop: '14px',
              }}
            >
              <div className="v9-section-title" style={{ fontSize: '18px', fontWeight: 800, color: '#132879', marginBottom: '12px' }}>
                3. Hasil Evaluasi Training
              </div>
              <table className="eval-table mb-4 w-full border-collapse text-sm">
                <thead>
                  <tr>
                    <th className="border border-[#e1e7f0] bg-[#f8faff] px-3 py-2 text-left text-[#132879]">Indikator</th>
                    <th className="w-1/4 border border-[#e1e7f0] bg-[#f8faff] px-3 py-2 text-left text-[#132879]">Sebelum</th>
                    <th className="w-1/4 border border-[#e1e7f0] bg-[#f8faff] px-3 py-2 text-left text-[#132879]">Sesudah</th>
                  </tr>
                </thead>
                <tbody>
                  <tr>
                    <td className="border border-[#e1e7f0] px-3 py-2">Rata-rata nilai</td>
                    <td className="border border-[#e1e7f0] px-3 py-2">{fmtNum(computed.avgPre)}</td>
                    <td className="border border-[#e1e7f0] px-3 py-2 font-bold text-[#132879]">{fmtNum(computed.avgPost)}</td>
                  </tr>
                </tbody>
              </table>

              <div
                className="chartwrap mb-3"
                style={{ border: '1px solid #e1e7f0', borderRadius: '12px', padding: '14px 16px', background: '#fbfcfe' }}
              >
                <div className="chart-title mb-2 text-xs font-extrabold text-[#132879]">
                  Perbandingan Rata-rata Nilai per Tanggal
                </div>
                {Object.keys(computed.byDateScore).length === 0 ? (
                  <div className="text-xs text-slate-500">Belum ada data evaluasi pre-test/post-test.</div>
                ) : (
                  Object.keys(computed.byDateScore)
                    .sort()
                    .map((dk) => {
                      const g = computed.byDateScore[dk];
                      const lbl = fmtDateShort(dk);
                      const avgP = g.pre.length ? g.pre.reduce((a, b) => a + b, 0) / g.pre.length : null;
                      const avgPo = g.post.length ? g.post.reduce((a, b) => a + b, 0) / g.post.length : null;
                      return (
                        <div key={dk} className="mb-2 space-y-1.5">
                          {avgP !== null && (
                            <div className="barline flex items-center gap-2 text-xs">
                              <span className="w-24 font-bold text-[#526889]">{lbl} · Pre</span>
                              <div className="bar-track h-2.5 flex-1 overflow-hidden rounded-full bg-[#e1e8f6]">
                                <span
                                  className="bar-fill pre block h-full rounded-full bg-slate-400"
                                  style={{ width: `${avgP.toFixed(1)}%` }}
                                />
                              </div>
                              <strong className="w-10 text-right text-slate-700">{fmtNum(avgP)}</strong>
                            </div>
                          )}
                          {avgPo !== null && (
                            <div className="barline flex items-center gap-2 text-xs">
                              <span className="w-24 font-bold text-[#526889]">{lbl} · Post</span>
                              <div className="bar-track h-2.5 flex-1 overflow-hidden rounded-full bg-[#e1e8f6]">
                                <span
                                  className="bar-fill alt block h-full rounded-full"
                                  style={{
                                    width: `${avgPo.toFixed(1)}%`,
                                    background: '#2f5dca',
                                    backgroundImage: 'linear-gradient(90deg, #2449ae, #4c89dd)',
                                  }}
                                />
                              </div>
                              <strong className="w-10 text-right text-[#132879]">{fmtNum(avgPo)}</strong>
                            </div>
                          )}
                        </div>
                      );
                    })
                )}
                <div className="legend mt-2 text-[11px] text-slate-500">
                  Skala nilai 0–100. Per tanggal menggabungkan sesi pada tanggal tersebut.
                </div>
              </div>

              <table className="kpi-small -mx-2 w-full border-separate border-spacing-2" role="presentation">
                <tbody>
                  <tr>
                    <td className="w-1/3 rounded-xl border border-[#e1e7f0] bg-[#fbfcfe] p-3 text-center text-xs text-slate-500">
                      <b className="block text-lg font-extrabold text-[#132879]">
                        {computed.preScores.length ? `${computed.naik} orang` : '-'}
                      </b>
                      Nilai meningkat
                    </td>
                    <td className="w-1/3 rounded-xl border border-[#e1e7f0] bg-[#fbfcfe] p-3 text-center text-xs text-slate-500">
                      <b className="block text-lg font-extrabold text-[#132879]">
                        {computed.preScores.length ? `${computed.tetap} orang` : '-'}
                      </b>
                      Nilai tetap
                    </td>
                    <td className="w-1/3 rounded-xl border border-[#e1e7f0] bg-[#fbfcfe] p-3 text-center text-xs text-slate-500">
                      <b className="block text-lg font-extrabold text-[#132879]">
                        {computed.preScores.length ? `${computed.turun} orang` : '-'}
                      </b>
                      Nilai menurun
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>

            {/* SEGMEN 4. ANALISIS & TINDAK LANJUT */}
            <div
              className="v9-card"
              style={{
                background: '#ffffff',
                border: '1px solid #e1e7f0',
                borderRadius: '15px',
                padding: '18px 20px',
                marginTop: '14px',
              }}
            >
              <div className="mb-3 flex items-center justify-between">
                <div className="v9-section-title" style={{ fontSize: '18px', fontWeight: 800, color: '#132879', margin: 0 }}>
                  4. Analisis & Tindak Lanjut
                </div>
                {isEditMode && (
                  <button
                    type="button"
                    onClick={addAnalisis}
                    className="rounded-md bg-[#2755b8] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#1b368f]"
                  >
                    + Tambah Analisis
                  </button>
                )}
              </div>

              <div className="space-y-2">
                {isEditMode ? (
                  effectiveAnalisis.length === 0 ? (
                    <div className="rounded-lg border border-dashed border-slate-300 p-3 text-xs text-slate-500">
                      Belum ada poin analisis. Klik "+ Tambah Analisis" di kanan atas.
                    </div>
                  ) : (
                    effectiveAnalisis.map((a, i) => (
                      <div
                        key={i}
                        className="space-y-1.5 rounded-xl border border-[#e1e7f0] border-l-4 border-l-[#3157b5] bg-[#fbfcfe] p-3 text-sm"
                      >
                        <div className="flex items-center gap-2">
                          <input
                            type="text"
                            value={a.judul}
                            onChange={(e) => updateAnalisisAt(i, { judul: e.target.value })}
                            placeholder="Judul poin analisis..."
                            className={`${EDIT_INPUT_CLS} text-xs font-bold text-[#132879]`}
                          />
                          <button
                            type="button"
                            onClick={() => removeAnalisisAt(i)}
                            className="rounded bg-rose-100 px-2 py-1 text-xs font-bold text-rose-700 hover:bg-rose-200"
                          >
                            ✕
                          </button>
                        </div>
                        <textarea
                          rows={2}
                          value={a.isi}
                          onChange={(e) => updateAnalisisAt(i, { isi: e.target.value })}
                          placeholder="Isi analisis / tindak lanjut..."
                          className={`${EDIT_INPUT_CLS} text-xs`}
                        />
                      </div>
                    ))
                  )
                ) : effectiveAnalisis.length > 0 ? (
                  effectiveAnalisis.map((a, i) => (
                    <div
                      key={i}
                      className="insight"
                      style={{
                        background: '#fbfcfe',
                        border: '1px solid #e1e7f0',
                        borderLeft: '4px solid #3157b5',
                        borderRadius: '10px',
                        padding: '11px 14px',
                        fontSize: '13.5px',
                        color: '#334155',
                      }}
                    >
                      <strong style={{ color: '#132879' }}>{a.judul}</strong> {a.isi}
                    </div>
                  ))
                ) : (
                  <div className="rounded-lg border border-[#e1e7f0] bg-[#fbfcfe] p-3 text-sm text-slate-500">
                    Belum ada data evaluasi untuk dianalisis.
                  </div>
                )}
              </div>
            </div>

            {/* SEGMEN 5. DOKUMENTASI TRAINING */}
            <div
              className="v9-card"
              style={{
                background: '#ffffff',
                border: '1px solid #e1e7f0',
                borderRadius: '15px',
                padding: '18px 20px',
                marginTop: '14px',
              }}
            >
              <div className="v9-section-title" style={{ fontSize: '18px', fontWeight: 800, color: '#132879', marginBottom: '6px' }}>
                5. Dokumentasi Training
              </div>
              <div className="mb-3 text-xs text-slate-500">
                <strong className="text-[#132879]">{photos.length} Foto Dokumentasi Kegiatan</strong> · {computed.tanggalRingkas}
              </div>
              <div id="photoGrid" className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                {photos.length === 0 ? (
                  <div className="col-span-full rounded-xl border border-dashed border-slate-300 bg-[#fbfcfe] p-5 text-center text-xs text-slate-500">
                    Belum ada foto dokumentasi terlampir.
                  </div>
                ) : (
                  photos.map((photo, idx) => (
                    <div key={idx} className="rounded-xl border border-[#e1e7f0] bg-[#fbfcfe] p-2.5">
                      <img src={photo.src} alt={photo.caption} className="mb-2 h-48 w-full rounded-lg object-cover" />
                      <div className="text-xs font-bold text-[#132879]">{photo.caption}</div>
                      {isLoggedIn && (
                        <div className="no-export mt-2 flex gap-1.5 print:hidden">
                          <input
                            type="text"
                            value={photo.caption}
                            onChange={(e) =>
                              setPhotos((prev) => prev.map((p, i) => (i === idx ? { ...p, caption: e.target.value } : p)))
                            }
                            className="flex-1 rounded-md border border-slate-300 bg-white px-2 py-1 text-xs"
                            placeholder="Edit caption..."
                          />
                          <button
                            type="button"
                            onClick={() => setPhotos((prev) => prev.filter((_, i) => i !== idx))}
                            className="rounded-md bg-rose-100 px-2.5 py-1 text-xs font-semibold text-rose-700 hover:bg-rose-200"
                          >
                            Hapus
                          </button>
                        </div>
                      )}
                    </div>
                  ))
                )}
              </div>
            </div>

            {/* SEGMEN 6. DAFTAR HADIR */}
            <div
              className="v9-card"
              style={{
                background: '#ffffff',
                border: '1px solid #e1e7f0',
                borderRadius: '15px',
                padding: '18px 20px',
                marginTop: '14px',
              }}
            >
              <div className="v9-section-title" style={{ fontSize: '18px', fontWeight: 800, color: '#132879', marginBottom: '12px' }}>
                6. Daftar Hadir Training
              </div>
              {computed.sesiKeys.length === 0 ? (
                <div className="text-xs text-slate-500">
                  Belum ada data daftar hadir. Unggah file Excel absensi melalui tombol <strong>1. Upload File</strong>.
                </div>
              ) : (
                computed.sesiKeys.map((dk, idx) => {
                  const list = computed.sesiMap[dk];
                  const half = Math.ceil(list.length / 2);
                  const tglLbl = dk !== 'Tanpa Tanggal' ? fmtDateMed(dk) : '';
                  return (
                    <div key={dk} className="mb-4 last:mb-0">
                      <div className="session-heading mb-2 flex items-center justify-between">
                        <h3 className="text-sm font-extrabold text-[#132879]">
                          Sesi {idx + 1} <span className="font-normal text-slate-500">{tglLbl}</span>
                        </h3>
                        <span className="session-count rounded-full border border-[#d7e3f6] bg-[#eef4ff] px-2.5 py-0.5 text-xs font-bold text-[#132879]">
                          {list.length} entri
                        </span>
                      </div>
                      <table className="attendance w-full border-collapse text-xs">
                        <thead>
                          <tr style={{ background: '#122476', color: '#ffffff' }}>
                            <th className="no w-[7%] border border-[#e1e7f0] px-2 py-2 text-center">No.</th>
                            <th className="w-[43%] border border-[#e1e7f0] px-2 py-2 text-left">Nama Peserta</th>
                            <th className="no w-[7%] border border-[#e1e7f0] px-2 py-2 text-center">No.</th>
                            <th className="w-[43%] border border-[#e1e7f0] px-2 py-2 text-left">Nama Peserta</th>
                          </tr>
                        </thead>
                        <tbody>
                          {Array.from({ length: half }).map((_, i) => {
                            const rIdx = i + half;
                            const hasR = rIdx < list.length;
                            const leftName = getAttendanceName(dk, i, list[i]);
                            const rightName = hasR ? getAttendanceName(dk, rIdx, list[rIdx]) : '';
                            return (
                              <tr key={i}>
                                <td className="no border border-[#e1e7f0] px-2 py-1.5 text-center">{i + 1}</td>
                                <td className="border border-[#e1e7f0] px-2 py-1.5">
                                  {isEditMode ? (
                                    <input
                                      type="text"
                                      value={leftName}
                                      onChange={(e) => setAttendanceName(dk, i, e.target.value)}
                                      className={`${EDIT_INPUT_CLS} py-0.5 text-xs`}
                                    />
                                  ) : (
                                    leftName
                                  )}
                                </td>
                                <td className="no border border-[#e1e7f0] px-2 py-1.5 text-center">{hasR ? rIdx + 1 : ''}</td>
                                <td className="border border-[#e1e7f0] px-2 py-1.5">
                                  {hasR ? (
                                    isEditMode ? (
                                      <input
                                        type="text"
                                        value={rightName}
                                        onChange={(e) => setAttendanceName(dk, rIdx, e.target.value)}
                                        className={`${EDIT_INPUT_CLS} py-0.5 text-xs`}
                                      />
                                    ) : (
                                      rightName
                                    )
                                  ) : (
                                    ''
                                  )}
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  );
                })
              )}
            </div>

            {/* SEGMEN 7. KESIMPULAN */}
            <div
              className="v9-card"
              style={{
                background: '#ffffff',
                border: '1px solid #e1e7f0',
                borderRadius: '15px',
                padding: '18px 20px',
                marginTop: '14px',
              }}
            >
              <div className="mb-2.5 flex items-center justify-between">
                <div className="v9-section-title" style={{ fontSize: '18px', fontWeight: 800, color: '#132879', margin: 0 }}>
                  7. Kesimpulan
                </div>
                {isEditMode && customKesimpulan !== null && (
                  <button
                    type="button"
                    onClick={() => setCustomKesimpulan(null)}
                    className="rounded bg-slate-200 px-2 py-0.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-300"
                  >
                    Reset Default
                  </button>
                )}
              </div>
              {isEditMode ? (
                <textarea
                  rows={3}
                  value={effectiveKesimpulan}
                  onChange={(e) => setCustomKesimpulan(e.target.value)}
                  className={`${EDIT_INPUT_CLS} text-sm`}
                  placeholder="Paragraf kesimpulan..."
                />
              ) : (
                <p className="whitespace-pre-line text-sm leading-relaxed text-[#475569]">{effectiveKesimpulan}</p>
              )}
            </div>

            {/* CARD PENUTUP & TANDA TANGAN (NON-EDITABLE SIGNATURE: PROFIL GMAIL + PT SHELTER INDONESIA) */}
            <div
              style={{
                border: '1px solid #dfe8f6',
                background: '#f8faff',
                borderRadius: '13px',
                padding: '18px 20px',
                marginTop: '14px',
              }}
            >
              {isEditMode ? (
                <div className="space-y-1.5">
                  <div className="flex items-center justify-between">
                    <span className="text-[11px] font-bold text-[#132879]">Kalimat Penutup</span>
                    {customClosing !== null && (
                      <button
                        type="button"
                        onClick={() => setCustomClosing(null)}
                        className="rounded bg-slate-200 px-2 py-0.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-300"
                      >
                        Reset
                      </button>
                    )}
                  </div>
                  <textarea
                    rows={2}
                    value={effectiveClosing}
                    onChange={(e) => setCustomClosing(e.target.value)}
                    className={`${EDIT_INPUT_CLS} text-sm`}
                  />
                </div>
              ) : (
                <div style={{ fontSize: '14px', lineHeight: '21px', color: '#475569', textAlign: 'justify' }}>
                  {effectiveClosing}
                </div>
              )}

              <div style={{ borderTop: '1px solid #e3eaf4', margin: '13px 0' }} />

              <div
                style={{
                  borderLeft: '3px solid #3157b5',
                  paddingLeft: '12px',
                  fontSize: '14px',
                  color: '#64748b',
                  lineHeight: '21px',
                }}
              >
                Hormat kami,
                <br />
                <b style={{ fontSize: '15.5px', color: '#132879' }}>{senderProfileName}</b>
                <br />
                <span style={{ fontSize: '14px', fontWeight: 700, color: '#64748b' }}>PT Shelter Indonesia</span>
              </div>
            </div>
          </div>

          <div
            className="v9-footer"
            style={{
              background: '#f8faff',
              borderTop: '1px solid #e2e8f0',
              padding: '14px 24px',
              fontSize: '12px',
              color: '#64748b',
              textAlign: 'center',
            }}
          >
            Laporan {effectiveJudul || '-'} • {computed.tanggalRingkas} • {effectiveSite || '-'}
          </div>
        </div>
      </div>

      {/* MODAL UPLOAD 3-IN-1 */}
      <UploadModal
        open={uploadModalOpen}
        onClose={() => setUploadModalOpen(false)}
        onExcelUpload={handleExcelUpload}
        onPptUpload={handlePptUpload}
        onPhotoUpload={handlePhotoUpload}
        onClearExcel={() => {
          setAbsensiRows([]);
          setTestRows([]);
          setRawExcelFiles([]);
          setCustomAttendanceNames({});
          setCustomHariTanggal(null);
          setCustomJumlahSesi(null);
          setCustomWaktuSesi(null);
          setCustomEvaluasi(null);
          setStatus({ msg: 'Data Excel direset.', type: '' });
        }}
        onClearPpt={() => {
          setPptSlides([]);
          setRawPptFile(null);
          setAiData(null);
          setCustomJudul(null);
          setCustomSite(null);
          setCustomSummary(null);
          setCustomGoals(null);
          setCustomSubmateri(null);
          setCustomAnalisis(null);
          setCustomKesimpulan(null);
          setStatus({ msg: 'Data Materi PPT direset.', type: '' });
        }}
        onClearPhotos={() => {
          setPhotos([]);
          setStatus({ msg: 'Foto dokumentasi direset.', type: '' });
        }}
        rawExcelFiles={rawExcelFiles}
        absensiCount={absensiRows.length}
        testCount={testRows.length}
        rawPptFile={rawPptFile}
        pptSlideCount={pptSlides.length}
        photosCount={photos.length}
        isReadingFile={isReadingFile}
        isAiLoading={isAiLoading}
        status={status}
        modalError={uploadModalError}
        onSaveAndRefine={handleSaveUploadAndRefine}
      />

      {/* MODAL RIWAYAT */}
      <HistoryModal open={historyModalOpen} onClose={() => setHistoryModalOpen(false)} />

      {/* MODAL KIRIM EMAIL (MULTI-FORM PENERIMA TERPISAH, TANPA LAMPIRAN) */}
      {emailModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4 print:hidden">
          <div className="flex max-h-[90vh] w-full max-w-2xl flex-col overflow-hidden rounded-2xl bg-white shadow-2xl">
            {/* Header Modal */}
            <div className="flex items-center justify-between border-b border-slate-100 px-6 py-4">
              <div>
                <h3 className="text-base font-extrabold text-[#132879]">Kirim Laporan via Email</h3>
                <p className="text-xs text-slate-500">
                  Setiap kartu dikirim sebagai email terpisah dan dicatat terpisah di Riwayat.
                </p>
              </div>
              <button
                type="button"
                disabled={isSendingEmail}
                onClick={() => setEmailModalOpen(false)}
                className="rounded-lg p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600 disabled:opacity-40"
              >
                ✕
              </button>
            </div>

            {/* Body Scrollable */}
            <div className="flex-1 space-y-4 overflow-y-auto px-6 py-4">
              <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-[#dfe8f6] bg-[#f8faff] px-3.5 py-2.5 text-xs">
                <div>
                  <span className="text-slate-500">Pengirim aktif: </span>
                  <b className="text-[#132879]">{senderProfileName}</b>{' '}
                  <span className="text-slate-500">({session?.user?.email})</span>
                </div>
                <span className="rounded-full bg-[#eef4ff] px-2.5 py-0.5 text-[11px] font-bold text-[#132879]">
                  {emailForms.length} pengiriman terpisah
                </span>
              </div>

              {/* Daftar Kartu Form Penerima */}
              {emailForms.map((form, idx) => (
                <div
                  key={form.id}
                  className="space-y-3 rounded-xl border border-[#d7e3f6] bg-[#f8faff] p-4 text-xs"
                >
                  <div className="flex items-center justify-between border-b border-[#e1e7f0] pb-2">
                    <div className="flex items-center gap-2">
                      <span className="rounded-md bg-[#132879] px-2 py-0.5 text-[11px] font-bold text-white">
                        Penerima #{idx + 1}
                      </span>
                      {idx === 0 && (
                        <span className="text-[11px] font-semibold text-[#3157b5]">
                          Sinkron 2 arah dengan pratinjau HTML
                        </span>
                      )}
                    </div>
                    {idx > 0 && (
                      <button
                        type="button"
                        disabled={isSendingEmail}
                        onClick={() => removeEmailRecipientForm(idx)}
                        className="rounded-md bg-rose-100 px-2.5 py-1 text-[11px] font-bold text-rose-700 hover:bg-rose-200 disabled:opacity-40"
                      >
                        Hapus
                      </button>
                    )}
                  </div>

                  {/* Sapaan Yth. + Pratinjau Pengantar */}
                  <div>
                    <label className="mb-1 block font-bold text-[#132879]">
                      Penerima Laporan (Yth.)
                    </label>
                    <div className="flex items-center overflow-hidden rounded-lg border border-slate-300 bg-white focus-within:border-[#2755b8]">
                      <span className="select-none border-r border-slate-200 bg-slate-100 px-3 py-2 font-extrabold text-[#132879]">
                        Yth.
                      </span>
                      <input
                        type="text"
                        value={form.recipient}
                        onChange={(e) => updateEmailFormAt(idx, { recipient: e.target.value })}
                        placeholder="Nama / Jabatan Penerima (misal: Manajemen Site)"
                        className="w-full px-3 py-2 text-xs font-semibold text-slate-800 focus:outline-none"
                      />
                    </div>
                    <div className="mt-2 rounded-lg border border-[#e1e7f0] bg-white p-2.5 text-[11.5px] leading-relaxed text-slate-600">
                      <div className="font-bold text-[#132879]">Yth. {form.recipient || '-'},</div>
                      <div className="mt-0.5">
                        Bersama email ini kami sampaikan Laporan Giat Training{' '}
                        <b className="text-slate-800">"{effectiveJudul || '-'}"</b> yang dilaksanakan pada{' '}
                        <b className="text-slate-800">{effectiveHariTanggal || '-'}</b>.
                      </div>
                    </div>
                  </div>

                  {/* Alamat Email Tujuan & Pemateri */}
                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                    <div>
                      <label className="mb-1 block font-bold text-slate-700">Kepada (To) *</label>
                      <input
                        type="text"
                        value={form.to}
                        onChange={(e) => updateEmailFormAt(idx, { to: e.target.value })}
                        placeholder="manajemen@perusahaan.com"
                        className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 focus:border-[#2755b8] focus:outline-none"
                      />
                    </div>
                    <div>
                      <label className="mb-1 block font-bold text-slate-700">Pemateri</label>
                      <input
                        type="text"
                        value={form.pemateri}
                        onChange={(e) => updateEmailFormAt(idx, { pemateri: e.target.value })}
                        placeholder="Nama Pemateri"
                        className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 focus:border-[#2755b8] focus:outline-none"
                      />
                    </div>
                  </div>

                  {/* CC & BCC */}
                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                    <div>
                      <label className="mb-1 block font-bold text-slate-700">CC (opsional)</label>
                      <input
                        type="text"
                        value={form.cc}
                        onChange={(e) => updateEmailFormAt(idx, { cc: e.target.value })}
                        placeholder="cc1@perusahaan.com"
                        className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 focus:border-[#2755b8] focus:outline-none"
                      />
                    </div>
                    <div>
                      <label className="mb-1 block font-bold text-slate-700">BCC (opsional)</label>
                      <input
                        type="text"
                        value={form.bcc}
                        onChange={(e) => updateEmailFormAt(idx, { bcc: e.target.value })}
                        placeholder="bcc1@perusahaan.com"
                        className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 focus:border-[#2755b8] focus:outline-none"
                      />
                    </div>
                  </div>

                  {/* Subjek & Reply-To */}
                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                    <div>
                      <label className="mb-1 block font-bold text-slate-700">Subjek Email *</label>
                      <input
                        type="text"
                        value={form.subject}
                        onChange={(e) => updateEmailFormAt(idx, { subject: e.target.value })}
                        className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 focus:border-[#2755b8] focus:outline-none"
                      />
                    </div>
                    <div>
                      <label className="mb-1 block font-bold text-slate-700">Reply-To (opsional)</label>
                      <input
                        type="email"
                        value={form.replyTo}
                        onChange={(e) => updateEmailFormAt(idx, { replyTo: e.target.value })}
                        placeholder="balas-ke@perusahaan.com"
                        className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 focus:border-[#2755b8] focus:outline-none"
                      />
                    </div>
                  </div>
                </div>
              ))}

              {/* Tombol Tambah Penerima */}
              <button
                type="button"
                disabled={isSendingEmail}
                onClick={addEmailRecipientForm}
                className="flex w-full items-center justify-center gap-1.5 rounded-xl border-2 border-dashed border-[#3157b5]/50 bg-[#f3f7ff] py-2.5 text-xs font-extrabold text-[#132879] transition-colors hover:border-[#3157b5] hover:bg-[#e8f0ff] disabled:opacity-50"
              >
                + Tambah Penerima (Salin Template & Kirim Terpisah)
              </button>
            </div>

            {/* Footer Modal */}
            <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 bg-slate-50/70 px-6 py-3.5">
              <span className="text-[11px] font-semibold text-slate-500">
                {sendingProgress || 'Tanda tangan otomatis memakai profil Google & PT Shelter Indonesia.'}
              </span>
              <div className="flex gap-2">
                <button
                  type="button"
                  disabled={isSendingEmail}
                  onClick={() => setEmailModalOpen(false)}
                  className="rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-bold text-slate-600 hover:bg-slate-50 disabled:opacity-40"
                >
                  Batal
                </button>
                <button
                  type="button"
                  disabled={isSendingEmail || !session?.user?.email}
                  onClick={handleSendAllEmails}
                  className="rounded-lg bg-emerald-600 px-5 py-2 text-xs font-bold text-white shadow-sm hover:bg-emerald-500 disabled:opacity-50"
                >
                  {isSendingEmail
                    ? 'Mengirim...'
                    : emailForms.length > 1
                    ? `Kirim ${emailForms.length} Email Terpisah`
                    : 'Kirim Sekarang'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}