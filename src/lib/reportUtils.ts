import * as XLSX from 'xlsx';
import type { PhotoItem } from '@/types/report';

export const HARI_ID = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
export const BULAN_ID = [
  'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
  'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember',
];
export const BULAN_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

// Logo SHELTER putih (PNG Base64) untuk kop laporan & CID inline email
export const SHELTER_LOGO_BASE64 =
  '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';

export function escapeHtml(str: unknown): string {
  const map: Record<string, string> = {
    '&': '&',
    '<': '<',
    '>': '>',
    '"': '"',
    "'": '&#39;',
  };
  return String(str == null ? '' : str).replace(/[&<>"']/g, (m) => map[m]);
}

export function stripEmoji(str: unknown): string {
  return String(str == null ? '' : str)
    .replace(/[\u{1F300}-\u{1FAFF}\u{2600}-\u{27BF}\u{FE00}-\u{FE0F}\u{200D}]/gu, '')
    .replace(/\s+/g, ' ')
    .trim();
}

export function toProperCase(str: unknown): string {
  const clean = stripEmoji(str);
  if (!clean) return '';
  const acronyms = ['PT', 'SOP', 'PHK', 'WIB', 'WITA', 'WIT', 'KTP', 'NIK', 'SPV', 'LOD', 'HRD', 'K3', 'APD', 'HO'];
  const letters = clean.replace(/[^a-zA-Z]/g, '');
  const uppers = clean.replace(/[^A-Z]/g, '');
  if (letters.length > 0 && uppers.length / letters.length < 0.7) {
    return clean;
  }
  return clean.toLowerCase().replace(/\b([a-z]+)\b/g, (word) => {
    const up = word.toUpperCase();
    if (acronyms.includes(up)) return up;
    return word.charAt(0).toUpperCase() + word.slice(1);
  });
}

export function fmtNum(val: number | null | undefined, dec = 1): string {
  if (val === null || val === undefined || isNaN(val)) return '-';
  return Number(val).toFixed(dec).replace('.', ',');
}

export function parseExcelDate(val: unknown): Date | null {
  if (!val) return null;
  if (val instanceof Date) return val;
  if (typeof val === 'number') {
    const d = XLSX.SSF.parse_date_code(val);
    if (d) return new Date(d.y, d.m - 1, d.d, d.H || 0, d.M || 0, d.S || 0);
  }
  const parsed = new Date(String(val).replace(' ', 'T'));
  return isNaN(parsed.getTime()) ? null : parsed;
}

export function dateKey(d: Date | null): string {
  if (!d) return '';
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

export function fmtDateFull(key: string): string {
  const [y, m, d] = key.split('-').map(Number);
  const dt = new Date(y, m - 1, d);
  return `${HARI_ID[dt.getDay()]}, ${d} ${BULAN_ID[m - 1]} ${y}`;
}

export function fmtDateShort(key: string): string {
  const [, m, d] = key.split('-').map(Number);
  return `${d} ${BULAN_SHORT[m - 1]}`;
}

export function fmtDateMed(key: string): string {
  const [y, m, d] = key.split('-').map(Number);
  return `${d} ${BULAN_ID[m - 1]} ${y}`;
}

function joinWithAmp(items: string[]): string {
  if (items.length <= 1) return items[0] || '';
  if (items.length === 2) return `${items[0]} & ${items[1]}`;
  return `${items.slice(0, -1).join(', ')} & ${items[items.length - 1]}`;
}

/**
 * Format daftar tanggal (YYYY-MM-DD) secara ringkas:
 * - Berurutan: "1 - 10 November 2029" atau "29 Oktober - 2 November 2026"
 * - Bulan & tahun sama: "21 & 28 November 2026" atau "10, 15 & 21 November 2026"
 * - Tahun sama, beda bulan: "28 Oktober & 2 November 2026"
 * - Beda tahun: "28 Desember 2026 & 4 Januari 2027"
 */
export function fmtDateListCompact(keys: string[]): string {
  const uniqueSorted = Array.from(new Set(keys.filter((k) => /^\d{4}-\d{2}-\d{2}$/.test(k)))).sort();
  if (uniqueSorted.length === 0) return '-';
  if (uniqueSorted.length === 1) return fmtDateMed(uniqueSorted[0]);

  const parsed = uniqueSorted.map((k) => {
    const [y, m, d] = k.split('-').map(Number);
    return { y, m, d, ms: Date.UTC(y, m - 1, d) };
  });

  // Cek apakah seluruh tanggal berurutan (selisih tepat 1 hari)
  const ONE_DAY_MS = 24 * 60 * 60 * 1000;
  let isConsecutive = true;
  for (let i = 1; i < parsed.length; i++) {
    if (parsed[i].ms - parsed[i - 1].ms !== ONE_DAY_MS) {
      isConsecutive = false;
      break;
    }
  }

  if (isConsecutive) {
    const first = parsed[0];
    const last = parsed[parsed.length - 1];
    if (first.y === last.y && first.m === last.m) {
      return `${first.d} - ${last.d} ${BULAN_ID[first.m - 1]} ${first.y}`;
    }
    if (first.y === last.y) {
      return `${first.d} ${BULAN_ID[first.m - 1]} - ${last.d} ${BULAN_ID[last.m - 1]} ${first.y}`;
    }
    return `${first.d} ${BULAN_ID[first.m - 1]} ${first.y} - ${last.d} ${BULAN_ID[last.m - 1]} ${last.y}`;
  }

  // Cek apakah semua di tahun yang sama
  const allSameYear = parsed.every((p) => p.y === parsed[0].y);
  const allSameMonth = allSameYear && parsed.every((p) => p.m === parsed[0].m);

  if (allSameMonth) {
    return `${joinWithAmp(parsed.map((p) => String(p.d)))} ${BULAN_ID[parsed[0].m - 1]} ${parsed[0].y}`;
  }

  if (allSameYear) {
    const byMonth = new Map<number, number[]>();
    parsed.forEach((p) => {
      if (!byMonth.has(p.m)) byMonth.set(p.m, []);
      byMonth.get(p.m)!.push(p.d);
    });
    const parts = Array.from(byMonth.entries()).map(
      ([m, days]) => `${joinWithAmp(days.map(String))} ${BULAN_ID[m - 1]}`
    );
    return `${joinWithAmp(parts)} ${parsed[0].y}`;
  }

  // Beda tahun: kelompokkan per (tahun, bulan)
  const byYearMonth = new Map<string, { y: number; m: number; days: number[] }>();
  parsed.forEach((p) => {
    const ym = `${p.y}-${p.m}`;
    if (!byYearMonth.has(ym)) byYearMonth.set(ym, { y: p.y, m: p.m, days: [] });
    byYearMonth.get(ym)!.days.push(p.d);
  });
  const parts = Array.from(byYearMonth.values()).map(
    ({ y, m, days }) => `${joinWithAmp(days.map(String))} ${BULAN_ID[m - 1]} ${y}`
  );
  return joinWithAmp(parts);
}

export function fileToBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const res = String(e.target?.result || '');
      resolve(res.split(',')[1] || '');
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

export function compressImage(file: File, maxWidth = 1000, quality = 0.75): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (ev) => {
      const img = new Image();
      img.onload = () => {
        let { width: w, height: h } = img;
        if (w > maxWidth) {
          h = Math.round((h * maxWidth) / w);
          w = maxWidth;
        }
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext('2d');
        ctx?.drawImage(img, 0, 0, w, h);
        resolve(canvas.toDataURL('image/jpeg', quality));
      };
      img.onerror = reject;
      img.src = String(ev.target?.result || '');
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

// CSS inti bergaya Shelter Report untuk ekspor HTML mandiri & email Gmail
export const REPORT_CORE_CSS = `
  body{margin:0;padding:0;background:#f1f4f8;font-family:Arial,Helvetica,sans-serif;color:#1f2937;line-height:1.55;}
  .wrapper{padding:22px 12px 24px;background:#f1f4f8;}
  .v9-page{width:100%;max-width:860px;margin:0 auto;background:#ffffff;border:1px solid #e2e8f0;border-radius:22px;overflow:hidden;text-align:left;}
  .v9-header{background:#080b52;background-image:linear-gradient(112deg,#080b52 0%,#122476 52%,#2755b8 100%);padding:30px 34px;color:#ffffff;}
  .v9-content{padding:22px 24px 28px;background:#ffffff;}
  .v9-card{background:#ffffff;border:1px solid #e1e7f0;border-radius:15px;padding:18px 20px;margin-top:14px;}
  .v9-card-soft{background:#f8faff;border:1px solid #dfe8f6;border-radius:14px;padding:18px 22px;}
  .v9-overview{background:#f3f7ff;border:1px solid #d7e3f6;border-radius:14px;padding:14px;margin-top:14px;}
  .v9-section-title{font-size:18px;font-weight:800;color:#132879;margin:0 0 13px;line-height:24px;}
  .v9-overview-title{font-size:18px;font-weight:800;color:#132879;border-bottom:1px solid #e3e8f0;padding:0 0 9px;margin:0 0 11px;}
  table.v9-keyrows{width:100%;border-collapse:collapse;table-layout:fixed;font-size:14px;}
  table.v9-keyrows th{border-top:1px solid #e7ebf2;padding:9px 8px 9px 0;color:#67768f;font-weight:600;text-align:left;vertical-align:top;width:36%;}
  table.v9-keyrows td{border-top:1px solid #e7ebf2;padding:9px 0;color:#25344d;font-weight:700;text-align:left;vertical-align:top;word-break:break-word;}
  table.v9-keyrows tr:first-child th,table.v9-keyrows tr:first-child td{border-top:0;}
  table.material,table.eval-table,table.attendance{width:100%;border-collapse:collapse;font-size:13.5px;margin-bottom:12px;}
  table.material th,table.material td,table.eval-table th,table.eval-table td,table.attendance th,table.attendance td{border:1px solid #e1e7f0;padding:9px 12px;text-align:left;vertical-align:top;}
  table.material th,table.eval-table th{background:#f8faff;color:#132879;font-weight:700;}
  table.material th{width:30%;}
  table.attendance th{background:#122476;color:#ffffff;font-weight:700;}
  table.attendance td.no,table.attendance th.no{text-align:center;width:7%;}
  .summary-strip{background:#f8faff;border:1px solid #dfe8f6;border-left:4px solid #3157b5;padding:12px 16px;border-radius:10px;font-size:14px;color:#334155;margin-bottom:12px;text-align:justify;}
  ul.goals{margin:0 0 14px;padding-left:20px;font-size:14px;color:#334155;}
  ul.goals li{margin:4px 0;text-align:justify;}
  .chartwrap{border:1px solid #e1e7f0;border-radius:12px;padding:14px 16px;background:#fbfcfe;margin-bottom:12px;}
  .chart-title{font-size:13.5px;font-weight:800;color:#132879;margin-bottom:10px;}
  .barline{display:flex;align-items:center;gap:10px;margin:7px 0;font-size:12.5px;}
  .barline span:first-child{width:92px;color:#526889;font-weight:700;}
  .bar-track{flex:1;height:10px;background:#e1e8f6;border-radius:999px;overflow:hidden;}
  .bar-fill{display:block;height:100%;border-radius:999px;}
  .bar-fill.pre{background:#94a3b8;}
  .bar-fill.alt{background:#2f5dca;background-image:linear-gradient(90deg,#2449ae,#4c89dd);}
  .legend{font-size:11.5px;color:#64748b;margin-top:8px;}
  .kpi-small{width:100%;border-collapse:separate;border-spacing:8px;margin:6px -8px 0;}
  .kpi-small td{width:33.33%;border:1px solid #e1e7f0;border-radius:10px;padding:11px;text-align:center;font-size:12.5px;color:#64748b;background:#fbfcfe;}
  .kpi-small td b{display:block;font-size:18px;font-weight:800;color:#132879;margin-bottom:2px;}
  .insight{background:#fbfcfe;border:1px solid #e1e7f0;border-left:4px solid #3157b5;border-radius:10px;padding:11px 14px;font-size:13.5px;color:#334155;margin-bottom:8px;text-align:justify;}
  .insight strong{color:#132879;}
  .session-heading{display:flex;justify-content:space-between;align-items:center;margin:12px 0 8px;}
  .session-heading h3{margin:0;font-size:14.5px;font-weight:800;color:#132879;}
  .session-count{font-size:12px;font-weight:700;background:#eef4ff;border:1px solid #d7e3f6;color:#132879;padding:3px 10px;border-radius:999px;}
  .v9-footer{background:#f8faff;border-top:1px solid #e2e8f0;padding:14px 24px;font-size:12px;color:#64748b;text-align:center;}
  p,table.material td{text-align:justify;}
  @media only screen and (max-width:680px){
    .v9-page{border-radius:0!important;}
    .v9-header{padding:22px 18px!important;}
    .v9-content{padding:16px 12px 22px!important;}
    .v9-header-info>tbody>tr>td{display:block!important;width:100%!important;text-align:left!important;padding:0 0 12px!important;}
  }
  @media print{
    body,.wrapper{background:#ffffff!important;padding:0!important;}
    .v9-page{border:none!important;border-radius:0!important;box-shadow:none!important;}
  }
`;

export function buildCleanReportHtml(wrapperEl: HTMLElement, titleText: string): string {
  const clone = wrapperEl.cloneNode(true) as HTMLElement;
  clone.querySelectorAll('.no-export').forEach((el) => el.remove());

  return `<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>Laporan Giat Training - ${escapeHtml(titleText)}</title>
<style>${REPORT_CORE_CSS}</style>
</head>
<body style="background:#f1f4f8;margin:0;font-family:Arial,Helvetica,sans-serif;color:#1f2937;">
${clone.outerHTML}
</body>
</html>`;
}

export function buildEmailInlineHtml(
  wrapperEl: HTMLElement,
  photos: PhotoItem[],
  overrides?: { recipient?: string; pemateri?: string }
): string {
  const clone = wrapperEl.cloneNode(true) as HTMLElement;
  clone.querySelectorAll('.no-export').forEach((el) => el.remove());

  // Override Yth. Penerima & Pemateri khusus per kartu pengiriman
  if (overrides?.recipient !== undefined) {
    const recEl = clone.querySelector('[data-email-recipient="true"]');
    if (recEl) {
      recEl.textContent = `Yth. ${overrides.recipient},`;
    }
  }
  if (overrides?.pemateri !== undefined) {
    const pemEl = clone.querySelector('[data-email-pemateri="true"]');
    if (pemEl) {
      pemEl.textContent = overrides.pemateri.trim() || '-';
    }
  }

  // Ganti logo base64 menjadi CID agar tampil mulus di Gmail
  const logoImg = clone.querySelector('img[data-shelter-logo="true"]');
  if (logoImg) {
    logoImg.setAttribute('src', 'cid:shelter_logo');
  }

  // Konversi grid foto menjadi tabel 2 kolom kompatibel Gmail dengan CID
  const photoGrid = clone.querySelector('#photoGrid');
  if (photoGrid && photos.length) {
    let tbl = '<table role="presentation" style="width:100%;border-collapse:separate;border-spacing:10px;">';
    for (let i = 0; i < photos.length; i += 2) {
      tbl += '<tr>';
      for (let j = i; j < i + 2; j++) {
        if (photos[j]) {
          tbl += `<td style="width:50%;vertical-align:top;border:1px solid #e1e7f0;border-radius:12px;padding:8px;background:#fbfcfe;">
            <img src="cid:foto_${j}" alt="${escapeHtml(photos[j].caption)}" style="width:100%;height:auto;border-radius:8px;display:block;margin-bottom:6px;"/>
            <div style="font-size:12px;font-weight:700;color:#132879;">${escapeHtml(photos[j].caption)}</div>
          </td>`;
        } else {
          tbl += '<td style="width:50%;"></td>';
        }
      }
      tbl += '</tr>';
    }
    tbl += '</table>';
    photoGrid.outerHTML = tbl;
  }

  return `<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<style>${REPORT_CORE_CSS}</style>
</head>
<body style="margin:0;padding:0;background:#f1f4f8;font-family:Arial,Helvetica,sans-serif;color:#1f2937;">
${clone.outerHTML}
</body>
</html>`;
}