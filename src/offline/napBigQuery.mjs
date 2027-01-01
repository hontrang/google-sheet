/**
 * Đưa dữ liệu sheet "data warehouse" lên BigQuery. Chỉ ĐỌC Google Sheet, không bao giờ ghi.
 *
 *   node src/offline/napBigQuery.mjs xuat       # 1. chụp toàn bộ tab ra JSON trên máy
 *   node src/offline/napBigQuery.mjs chuyen     # 2. chuyển thành bảng (.ndjson.gz), kiểm tra khoá trùng
 *   node src/offline/napBigQuery.mjs nap        # 3. đăng nhập, nạp, đọc lại từng dòng để đối chiếu
 *
 * Mặc định dùng thư mục `backup-dw/bigquery` (gitignore), đổi bằng env `thuMucDw`.
 * `nap` từ chối chạy nếu bảng đích đã có dữ liệu; chỉ `--ghi-de` mới thay toàn bộ nội dung bảng.
 * Access token BigQuery chỉ nằm trong bộ nhớ. Cấu trúc bảng: docs/bigquery.md.
 */
import { execFile } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import zlib from 'node:zlib';
import { SPREADSHEET, docOauthClient, layAccessToken, tenCot } from './sheetsApi.mjs';

const GOC = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const THU_MUC = process.env.thuMucDw ?? path.join(GOC, 'backup-dw', 'bigquery');
const DATASET = process.env.bqDataset ?? 'chung_khoan';
const VUNG = 'asia-southeast1';
const CONG = 4573;

const cot = (name, type, description) => ({ name, type, ...(description && { description }) });
/** khoa: các cột định danh một dòng, dùng để bắt trùng và để đối chiếu sau khi nạp. */
const BANG = {
  lich_su: {
    khoa: ['ma', 'ngay'],
    cum: ['ma', 'ngay'],
    cot: [
      cot('ma', 'STRING'),
      cot('ngay', 'DATE'),
      cot('gia', 'FLOAT64', 'Giá đóng cửa (đồng), tab Giá'),
      cot('khoi_luong', 'INT64', 'Tab Khối Lượng'),
      cot('kn_mua', 'INT64', 'Tab KN Mua'),
      cot('kn_ban', 'INT64', 'Tab KN Bán')
    ]
  },
  vnindex: {
    khoa: ['ngay'],
    cot: [
      cot('ngay', 'DATE'),
      cot('diem', 'FLOAT64'),
      cot('ti_le_thay_doi', 'FLOAT64', '0.01 = 1%'),
      cot('thanh_khoan', 'FLOAT64', 'Đồng; vài ngày sheet có phần lẻ'),
      cot('cot_e', 'INT64', 'Cột E tab hose, sheet không ghi tiêu đề')
    ]
  },
  ma_chung_khoan: {
    khoa: ['ma'],
    cot: [
      cot('ma', 'STRING'),
      cot('ten_cong_ty', 'STRING'),
      cot('nganh', 'STRING'),
      cot('pb', 'FLOAT64'),
      cot('pe', 'FLOAT64'),
      cot('room_toi_da', 'FLOAT64'),
      cot('room_con_lai', 'FLOAT64'),
      cot('khoi_luong_tb10', 'FLOAT64'),
      cot('dang_theo_doi', 'BOOL', 'Có ở cột A tab dữ liệu; FALSE = chỉ còn trong bảng tên J:K')
    ]
  },
  quy_danh_muc: {
    khoa: ['quy', 'ma', 'ngay'],
    cot: [cot('quy', 'STRING'), cot('ma', 'STRING'), cot('nhom_nganh', 'STRING'), cot('san', 'STRING'), cot('ti_trong', 'FLOAT64', '% NAV'), cot('ngay', 'DATE')]
  },
  quy_tai_san: { khoa: ['quy', 'ten', 'ngay'], cot: [cot('quy', 'STRING'), cot('ten', 'STRING'), cot('ti_trong', 'FLOAT64', '%'), cot('ngay', 'DATE')] },
  quy_bao_cao: { khoa: ['link'], cot: [cot('ten', 'STRING'), cot('link', 'STRING'), cot('ngay', 'DATE')] },
  phai_sinh_dao_han: { khoa: ['ngay'], cot: [cot('ngay', 'DATE')] },
  eps: { khoa: ['ma', 'ngay'], cot: [cot('ma', 'STRING'), cot('ngay', 'DATE'), cot('eps', 'FLOAT64', 'Nhập tay ở tab TRUY VAN')] }
};

/** `_` là chỗ trống mà code projectDw ghi khi nguồn không trả dữ liệu. */
const trong = (v) => v === undefined || v === null || v === '' || v === '_';
const ngu = (ms) => new Promise((r) => setTimeout(r, ms));
const tepBang = (ten) => path.join(THU_MUC, `${ten}.ndjson.gz`);

async function goiLai(ham) {
  for (let lan = 0; ; lan++) {
    const res = await ham();
    if (res.ok) return res;
    if (lan >= 5 || ![429, 500, 502, 503].includes(res.status)) throw new Error(`HTTP ${res.status}: ${(await res.text()).slice(0, 600)}`);
    await ngu(3000 * 2 ** lan);
  }
}

// ---------- 1. Xuất ----------
async function xuat() {
  fs.mkdirSync(THU_MUC, { recursive: true });
  const goc = `https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET.dw}`;
  const lay = async (duoi) => (await goiLai(async () => fetch(goc + duoi, { headers: { Authorization: `Bearer ${await layAccessToken()}` } }))).json();
  const { sheets } = await lay('?fields=sheets.properties');
  for (const { properties: p } of sheets) {
    const { rowCount, columnCount } = p.gridProperties;
    const hang = [];
    for (let dau = 1; dau <= rowCount; dau += 1000) {
      const cuoi = Math.min(rowCount, dau + 999);
      const vung = encodeURIComponent(`'${p.title}'!A${dau}:${tenCot(columnCount - 1)}${cuoi}`);
      const { values = [] } = await lay(`/values/${vung}?valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=FORMATTED_STRING`);
      while (values.length < cuoi - dau + 1) values.push([]); // API cắt hàng trống ở cuối
      hang.push(...values);
    }
    while (hang.length && !hang.at(-1).length) hang.pop();
    fs.writeFileSync(path.join(THU_MUC, `${p.title}.json`), JSON.stringify(hang));
    console.log(`✔ ${p.title}: ${hang.length} hàng`);
  }
}

// ---------- 2. Chuyển ----------
const docTab = (ten) => JSON.parse(fs.readFileSync(path.join(THU_MUC, `${ten}.json`), 'utf8'));

function so(v, noi) {
  if (trong(v)) return null;
  // vài ô tab hose là chữ kiểu "2.770.021.138.573"; chỉ nhận khi có từ 2 dấu chấm nhóm nghìn trở lên
  const n = typeof v === 'number' ? v : Number(/^\d{1,3}(\.\d{3}){2,}$/.test(v) ? v.replaceAll('.', '') : v);
  if (!Number.isFinite(n)) throw new Error(`${noi}: không phải số: ${JSON.stringify(v)}`);
  return n;
}
function ngay(v, noi) {
  if (v === '_') return null;
  const m = /(\d{4})[-/](\d{2})[-/](\d{2})$/.exec(String(v));
  if (!m) throw new Error(`${noi}: không phải ngày: ${JSON.stringify(v)}`);
  return `${m[1]}-${m[2]}-${m[3]}`;
}

function taoBang() {
  const ra = Object.fromEntries(Object.keys(BANG).map((k) => [k, []]));

  const lichSu = new Map();
  for (const [tab, truong] of [
    ['Giá', 'gia'],
    ['Khối Lượng', 'khoi_luong'],
    ['KN Mua', 'kn_mua'],
    ['KN Bán', 'kn_ban']
  ]) {
    const [tieuDe, ...hang] = docTab(tab);
    hang.forEach((r, i) => {
      const d = ngay(r[0], `${tab}!A${i + 2}`);
      for (let j = 1; j < r.length; j++) {
        if (trong(r[j])) continue;
        const noi = `${tab}!${tenCot(j)}${i + 2}`;
        const ma = tieuDe[j];
        if (!ma) throw new Error(`${noi}: cột không có mã`);
        const giaTri = so(r[j], noi);
        const khoa = `${ma}|${d}`;
        let dong = lichSu.get(khoa);
        if (!dong) lichSu.set(khoa, (dong = { ma, ngay: d, gia: null, khoi_luong: null, kn_mua: null, kn_ban: null }));
        if (dong[truong] !== null && dong[truong] !== giaTri) throw new Error(`${noi}: ngày lặp nhưng giá trị khác nhau`);
        dong[truong] = giaTri;
      }
    });
  }
  ra.lich_su = [...lichSu.values()].sort((a, b) => (a.ma < b.ma ? -1 : a.ma > b.ma ? 1 : a.ngay < b.ngay ? -1 : 1));

  ra.vnindex = docTab('hose').map((r, i) => {
    const noi = `hose!${i + 1}`;
    return { ngay: ngay(r[0], noi), diem: so(r[1], noi), ti_le_thay_doi: so(r[2], noi), thanh_khoan: so(r[3], noi), cot_e: so(r[4], noi) };
  });

  const duLieu = docTab('dữ liệu').slice(1);
  const tenTheoMa = new Map(duLieu.filter((r) => r[9]).map((r) => [r[9], r[10]]));
  const ngayDaoHan = new Set();
  duLieu.forEach((r, i) => {
    const noi = `dữ liệu!${i + 2}`;
    if (r[0]) {
      ra.ma_chung_khoan.push({
        ma: r[0],
        ten_cong_ty: r[1] || null,
        nganh: r[3] || null,
        pb: so(r[4], noi),
        pe: so(r[5], noi),
        room_toi_da: so(r[6], noi),
        room_con_lai: so(r[7], noi),
        khoi_luong_tb10: so(r[8], noi),
        dang_theo_doi: true
      });
    }
    // sheet ghi 1 dòng mỗi hợp đồng, nhiều hợp đồng chung ngày đáo hạn → chỉ giữ ngày
    if (!trong(r[73])) ngayDaoHan.add(ngay(r[73], noi));
  });
  ra.phai_sinh_dao_han = [...ngayDaoHan].map((d) => ({ ngay: d }));
  const daCo = new Set(ra.ma_chung_khoan.map((r) => r.ma));
  for (const [ma, ten] of tenTheoMa) {
    if (!daCo.has(ma))
      ra.ma_chung_khoan.push({ ma, ten_cong_ty: ten || null, nganh: null, pb: null, pe: null, room_toi_da: null, room_con_lai: null, khoi_luong_tb10: null, dang_theo_doi: false });
  }

  docTab('DC')
    .slice(1)
    .forEach((r, i) => {
      const noi = `DC!${i + 2}`;
      for (const [quy, c] of [
        ['DCDS', 0],
        ['DCDE', 8]
      ]) {
        // dòng Total là tổng của các dòng trên, bỏ để không cộng đôi
        if (r[c] && r[c] !== 'Total')
          ra.quy_danh_muc.push({ quy, ma: r[c], nhom_nganh: r[c + 1] || null, san: r[c + 2] || null, ti_trong: so(r[c + 3], noi), ngay: ngay(r[c + 4], noi) });
        if (r[c + 5] && r[c + 5] !== 'Total') ra.quy_tai_san.push({ quy, ten: r[c + 5], ti_trong: so(r[c + 6], noi), ngay: ngay(r[c + 7], noi) });
      }
      if (r[16]) ra.quy_bao_cao.push({ ten: r[16], link: r[17], ngay: ngay(r[18], noi) });
    });

  const truyVan = docTab('TRUY VAN');
  for (const c of [34, 35, 36]) {
    const ma = String(truyVan[0][c]).replace('-EPS', '');
    const theoNgay = new Map(); // tab Giá lặp 2023-07-11 nên ở đây cũng lặp
    truyVan.slice(1).forEach((r, i) => {
      if (trong(r[c])) return;
      const noi = `TRUY VAN!${tenCot(c)}${i + 2}`;
      const d = ngay(r[30], noi);
      const eps = so(r[c], noi);
      if (theoNgay.has(d) && theoNgay.get(d) !== eps) throw new Error(`${noi}: ngày lặp nhưng giá trị khác nhau`);
      theoNgay.set(d, eps);
    });
    for (const [d, eps] of theoNgay) ra.eps.push({ ma, ngay: d, eps });
  }
  return ra;
}

function chuyen() {
  const ra = taoBang();
  for (const [ten, dong] of Object.entries(ra)) {
    const { khoa, cot: cacCot } = BANG[ten];
    if (!dong.length) throw new Error(`${ten}: không có dòng nào`);
    const thay = new Set();
    for (const d of dong) {
      if (khoa.some((c) => trong(d[c]))) throw new Error(`${ten}: thiếu khoá ${JSON.stringify(d)}`);
      const k = khoa.map((c) => d[c]).join('|');
      if (thay.has(k)) throw new Error(`${ten}: trùng khoá ${k}`);
      thay.add(k);
      for (const c of cacCot)
        if (c.type === 'INT64' && d[c.name] !== null && !Number.isSafeInteger(d[c.name])) throw new Error(`${ten}.${c.name} không phải số nguyên: ${d[c.name]} (${k})`);
    }
    const noiDung = dong.map((d) => JSON.stringify(d)).join('\n');
    fs.writeFileSync(tepBang(ten), zlib.gzipSync(noiDung));
    console.log(`✔ ${ten}: ${dong.length} dòng, ${(Buffer.byteLength(noiDung) / 1e6).toFixed(1)} MB`);
  }
}

// ---------- 3. Nạp ----------
async function dangNhap() {
  const { clientId, clientSecret, nguon } = docOauthClient();
  const j = JSON.parse(fs.readFileSync(nguon, 'utf8'));
  const project = process.env.bqProject ?? (j.installed ?? j.web ?? j).project_id;
  if (!project) throw new Error('Không biết project, đặt env bqProject');
  const verifier = crypto.randomBytes(32).toString('base64url');
  const state = crypto.randomBytes(16).toString('base64url');
  const redirect = `http://127.0.0.1:${CONG}`;
  const url =
    'https://accounts.google.com/o/oauth2/v2/auth?' +
    new URLSearchParams({
      client_id: clientId,
      redirect_uri: redirect,
      response_type: 'code',
      scope: 'https://www.googleapis.com/auth/bigquery',
      state,
      code_challenge: crypto.createHash('sha256').update(verifier).digest('base64url'),
      code_challenge_method: 'S256'
    });
  const code = await new Promise((ok, loi) => {
    const hen = setTimeout(
      () => {
        srv.close();
        loi(new Error('Hết giờ chờ đăng nhập'));
      },
      Number(process.env.choDangNhapPhut ?? 30) * 60_000
    );
    const srv = http.createServer((q, r) => {
      const p = new URL(q.url, redirect).searchParams;
      if (p.get('state') !== state) return void r.writeHead(400).end();
      r.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8', Connection: 'close' }).end('Xong, có thể đóng tab này.');
      clearTimeout(hen);
      srv.close();
      if (p.get('code')) ok(p.get('code'));
      else loi(new Error(`Đăng nhập lỗi: ${p.get('error')}`));
    });
    srv.on('error', loi);
    srv.listen(CONG, '127.0.0.1', () => {
      console.log(`Mở link để cho phép BigQuery:\n${url}`);
      execFile('open', [url], () => undefined);
    });
  });
  const res = await fetch('https://oauth2.googleapis.com/token', {
    method: 'POST',
    body: new URLSearchParams({ code, client_id: clientId, client_secret: clientSecret, redirect_uri: redirect, grant_type: 'authorization_code', code_verifier: verifier })
  });
  const t = await res.json();
  if (!t.access_token) throw new Error(`Không lấy được token: ${t.error}`);
  return { project, token: t.access_token };
}

async function nap(ghiDe) {
  for (const ten of Object.keys(BANG)) if (!fs.existsSync(tepBang(ten))) throw new Error(`Thiếu ${tepBang(ten)}, chạy "chuyen" trước`);
  const { project, token } = await dangNhap();
  const goc = `https://bigquery.googleapis.com/bigquery/v2/projects/${project}`;
  const tho = (method, url, body, type = 'application/json') =>
    fetch(url.startsWith('http') ? url : goc + url, { method, headers: { Authorization: `Bearer ${token}`, ...(body && { 'Content-Type': type }) }, body });
  const goi = async (...a) => (await goiLai(() => tho(...a))).json();

  const coDs = await tho('GET', `/datasets/${DATASET}`);
  if (coDs.status === 404) {
    await goi('POST', '/datasets', JSON.stringify({ datasetReference: { projectId: project, datasetId: DATASET }, location: VUNG }));
    console.log(`✔ tạo dataset ${DATASET} (${VUNG})`);
  } else if (!coDs.ok) throw new Error(`HTTP ${coDs.status}: ${await coDs.text()}`);
  const ds = await goi('GET', `/datasets/${DATASET}`);
  if (ds.defaultTableExpirationMs) throw new Error(`Dataset ${DATASET} đang đặt bảng tự xoá, dừng lại`);

  if (!ghiDe) {
    for (const ten of Object.keys(BANG)) {
      const r = await tho('GET', `/datasets/${DATASET}/tables/${ten}`);
      if (r.ok && Number((await r.json()).numRows) > 0) throw new Error(`Bảng ${ten} đã có dữ liệu. Thêm --ghi-de nếu thật sự muốn thay toàn bộ.`);
    }
  }

  let loi = 0;
  for (const [ten, { cot: cacCot, cum, khoa }] of Object.entries(BANG)) {
    const tep = fs.readFileSync(tepBang(ten));
    const cauHinh = {
      jobReference: { projectId: project, location: ds.location, jobId: `nap_${ten}_${Date.now()}` }, // jobId cố định: thử lại không nạp hai lần
      configuration: {
        load: {
          destinationTable: { projectId: project, datasetId: DATASET, tableId: ten },
          sourceFormat: 'NEWLINE_DELIMITED_JSON',
          writeDisposition: 'WRITE_TRUNCATE',
          schema: { fields: cacCot },
          ...(cum && { clustering: { fields: cum } })
        }
      }
    };
    const than = Buffer.concat([
      Buffer.from(`--ranh\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(cauHinh)}\r\n--ranh\r\nContent-Type: application/octet-stream\r\n\r\n`),
      tep,
      Buffer.from('\r\n--ranh--')
    ]);
    let job = await goi('POST', `https://bigquery.googleapis.com/upload/bigquery/v2/projects/${project}/jobs?uploadType=multipart`, than, 'multipart/related; boundary=ranh');
    for (const han = Date.now() + 600_000; job.status.state !== 'DONE'; ) {
      if (Date.now() > han) throw new Error(`${ten}: nạp quá 10 phút`);
      await ngu(1500);
      job = await goi('GET', `/jobs/${job.jobReference.jobId}?location=${ds.location}`);
    }
    if (job.status.errorResult) throw new Error(`${ten}: ${JSON.stringify(job.status.errors)}`);

    const bang = await goi('GET', `/datasets/${DATASET}/tables/${ten}`);
    const sai = await doiChieu(ten, zlib.gunzipSync(tep).toString('utf8'), khoa, cacCot, goi);
    loi += sai;
    console.log(
      `${sai ? '✘' : '✔'} ${ten}: ${bang.numRows} dòng, ${(bang.numBytes / 1e6).toFixed(1)} MB, lệch ${sai}, hết hạn: ${bang.expirationTime ? new Date(Number(bang.expirationTime)).toISOString() : 'không'}`
    );
  }
  if (loi) throw new Error(`Có ${loi} dòng lệch`);
  console.log('✔ Mọi dòng trên BigQuery khớp dữ liệu đã xuất');
}

/** Đọc lại cả bảng (tabledata.list miễn phí, không tính vào hạn mức truy vấn) và so từng ô. Trả về số dòng lệch. */
async function doiChieu(ten, noiDung, khoa, cacCot, goi) {
  const kho = new Map(
    noiDung
      .split('\n')
      .map((s) => JSON.parse(s))
      .map((d) => [khoa.map((c) => d[c]).join('|'), d])
  );
  let sai = 0;
  let trang = '';
  do {
    const r = await goi('GET', `/datasets/${DATASET}/tables/${ten}/data?maxResults=50000${trang && `&pageToken=${encodeURIComponent(trang)}`}`);
    for (const { f } of r.rows ?? []) {
      const d = {};
      cacCot.forEach((c, i) => {
        const v = f[i].v;
        d[c.name] = v === null ? null : c.type === 'BOOL' ? v === 'true' : ['INT64', 'FLOAT64'].includes(c.type) ? Number(v) : v;
      });
      const k = khoa.map((c) => d[c]).join('|');
      const goc = kho.get(k);
      if (!goc || cacCot.some((c) => goc[c.name] !== d[c.name])) sai++;
      kho.delete(k);
    }
    trang = r.pageToken ?? '';
  } while (trang);
  return sai + kho.size;
}

const lenh = process.argv[2];
try {
  if (lenh === 'xuat') await xuat();
  else if (lenh === 'chuyen') chuyen();
  else if (lenh === 'nap') await nap(process.argv.includes('--ghi-de'));
  else console.log('Dùng: node src/offline/napBigQuery.mjs xuat | chuyen | nap [--ghi-de]');
} catch (e) {
  console.error(`✘ ${e.message}`);
  process.exitCode = 1;
}
