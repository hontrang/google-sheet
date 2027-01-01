/* eslint-disable @typescript-eslint/no-unused-vars */
/* eslint camelcase: off, @typescript-eslint/naming-convention: off -- tên cột BigQuery viết kiểu snake_case */
import URLFetchRequestOptions = GoogleAppsScript.URL_Fetch.URLFetchRequestOptions;
import { BigQueryHelper, CotBigQuery } from '@utils/BigQueryHelper';
import { DateHelper } from '@utils/DateHelper';
import { HttpHelper } from '@utils/HttpHelper';
import { LogHelper } from '@utils/LogHelper';
import { SheetHelper } from '@utils/SheetHelper';
import { FredHelper } from '@utils/FredHelper';
import { IResponseDC, IResponseSimplize, IResponseVndirect } from '@src/types/generic';

function layChiSoVnIndex(): void {

  const sheetHelper = new SheetHelper();
  const httpHelper = new HttpHelper();
  const ngayHienTai: string = DateHelper.layNgayHienTai('yyyy-MM-dd');
  const duLieuNgayMoiNhat: string = sheetHelper.layDuLieuTrongO(SheetHelper.sheetName.sheetHose, 'A1');
  const thanhKhoanMoiNhat: number = parseFloat(sheetHelper.layDuLieuTrongO(SheetHelper.sheetName.sheetHose, 'D1'));
  const tenMa = 'VNINDEX';
  const url = `https://api2.simplize.vn/api/historical/quote/${tenMa}?type=index`;

  const response = httpHelper.sendGetRequest(url);
  const duLieuNhanVe: IResponseSimplize = response.data;
  const thanhKhoan: number = duLieuNhanVe.totalValue ?? 0;
  const tiLeThayDoi: number = duLieuNhanVe.pctChange ?? 0;
  if (duLieuNgayMoiNhat === ngayHienTai && thanhKhoan !== thanhKhoanMoiNhat) {
    sheetHelper.ghiDuLieuVaoDayTheoVung([[ngayHienTai, duLieuNhanVe?.priceClose, tiLeThayDoi / 100, thanhKhoan]], SheetHelper.sheetName.sheetHose, 'A1:D1');
  } else if (thanhKhoan !== thanhKhoanMoiNhat) {
    sheetHelper.chen1HangVaoDauSheet(SheetHelper.sheetName.sheetHose);
    sheetHelper.ghiDuLieuVaoDayTheoVung([[ngayHienTai, duLieuNhanVe?.priceClose, tiLeThayDoi / 100, thanhKhoan]], SheetHelper.sheetName.sheetHose, 'A1:D1');
  } else {
    console.log('No action required');
  }
}

function layThongTinCoBan(): void {
  const sheetHelper = new SheetHelper();
  const danhSachMa: string[] = sheetHelper.layDuLieuTrongCot(SheetHelper.sheetName.sheetDuLieu, 'A').slice(1);
  layThongTinPB(danhSachMa);
  layThongTinPE(danhSachMa);
  layThongTinRoomNuocNgoai(danhSachMa);
  layThongTinKhoiLuongTrungBinh10Ngay(danhSachMa);
}

// Hàm lấy giá, khối lượng và thông tin mua bán của khối ngoại hàng ngày
function layGiaKhoiLuongKhoiNgoaiMuaBanHangNgay(): void {
  layGiaHangNgay();
  layKhoiLuongHangNgay();
  layKhoiNgoaiMuaHangNgay();
  layKhoiNgoaiBanHangNgay();
  LogHelper.logTime(SheetHelper.sheetName.sheetCauHinh, 'G4');
  try {
    dongBoBigQuery();
  } catch (e) {
    // sheet vẫn là nguồn chính: BigQuery lỗi thì ghi lại, lần chạy sau tự bù
    LogHelper.logDebug(`Đồng bộ BigQuery lỗi: ${e}`);
  }
  try {
    capNhatMucSuDungBigQuery();
  } catch (e) {
    LogHelper.logDebug(`Cập nhật mức sử dụng BigQuery lỗi: ${e}`);
  }
}

/**
 * Ghi mức sử dụng BigQuery theo ngày vào tab ẩn `BigQuery`, rồi vẽ bảng tóm tắt và 2 biểu đồ ở cột F:I tab `hose`.
 * Số truy vấn 35 ngày gần nhất được tính lại mỗi lần chạy; dung lượng chỉ có từ ngày bắt đầu theo dõi.
 */
function capNhatMucSuDungBigQuery(): void {
  const gb = 1024 * 1024 * 1024;
  const truyVanMienPhiGb = 1024;
  const luuTruMienPhiGb = 10;
  const motNgay = 86400000;
  const file = SpreadsheetApp.getActive();
  const tab = file.getSheetByName(SheetHelper.sheetName.sheetBigQuery);
  const hose = file.getSheetByName(SheetHelper.sheetName.sheetHose);
  if (!tab || !hose) throw new Error('Thiếu tab BigQuery hoặc hose');
  const dinhDang = (luc: Date) => Utilities.formatDate(luc, 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');

  const bigQuery = new BigQueryHelper();
  const truyVan = bigQuery.layTruyVanTheoNgay(35);
  const luuTru = bigQuery.layDungLuongLuuTru();
  const homNay = dinhDang(new Date());

  const lichSu: Record<string, { truyVan: number; soCau: number; luuTru: number | '' }> = {};
  const soHangCu = tab.getLastRow() - 1;
  if (soHangCu > 0) {
    tab
      .getRange(2, 1, soHangCu, 4)
      .getValues()
      .forEach(([ngay, truyVanGb, soCau, luuTruGb]) => {
        if (ngay !== '') lichSu[dinhDang(ngay as Date)] = { truyVan: Number(truyVanGb), soCau: Number(soCau), luuTru: luuTruGb === '' ? '' : Number(luuTruGb) };
      });
  }
  // ngày đầu của khoảng 35 ngày chỉ lấy được một phần, không đè lên số đã lưu
  const ngayDauKhoang = dinhDang(new Date(Date.now() - 35 * motNgay));
  Object.keys(truyVan).forEach((ngay) => {
    if (ngay === ngayDauKhoang && lichSu[ngay]) return;
    lichSu[ngay] = { truyVan: truyVan[ngay].byte / gb, soCau: truyVan[ngay].soCau, luuTru: lichSu[ngay]?.luuTru ?? '' };
  });
  lichSu[homNay] = { truyVan: lichSu[homNay]?.truyVan ?? 0, soCau: lichSu[homNay]?.soCau ?? 0, luuTru: luuTru / gb };

  // cột A:G — toàn bộ lịch sử
  const dong: unknown[][] = [];
  let luyKe = 0;
  const ngayDau = Object.keys(lichSu).sort()[0];
  for (let luc = new Date(`${ngayDau}T12:00:00+07:00`).getTime(); dinhDang(new Date(luc)) <= homNay; luc += motNgay) {
    const ngay = dinhDang(new Date(luc));
    const d = lichSu[ngay] ?? { truyVan: 0, soCau: 0, luuTru: '' };
    luyKe = (ngay.slice(8) === '01' ? 0 : luyKe) + d.truyVan;
    dong.push([new Date(`${ngay}T00:00:00+07:00`), d.truyVan, d.soCau, d.luuTru, luyKe, luyKe / truyVanMienPhiGb, d.luuTru === '' ? '' : d.luuTru / luuTruMienPhiGb]);
  }
  tab.getRange(2, 1, dong.length, 7).setValues(dong);

  // cột I:K — 30 ngày gần nhất, nguồn của biểu đồ
  const ganNhat: unknown[][] = [];
  for (let i = 29; i >= 0; i--) {
    const ngay = dinhDang(new Date(Date.now() - i * motNgay));
    const d = lichSu[ngay];
    ganNhat.push([`${ngay.slice(8)}/${ngay.slice(5, 7)}`, (d?.truyVan ?? 0) * 1024, d && d.luuTru !== '' ? d.luuTru * 1024 : '']);
  }
  tab.getRange(2, 9, ganNhat.length, 3).setValues(ganNhat);

  const luuTruGb = luuTru / gb;
  veMucSuDungBigQuery(hose, tab, [
    ['Truy vấn tháng này (GB)', luyKe, truyVanMienPhiGb, luyKe / truyVanMienPhiGb],
    ['Lưu trữ (GB)', luuTruGb, luuTruMienPhiGb, luuTruGb / luuTruMienPhiGb]
  ]);
  console.log(`Mức sử dụng BigQuery: truy vấn ${luyKe.toFixed(2)} GB trong tháng, lưu trữ ${luuTruGb.toFixed(3)} GB`);
}

/**
 * Tab hose bị chèn 1 hàng ở đầu mỗi phiên nên bảng và biểu đồ trôi dần xuống: mỗi lần chạy xoá vùng F1:I60 rồi vẽ lại ở trên cùng.
 * Chỉ thay biểu đồ lấy số từ tab BigQuery, không đụng biểu đồ khác trong tab.
 */
function veMucSuDungBigQuery(hose: GoogleAppsScript.Spreadsheet.Sheet, tabSoLieu: GoogleAppsScript.Spreadsheet.Sheet, mucDung: [string, number, number, number][]): void {
  const cotDau = 6; // F
  hose.getRange(1, cotDau, 60, 4).clear();
  hose.getRange(1, cotDau, 5, 4).setValues([
    ['Mức sử dụng BigQuery', '', '', ''],
    [`Cập nhật lúc ${DateHelper.layNgayHienTai('HH:mm dd/MM/yyyy')}`, '', '', ''],
    ['', 'Đã dùng', 'Miễn phí', 'Tỷ lệ'],
    ...mucDung
  ]);
  hose.getRange(1, cotDau).setFontSize(14).setFontWeight('bold');
  hose.getRange(3, cotDau, 1, 4).setFontWeight('bold').setBackground('#edf2fa').setHorizontalAlignment('right');
  hose.getRange(4, cotDau + 1, 2, 1).setNumberFormat('#,##0.00');
  hose.getRange(4, cotDau + 2, 2, 1).setNumberFormat('#,##0');
  hose.getRange(4, cotDau + 3, 2, 1).setNumberFormat('0.0%').setFontWeight('bold');
  mucDung.forEach(([, , , tyLe], i) => {
    if (tyLe >= 0.8) hose.getRange(4 + i, cotDau + 3).setBackground('#f4cccc');
  });

  hose.getCharts().forEach((bieuDo) => {
    const nguon = bieuDo.getRanges();
    if (nguon.length > 0 && nguon.every((vung) => vung.getSheet().getSheetId() === tabSoLieu.getSheetId())) hose.removeChart(bieuDo);
  });
  const veCot = (tieuDe: string, cot: number, mau: string, hang: number) => {
    hose.insertChart(
      hose
        .newChart()
        .addRange(tabSoLieu.getRange(1, 9, 31, 1))
        .addRange(tabSoLieu.getRange(1, cot, 31, 1))
        .setNumHeaders(1)
        .setOption('vAxis.minValue', 0)
        .setOption('width', 380)
        .setOption('height', 260)
        .setPosition(hang, cotDau, 0, 0)
        .asColumnChart()
        .setTitle(tieuDe)
        .setColors([mau])
        .setLegendPosition(Charts.Position.NONE)
        .build()
    );
  };
  veCot('Truy vấn BigQuery mỗi ngày (MB)', 10, '#1a73e8', 7);
  veCot('Lưu trữ BigQuery mỗi ngày (MB)', 11, '#128c7d', 21);
}

/**
 * Đưa các phiên gần nhất trong sheet lên BigQuery (`lich_su`, `vnindex`), khoá theo mã + ngày.
 * Chạy lại bao nhiêu lần cũng không sinh dòng trùng; phiên nào lỡ thì lần sau tự bù, miễn còn trong 10 phiên cuối.
 */
function dongBoBigQuery(): void {
  const soPhien = 10;
  const sheetHelper = new SheetHelper();
  const bigQuery = new BigQueryHelper();
  const bang = `${BigQueryHelper.project}.${BigQueryHelper.dataset}`;

  const lichSu = gomLichSu(sheetHelper, soPhien);
  if (lichSu.length > 0) {
    const cot: CotBigQuery[] = [
      { name: 'ma', type: 'STRING' },
      { name: 'ngay', type: 'DATE' },
      { name: 'gia', type: 'FLOAT64' },
      { name: 'khoi_luong', type: 'INT64' },
      { name: 'kn_mua', type: 'INT64' },
      { name: 'kn_ban', type: 'INT64' }
    ];
    bigQuery.thayNoiDungBang('tam_lich_su', cot, lichSu);
    bigQuery.chaySql(`MERGE \`${bang}.lich_su\` AS d USING \`${bang}.tam_lich_su\` AS n ON d.ma = n.ma AND d.ngay = n.ngay
      WHEN MATCHED THEN UPDATE SET gia = COALESCE(n.gia, d.gia), khoi_luong = COALESCE(n.khoi_luong, d.khoi_luong),
        kn_mua = COALESCE(n.kn_mua, d.kn_mua), kn_ban = COALESCE(n.kn_ban, d.kn_ban)
      WHEN NOT MATCHED THEN INSERT (ma, ngay, gia, khoi_luong, kn_mua, kn_ban) VALUES (n.ma, n.ngay, n.gia, n.khoi_luong, n.kn_mua, n.kn_ban)`);
  }

  // tab hose: phiên mới nhất nằm ở hàng 1, không có tiêu đề
  const vnIndex = sheetHelper.layDuLieuTheoKhoi(SheetHelper.sheetName.sheetHose, 1, soPhien, 4).map((hang) => ({
    ngay: kiemTraNgay(hang[0], SheetHelper.sheetName.sheetHose),
    diem: soHoacNull(hang[1]),
    ti_le_thay_doi: soHoacNull(hang[2]),
    thanh_khoan: soHoacNull(hang[3])
  }));
  if (vnIndex.length > 0) {
    const cot: CotBigQuery[] = [
      { name: 'ngay', type: 'DATE' },
      { name: 'diem', type: 'FLOAT64' },
      { name: 'ti_le_thay_doi', type: 'FLOAT64' },
      { name: 'thanh_khoan', type: 'FLOAT64' }
    ];
    bigQuery.thayNoiDungBang('tam_vnindex', cot, vnIndex);
    bigQuery.chaySql(`MERGE \`${bang}.vnindex\` AS d USING \`${bang}.tam_vnindex\` AS n ON d.ngay = n.ngay
      WHEN MATCHED THEN UPDATE SET diem = COALESCE(n.diem, d.diem), ti_le_thay_doi = COALESCE(n.ti_le_thay_doi, d.ti_le_thay_doi),
        thanh_khoan = COALESCE(n.thanh_khoan, d.thanh_khoan)
      WHEN NOT MATCHED THEN INSERT (ngay, diem, ti_le_thay_doi, thanh_khoan) VALUES (n.ngay, n.diem, n.ti_le_thay_doi, n.thanh_khoan)`);
  }
  console.log(`Đồng bộ BigQuery xong: ${lichSu.length} dòng lich_su, ${vnIndex.length} dòng vnindex`);
}

interface DongLichSu {
  ma: string;
  ngay: string;
  gia: number | null;
  khoi_luong: number | null;
  kn_mua: number | null;
  kn_ban: number | null;
}

/** Gộp các phiên cuối của 4 tab ma trận thành mỗi mã mỗi ngày một dòng. Ô trống thành null, khác với số 0. */
function gomLichSu(sheetHelper: SheetHelper, soPhien: number): DongLichSu[] {
  const theoKhoa: Record<string, DongLichSu> = {};
  const cacTab: [string, 'gia' | 'khoi_luong' | 'kn_mua' | 'kn_ban'][] = [
    [SheetHelper.sheetName.sheetGia, 'gia'],
    [SheetHelper.sheetName.sheetKhoiLuong, 'khoi_luong'],
    [SheetHelper.sheetName.sheetKhoiNgoaiMua, 'kn_mua'],
    [SheetHelper.sheetName.sheetKhoiNgoaiBan, 'kn_ban']
  ];
  cacTab.forEach(([tenTab, truong]) => {
    const tieuDe = sheetHelper.layDuLieuTrongHang(tenTab, 1);
    const hangDau = Math.max(2, sheetHelper.laySoHangTrongSheet(tenTab) - soPhien + 1);
    sheetHelper.layDuLieuTheoKhoi(tenTab, hangDau, soPhien).forEach((hang) => {
      const ngay = kiemTraNgay(hang[0], tenTab);
      for (let i = 1; i < hang.length; i++) {
        const giaTri = soHoacNull(hang[i]);
        if (giaTri === null || !tieuDe[i]) continue;
        const khoa = `${tieuDe[i]}|${ngay}`;
        theoKhoa[khoa] = theoKhoa[khoa] ?? { ma: tieuDe[i], ngay, gia: null, khoi_luong: null, kn_mua: null, kn_ban: null };
        theoKhoa[khoa][truong] = giaTri;
      }
    });
  });
  return Object.keys(theoKhoa).map((khoa) => theoKhoa[khoa]);
}

function soHoacNull(giaTri: unknown): number | null {
  return typeof giaTri === 'number' && isFinite(giaTri) ? giaTri : null;
}

function kiemTraNgay(giaTri: unknown, tenTab: string): string {
  const ngay = String(giaTri);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(ngay)) throw new Error(`Tab ${tenTab}: ngày không đúng dạng yyyy-MM-dd: ${ngay}`);
  return ngay;
}

/**
 * Ghi ngày + số liệu của mọi mã thành một hàng trong một lần gọi. Ghi từng ô mất ~400 lần gọi mỗi tab,
 * dễ quá giới hạn 6 phút và để lại hàng dở dang mà lần chạy sau tưởng là đã xong.
 */
function ghiHangTheoMa(sheetName: string, hang: number, ngay: string, duLieu: IResponseVndirect[], layGiaTri: (item: IResponseVndirect) => number | undefined): void {
  const sheetHelper = new SheetHelper();
  const giaTriTheoMa: Record<string, number | undefined> = {};
  duLieu.forEach((item) => {
    if (item.code) giaTriTheoMa[item.code] = layGiaTri(item);
  });
  const dong = sheetHelper.layDuLieuTrongHang(sheetName, 1).map((ma, i) => (i === 0 ? `'${ngay}` : giaTriTheoMa[ma] ?? ''));
  sheetHelper.ghiDuLieuVaoDay([dong], sheetName, hang, 1);
}

async function layGiaThamChieu(): Promise<void> {
  const sheetHelper = new SheetHelper();
  const danhSachMa: string[] = sheetHelper.layDuLieuTrongCot(SheetHelper.sheetName.sheetDuLieu, 'A').slice(1);
  const danhSachMaSheetGia = sheetHelper.layDuLieuTrongHang(SheetHelper.sheetName.sheetGia, 1);
  const mangCotNgay = sheetHelper.layDuLieuTrongCot(SheetHelper.sheetName.sheetGia, 'A').slice(1);
  const date: string = sheetHelper.layDuLieuTrongO(SheetHelper.sheetName.sheetCauHinh, 'B1');
  // bo cot dau la ngay & so thu tu bat dau tu 0 => +2
  const viTriNgayCanTimTrongCotNgay = mangCotNgay.indexOf(date) + 2;
  const mangGiaSheetGia = sheetHelper.layDuLieuTrongHang(SheetHelper.sheetName.sheetGia, viTriNgayCanTimTrongCotNgay);
  let index = 2;
  const datas = danhSachMaSheetGia.map((code, i) => ({
    Symbol: code,
    ClosePrice: mangGiaSheetGia[i],
  }));
  for (const e of datas) {
    const vitri = sheetHelper.layViTriCotThamChieu(e.Symbol, danhSachMa, 2);
    if (e.Symbol.length === 3 && vitri !== -1) {
      sheetHelper.ghiDuLieuVaoDayTheoVung([[e.ClosePrice]], SheetHelper.sheetName.sheetDuLieu, `C${vitri}:C${vitri}`);
      index++;
    }
  }
}

function layThongTinPB(danhSachMa: string[]): void {
  const sheetHelper = new SheetHelper();
  const httpHelper = new HttpHelper();
  const queryApi = 'https://api-finfo.vndirect.com.vn/v4/ratios/latest';
  const duLieuCotThamChieu = sheetHelper.layDuLieuTrongCot(SheetHelper.sheetName.sheetDuLieu, 'A').slice(1);

  for (let i = 0; i < danhSachMa.length; i += SheetHelper.kichThuocMangPhu) {
    const url = `${queryApi}?order=reportDate&where=itemCode:51012&filter=code:${danhSachMa.slice(i, i + SheetHelper.kichThuocMangPhu).join(',')}`;
    const object = httpHelper.sendGetRequest(url);

    object.data.forEach((element: IResponseVndirect) => {
      const value: number = element.value ?? 0;
      const tenMa: string = element.code ?? '_';
      const vitri = sheetHelper.layViTriCotThamChieu(tenMa, duLieuCotThamChieu, 2);
      sheetHelper.ghiDuLieuVaoDayTheoVung([[value]], SheetHelper.sheetName.sheetDuLieu, `E${vitri}:E${vitri}`);
    });
  }
}

function layThongTinPE(danhSachMa: string[]): void {
  const sheetHelper = new SheetHelper();
  const httpHelper = new HttpHelper();
  const queryApi = 'https://api-finfo.vndirect.com.vn/v4/ratios/latest';
  const duLieuCotThamChieu = sheetHelper.layDuLieuTrongCot(SheetHelper.sheetName.sheetDuLieu, 'A').slice(1);

  for (let i = 0; i < danhSachMa.length; i += SheetHelper.kichThuocMangPhu) {
    const url = `${queryApi}?order=reportDate&where=itemCode:51006&filter=code:${danhSachMa.slice(i, i + SheetHelper.kichThuocMangPhu).join(',')}`;
    const object = httpHelper.sendGetRequest(url);
    object.data.forEach((element: IResponseVndirect) => {
      const value: number = element.value ?? 0;
      const tenMa: string = element.code ?? '_';
      const vitri = sheetHelper.layViTriCotThamChieu(tenMa, duLieuCotThamChieu, 2);
      sheetHelper.ghiDuLieuVaoDayTheoVung([[value]], SheetHelper.sheetName.sheetDuLieu, `F${vitri}:F${vitri}`);
    });
  }
}

function layThongTinRoomNuocNgoai(danhSachMa: string[]): void {
  const sheetHelper = new SheetHelper();
  const httpHelper = new HttpHelper();
  const queryApi = 'https://api-finfo.vndirect.com.vn/v4';
  const duLieuCotThamChieu = sheetHelper.layDuLieuTrongCot(SheetHelper.sheetName.sheetDuLieu, 'A').slice(1);

  for (let i = 0; i < danhSachMa.length; i += SheetHelper.kichThuocMangPhu) {
    const url = `${queryApi}/ownership_foreigns/latest?order=reportedDate&filter=code:${danhSachMa.slice(i, i + SheetHelper.kichThuocMangPhu).join(',')}`;
    const object = httpHelper.sendGetRequest(url);
    object.data.forEach((element: IResponseVndirect) => {
      const totalRoom: number = element.totalRoom ?? 0;
      const currentRoom: number = element.currentRoom ?? 0;
      const tenMa: string = element.code ?? '_';
      const vitri = sheetHelper.layViTriCotThamChieu(tenMa, duLieuCotThamChieu, 2);
      sheetHelper.ghiDuLieuVaoDayTheoVung([[totalRoom, currentRoom]], SheetHelper.sheetName.sheetDuLieu, `G${vitri}:H${vitri}`);
    });
  }
}

function layThongTinKhoiLuongTrungBinh10Ngay(danhSachMa: string[]): void {
  const sheetHelper = new SheetHelper();
  const httpHelper = new HttpHelper();
  const queryApi = 'https://api-finfo.vndirect.com.vn/v4/ratios/latest';
  const duLieuCotThamChieu = sheetHelper.layDuLieuTrongCot(SheetHelper.sheetName.sheetDuLieu, 'A').slice(1);

  for (let i = 0; i < danhSachMa.length; i += SheetHelper.kichThuocMangPhu) {
    const url = `${queryApi}?order=reportDate&where=itemCode:51016&filter=code:${danhSachMa.slice(i, i + SheetHelper.kichThuocMangPhu).join(',')}`;
    const object = httpHelper.sendGetRequest(url);
    object.data.forEach((element: IResponseVndirect) => {
      const value: number = element.value ?? 0;
      const tenMa: string = element.code ?? '_';
      const vitri = sheetHelper.layViTriCotThamChieu(tenMa, duLieuCotThamChieu, 2);
      sheetHelper.ghiDuLieuVaoDayTheoVung([[value]], SheetHelper.sheetName.sheetDuLieu, `I${vitri}:I${vitri}`);
    });
  }
}

export function duLieuTam(): void {
  const sheetHelper = new SheetHelper();
  sheetHelper.layDuLieuTrongCot('TRUY VAN', 'A').slice(1).forEach((date: string) => {
    layKhoiNgoaiBanHangNgay('Tam', date);
    layKhoiNgoaiMuaHangNgay('Tam', date);
    layKhoiLuongHangNgay('Tam', date);
    layGiaHangNgay('Tam', date);
  });
}

export function layKhoiNgoaiBanHangNgay(sheetName = SheetHelper.sheetName.sheetKhoiNgoaiBan, date = new SheetHelper().layDuLieuTrongO(SheetHelper.sheetName.sheetHose, 'A1')) {
  const sheetHelper = new SheetHelper();
  const httpHelper = new HttpHelper();
  const headers: string[] = sheetHelper.layDuLieuTrongHang(SheetHelper.sheetName.sheetKhoiNgoaiBan, 1).slice(1);
  const hangCuoi = sheetHelper.laySoHangTrongSheet(sheetName);
  const duLieuNgayMoiNhat = sheetHelper.layDuLieuTrongO(sheetName, 'A' + hangCuoi);
  if (duLieuNgayMoiNhat !== date) {
    const url = `https://api-finfo.vndirect.com.vn/v4/foreigns?size=10000&sort=tradingDate&q=code:${headers.join(',')}~tradingDate:gte:${date}~tradingDate:lte:${date}`;
    const object = httpHelper.sendGetRequest(url);
    if (object?.data.length > 0) {
      ghiHangTheoMa(sheetName, hangCuoi + 1, date, object.data, (item) => item.sellVol);
    }
    console.log('Lấy khối ngoại bán hàng ngày thành công');
  } else {
    console.log('done');
  }
}

function layKhoiNgoaiMuaHangNgay(sheetName = SheetHelper.sheetName.sheetKhoiNgoaiMua, date = new SheetHelper().layDuLieuTrongO(SheetHelper.sheetName.sheetHose, 'A1')) {
  const sheetHelper = new SheetHelper();
  const httpHelper = new HttpHelper();
  const headers: string[] = sheetHelper.layDuLieuTrongHang(SheetHelper.sheetName.sheetKhoiNgoaiMua, 1).slice(1);
  const hangCuoi = sheetHelper.laySoHangTrongSheet(sheetName);
  const duLieuNgayMoiNhat = sheetHelper.layDuLieuTrongO(sheetName, 'A' + hangCuoi);
  if (duLieuNgayMoiNhat !== date) {
    const url = `https://api-finfo.vndirect.com.vn/v4/foreigns?size=10000&sort=tradingDate&q=code:${headers.join(',')}~tradingDate:gte:${date}~tradingDate:lte:${date}`;
    const object = httpHelper.sendGetRequest(url);
    if (object?.data.length > 0) {
      ghiHangTheoMa(sheetName, hangCuoi + 1, date, object.data, (item) => item.buyVol);
    }
    console.log('Lấy khối ngoại mua hàng ngày thành công');
  } else {
    console.log('done');
  }
}

function layKhoiLuongHangNgay(sheetName = SheetHelper.sheetName.sheetKhoiLuong, date = new SheetHelper().layDuLieuTrongO(SheetHelper.sheetName.sheetHose, 'A1')) {
  const sheetHelper = new SheetHelper();
  const httpHelper = new HttpHelper();
  const headers: string[] = sheetHelper.layDuLieuTrongHang(SheetHelper.sheetName.sheetKhoiLuong, 1).slice(1);
  const hangCuoi = sheetHelper.laySoHangTrongSheet(sheetName);
  const duLieuNgayMoiNhat = sheetHelper.layDuLieuTrongO(sheetName, 'A' + hangCuoi);
  if (duLieuNgayMoiNhat !== date) {
    const url = `https://api-finfo.vndirect.com.vn/v4/stock_prices?size=1000&sort=date&q=code:${headers.join(',')}~date:gte:${date}~date:lte:${date}`;
    const object = httpHelper.sendGetRequest(url);
    if (object?.data.length > 0) {
      ghiHangTheoMa(sheetName, hangCuoi + 1, date, object.data, (item) => item.nmVolume);
    }
    console.log('Lấy khối lượng hàng ngày thành công');
  } else {
    console.log('done');
  }
}
function layGiaHangNgay(sheetName = SheetHelper.sheetName.sheetGia, ngayMoiNhatSheetHose = new SheetHelper().layDuLieuTrongO(SheetHelper.sheetName.sheetHose, 'A1')) {
  const sheetHelper = new SheetHelper();
  const httpHelper = new HttpHelper();
  const headers: string[] = sheetHelper.layDuLieuTrongHang(SheetHelper.sheetName.sheetKhoiLuong, 1).slice(1);
  const hangCuoi = sheetHelper.laySoHangTrongSheet(sheetName);
  const duLieuNgayMoiNhat = sheetHelper.layDuLieuTrongO(sheetName, 'A' + hangCuoi);
  if (duLieuNgayMoiNhat !== ngayMoiNhatSheetHose) {
    const url = `https://api-finfo.vndirect.com.vn/v4/stock_prices?size=1000&sort=date&q=code:${headers.join(',')}~date:gte:${ngayMoiNhatSheetHose}~date:lte:${ngayMoiNhatSheetHose}`;
    const object = httpHelper.sendGetRequest(url);
    if (object?.data.length > 0) {
      ghiHangTheoMa(sheetName, hangCuoi + 1, ngayMoiNhatSheetHose, object.data, (item) => (item.close === undefined ? undefined : item.close * 1000));
    }
    console.log('Lấy giá hàng ngày thành công');
  } else {
    console.log('done');
  }
}

/**
 * @customfunction
 */
function LAY_THONG_TIN_DANH_MUC_DC(url: string) {
  const httpHelper = new HttpHelper();
  const sheetHelper = new SheetHelper();
  const defaultFormat = sheetHelper.layDuLieuTrongO(SheetHelper.sheetName.sheetCauHinh, 'B6');
  const result: string[][] = [];
  const response = httpHelper.sendRequest(url);
  const data = response.returnValue.top10Holding;
  const capNhatLuc = DateHelper.doiDinhDangNgayISO(response.returnValue.tradingDate, defaultFormat);
  data.forEach((element: IResponseDC) => {
    const tenMa = element.assetId ?? '_';
    const nhomNganh = element.translation?.vi?.sectorLevel ?? '_';
    const tyLe = element.weight ?? 0;
    const sanGD = element.exchange ?? '_';
    result.push([tenMa, nhomNganh, sanGD, String(tyLe), capNhatLuc]);
  });
  return result;
}

/**
 * @customfunction
 */
function LAY_THONG_TIN_TAI_SAN_DC(url: string) {
  const httpHelper = new HttpHelper();
  const sheetHelper = new SheetHelper();
  const defaultFormat = sheetHelper.layDuLieuTrongO(SheetHelper.sheetName.sheetCauHinh, 'B6');
  const result: string[][] = [];
  const response = httpHelper.sendRequest(url);
  const data = response.returnValue.allocationBySectors;
  const capNhatLuc = DateHelper.doiDinhDangNgayISO(response.returnValue.tradingDate, defaultFormat);
  data.forEach((element: IResponseDC) => {
    const tenTaiSan = element.translation?.vi?.industryLevel2 ?? '_';
    const tyLe = element.fundWeight?.VF1 ?? element.fundWeight?.VF4 ?? '_';
    result.push([tenTaiSan, String(tyLe), capNhatLuc]);
  });
  return result;
}

function layBaoCaoDC() {
  const httpHelper = new HttpHelper();
  const sheetHelper = new SheetHelper();
  const result: string[][] = [];
  const url = `https://www.dragoncapital.com.vn/individual/vi/webruntime/api/apex/execute?language=vi&asGuest=true&htmlEncode=false`;
  const option = JSON.stringify({
    "namespace": "",
    "classname": "@udd/01pJ2000000CgR7",
    "method": "getDocumentContentsV2",
    "isContinuation": false,
    "params": {
      "siteId": "0DMJ2000000oLukOAE",
      "fundCodeOrReportCode": "VF1",
      "documentType": null,
      "targetYear": DateHelper.layNamHienTaiAsString(),
      "language": "vi"
    },
    "cacheable": false
  });

  const configs = {
    "method": "post",
    "contentType": "application/json",
    "payload": option,
    "headers": {
      'Content-Type': 'application/json',
      'Cookie': 'CookieConsentPolicy=0:1; LSKey-c$CookieConsentPolicy=0:1'
    },
    "maxBodyLength": "Infinity",
  };

  const response = httpHelper.sendPostRequest(url, configs);
  const data = response.returnValue;
  const danhSachBaoCao: IResponseDC[] = data[5].files;
  danhSachBaoCao.forEach((baoCao) => {
    const tenBaoCao = baoCao.activeFileName__c ?? '_';
    const dlc = baoCao.downloadUrl__c ?? '_';
    const capNhatLuc = baoCao.displayDate__c ?? '_';
    result.push([tenBaoCao, dlc, capNhatLuc]);
  });
  sheetHelper.ghiDuLieuVaoDay(result, SheetHelper.sheetName.sheetDC, 2, 17);
}

function layThongTinPhaiSinh() {
  const result: string[][] = [];
  const httpHelper = new HttpHelper();
  const sheetHelper = new SheetHelper();
  const defaultFormat = sheetHelper.layDuLieuTrongO(SheetHelper.sheetName.sheetCauHinh, 'B6');
  const url = `https://api-finfo.vndirect.com.vn/v4/derivatives?q=underlyingType:INDEX~status:LISTED&size=10000`;
  const response = httpHelper.sendGetRequest(url);
  const datas: IResponseVndirect[] = response.data.filter((d: IResponseVndirect) => new Date(d.expiryDate ?? '').getTime() > Date.now())
    .sort((a: IResponseVndirect, b: IResponseVndirect) =>
      new Date(a.expiryDate ?? '').getTime() - new Date(b.expiryDate ?? '').getTime()
    );
  datas.forEach((data) => {
    result.push([DateHelper.doiDinhDangNgay(data.expiryDate ?? '_', defaultFormat, 'EEEE yyyy/MM/dd', { locale: 'vi-VN' })]);
  });
  sheetHelper.ghiDuLieuVaoDay(result, SheetHelper.sheetName.sheetDuLieu, 2, 74);
}

/**
 * Xác định Google Sheet mà project GAS này đang bound vào — chính là sheet mà mọi
 * `SpreadsheetApp.getActive()` trong code đọc/ghi. Chạy trực tiếp trong GAS editor
 * rồi xem Execution log. Trả về `null` nếu script là standalone (không bound).
 */
function xacDinhSheetDangLienKet(): string | null {
  const scriptId = ScriptApp.getScriptId();
  const sheetApp = SpreadsheetApp.getActiveSpreadsheet();
  if (!sheetApp) {
    console.log(`scriptId: ${scriptId} | script standalone, không bound vào sheet nào`);
    return null;
  }
  const danhSachTab = sheetApp
    .getSheets()
    .map((sheet) => sheet.getName())
    .join(', ');
  console.log(
    [`scriptId : ${scriptId}`, `tên sheet: ${sheetApp.getName()}`, `sheet id : ${sheetApp.getId()}`, `url      : ${sheetApp.getUrl()}`, `các tab  : ${danhSachTab}`].join('\n')
  );
  return sheetApp.getId();
}

/**
 * Lưu FRED API key vào Script Properties `FRED_API_KEY` của project này (FredHelper đọc từ đó).
 * Truyền key làm tham số — không ghi key vào code: `clasp run caiDatFredApiKey --params '["<key>"]'`.
 * Trả về FRED_API_KEY đã lưu được hay chưa và biên độ lãi suất mục tiêu đọc thử bằng key đó.
 */
function caiDatFredApiKey(apiKey: string): string {
  FredHelper.luuApiKey(apiKey);
  const laiSuat = new FredHelper().layLaiSuatMucTieuFed();
  return `Đã lưu ${FredHelper.tenThuocTinhApiKey}. Lãi suất mục tiêu Fed: ${laiSuat ? `${laiSuat.canDuoi}%–${laiSuat.canTren}% (${laiSuat.ngay})` : 'không đọc được'}`;
}
