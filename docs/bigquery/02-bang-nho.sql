SET @@location = 'asia-southeast1';

CREATE OR REPLACE EXTERNAL TABLE chung_khoan.x_dl (ma STRING, ten STRING, dsc STRING, nganh STRING, pb FLOAT64, pe FLOAT64, room_toi_da FLOAT64, room_con_lai FLOAT64, kl FLOAT64, ma_ten STRING, ten_ten STRING)
OPTIONS (format = 'GOOGLE_SHEETS', uris = ['https://docs.google.com/spreadsheets/d/1yttudZqXZD9URweOzEtkRDda-iUiQEh4a2uNmPlKRfw'], sheet_range = 'dữ liệu!A2:K399');
CREATE OR REPLACE TABLE chung_khoan.ma_chung_khoan AS
SELECT ma, ten AS ten_cong_ty, nganh, pb, pe, room_toi_da, room_con_lai, kl AS khoi_luong_tb10, TRUE AS dang_theo_doi
FROM chung_khoan.x_dl WHERE ma != ''
UNION ALL
SELECT ma_ten, ten_ten, NULL, NULL, NULL, NULL, NULL, NULL, FALSE
FROM chung_khoan.x_dl WHERE ma_ten != '' AND ma_ten NOT IN (SELECT ma FROM chung_khoan.x_dl WHERE ma != '');

CREATE OR REPLACE EXTERNAL TABLE chung_khoan.x_ps (ngay STRING)
OPTIONS (format = 'GOOGLE_SHEETS', uris = ['https://docs.google.com/spreadsheets/d/1yttudZqXZD9URweOzEtkRDda-iUiQEh4a2uNmPlKRfw'], sheet_range = 'dữ liệu!BV2:BV399');
CREATE OR REPLACE TABLE chung_khoan.phai_sinh_dao_han AS
SELECT DISTINCT PARSE_DATE('%Y/%m/%d', RIGHT(ngay, 10)) AS ngay FROM chung_khoan.x_ps WHERE LENGTH(ngay) >= 10;

CREATE OR REPLACE EXTERNAL TABLE chung_khoan.x_dc (c0 STRING, c1 STRING, c2 STRING, c3 STRING, c4 STRING, c5 STRING, c6 STRING, c7 STRING, c8 STRING, c9 STRING, c10 STRING, c11 STRING, c12 STRING, c13 STRING, c14 STRING, c15 STRING, c16 STRING, c17 STRING, c18 STRING)
OPTIONS (format = 'GOOGLE_SHEETS', uris = ['https://docs.google.com/spreadsheets/d/1yttudZqXZD9URweOzEtkRDda-iUiQEh4a2uNmPlKRfw'], sheet_range = 'DC!A2:S328');
CREATE OR REPLACE TABLE chung_khoan.quy_danh_muc AS
SELECT 'DCDS' AS quy, c0 AS ma, NULLIF(c1, '_') AS nhom_nganh, NULLIF(c2, '_') AS san, SAFE_CAST(c3 AS FLOAT64) AS ti_trong, SAFE_CAST(c4 AS DATE) AS ngay
FROM chung_khoan.x_dc WHERE c0 NOT IN ('', 'Total')
UNION ALL
SELECT 'DCDE', c8, NULLIF(c9, '_'), NULLIF(c10, '_'), SAFE_CAST(c11 AS FLOAT64), SAFE_CAST(c12 AS DATE)
FROM chung_khoan.x_dc WHERE c8 NOT IN ('', 'Total');
CREATE OR REPLACE TABLE chung_khoan.quy_tai_san AS
SELECT 'DCDS' AS quy, c5 AS ten, SAFE_CAST(c6 AS FLOAT64) AS ti_trong, SAFE_CAST(c7 AS DATE) AS ngay
FROM chung_khoan.x_dc WHERE c5 NOT IN ('', 'Total')
UNION ALL
SELECT 'DCDE', c13, SAFE_CAST(c14 AS FLOAT64), SAFE_CAST(c15 AS DATE)
FROM chung_khoan.x_dc WHERE c13 NOT IN ('', 'Total');
CREATE OR REPLACE TABLE chung_khoan.quy_bao_cao AS
SELECT c16 AS ten, c17 AS link, SAFE_CAST(c18 AS DATE) AS ngay FROM chung_khoan.x_dc WHERE c16 != '';

CREATE OR REPLACE EXTERNAL TABLE chung_khoan.x_eps (ngay STRING, a FLOAT64, b FLOAT64, c FLOAT64, VND FLOAT64, SSI FLOAT64, HCM FLOAT64)
OPTIONS (format = 'GOOGLE_SHEETS', uris = ['https://docs.google.com/spreadsheets/d/1yttudZqXZD9URweOzEtkRDda-iUiQEh4a2uNmPlKRfw'], sheet_range = 'TRUY VAN!AE2:AK620');
CREATE OR REPLACE TABLE chung_khoan.eps AS
SELECT DISTINCT ma, CAST(ngay AS DATE) AS ngay, eps
FROM (SELECT ngay, VND, SSI, HCM FROM chung_khoan.x_eps) UNPIVOT (eps FOR ma IN (VND, SSI, HCM));

CREATE OR REPLACE EXTERNAL TABLE chung_khoan.x_hose (ngay STRING, diem FLOAT64, ti_le_thay_doi FLOAT64, thanh_khoan FLOAT64, e STRING)
OPTIONS (format = 'GOOGLE_SHEETS', uris = ['https://docs.google.com/spreadsheets/d/1yttudZqXZD9URweOzEtkRDda-iUiQEh4a2uNmPlKRfw'], sheet_range = 'hose!A1:E6432');
CREATE OR REPLACE TABLE chung_khoan.vnindex AS
SELECT CAST(ngay AS DATE) AS ngay, diem, ti_le_thay_doi, thanh_khoan,
  COALESCE(SAFE_CAST(SAFE_CAST(e AS FLOAT64) AS INT64), SAFE_CAST(REGEXP_REPLACE(e, r'[.,]', '') AS INT64)) AS cot_e
FROM chung_khoan.x_hose;

DROP EXTERNAL TABLE chung_khoan.x_dl;
DROP EXTERNAL TABLE chung_khoan.x_ps;
DROP EXTERNAL TABLE chung_khoan.x_dc;
DROP EXTERNAL TABLE chung_khoan.x_eps;
DROP EXTERNAL TABLE chung_khoan.x_hose;

WITH mong_doi AS (
  SELECT * FROM UNNEST(ARRAY<STRUCT<bang STRING, so_dong INT64, tong FLOAT64>>[
    ('ma_chung_khoan', 399, NULL),
    ('quy_danh_muc', 20, 93.8),
    ('quy_tai_san', 37, 200.0),
    ('quy_bao_cao', 327, NULL),
    ('phai_sinh_dao_han', 4, NULL),
    ('eps', 1854, 3792770.0),
    ('vnindex (cot_e)', 54, 142090949275609.0),
    ('bảng có hạn tự xoá', 0, NULL)])
), thuc_te AS (
  SELECT 'ma_chung_khoan' AS bang, COUNT(*) AS so_dong, CAST(NULL AS FLOAT64) AS tong FROM chung_khoan.ma_chung_khoan
  UNION ALL SELECT 'quy_danh_muc', COUNT(*), SUM(ti_trong) FROM chung_khoan.quy_danh_muc
  UNION ALL SELECT 'quy_tai_san', COUNT(*), SUM(ti_trong) FROM chung_khoan.quy_tai_san
  UNION ALL SELECT 'quy_bao_cao', COUNT(*), NULL FROM chung_khoan.quy_bao_cao
  UNION ALL SELECT 'phai_sinh_dao_han', COUNT(*), NULL FROM chung_khoan.phai_sinh_dao_han
  UNION ALL SELECT 'eps', COUNT(*), SUM(eps) FROM chung_khoan.eps
  UNION ALL SELECT 'vnindex (cot_e)', COUNT(cot_e), SUM(cot_e) FROM chung_khoan.vnindex
  UNION ALL SELECT 'bảng có hạn tự xoá', COUNT(*), NULL FROM chung_khoan.INFORMATION_SCHEMA.TABLE_OPTIONS WHERE option_name = 'expiration_timestamp'
)
SELECT m.bang, t.so_dong, m.so_dong AS so_dong_trong_sheet,
  IF(t.so_dong = m.so_dong AND (m.tong IS NULL OR ABS(t.tong - m.tong) <= 0.1 + 1e-9 * m.tong), 'KHỚP', 'LỆCH') AS ket_qua
FROM mong_doi AS m LEFT JOIN thuc_te AS t USING (bang) ORDER BY m.bang;
