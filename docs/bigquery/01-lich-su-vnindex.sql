SET @@location = 'asia-southeast1';
CREATE SCHEMA IF NOT EXISTS chung_khoan;

BEGIN
  DECLARE v_url STRING DEFAULT 'https://docs.google.com/spreadsheets/d/1yttudZqXZD9URweOzEtkRDda-iUiQEh4a2uNmPlKRfw';
  DECLARE v_sql, v_cot STRING;
  DECLARE v_ma ARRAY<STRING>;

  CREATE OR REPLACE TABLE chung_khoan.x_dai (truong STRING, ma STRING, ngay DATE, v FLOAT64);

  FOR t IN (
    SELECT * FROM UNNEST([
      STRUCT('Giá' AS tab, 'gia' AS truong, 3401 AS hang),
      STRUCT('Khối Lượng', 'khoi_luong', 2063),
      STRUCT('KN Mua', 'kn_mua', 2048),
      STRUCT('KN Bán', 'kn_ban', 2042)])
  ) DO
    SET v_cot = (SELECT STRING_AGG(FORMAT('c%d STRING', i), ', ' ORDER BY i) FROM UNNEST(GENERATE_ARRAY(1, 407)) AS i);
    SET v_sql = FORMAT("CREATE OR REPLACE EXTERNAL TABLE chung_khoan.x_ma (%s) OPTIONS (format = 'GOOGLE_SHEETS', uris = ['%s'], sheet_range = '%s!B1:OR1')", v_cot, v_url, t.tab);
    EXECUTE IMMEDIATE v_sql;
    SET v_cot = (SELECT STRING_AGG(FORMAT('c%d', i), ', ' ORDER BY i) FROM UNNEST(GENERATE_ARRAY(1, 407)) AS i);
    SET v_sql = FORMAT("SELECT ARRAY_AGG(ma ORDER BY CAST(SUBSTR(c, 2) AS INT64)) FROM chung_khoan.x_ma UNPIVOT (ma FOR c IN (%s))", v_cot);
    EXECUTE IMMEDIATE v_sql INTO v_ma;

    SET v_cot = (SELECT STRING_AGG(FORMAT('`%s` FLOAT64', m), ', ' ORDER BY i) FROM UNNEST(v_ma) AS m WITH OFFSET AS i);
    SET v_sql = FORMAT("CREATE OR REPLACE EXTERNAL TABLE chung_khoan.x_tab (ngay STRING, %s) OPTIONS (format = 'GOOGLE_SHEETS', uris = ['%s'], sheet_range = '%s!A2:OR%d')", v_cot, v_url, t.tab, t.hang);
    EXECUTE IMMEDIATE v_sql;
    SET v_cot = (SELECT STRING_AGG(FORMAT('`%s`', m), ', ' ORDER BY i) FROM UNNEST(v_ma) AS m WITH OFFSET AS i);
    SET v_sql = FORMAT("INSERT INTO chung_khoan.x_dai (truong, ma, ngay, v) SELECT '%s', ma, CAST(ngay AS DATE), v FROM chung_khoan.x_tab UNPIVOT (v FOR ma IN (%s))", t.truong, v_cot);
    EXECUTE IMMEDIATE v_sql;
  END FOR;

  CREATE OR REPLACE TABLE chung_khoan.lich_su CLUSTER BY ma, ngay AS
  SELECT ma, ngay,
    MAX(IF(truong = 'gia', v, NULL)) AS gia,
    CAST(MAX(IF(truong = 'khoi_luong', v, NULL)) AS INT64) AS khoi_luong,
    CAST(MAX(IF(truong = 'kn_mua', v, NULL)) AS INT64) AS kn_mua,
    CAST(MAX(IF(truong = 'kn_ban', v, NULL)) AS INT64) AS kn_ban
  FROM chung_khoan.x_dai GROUP BY ma, ngay;

  SET v_sql = FORMAT("CREATE OR REPLACE EXTERNAL TABLE chung_khoan.x_hose (ngay STRING, diem FLOAT64, ti_le_thay_doi FLOAT64, thanh_khoan FLOAT64) OPTIONS (format = 'GOOGLE_SHEETS', uris = ['%s'], sheet_range = 'hose!A1:D6432')", v_url);
  EXECUTE IMMEDIATE v_sql;
  CREATE OR REPLACE TABLE chung_khoan.vnindex AS
  SELECT CAST(ngay AS DATE) AS ngay, diem, ti_le_thay_doi, thanh_khoan FROM chung_khoan.x_hose;

  DROP EXTERNAL TABLE IF EXISTS chung_khoan.x_ma;
  DROP EXTERNAL TABLE IF EXISTS chung_khoan.x_tab;
  DROP EXTERNAL TABLE IF EXISTS chung_khoan.x_hose;
  DROP TABLE IF EXISTS chung_khoan.x_dai;
END;

WITH mong_doi AS (
  SELECT * FROM UNNEST(ARRAY<STRUCT<cot STRING, so_o INT64, tong FLOAT64, tong_kiem FLOAT64>>[
    ('gia', 1139656, 30664336989.1, 1533348206223.8),
    ('khoi_luong', 816509, 1110590424080.0, 55525428801517.0),
    ('kn_mua', 810832, 85359035240.0, 4248765298713.0),
    ('kn_ban', 807085, 95221142265.0, 4746958222212.0),
    ('vnindex', 6432, 4713368.4, 36122536180910568.0)])
), lich AS (
  SELECT *, MOD(UNIX_DATE(ngay) * 31 + ASCII(SUBSTR(ma, 1, 1)) * 7 + ASCII(SUBSTR(ma, 2, 1)) * 13 + ASCII(SUBSTR(ma, 3, 1)) * 17, 101) AS w
  FROM chung_khoan.lich_su
), thuc_te AS (
  SELECT cot, COUNT(v) AS so_o, SUM(v) AS tong, SUM(v * w) AS tong_kiem
  FROM (SELECT w, gia, CAST(khoi_luong AS FLOAT64) AS khoi_luong, CAST(kn_mua AS FLOAT64) AS kn_mua, CAST(kn_ban AS FLOAT64) AS kn_ban FROM lich)
  UNPIVOT (v FOR cot IN (gia, khoi_luong, kn_mua, kn_ban)) GROUP BY cot
  UNION ALL
  SELECT 'vnindex', COUNT(*), SUM(diem), SUM(thanh_khoan) FROM chung_khoan.vnindex
)
SELECT m.cot, t.so_o, m.so_o AS so_o_trong_sheet,
  IF(t.so_o = m.so_o AND ABS(t.tong - m.tong) <= 1e-9 * m.tong AND ABS(t.tong_kiem - m.tong_kiem) <= 1e-9 * m.tong_kiem, 'KHỚP', 'LỆCH') AS ket_qua
FROM mong_doi AS m LEFT JOIN thuc_te AS t USING (cot) ORDER BY m.cot;
