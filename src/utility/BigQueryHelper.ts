export interface CotBigQuery {
  name: string;
  type: 'STRING' | 'DATE' | 'FLOAT64' | 'INT64';
}

interface JobBigQuery {
  jobReference: { jobId: string };
  status: { state: string; errorResult?: { message: string } };
}

interface DanhSachJob {
  nextPageToken?: string;
  jobs?: { statistics: { creationTime: string; query?: { totalBytesBilled?: string } } }[];
}

/**
 * Ghi BigQuery từ GAS qua REST, bằng token của chính script.
 * Cần scope `https://www.googleapis.com/auth/bigquery` trong appsscript.json.
 * Nạp bằng load job (miễn phí), không dùng streaming insert (có phí). Mọi lỗi đều throw.
 */
export class BigQueryHelper {
  public static readonly project = 'graphite-girder-374314';
  public static readonly dataset = 'chung_khoan';
  public static readonly vung = 'asia-southeast1';
  private static readonly api = 'https://bigquery.googleapis.com';
  private static readonly choToiDaMs = 90000;

  /** Thay toàn bộ nội dung một bảng bằng `dong`. Chỉ dùng cho bảng tạm. */
  thayNoiDungBang(tenBang: string, cot: CotBigQuery[], dong: object[]): void {
    const ranh = 'ranh_gioi_bigquery';
    const cauHinh = {
      jobReference: this.taoMaJob(),
      configuration: {
        load: {
          destinationTable: { projectId: BigQueryHelper.project, datasetId: BigQueryHelper.dataset, tableId: tenBang },
          sourceFormat: 'NEWLINE_DELIMITED_JSON',
          writeDisposition: 'WRITE_TRUNCATE',
          schema: { fields: cot }
        }
      }
    };
    const payload = [
      `--${ranh}`,
      'Content-Type: application/json; charset=UTF-8',
      '',
      JSON.stringify(cauHinh),
      `--${ranh}`,
      'Content-Type: application/octet-stream',
      '',
      dong.map((d) => JSON.stringify(d)).join('\n'),
      `--${ranh}--`
    ].join('\r\n');
    this.choXong(this.goi<JobBigQuery>('post', `/upload/bigquery/v2/projects/${BigQueryHelper.project}/jobs?uploadType=multipart`, payload, `multipart/related; boundary=${ranh}`));
  }

  /** Chạy một câu SQL và chờ xong. Chặn câu đọc quá 1 GB để không lỡ vượt hạn mức miễn phí. */
  chaySql(query: string): void {
    const cauHinh = {
      jobReference: this.taoMaJob(),
      configuration: { query: { query, useLegacySql: false, maximumBytesBilled: '1000000000' } }
    };
    this.choXong(this.goi<JobBigQuery>('post', `/bigquery/v2/projects/${BigQueryHelper.project}/jobs`, JSON.stringify(cauHinh), 'application/json'));
  }

  /**
   * Số byte bị tính vào hạn mức và số câu truy vấn theo ngày (giờ Việt Nam), lấy từ lịch sử job nên không tốn truy vấn.
   * BigQuery giữ lịch sử job khoảng 6 tháng.
   */
  layTruyVanTheoNgay(soNgay: number): Record<string, { byte: number; soCau: number }> {
    const ketQua: Record<string, { byte: number; soCau: number }> = {};
    const tuLuc = Date.now() - soNgay * 86400000;
    let trang = '';
    do {
      const r = this.goi<DanhSachJob>(
        'get',
        `/bigquery/v2/projects/${BigQueryHelper.project}/jobs?allUsers=true&projection=full&maxResults=500&minCreationTime=${tuLuc}` +
          `&fields=nextPageToken,jobs(statistics(creationTime,query(totalBytesBilled)))${trang && `&pageToken=${encodeURIComponent(trang)}`}`
      );
      (r.jobs ?? []).forEach(({ statistics }) => {
        if (!statistics.query) return; // job nạp dữ liệu: miễn phí
        const ngay = Utilities.formatDate(new Date(Number(statistics.creationTime)), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
        ketQua[ngay] = ketQua[ngay] ?? { byte: 0, soCau: 0 };
        ketQua[ngay].byte += Number(statistics.query.totalBytesBilled ?? 0);
        ketQua[ngay].soCau++;
      });
      trang = r.nextPageToken ?? '';
    } while (trang);
    return ketQua;
  }

  /** Tổng dung lượng mọi bảng trong project, tính bằng byte. */
  layDungLuongLuuTru(): number {
    const goc = `/bigquery/v2/projects/${BigQueryHelper.project}/datasets`;
    let tong = 0;
    (this.goi<{ datasets?: { datasetReference: { datasetId: string } }[] }>('get', `${goc}?maxResults=1000`).datasets ?? []).forEach((ds) => {
      const gocBang = `${goc}/${ds.datasetReference.datasetId}/tables`;
      (this.goi<{ tables?: { tableReference: { tableId: string } }[] }>('get', `${gocBang}?maxResults=1000`).tables ?? []).forEach((b) => {
        tong += Number(this.goi<{ numBytes?: string }>('get', `${gocBang}/${b.tableReference.tableId}?fields=numBytes`).numBytes ?? 0);
      });
    });
    return tong;
  }

  private taoMaJob() {
    return { projectId: BigQueryHelper.project, location: BigQueryHelper.vung, jobId: `gas_${Utilities.getUuid()}` };
  }

  private choXong(jobBanDau: JobBigQuery): void {
    let job = jobBanDau;
    const batDau = Date.now();
    while (job.status.state !== 'DONE') {
      if (Date.now() - batDau > BigQueryHelper.choToiDaMs) throw new Error(`BigQuery: job ${job.jobReference.jobId} chưa xong sau ${BigQueryHelper.choToiDaMs / 1000} giây`);
      Utilities.sleep(1000);
      job = this.goi<JobBigQuery>('get', `/bigquery/v2/projects/${BigQueryHelper.project}/jobs/${job.jobReference.jobId}?location=${BigQueryHelper.vung}`);
    }
    if (job.status.errorResult) throw new Error(`BigQuery: ${job.status.errorResult.message}`);
  }

  private goi<T>(method: 'get' | 'post', duongDan: string, payload?: string, contentType?: string): T {
    const response = UrlFetchApp.fetch(BigQueryHelper.api + duongDan, {
      method,
      headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
      muteHttpExceptions: true,
      ...(payload !== undefined && { payload, contentType })
    });
    const ma = response.getResponseCode();
    if (ma < 200 || ma >= 300) throw new Error(`BigQuery HTTP ${ma}: ${response.getContentText().slice(0, 300)}`);
    return JSON.parse(response.getContentText()) as T;
  }
}
