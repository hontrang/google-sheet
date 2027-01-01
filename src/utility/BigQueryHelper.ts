export interface CotBigQuery {
  name: string;
  type: 'STRING' | 'DATE' | 'FLOAT64' | 'INT64';
}

interface JobBigQuery {
  jobReference: { jobId: string };
  status: { state: string; errorResult?: { message: string } };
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
    this.choXong(this.goi('post', `/upload/bigquery/v2/projects/${BigQueryHelper.project}/jobs?uploadType=multipart`, payload, `multipart/related; boundary=${ranh}`));
  }

  /** Chạy một câu SQL và chờ xong. Chặn câu đọc quá 1 GB để không lỡ vượt hạn mức miễn phí. */
  chaySql(query: string): void {
    const cauHinh = {
      jobReference: this.taoMaJob(),
      configuration: { query: { query, useLegacySql: false, maximumBytesBilled: '1000000000' } }
    };
    this.choXong(this.goi('post', `/bigquery/v2/projects/${BigQueryHelper.project}/jobs`, JSON.stringify(cauHinh), 'application/json'));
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
      job = this.goi('get', `/bigquery/v2/projects/${BigQueryHelper.project}/jobs/${job.jobReference.jobId}?location=${BigQueryHelper.vung}`);
    }
    if (job.status.errorResult) throw new Error(`BigQuery: ${job.status.errorResult.message}`);
  }

  private goi(method: 'get' | 'post', duongDan: string, payload?: string, contentType?: string): JobBigQuery {
    const response = UrlFetchApp.fetch(BigQueryHelper.api + duongDan, {
      method,
      headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
      muteHttpExceptions: true,
      ...(payload !== undefined && { payload, contentType })
    });
    const ma = response.getResponseCode();
    if (ma < 200 || ma >= 300) throw new Error(`BigQuery HTTP ${ma}: ${response.getContentText().slice(0, 300)}`);
    return JSON.parse(response.getContentText()) as JobBigQuery;
  }
}
