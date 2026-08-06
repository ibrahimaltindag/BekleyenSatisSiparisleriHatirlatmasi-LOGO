using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data.SqlClient;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Mail;
using System.ServiceProcess;
using System.Text;
using System.Timers;
using BekleyenSatışSiparişleri;
using ClosedXML.Excel;

namespace BekleyenSiparisMailService
{
    public partial class Service1 : ServiceBase
    {
        private Timer _timer;
        private DateTime _lastRunDate = DateTime.MinValue;
        
        private readonly string _logPath = Path.Combine(
            AppDomain.CurrentDomain.BaseDirectory,
            "service-log.txt");

        public Service1()
        {
            InitializeComponent();
        }

        protected override void OnStart(string[] args)
        {
            WriteLog("INFO", "SERVICE", "Servis başladı.");

            int intervalMinutes = Convert.ToInt32(ConfigurationManager.AppSettings["TimerIntervalMinutes"] ?? "5");

            _timer = new Timer(intervalMinutes * 60 * 1000);
            _timer.Elapsed += TimerElapsed;
            _timer.AutoReset = true;
            _timer.Start();

            WriteLog("INFO", "SERVICE", "Timer başlatıldı. IntervalMinutes: " + intervalMinutes);

            // Test
            //RunProcessForTest();
        }

        protected override void OnStop()
        {
            if (_timer != null)
            {
                _timer.Stop();
                _timer.Dispose();
            }

            WriteLog("INFO", "SERVICE", "Servis durdu.");
        }

        private void TimerElapsed(object sender, ElapsedEventArgs e)
        {
            WriteLog("INFO", "TIMER", "Timer tetiklendi.");
            RunProcess();
        }

        private void RunProcess()
        {
            try
            {
                if (!ShouldRunNow())
                {
                    WriteLog("INFO", "SERVICE", "Çalışma zamanı uygun değil.");
                    return;
                }

                WriteLog("INFO", "SERVICE", "Çalışma zamanı uygun. Job'lar başlatılıyor.");

                List<MailJobConfig> jobs = GetJobs();

                foreach (MailJobConfig job in jobs)
                {
                    ProcessJob(job, false);
                }

                _lastRunDate = DateTime.Today;
                WriteLog("INFO", "SERVICE", "_lastRunDate güncellendi: " + _lastRunDate.ToString("yyyy-MM-dd"));
            }
            catch (Exception ex)
            {
                WriteLog("ERROR", "SERVICE", "RunProcess HATA: " + ex);
            }
        }

        // TEST
        private void RunProcessForTest()
        {
            try
            {
                WriteLog("INFO", "SERVICE", "TEST amaçlı manuel çalıştırma başladı.");

                List<MailJobConfig> jobs = GetJobs();

                foreach (MailJobConfig job in jobs)
                {
                    ProcessJob(job, true);
                }
            }
            catch (Exception ex)
            {
                WriteLog("ERROR", "SERVICE", "TEST HATA: " + ex);
            }
        }

        private void ProcessJob(MailJobConfig job, bool isTest)
        {
            string source = job.JobName;
            string step = "START";
            string excelPath = null;

            WriteLog("INFO", source, "Job başladı. TestModu: " + isTest);

            try
            {
                step = "DATA_FETCH";
                List<BekleyenSiparisDto> data = GetData(job.ConnectionStringName, job.ViewName, job.JobName);

                if (data == null || data.Count == 0)
                {
                    WriteLog("INFO", source, "Gönderilecek kayıt bulunamadı.");

                    WriteSqlLog(
                        job.JobName,
                        "NO_DATA",
                        true,
                        "Gönderilecek kayıt bulunamadı.");

                    return;
                }

                step = "MAIL_BODY";
                string body = BuildGroupedMailBody(job.JobName, data);
                WriteLog("INFO", source, "Mail body oluşturuldu. Satır sayısı: " + data.Count);

                step = "EXCEL_CREATE";
                excelPath = CreateExcelFile(data, job.JobName);
                WriteLog("INFO", source, "Excel oluşturuldu. Dosya: " + excelPath);

                step = "MAIL_SEND";
                SendMail(job, body, excelPath);

                string subject = (job.MailSubject ?? "").Replace("{Tarih}", DateTime.Now.ToString("dd.MM.yyyy"));
                string detail =
                    "Satır sayısı: " + data.Count +
                    " | Excel oluşturuldu" +
                    " | Mail gönderildi" +
                    " | Alıcı: " + job.MailTo +
                    " | Konu: " + subject;

                WriteLog("INFO", source, "E-posta başarıyla gönderildi.");
                WriteSqlLog(job.JobName, "COMPLETED", true, detail);
            }
            catch (Exception ex)
            {
                string errorDetail = "Hata Adımı: " + step + " | Mesaj: " + ex.Message;

                if (ex.InnerException != null)
                {
                    errorDetail += " | InnerException: " + ex.InnerException.Message;
                }

                WriteLog("ERROR", source, errorDetail);
                WriteSqlLog(job.JobName, "ERROR", false, errorDetail);

                if (!string.IsNullOrWhiteSpace(excelPath) && File.Exists(excelPath))
                {
                    try
                    {
                        File.Delete(excelPath);
                        WriteLog("INFO", source, "Hata sonrası geçici excel dosyası silindi.");
                    }                   
                    catch (Exception exDelete)
                    {
                        WriteLog("ERROR", source, "Excel silme hatası: " + exDelete.Message);
                    }
                }
            }
        }

        private void WriteSqlLog(string jobName, string status, bool success, string detail)
        {
            try
            {
                ConnectionStringSettings cs = ConfigurationManager.ConnectionStrings["LogDb"];

                if (cs == null || string.IsNullOrWhiteSpace(cs.ConnectionString))
                {
                    WriteLog("ERROR", "SQLLOG", "LogDb connection string bulunamadı.");
                    return;
                }

                string connectionString = cs.ConnectionString;

                using (SqlConnection conn = new SqlConnection(connectionString))
                using (SqlCommand cmd = new SqlCommand(@"
INSERT INTO dbo.ServiceLog
(
    LogDate,
    JobName,
    Status,
    Success,
    Detail,
    MachineName,
    ServiceName
)
VALUES
(
    GETDATE(),
    @JobName,
    @Status,
    @Success,
    @Detail,
    @MachineName,
    @ServiceName
);", conn))
                {
                    cmd.Parameters.AddWithValue("@JobName", jobName ?? "");
                    cmd.Parameters.AddWithValue("@Status", status ?? "");
                    cmd.Parameters.AddWithValue("@Success", success);
                    cmd.Parameters.AddWithValue("@Detail", string.IsNullOrWhiteSpace(detail) ? (object)DBNull.Value : detail);
                    cmd.Parameters.AddWithValue("@MachineName", Environment.MachineName);
                    cmd.Parameters.AddWithValue("@ServiceName", this.ServiceName);

                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
            }
            catch (Exception ex)
            {
                WriteLog("ERROR", "SQLLOG", "SQL log yazılamadı. Job: " + jobName + " | Status: " + status + " | Hata: " + ex);
            }
        }

        private bool ShouldRunNow()
        {
            DateTime now = DateTime.Now;

            if (_lastRunDate.Date == now.Date)
                return false;

            string runDay = ConfigurationManager.AppSettings["RunDay"] ?? "Monday";
            int runHour = Convert.ToInt32(ConfigurationManager.AppSettings["RunHour"] ?? "8");
            int runMinute = Convert.ToInt32(ConfigurationManager.AppSettings["RunMinute"] ?? "0");

            DayOfWeek targetDay = DayOfWeek.Monday;
            Enum.TryParse(runDay, true, out targetDay);

            if (now.DayOfWeek != targetDay)
                return false;

            if (now.Hour < runHour)
                return false;

            if (now.Hour == runHour && now.Minute < runMinute)
                return false;

            return true;
        }

        private List<MailJobConfig> GetJobs()
        {
            List<MailJobConfig> jobs = new List<MailJobConfig>();

            string jobNames = ConfigurationManager.AppSettings["JobNames"] ?? "";

            List<string> names = jobNames
                .Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(x => x.Trim())
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            WriteLog("INFO", "SERVICE", "Config JobNames: " + string.Join(", ", names));

            foreach (string name in names)
            {
                MailJobConfig job = new MailJobConfig
                {
                    JobName = name,
                    ConnectionStringName = ConfigurationManager.AppSettings[name + ".ConnectionStringName"],
                    ViewName = ConfigurationManager.AppSettings[name + ".ViewName"],
                    MailFrom = ConfigurationManager.AppSettings[name + ".MailFrom"],
                    MailTo = ConfigurationManager.AppSettings[name + ".MailTo"],
                    MailBcc = ConfigurationManager.AppSettings[name + ".MailBcc"],
                    MailSubject = ConfigurationManager.AppSettings[name + ".MailSubject"]
                };

                ValidateJob(job);
                jobs.Add(job);

                WriteLog("INFO", "SERVICE",
                    "Job yüklendi: " + job.JobName +
                    " | ConnectionStringName: " + job.ConnectionStringName +
                    " | ViewName: " + job.ViewName +
                    " | MailTo: " + job.MailTo +
                    " | MailBcc: " + job.MailBcc);
            }

            return jobs;
        }

        private void ValidateJob(MailJobConfig job)
        {
            if (job == null)
                throw new Exception("Job bilgisi boş.");

            if (string.IsNullOrWhiteSpace(job.JobName))
                throw new Exception("JobName boş.");

            if (string.IsNullOrWhiteSpace(job.ConnectionStringName))
                throw new Exception("ConnectionStringName boş. Job: " + job.JobName);

            if (ConfigurationManager.ConnectionStrings[job.ConnectionStringName] == null)
                throw new Exception("Connection string bulunamadı: " + job.ConnectionStringName + " | Job: " + job.JobName);

            if (string.IsNullOrWhiteSpace(job.ViewName))
                throw new Exception("ViewName boş. Job: " + job.JobName);

            if (string.IsNullOrWhiteSpace(job.MailFrom))
                throw new Exception("MailFrom boş. Job: " + job.JobName);

            if (string.IsNullOrWhiteSpace(job.MailTo) && string.IsNullOrWhiteSpace(job.MailBcc))
                throw new Exception("MailTo ve MailBcc aynı anda boş olamaz. Job: " + job.JobName);

            if (string.IsNullOrWhiteSpace(job.MailSubject))
                throw new Exception("MailSubject boş. Job: " + job.JobName);
        }

        private string ValidateViewName(string viewName)
        {
            if (string.IsNullOrWhiteSpace(viewName))
                throw new Exception("ViewName boş.");

            return viewName;
        }

        private List<BekleyenSiparisDto> GetData(string connectionStringName, string viewName, string jobName)
        {
            List<BekleyenSiparisDto> list = new List<BekleyenSiparisDto>();

            ConnectionStringSettings cs = ConfigurationManager.ConnectionStrings[connectionStringName];
            if (cs == null || string.IsNullOrWhiteSpace(cs.ConnectionString))
                throw new Exception("Connection string bulunamadı: " + connectionStringName);

            string connectionString = cs.ConnectionString;
            string safeViewName = ValidateViewName(viewName);

            WriteLog("INFO", jobName, "Veri çekme başladı. ConnectionStringName: " + connectionStringName + " | ViewName: " + safeViewName);

            string query = @"
SELECT
    DOKUNMAYIN_LOGICAL_REF,
    CariHesapKodu,
    CariHesapUnvani,
    SatisSiparisiFisNumarasi,
    SatisSiparisiBelgeNumarasi,
    SatisSiparisiOlusturmaTarihi,
    SiparisTarihi,
    GecenGun,
    Durum,
    SatirNo,
    Tur,
    UrunHizmetKodu,
    UrunHizmetAdi,
    Stok,
    ToplamMiktar,
    SevkEdilenMiktar,
    BekleyenMiktar
FROM " + safeViewName + @"
ORDER BY GecenGun DESC, CariHesapKodu, SatisSiparisiBelgeNumarasi, SatirNo;";

            using (SqlConnection conn = new SqlConnection(connectionString))
            using (SqlCommand cmd = new SqlCommand(query, conn))
            {
                conn.Open();
                WriteLog("INFO", jobName, "SQL bağlantısı açıldı.");

                using (SqlDataReader reader = cmd.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        BekleyenSiparisDto item = new BekleyenSiparisDto
                        {
                            DOKUNMAYIN_LOGICAL_REF = reader["DOKUNMAYIN_LOGICAL_REF"] == DBNull.Value ? 0 : Convert.ToInt64(reader["DOKUNMAYIN_LOGICAL_REF"]),
                            CariHesapKodu = reader["CariHesapKodu"] == DBNull.Value ? "" : reader["CariHesapKodu"].ToString(),
                            CariHesapUnvani = reader["CariHesapUnvani"] == DBNull.Value ? "" : reader["CariHesapUnvani"].ToString(),
                            SatisSiparisiFisNumarasi = reader["SatisSiparisiFisNumarasi"] == DBNull.Value ? "" : reader["SatisSiparisiFisNumarasi"].ToString(),
                            SatisSiparisiBelgeNumarasi = reader["SatisSiparisiBelgeNumarasi"] == DBNull.Value ? "" : reader["SatisSiparisiBelgeNumarasi"].ToString(),
                            SatisSiparisiOlusturmaTarihi = reader["SatisSiparisiOlusturmaTarihi"] == DBNull.Value ? (DateTime?)null : Convert.ToDateTime(reader["SatisSiparisiOlusturmaTarihi"]),
                            SiparisTarihi = reader["SiparisTarihi"] == DBNull.Value ? (DateTime?)null : Convert.ToDateTime(reader["SiparisTarihi"]),
                            GecenGun = reader["GecenGun"] == DBNull.Value ? 0 : Convert.ToInt32(reader["GecenGun"]),
                            Durum = reader["Durum"] == DBNull.Value ? "" : reader["Durum"].ToString(),
                            SatirNo = reader["SatirNo"] == DBNull.Value ? 0 : Convert.ToInt32(reader["SatirNo"]),
                            Tur = reader["Tur"] == DBNull.Value ? "" : reader["Tur"].ToString(),
                            UrunHizmetKodu = reader["UrunHizmetKodu"] == DBNull.Value ? "" : reader["UrunHizmetKodu"].ToString(),
                            UrunHizmetAdi = reader["UrunHizmetAdi"] == DBNull.Value ? "" : reader["UrunHizmetAdi"].ToString(),
                            Stok = reader["Stok"] == DBNull.Value ? "" : reader["Stok"].ToString(),
                            ToplamMiktar = reader["ToplamMiktar"] == DBNull.Value ? 0 : Convert.ToDecimal(reader["ToplamMiktar"]),
                            SevkEdilenMiktar = reader["SevkEdilenMiktar"] == DBNull.Value ? 0 : Convert.ToDecimal(reader["SevkEdilenMiktar"]),
                            BekleyenMiktar = reader["BekleyenMiktar"] == DBNull.Value ? 0 : Convert.ToDecimal(reader["BekleyenMiktar"])
                        };

                        list.Add(item);
                    }
                }
            }

            WriteLog("INFO", jobName, "Veri çekme tamamlandı. Satır sayısı: " + list.Count);
            return list;
        }

        private string BuildGroupedMailBody(string jobName, List<BekleyenSiparisDto> data)
        {
            StringBuilder sb = new StringBuilder();

            sb.Append("<html><head><meta charset='utf-8' />");
            sb.Append("<style>");
            sb.Append("body { font-family: Arial; font-size: 12px; color: #222; }");
            sb.Append("table { border-collapse: collapse; width: 100%; margin-bottom: 25px; }");
            sb.Append("th, td { border: 1px solid #d9d9d9; padding: 6px; text-align: left; vertical-align: top; }");
            sb.Append("th { background-color: #f2f2f2; }");
            sb.Append(".cari-title { background-color: #dbeafe; padding: 10px; margin-top: 20px; font-weight: bold; font-size: 14px; }");
            sb.Append(".summary { margin-bottom: 20px; }");
            sb.Append(".belge-row td { background-color: #eef6ff; font-weight: bold; }");
            sb.Append(".toplam-row td { background-color: #f8f8f8; font-weight: bold; }");
            sb.Append("</style></head><body>");

            sb.Append("<h2>Bekleyen Satış Siparişleri - " + HtmlEncode(jobName) + "</h2>");
            sb.Append("<div class='summary'>");
            sb.Append("Toplam kayıt sayısı: <b>" + data.Count + "</b>");
            sb.Append("</div>");

            var cariGruplar = data
                .GroupBy(x => new { x.CariHesapKodu, x.CariHesapUnvani })
                .OrderByDescending(g => g.Max(x => x.GecenGun))
                .ThenBy(g => g.Key.CariHesapKodu);

            foreach (var cariGrup in cariGruplar)
            {
                var cariList = cariGrup
                    .OrderByDescending(x => x.GecenGun)
                    .ThenBy(x => x.SatisSiparisiBelgeNumarasi)
                    .ThenBy(x => x.SatirNo)
                    .ToList();

                sb.Append("<div class='cari-title'>");
                sb.Append("Cari Kod: " + HtmlEncode(cariGrup.Key.CariHesapKodu) + " - " + HtmlEncode(cariGrup.Key.CariHesapUnvani));
                sb.Append("</div>");

                sb.Append("<table>");
                sb.Append("<tr>");
                sb.Append("<th>Belge No</th>");
                sb.Append("<th>Fiş No</th>");
                sb.Append("<th>Sipariş Tarihi</th>");
                sb.Append("<th>Satır No</th>");
                sb.Append("<th>Tür</th>");
                sb.Append("<th>Ürün/Hizmet Kodu</th>");
                sb.Append("<th>Ürün/Hizmet Adı</th>");
                sb.Append("<th>Stok</th>");
                sb.Append("<th>Toplam Miktar</th>");
                sb.Append("<th>Sevk Edilen</th>");
                sb.Append("<th>Bekleyen</th>");
                sb.Append("<th>Geçen Gün</th>");
                sb.Append("</tr>");

                var belgeGruplar = cariList
                    .GroupBy(x => x.SatisSiparisiBelgeNumarasi)
                    .OrderByDescending(g => g.Max(x => x.GecenGun))
                    .ThenBy(g => g.Key);

                foreach (var belgeGrup in belgeGruplar)
                {
                    var first = belgeGrup
                        .OrderByDescending(x => x.GecenGun)
                        .ThenBy(x => x.SatirNo)
                        .FirstOrDefault();

                    sb.Append("<tr class='belge-row'>");
                    sb.Append("<td colspan='12'>");
                    sb.Append("Belge No: " + HtmlEncode(belgeGrup.Key));

                    if (first != null)
                    {
                        sb.Append(" | Fiş No: " + HtmlEncode(first.SatisSiparisiFisNumarasi));
                        sb.Append(" | Sipariş Tarihi: " + (first.SiparisTarihi.HasValue ? first.SiparisTarihi.Value.ToString("dd.MM.yyyy") : ""));
                        sb.Append(" | Belge Maks. Bekleyen Gün: " + first.GecenGun);
                    }

                    sb.Append("</td>");
                    sb.Append("</tr>");

                    foreach (var item in belgeGrup
                        .OrderByDescending(x => x.GecenGun)
                        .ThenBy(x => x.SatirNo))
                    {
                        sb.Append("<tr>");
                        sb.Append("<td>" + HtmlEncode(item.SatisSiparisiBelgeNumarasi) + "</td>");
                        sb.Append("<td>" + HtmlEncode(item.SatisSiparisiFisNumarasi) + "</td>");
                        sb.Append("<td>" + (item.SiparisTarihi.HasValue ? item.SiparisTarihi.Value.ToString("dd.MM.yyyy") : "") + "</td>");
                        sb.Append("<td>" + item.SatirNo + "</td>");
                        sb.Append("<td>" + HtmlEncode(item.Tur) + "</td>");
                        sb.Append("<td>" + HtmlEncode(item.UrunHizmetKodu) + "</td>");
                        sb.Append("<td>" + HtmlEncode(item.UrunHizmetAdi) + "</td>");
                        sb.Append("<td>" + HtmlEncode(item.Stok) + "</td>");
                        sb.Append("<td>" + item.ToplamMiktar.ToString("N2") + "</td>");
                        sb.Append("<td>" + item.SevkEdilenMiktar.ToString("N2") + "</td>");
                        sb.Append("<td>" + item.BekleyenMiktar.ToString("N2") + "</td>");
                        sb.Append("<td>" + item.GecenGun + "</td>");
                        sb.Append("</tr>");
                    }

                    decimal belgeToplamBekleyen = belgeGrup.Sum(x => x.BekleyenMiktar);

                    sb.Append("<tr class='toplam-row'>");
                    sb.Append("<td colspan='10' style='text-align:right;'>Sipariş Toplam Bekleyen</td>");
                    sb.Append("<td>" + belgeToplamBekleyen.ToString("N2") + "</td>");
                    sb.Append("<td></td>");
                    sb.Append("</tr>");
                }

                decimal cariToplamBekleyen = cariList.Sum(x => x.BekleyenMiktar);
                int cariMaxGecenGun = cariList.Count > 0 ? cariList.Max(x => x.GecenGun) : 0;

                sb.Append("<tr class='toplam-row'>");
                sb.Append("<td colspan='10' style='text-align:right;'>Cari Toplam Bekleyen</td>");
                sb.Append("<td>" + cariToplamBekleyen.ToString("N2") + "</td>");
                sb.Append("<td>Maks: " + cariMaxGecenGun + "</td>");
                sb.Append("</tr>");

                sb.Append("</table>");
            }

            sb.Append("</body></html>");

            return sb.ToString();
        }

        private void SendMail(MailJobConfig job, string body, string excelPath)
        {
            string from = job.MailFrom;
            string to = job.MailTo;
            string bcc = job.MailBcc;
            string subject = (job.MailSubject ?? "").Replace("{Tarih}", DateTime.Now.ToString("dd.MM.yyyy"));
            string smtpHost = ConfigurationManager.AppSettings["SmtpHost"];
            int smtpPort = Convert.ToInt32(ConfigurationManager.AppSettings["SmtpPort"]);
            string smtpUser = ConfigurationManager.AppSettings["SmtpUser"];
            string smtpPassword = ConfigurationManager.AppSettings["SmtpPassword"];
            bool enableSsl = Convert.ToBoolean(ConfigurationManager.AppSettings["EnableSsl"]);

            using (MailMessage mail = new MailMessage())
            {
                mail.From = new MailAddress(from);

                if (!string.IsNullOrWhiteSpace(to))
                {
                    foreach (var address in to.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        if (!string.IsNullOrWhiteSpace(address))
                            mail.To.Add(address.Trim());
                    }
                }

                if (!string.IsNullOrWhiteSpace(bcc))
                {
                    foreach (var address in bcc.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        if (!string.IsNullOrWhiteSpace(address))
                            mail.Bcc.Add(address.Trim());
                    }
                }

                mail.Subject = subject;
                mail.Body = body;
                mail.IsBodyHtml = true;

                if (!string.IsNullOrWhiteSpace(excelPath) && File.Exists(excelPath))
                {
                    mail.Attachments.Add(new Attachment(excelPath));
                }

                using (SmtpClient smtp = new SmtpClient(smtpHost, smtpPort))
                {
                    smtp.Credentials = new NetworkCredential(smtpUser, smtpPassword);
                    smtp.EnableSsl = enableSsl;
                    smtp.Send(mail);
                }
            }

            if (!string.IsNullOrWhiteSpace(excelPath) && File.Exists(excelPath))
            {
                File.Delete(excelPath);
            }
        }

        private string CreateExcelFile(List<BekleyenSiparisDto> data, string jobName)
        {
            string safeJobName = MakeSafeFileName(jobName);
            string fileName = "BekleyenSatisSiparisleri_" + safeJobName + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".xlsx";
            string filePath = Path.Combine(Path.GetTempPath(), fileName);

            using (XLWorkbook workbook = new XLWorkbook())
            {
                var ws = workbook.Worksheets.Add("Bekleyen Siparişler");

                ws.Cell(1, 1).Value = "Cari Hesap Kodu";
                ws.Cell(1, 2).Value = "Cari Hesap Ünvanı";
                ws.Cell(1, 3).Value = "Fiş No";
                ws.Cell(1, 4).Value = "Belge No";
                ws.Cell(1, 5).Value = "Sipariş Oluşturma Tarihi";
                ws.Cell(1, 6).Value = "Sipariş Tarihi";
                ws.Cell(1, 7).Value = "Geçen Gün";
                ws.Cell(1, 8).Value = "Durum";
                ws.Cell(1, 9).Value = "Satır No";
                ws.Cell(1, 10).Value = "Tür";
                ws.Cell(1, 11).Value = "Ürün/Hizmet Kodu";
                ws.Cell(1, 12).Value = "Ürün/Hizmet Adı";
                ws.Cell(1, 13).Value = "Stok";
                ws.Cell(1, 14).Value = "Toplam Miktar";
                ws.Cell(1, 15).Value = "Sevk Edilen Miktar";
                ws.Cell(1, 16).Value = "Bekleyen Miktar";

                int row = 2;

                foreach (var item in data)
                {
                    ws.Cell(row, 1).Value = item.CariHesapKodu;
                    ws.Cell(row, 2).Value = item.CariHesapUnvani;
                    ws.Cell(row, 3).Value = item.SatisSiparisiFisNumarasi;
                    ws.Cell(row, 4).Value = item.SatisSiparisiBelgeNumarasi;
                    ws.Cell(row, 5).Value = item.SatisSiparisiOlusturmaTarihi.HasValue ? item.SatisSiparisiOlusturmaTarihi.Value.ToString("dd.MM.yyyy") : "";
                    ws.Cell(row, 6).Value = item.SiparisTarihi.HasValue ? item.SiparisTarihi.Value.ToString("dd.MM.yyyy") : "";
                    ws.Cell(row, 7).Value = item.GecenGun;
                    ws.Cell(row, 8).Value = item.Durum;
                    ws.Cell(row, 9).Value = item.SatirNo;
                    ws.Cell(row, 10).Value = item.Tur;
                    ws.Cell(row, 11).Value = item.UrunHizmetKodu;
                    ws.Cell(row, 12).Value = item.UrunHizmetAdi;
                    ws.Cell(row, 13).Value = item.Stok;
                    ws.Cell(row, 14).Value = item.ToplamMiktar;
                    ws.Cell(row, 15).Value = item.SevkEdilenMiktar;
                    ws.Cell(row, 16).Value = item.BekleyenMiktar;
                    row++;
                }

                ws.Row(1).Style.Font.Bold = true;
                ws.Columns().AdjustToContents();

                workbook.SaveAs(filePath);
            }

            return filePath;
        }

        private string HtmlEncode(string value)
        {
            return WebUtility.HtmlEncode(value ?? "");
        }

        private string MakeSafeFileName(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return "Unknown";

            foreach (char c in Path.GetInvalidFileNameChars())
            {
                value = value.Replace(c, '_');
            }

            return value;
        }

        private void WriteLog(string message)
        {
            WriteLog("INFO", "GENERAL", message);
        }


        private void WriteLog(string level, string source, string message)
        {
            try
            {
                string logLine = string.Format(
                    "{0} | {1,-5} | {2} | {3}{4}",
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    level,
                    source,
                    message,
                    Environment.NewLine);

                File.AppendAllText(_logPath, logLine, Encoding.UTF8);
            }
            catch
            {
            }
        }
    }
}