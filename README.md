# Bekleyen Satış Siparişleri Mail Servisi

Bu proje, Logo Tiger veritabanındaki bekleyen satış siparişlerini belirlenen kurallara göre sorgular, sonuçları HTML e-posta ve Excel eki olarak gönderir. Uygulama Windows Service olarak çalışır ve işlem sonuçlarını hem metin dosyasına hem de SQL log tablosuna yazar.


## Gereksinimler

- Windows işletim sistemi
- Visual Studio 2022 veya MSBuild
- .NET Framework Developer Pack
- SQL Server erişimi
- Logo Tiger veritabanına okuma yetkisi
- SMTP sunucusuna erişim
- Windows Service kurma yetkisine sahip kullanıcı

### .NET Framework sürümü

`.NET Framework 4.7.2`

## 1. SQL görünümünü hazırlama

Verilen görünüm scripti her Logo firması ve dönemi için uyarlanarak ilgili Logo veritabanında çalıştırılmalıdır.

Değiştirilmesi gereken alanlar:

- `USE [TIGERDB]`: Gerçek Logo veritabanı adı.
- `VW_BEKLEYENSATISSIPARISLERI_MAIL_001`: Görünüm adındaki firma numarası.
- `LG_001_01_ORFICHE`: Firma numarası `001`, dönem numarası `01`.
- `LG_001_01_ORFLINE`: Firma numarası `001`, dönem numarası `01`.
- `LG_001_CLCARD`, `LG_001_ITEMS`, `LG_001_SRVCARD`: Firma numarası `001`.
- `LV_001_01_GNTOTST`: Firma numarası `001`, dönem numarası `01`.

Örnek eşleştirme:

- Firma: `520`
- Dönem: `01`
- Görünüm: `dbo.VW_BEKLEYENSATISSIPARISLERI_MAIL_520`
- Sipariş tabloları: `LG_520_01_ORFICHE`, `LG_520_01_ORFLINE`
- Kart tabloları: `LG_520_CLCARD`, `LG_520_ITEMS`, `LG_520_SRVCARD`
- Stok toplam görünümü: `LV_520_01_GNTOTST`

### İş kuralları

Görünüm şu kayıtları döndürür:

- Kapanmamış ve bekleyen miktarı bulunan satış siparişi satırları.
- Hizmet satırları, gün sınırı olmadan.
- Stoğu olmayan ürün satırları, sipariş tarihi 30 günü geçtiğinde.
- Stoğu olan ürün satırları, sipariş tarihi 7 günü geçtiğinde.

İşletmenin kuralları farklıysa görünümdeki `30` ve `7` günlük eşikler değiştirilmelidir.

Uygulama aşağıdaki kolon adlarını doğrudan beklemektedir. Kod değiştirilmeyecekse görünümde bu adlar korunmalıdır:

`DOKUNMAYIN_LOGICAL_REF`, `CariHesapKodu`, `CariHesapUnvani`, `SatisSiparisiFisNumarasi`, `SatisSiparisiBelgeNumarasi`, `SatisSiparisiOlusturmaTarihi`, `SiparisTarihi`, `GecenGun`, `Durum`, `SatirNo`, `Tur`, `UrunHizmetKodu`, `UrunHizmetAdi`, `Stok`, `ToplamMiktar`, `SevkEdilenMiktar`, `BekleyenMiktar`.

Görünümü oluşturduktan sonra örnek kontrol:

```sql
SELECT TOP (100) *
FROM dbo.VW_BEKLEYENSATISSIPARISLERI_MAIL_001
ORDER BY GecenGun DESC;
```

## 2. SQL log veritabanını hazırlama

`BekleyenSiparisler LOG TABLOSU VE İNDEXLER.sql` dosyası çalıştırılmadan önce `BekleyenSiparisler` adlı log veritabanı oluşturulmuş olmalıdır.

Gerekirse scriptteki şu satırı gerçek log veritabanı adıyla değiştirin:

```sql
USE BekleyenSiparisler;
```

Script aşağıdakileri oluşturur:

- `dbo.ServiceLog` tablosu
- Tarihe göre log indeksi
- Job adı ve tarihe göre log indeksi

`LogDb` bağlantısında kullanılan SQL kullanıcısına en azından `dbo.ServiceLog` tablosu için `INSERT` yetkisi verilmelidir.

## 3. `App.config` ayarlarını düzenleme

`App.config` içindeki tüm örnek değerleri ortamınıza göre değiştirin.

### Çalışma zamanı

| Anahtar | Yapılacak işlem |
|---|---|
| `RunDay` | Servisin çalışacağı haftanın gününü İngilizce yazın: `Monday`, `Tuesday`, `Wednesday`, `Thursday`, `Friday`, `Saturday`, `Sunday`. |
| `RunHour` | Çalışma saatini 24 saat formatında girin. |
| `RunMinute` | Çalışma dakikasını girin. |
| `TimerIntervalMinutes` | Servisin çalışma zamanını kaç dakikada bir kontrol edeceğini belirleyin. |

Servis, ayarlanan gün ve saat geçtikten sonraki ilk timer kontrolünde çalışır. Servis açılır açılmaz çalışmaz; ilk kontrol `TimerIntervalMinutes` sonrasında yapılır.

### SMTP ayarları

| Anahtar | Yapılacak işlem |
|---|---|
| `SmtpHost` | SMTP sunucu adresi. |
| `SmtpPort` | SMTP portu. Genellikle TLS için `587` kullanılır. |
| `SmtpUser` | SMTP kullanıcı adı. |
| `SmtpPassword` | SMTP parolası veya uygulama parolası. |
| `EnableSsl` | SMTP sunucusunun gereksinimine göre `true` veya `false`. |

`MailFrom` adresinin SMTP hesabı tarafından gönderime yetkili olması gerekir. Aksi halde SMTP sunucusu relay veya “send as” hatası verebilir.

### Job tanımları

`JobNames`, çalıştırılacak job adlarını virgülle ayırır:

```xml
<add key="JobNames" value="Firma001,Firma520" />
```

Buradaki her job adı için aşağıdaki ayarlar eksiksiz bulunmalıdır:

```text
<JobAdi>.ConnectionStringName
<JobAdi>.ViewName
<JobAdi>.MailFrom
<JobAdi>.MailTo
<JobAdi>.MailBcc
<JobAdi>.MailSubject
```

Önemli kurallar:

- Job adı, tüm ayar anahtarlarında birebir aynı yazılmalıdır.
- `ConnectionStringName`, `connectionStrings` bölümündeki bir `name` değeriyle birebir eşleşmelidir.
- `ViewName`, ilgili bağlantının açtığı veritabanındaki tam görünüm adı olmalıdır. Örnek: `dbo.VW_BEKLEYENSATISSIPARISLERI_MAIL_001`.
- Birden fazla `MailTo` veya `MailBcc` adresi noktalı virgül (`;`) ile ayrılmalıdır.
- `MailTo` ve `MailBcc` aynı anda boş bırakılamaz.
- `MailBcc` kullanılmayacaksa değeri boş bırakılabilir.
- `MailSubject` içinde `{Tarih}` kullanılırsa gönderim sırasında `gg.AA.yyyy` formatındaki tarih ile değiştirilir.
- Bir jobı geçici olarak kapatmak için adını `JobNames` listesinden çıkarmak yeterlidir.

Örnek job şablonu:

```xml
<add key="Firma001.ConnectionStringName" value="LogoDbFirma001" />
<add key="Firma001.ViewName" value="dbo.VW_BEKLEYENSATISSIPARISLERI_MAIL_001" />
<add key="Firma001.MailFrom" value="noreply@example.com" />
<add key="Firma001.MailTo" value="sales@example.com" />
<add key="Firma001.MailBcc" value="audit@example.com" />
<add key="Firma001.MailSubject" value="Bekleyen Satış Siparişleri - Firma 001 - {Tarih}" />
```

### Veritabanı bağlantıları

Her Logo veritabanı için ayrı bir bağlantı tanımlayın:

```xml
<add name="LogoDbFirma001"
     connectionString="Server=SQL_SERVER;Database=LOGO_DATABASE;User Id=SQL_USER;Password=SQL_PASSWORD;TrustServerCertificate=True;"
     providerName="System.Data.SqlClient" />
```

Log veritabanı bağlantısının adı kod tarafından sabit olarak `LogDb` beklenmektedir:

```xml
<add name="LogDb"
     connectionString="Server=LOG_SERVER;Database=BekleyenSiparisler;User Id=LOG_USER;Password=LOG_PASSWORD;TrustServerCertificate=True;"
     providerName="System.Data.SqlClient" />
```

`LogDb` adı değiştirilirse kodda da değişiklik gerekir. Bu nedenle adın korunması önerilir.

## 4. Yetkiler

Servisin kullandığı hesap ve SQL kullanıcıları için aşağıdakileri doğrulayın:

- Logo veritabanındaki ilgili görünüme `SELECT` yetkisi.
- Log veritabanındaki `dbo.ServiceLog` tablosuna `INSERT` yetkisi.
- SQL Server portuna ağ erişimi.
- SMTP sunucusu ve portuna ağ erişimi.
- SMTP hesabının gönderim yetkisi.
- Windows servis hesabının geçici klasöre yazma/silme yetkisi.
- Windows servis hesabının uygulama klasörüne yazma yetkisi.

Uygulama, `service-log.txt` dosyasını çalıştığı klasöre yazar. Servis `Program Files` altında veya kısıtlı bir hesapla çalışıyorsa bu klasöre `Modify` yetkisi verilmelidir. Aksi halde dosya logu oluşmayabilir.

## 5. NuGet paketlerini geri yükleme ve derleme

Çözümü Visual Studio ile açın:

```text
BekleyenSatışSiparişleri.sln
```

Ardından:

1. NuGet paketlerini geri yükleyin.
2. Hedef framework sürümünü doğrulayın.
3. `Release` modunda derleyin.
4. `bin\Release` klasöründeki tüm dosyaları sunucudaki servis klasörüne kopyalayın.

Dağıtım klasöründe en azından şu dosyalar bulunmalıdır:

- `BekleyenSatışSiparişleri.exe`
- `BekleyenSatışSiparişleri.exe.config`
- Projeyle birlikte üretilen bağımlı DLL dosyaları

Sunucuda düzenlenecek dosya, kaynak projedeki `App.config` değil, derleme çıktısındaki `BekleyenSatışSiparişleri.exe.config` dosyasıdır.

## 6. Windows Service kurulumu

Komut İstemi veya PowerShell'i yönetici olarak açın.

Servis adı kod içinde `BekleyenSiparisMailService` olarak tanımlıdır. Kurulumda aynı ad kullanılmalıdır.

```bat
sc.exe create BekleyenSiparisMailService binPath= "C:\Services\BekleyenSatisSiparisleri\BekleyenSatışSiparişleri.exe" start= auto DisplayName= "Bekleyen Sipariş Mail Servisi"
```

Servisi başlatın:

```bat
sc.exe start BekleyenSiparisMailService
```

Servisi kaldırmak için:

```bat
sc.exe stop BekleyenSiparisMailService
sc.exe delete BekleyenSiparisMailService
```

Servis farklı bir Windows hesabıyla çalışacaksa `services.msc` üzerinden **Oturum Aç** sekmesinden hesap tanımlanmalı; ilgili hesaba “Hizmet olarak oturum aç” hakkı ve gerekli dosya/ağ izinleri verilmelidir.

## 7. Kurulum sonrası kontrol

Aşağıdaki kontrolleri sırasıyla yapın:

1. Windows Services ekranında servis durumunun `Running` olduğunu doğrulayın.
2. Uygulama klasöründe `service-log.txt` oluştuğunu kontrol edin.
3. Timer tetiklenme kayıtlarını inceleyin.
4. Kaynak SQL görünümünü manuel çalıştırarak veri döndüğünü doğrulayın.
5. `dbo.ServiceLog` tablosunda job kayıtlarını kontrol edin.
6. E-postanın HTML içerik ve Excel ekiyle geldiğini doğrulayın.
7. Excel geçici dosyalarının gönderimden sonra silindiğini doğrulayın.

Log kontrol sorgusu:

```sql
SELECT TOP (100)
    LogDate,
    JobName,
    Status,
    Success,
    Detail,
    MachineName,
    ServiceName
FROM dbo.ServiceLog
ORDER BY LogDate DESC;
```

## Çalışma davranışı

- Görünüm veri döndürmezse e-posta gönderilmez ve SQL loguna `NO_DATA` yazılır.
- Başarılı işlemde SQL loguna `COMPLETED` yazılır.
- Hata oluşursa SQL loguna `ERROR` yazılır.
- E-posta eki Windows geçici klasöründe oluşturulur ve gönderimden sonra silinir.
- Servis aynı gün bir kez çalışmayı bellekte takip eder. Servis, başarılı çalışmadan sonra aynı gün yeniden başlatılırsa bu bilgi sıfırlanacağı için e-posta tekrar gönderilebilir.

## Sık karşılaşılan sorunlar

### Servis çalışıyor fakat e-posta gelmiyor

- `RunDay`, `RunHour` ve `RunMinute` değerlerini kontrol edin.
- Gün adının İngilizce yazıldığını doğrulayın.
- Kaynak görünümün veri döndürdüğünü kontrol edin.
- `JobNames` ile job anahtarlarının birebir eşleştiğini doğrulayın.
- SMTP kullanıcı/parola ve gönderici yetkisini kontrol edin.
- `service-log.txt` ve `dbo.ServiceLog` kayıtlarını inceleyin.

### Connection string bulunamadı

Job içindeki `<JobAdi>.ConnectionStringName` değeri ile `connectionStrings` bölümündeki `name` değeri aynı değildir veya ilgili bağlantı tanımı eksiktir.

### Invalid object name / görünüm bulunamadı

- `ViewName` yanlış olabilir.
- Firma veya dönem numarası yanlış uyarlanmış olabilir.
- Connection string yanlış veritabanını açıyor olabilir.
- Görünüm ilgili veritabanında oluşturulmamış olabilir.

### `service-log.txt` oluşmuyor

Servis hesabının uygulama klasörüne yazma yetkisini kontrol edin. Uygulama dosya logu yazarken oluşan hataları servis çalışmasını durdurmamak için yutmaktadır; bu nedenle klasör izni özellikle doğrulanmalıdır.

### Excel oluşturma hatası

- NuGet bağımlılıklarının tamamının dağıtım klasöründe bulunduğunu kontrol edin.
- Servis hesabının Windows geçici klasörüne yazabildiğini doğrulayın.
- Sunucudaki .NET Framework sürümünü kontrol edin.
