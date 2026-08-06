using System;


namespace BekleyenSatışSiparişleri
{
    internal class BekleyenSiparisDto
    {
        public long DOKUNMAYIN_LOGICAL_REF { get; set; }
        public string CariHesapKodu { get; set; }
        public string CariHesapUnvani { get; set; }
        public string SatisSiparisiFisNumarasi { get; set; }
        public string SatisSiparisiBelgeNumarasi { get; set; }
        public DateTime? SatisSiparisiOlusturmaTarihi { get; set; }
        public DateTime? SiparisTarihi { get; set; }
        public int GecenGun { get; set; }
        public string Durum { get; set; }
        public int SatirNo { get; set; }
        public string Tur { get; set; }
        public string UrunHizmetKodu { get; set; }
        public string UrunHizmetAdi { get; set; }
        public string Stok { get; set; }
        public decimal ToplamMiktar { get; set; }
        public decimal SevkEdilenMiktar { get; set; }
        public decimal BekleyenMiktar { get; set; }
    }
}
