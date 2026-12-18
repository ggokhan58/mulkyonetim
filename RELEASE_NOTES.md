# Mülk Yönetim 1.0.11

- Finans / Kira bölümüne kiracı ödemelerinden bağımsız Tahsilat Ekle ve Tahsilat Geçmişi eklendi.
- Dış tahsilatlarda kimden alındığı, giriş hesabı, tutar, tarih ve açıklama kaydedilir.
- Tahsilatlar seçilen kasa bakiyesini artırır; silinen tahsilatın tutarı bakiyeden düşer.
- Hesap detaylarında dış tahsilatlar gösterilir; Excel çıktısında ayrı sayfaya aktarılır.
- Önceden hazırlanmış 1.0.10 eski kiracı geçmişi iyileştirmelerini içerir.

# Mülk Yönetim 1.0.10

- Yeni kiracıya geçerken eski kiracının sözleşmesi ve ödemeleri korunur.
- Ödeme geçmişinde eski ve mevcut kiracı dönemleri ayrı seçilebilir.
- Eski kiracının çıkış tarihine kadar vadesi gelen kalan borç gösterilir; sonradan ödeme kaydedilebilir.
- Geçmiş sözleşme bilgisi eksikse borcun yalnızca bilinen dönemleri kapsadığı belirtilir.
- Hesap detayları ve Excel çıktısı eski ödemeleri ilgili kiracının adıyla gösterir.

# Mülk Yönetim 1.0.9

- Kira değişikliklerine yeni tutarın geçerlilik tarihi eklendi.
- Her sözleşme tutarı bir sonraki sözleşme tarihine kadar geçerlidir. Ayın ödeme günü esas alınır; günlük bölüştürme yapılmaz.
- Sözleşme geçmişi mülk düzenleme ekranında gösterilir; tarihler artan sırayla eklenir.
- Kayıtlı tahsilatlar, kesintiler ve kasa bakiyeleri kira değişikliğinden etkilenmez.
- Eski sürümde tarihçesi tutulmamış dönemlerin tutarı tahmin edilmez. İlgili tutar ve başlangıç tarihi girilerek sözleşme geçmişi başlatılabilir. Önceden yanlış kaydedilmiş tahsilatlar otomatik düzeltilmez.
- PDF ekleme ve çıkarma, henüz kaydedilmemiş kira değişikliklerini uygulamaz.
