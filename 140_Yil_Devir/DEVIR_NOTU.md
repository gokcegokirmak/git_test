# 140. Yıl Sunumu: Devir Notu

Bu not yeni bir sohbette işe kaldığımız yerden devam etmek için yazıldı. Yeni sohbetteki Claude: önce bu dosyanın tamamını oku, sonra işe başla. Kullanıcıya bu bilgileri tekrar sorma.

## 0. EN GÜNCEL DURUM (22 Aralık 2026): önce burayı oku

- Kullanıcı `ODMD_140_Years_360_Tur.pptx` için "hâlâ istediğim gibi olmadı, animasyon geçişleri sunuma uyum sağlamadı" dedi. Sunumun son hâli olarak `140_Yil_Inovasyon.pptx`'i gönderdi (repodakiyle birebir aynıydı).
- 360° tur artık **ana destenin 4. slaytının içinde**; deste 6 slayt kaldı. Güncel dosya: `140_Yil_Inovasyon.pptx`. Diğer 5 slayta dokunulmadı.
- Akış: halka ortada açılır → 3,2. sn'de tur başlar, 16 kalem × 0,7 sn; kalem adı halkanın ortasında 30 punto serif, derece sayacı üstünde küçük, tur boyunca halkanın içi koyulaşır (kullanıcı eski 14 punto adı okunaksız buldu); 16 fotoğraf iki yanda açılıp kalır → 15,3. sn'de halka sola kayar → 4 grup listesi, yaklaşık 18. sn'de biter.
- Fotoğrafı olmayan kalemlerde artık numaralı koyu kart YOK; sadece adı merkezde geçer. Yeni fotoğraf gelirse script'teki `GROUPS` listesine dosya ve konum eklenir.
- Script: `scripts/build360_entegre.py kaynak.pptx cikti.pptx`. Kaynak, turdan ÖNCEKİ deste olmalı (git geçmişinde). Tura özel şekiller düzenleme görünümünde slaytın altında durur; silinmemeli.
- PowerPoint'te oynatılarak test edilmedi; kullanıcının geri bildirimi bekleniyor. Bölüm 4 eski, ayrı tur dosyasını anlatır.
- Açık: 5. slaytta "IZLENME, ERIŞIM, GÖSTERIM, DEĞERI" yazılarında İ noktaları eksik; kullanıcıya soruldu.

### Yeni 3. slayt: İnovasyon Yolculuğu (22 Aralık 2026)

- Kullanıcının isteğiyle 2. slayttan sonra eklendi; deste artık **7 slayt** (360° slaytı 5. sırada). Bir PR ödül başvurusu için.
- İçerik ve görseller ajansın PDF'inden: `kaynaklar/yuklenen_dosyalar/MB140_Updated_V3_ajans_referans.pdf`. Metinler Türkçeye uyarlandı.
- **Kullanıcı ilk hâli reddetti** (çok mavi, fütüristik, otomatik ve hızlı). 2. sürüm: **tıklamalı** (1886 kendiliğinden gelir, 13 tıklama), mavi/neon/huzme/parıltı yok.
- Ölçülen deste renkleri: koyu zemin #1B1F24–#202429 ve #0B0D10, yazı F4F3F0, gri D0D1D3/B9BBBE. İlk hâlin zemini #334050 idi. Yeni iş bu grilerin dışına çıkmasın; bu slaytta fütüristik efekt istenmiyor.
- Kurgu: her tıklamada yıl kilometre sayacı gibi döner, görsel ve metin değişir. Son tıklamada sayaç 2024, 2025, 2026 diye ilerler; 2026 büyür ve tek başına kalır (kullanıcı "Cevaplar yeni başlıyor" metnini beğenmedi, 2026 yanında yazı istemiyor). Alt çizgi sonraki slaytın zaman çizgisiyle aynı konumda.
- Görseller nötr griye çevrildi (`scripts/inovasyon_gorsel.py`). Slayt: `scripts/build_inovasyon.py`.
- Tarihler kullanıcı onayıyla düzeltildi: 1950 -> 1951 (ezilme bölgesi patent başvurusu, 23 Ocak 1951, DBP 854157) ve 1990 -> 1995 (ESP seri üretimde, S 600 Coupé). Ajans PDF’inde eski yıllar yazar.
- **360 turunda boş kalem yok** (kullanıcı görselsiz kalem istemiyor). "Müşteri & Acente Etkinlikleri" ve "Sanat İş Birliği" kullanıcı isteğiyle turdan ve son listeden çıktı (`CIKAN`). Sektörel Medya = kullanıcının gönderdiği gazete küpürü (364 px geniş; büyük sürümü gelirse değişsin). Hâlâ temsili görselli: Özel İndirimler `indirim.jpg`, SEO & SEM `seo.jpg`, OneWeb/CRM `oneweb.jpg`.

### 4. slayt: 2026 / Şimdi sıra bizde (22 Aralık 2026)

- Eski "140 Years of Innovation" slaytının logo ve iki paragrafı çıktı. Önceki slaytın büyük 2026'sıyla başlar, 2026 küçülüp yerine oturur (`SHRINK`, `SMALL`), ardından "Şimdi sıra bizde." ve mesaj kelime kelime gelir.
- Araçlar ilk sürümden hızlı: süre katsayısı `SPEED = .75` (kullanıcı 1,3'ü yavaş buldu).
- 2026 tek metin kutusu (`big_year`); ayrı rakam kutuları harf aralığını bozuyordu. Yeri/boyu `BIG`, `BIG_CY`; iki slaytta aynı kalmalı.
- Script: `scripts/build_2026.py` (sıra: entegre -> inovasyon -> 2026).
- Cümle onaylandı: "Bu tarihi yılı, 360 derece kurguladığımız kapsamlı iletişim çalışmalarımızla toplam 1.000 paydaşımıza anlatmayı başardık."

### 2. slayt: 3. slayta köprü (22 Aralık 2026)

- "Şimdi sıra 360° iletişimde." çıktı. Manifesto ve Carl Benz sözü kendiliğinden gelir; tıklayınca söz çekilir, "Peki her şey nasıl başladı?" gelir, kolaj 3. slaydın zeminine kararır; sonraki tıklama 1886.
- Script: `scripts/build_manifesto.py` (sıra: entegre -> inovasyon -> 2026 -> manifesto).

### 3. ve 4. slayt metin güncellemesi (23 Aralık 2026, önceki notların yerine geçer)

- 3. slaytta 1901, 1934, 1951, 1995 çıktı (görselleri `assets/inovasyon` içinde duruyor). Kalanlar: 1886, 1888, 1926, 1936, 1978, 2006, 2013, 2021, 2023; toplam 9 tıklama. Patent numarası yazılmıyor.
- Başlıklar kullanıcıdan: 1888 "Tarihteki en uzun…", 1926 "100 yıl önce Mercedes-Benz markası işte böyle doğdu.", 1978 "Tarihte ilk kez…".
- 4. slaytta alttaki "29 Ocak 1886…" notu silindi. Mesaj: "Bu tarihi yılı, 360 derece kurguladığımız kapsamlı iletişim çalışmalarımızla 1000 paydaşımızla birlikte anlatmayı başardık!"

### 3. slayt: tek sayfa (24 Aralık 2026, önceki 3. slayt kurgusunun yerine geçer)

- Kullanıcı isteği: hepsi tek sayfada, her tıklamada bir yıl gelsin, görseller oynasın, daha seri olsun. Ortada zaman çizgisi; yıllar sırayla üstüne/altına yerleşir ve kalır (yıl ~0,65 sn'de oturur). Görseller sonra hafifçe nefes alır.
- 1886 kendiliğinden, 8 tıklama yıllar, 9. tıklama sonraki slayta geçer.
- Ekranda yıl + başlık var; açıklama paragrafları konuşmacı notunda (`SCENES`). Metinler değişmedi.
- Kırpma oranları `SCENES`, kenar yumuşatma `YUMUSAK`. `hizlandir.py` 3. slayda dokunmaz.

### 27 Aralık 2026 değişiklikleri (öncekilerin yerine geçer)

- **2026 finali ve "2026 / Şimdi sıra bizde / 1000 paydaş" slaytı çıktı** (kullanıcı: hantal). 2023'ten sonraki tıklama doğrudan 360° slaytını açar. `build_2026.py` zincirde yok, dosya geri dönüş için duruyor.
- Sıra: 1 kapak, 2 manifesto, 3 inovasyon, **4 360° fotoğraflı, 5 360° fotoğrafsız** (kullanıcı ikisinden birini seçecek, diğeri silinecek), 6-7 neler başardık, 8 medya, 9 teşekkürler.
- 360°: tıklama yok, tarih yok, sayfa ~1 sn'de bütünüyle açılır. 16 kalem halkanın çevresinde, ortada video + "360° İLETİŞİM". Script `build360_entegre.py` (`ITEMS`, `DUZEN`).
- Kalemler tek satır (A'da yalnız uzun beş ad iki satır, `IKI_SATIR`), noktadan ince kılavuz çizgiyle bağlı: kullanıcı iki satırlı sıkışık hâli "paragraf gibi" bulup beğenmedi.
- Halkada dolaşan ışık yayı kaldırıldı: PowerPoint yay parçasını halkanın değil kendi merkezinin etrafında döndürüyor. Yay şekline `spin` verme.
- Fotoğraflar: Kırmızı Çocuklar = dernek logosu (`kirmizi_logo.png`, e-posta görselinden temizlendi; orijinal vektör gelirse değişsin). Doğu Ekspresi = `dogu_tren.jpg` (glc_film 23,2. sn: araçlar vagonda, arkada tren).
- 7. slaytın manzaralı video fonu çıktı, yerine koyu araç kolajı (`fon_kolaj.jpg`) ağır ağır kayar.
- 31 Aralık: case videosu (3:42, 1080p H.264) Times/Arial dosyasının 7. slaytına tam ekran, otomatik başlayacak şekilde gömüldü; script `case_video_ekle.py`. İki dosya kullanıcıya gönderildi: orijinal kalite 281 MB, hafif 144 MB. GitHub'ın 100 MB dosya sınırı yüzünden ikisi de depoda YOK; video tekrar gerekirse kullanıcıdan istenmeli.
- 30 Aralık (4): kullanıcı büyütülmüş yazıları fazla büyük buldu; puntolar ve yerleşim kendi yüklediği dosyadakine döndü, yalnız font Times New Roman + Arial. Aynı dosya adı. Ufak ayar: 2006 metni ve %14 etiketinin satır sonu, 'Çalışanlarımıza' kutusunun genişliği.
- 30 Aralık (3): kullanıcı Garamond'u beğenmedi; onayıyla başlık/rakam Times New Roman (harf aralığı sıkı), metin Arial oldu: `140_Yillik_Inovasyon_Final_Kisa_Versiyon_Times_Arial.pptx` (Garamond dosyasının yerine geçti, eskisi git geçmişinde). Puntolar aynı kaldı.
- 30 Aralık (2): kullanıcının 8 slaytlık son kısa versiyonu, başka bilgisayarda açılsın diye MB Corpo'dan Garamond (başlık, rakam) + Segoe UI (metin) fontlarına çevrildi: `140_Yillik_Inovasyon_Final_Kisa_Versiyon_Garamond.pptx`, script `font_degistir.py`. Georgia seçilmedi (rakamları dalgalı, daha geniş). 7. slayt boş: "BURAYA CASE VİDEOSU EKLENECEK". Kullanıcı yazıları küçük buldu, büyütüldü: zaman çizelgesi 16, yıllar 40, 360 etiketleri 20, kart metinleri 12,5 punto (Garamond küçük göründüğü için daha aşağı inme).
- 30 Aralık: kullanıcı kendi destesinde "Neler başardık"ın kare görselli beş proje sürümünü (iki satır başlık) kullanıyor. O sürüm `build_bes_proje_kare.py` ile ayrı dosya: `Neler_Basardik_5_Proje_Slayti.pptx`; C 200 karesinde 140 logosu tam görünür, kullanıcının düzeltmeleri (410 K, "140. Yıl / Özel Serisi") alındı. Ana destedeki 7. slayt değişmedi.
- 28 Aralık (6): medya slaytı (9) KPI'ları güncellendi: 26,3 M+ erişim, 43,9 M+ TL reklam eş değeri (kullanıcının ekran görüntüsü). Yeni sosyal medya görseli `otoparkcom` eklendi, final yığınında üstte görünür. Ayrı dosya: `Medya_Yansimalari_Slayti.pptx`. 4. slaytın küpürü değişmedi (kullanıcı "boşver" dedi).
- 28 Aralık (5): deste 10 slayt. 3. slayta 2026 eklendi (`gorsel_2026.py`: prömiyer fotoğrafındaki S-Serisi, diğer yılların saten gri dilinde + ince gri ışık çizgisi, kullanıcı kırmızı istemedi; 9 tıklama), fonu 7. slayttaki kayan araç kolajı. 4. slaytın küpürü GLC/GLB lansmanı ("Yeni elektrikli modeller Türkiye yollarında"). KPI'lar güncel: 140. Yıl Kampanyası 28 M / 86,4 M. "Neler başardık" tek sayfa için iki alternatif: 7 = beş proje (daha ferah), 8 = ilk üç proje (üç eş kart; dama düzeni denendi, kullanıcı karışık buldu). Medya 9, kapanış 10. Kullanıcının kendi dosyasındaki iki etiket (C 200 "140. Yıla Özel Seri", "The 140 Festival Stuttgart") alındı.
- 28 Aralık (4): 5. slaytın (360° fotoğrafsız) akan duvarına 5 gazete manşeti, Kırmızı Çocuklar logosu, En Yakıt eklendi; iş birliği 1 öne alındı; karartma %66'dan %44'e indi. Tek slaytlık kopyası: `360_Fotografsiz_Slayt.pptx` (`tek_slayt.py`).
- 28 Aralık (3): 3. slaytın dokuz metni kullanıcının onayıyla tam cümlelere çevrildi (manşet üslubu istemiyor; 14 pt, tek paragraf, son bölüm italik). 4. slaytta: iş birliği 1 (kullanıcıya göre Fatih Altaylı) fotoğrafı tam ve büyük, OneWeb/CRM'in eski otomobil fotoğrafı çıktı (kalemin yazısı duruyor), C-Serisi tam ve ortalı.
- 28 Aralık (2): 4. slaytta (360° fotoğraflı) kullanıcı isteğiyle: kuleli S-Serisi fotoğrafının tamamı (`kule.jpg`), kullanıcının gönderdiği gece istasyon fotoğrafı (`dogu_gece.jpg`), müze fotoğrafında kişinin tamamı, yeni küpür ("Mercedes'in artık 'yıldız'ı parlıyor"), dijital iş birliklerinden üç isim (`EK_FOTO`). Dijital Kampanya'nın klasik araç fotoğrafı çıktı. İş birliği 1 ve 2'nin hangi isim olduğu dosyalarda yazmıyor, kullanıcıya soruldu.
- 28 Aralık: kullanıcı 360° için eski liste düzenini (halka solda, dört grup sağda) tıklamasız, tek slaytlık ayrı dosya olarak istedi: `360_Iletisim_Slayti.pptx`, script `build360_liste.py`. Ana desteye henüz girmedi (kullanıcıya soruldu).
- 8. slayt (medya) kullanıcı isteğiyle hızlandı: ~15 sn yerine ~8 sn. Süreler `build_medya.py` içinde (`START, GAP0, GAP1, FLY`, `RG0, RG1, RFLY`); `hizlandir.py` 8'e dokunmaz.
- **Yeni başlık/metin önerirken önce sor.** BEKLEYEN: "C 200 4MATIC 140th Year Edition" yerine "140. Yıla Özel C-Serisi…" için ad seçimi.

### Sunum hızı (24 Aralık 2026)

- Zaman kısıtı nedeniyle akış serileştirildi: `scripts/hizlandir.py` zincirin SON adımıdır (slayt geçişi 0,4 sn; slayt başına katsayı `HIZ`). 3, 4 ve 5. slaytlar kendi scriptlerinde ayarlı.
- Sıra: entegre -> inovasyon -> manifesto -> basari -> medya -> hizlandir.

### 6. ve 7. slayt: Neler başardık (23 Aralık 2026)

- Başlık "140. yılımızı kutlamakla kalmadık, tarihimize yeni sayfalar ekledik." Metin ve KPI'lar kullanıcıdan.
- **6. slayt tıklamalı** (kullanıcı isteği): her tıklamada bir proje büyük sahnede (5 tıklama). Projeler üst üste durur, 01 en üstte; öndeki çözülünce sıradaki görünür.
- **7. slayt tek sayfa**: beş proje aynı anda çıkar ve oynar, tıklama yok. Önceki küçük kartlı özet beğenilmedi, kaldırıldı.
- Düz gri fon istenmedi: 6'da her projenin arkasında filmlerden net, karartılmış bir sahne; 7'de bu sahnelerin aktığı `fon.mp4` (30 sn döngü). Üretim: `scripts/basari_medya.py`; sahne saniyeleri `SRC` içinde.
- Script: `scripts/build_basari.py` (eski 6. slaytı iki slaytla değiştirir). Sıra: entegre -> inovasyon -> 2026 -> manifesto -> basari -> medya.
- `en_yakit.jpg` yalnızca 500x333 px; büyük sahnede bu yüzden daha küçük gösterilir, büyük dosya gelirse değiştirilmeli.

- 7. slayta 8. slaytın klasik araç videosu fon olarak denendi, kullanıcı istemedi; manzara fonu (`fon.mp4`) kalıyor.

### 8. slayt: Medya yansımaları (23 Aralık 2026)

- Son metinler (kullanıcı): "140 yıllık hikâyemizle yıl boyunca manşetlerdeydik.", "TOPLAM REKLAM EŞ DEĞERİ" (ayrı yazılır); "Online, dijital ve basılı medya toplamı" satırı silindi.
- 23 Aralık 2026: 13 sosyal medya ekran görüntüsü (`kaynaklar/dijital`, hazırlama: `scripts/dijital_hazirla.py`) gazete küpürlerinin arasına karışık serpildi (`DIJITAL`, `DIJITAL_RAIN`); küpürlerin yeri, sırası, başlık ve KPI'lar aynı. Görüntüler 165-240 px geniş, büyütülmemeli.

- Teşekkürler'den önce. Başlık "140 yıllık hikâye, yıl boyunca manşetlerdeydi." Arka planda 4. slayttaki klasik araç videosu (`classic.mp4`) karartılmış oynar. 18 küpür hızlanarak üst üste iner, sonra aynı küpürler 24 hızlı inişle (`RAIN`) üstlerine yağar, kolaj solda toplanır, iki KPI sağda sayarak gelir. Script: `scripts/build_medya.py` (sıra: entegre -> inovasyon -> 2026 -> manifesto -> medya), görseller `assets/medya/`.
- **KPI değerleri** kullanıcının ekran görüntüsünden (23 Aralık 2026): Toplam Erişim 26,4 M+ ve Toplam Reklam Eşdeğeri 46,5 M+ TL ("Total Reach", "Total Ad Equivalent"). `KPIS` içinden değişir. Renkli vurgu (mercan, gümüş, bakır) denendi, beğenilmedi; koyu zemin de istenmedi. Son hâl: küpürler solda renkli yığına toplanır, zemin kapaktaki gibi aydınlık gri stüdyoya döner, rakamlar sağda beyaz. Küpürlerin slayttaki gerçek konumu yığındaki yeridir; kolaj konumu animasyonla verilir (`path`).
- "Taht savaşları" küpürü kullanıcı isteğiyle çıkarıldı. "İkon olmak artık yetmiyor!" haberi bilerek konmadı (lüks sedan satışları ve Çin kaybı hakkında olumsuz ifadeler). Küpürler 144 dpi'de, kendi çözünürlüğünden büyük gösterilmez.

### Metin dili (kullanıcı kuralı)

- Ajansın İngilizce sloganları birebir çevrilmez ("Otomobil sürüyor, Mercedes imzalıyor" gibi başlıklar beğenilmedi). Başlık doğal Türkçe olacak ve olayı tek başına anlatacak; açıklama kim, ne, neden önemli sorularını cevaplayacak.
- 4. slaytta 2026 yukarıda durur (`SMALL_CY`), yazılar altında ferah aralıkla ortalanır.

## 1. Kim, ne için

- Kullanıcı Mercedes-Benz Türkiye'de "140 Yıllık İnovasyon" iletişimi üzerinde çalışıyor. Türkçe yazıyor, samimi bir dil kullanıyor ("kanka").
- İş, 140. yıl iletişim çalışmalarını anlatan **6 slaytlık animasyonlu bir PowerPoint**. Animasyonlar kendiliğinden oynuyor.
- Kullanıcı sonucu her zaman **indirilebilir bir .pptx** olarak istiyor. Önizleme veya web sayfası yetmez.

## 2. Dosyalar: neyin nerede olduğu

Hepsi bu repoda, `claude/vibrant-sagan-go70pm` dalında.

| Dosya | Ne |
|---|---|
| `140_Yil_Inovasyon.pptx` (repo kökü) | Benim yaptığım 6 slaytlık ana deste (son hâli: 11 Aralık). |
| `140_Yil_Devir/kaynaklar/yuklenen_dosyalar/ODMD_140_Years_of_Innovation_Final_Opt3.pptx` | **Kullanıcının kendi final versiyonundan** gönderdiği tek slayt (360° İletişim Stratejisi). Son işin çıkış noktası bu. |
| `ODMD_140_Years_360_Tur.pptx` (repo kökü) | **Şu an üzerinde çalıştığımız dosya.** Opt3 slaytının otomatik "360° tur" animasyonlu hâli. |
| `140_Yil_Devir/kaynaklar/yuklenen_dosyalar/` | Kullanıcının yüklediği orijinaller:<br>• `odmd_2_ilk3slayt.pptx` ve `odmddd3_devam.pptx`: kullanıcının ilk, kendi hazırladığı sunumu, iki parça<br>• `ODMD_140_Years_-_Redesign.pptx`: alt kısmındaki araba-timeline animasyonu 3. slayta taşınan referans<br>• `Media1_bogaz.mp4`: Boğaz'da S-Serisi videosu, 360° çemberinin içindeki video<br>• `Media2.mp4`<br>• `melis_ile_1401.mp4` |
| `140_Yil_Devir/kaynaklar/sohbet_gorselleri/` | Sohbete yapıştırılan görseller:<br>• 1–5: kullanıcının ilk sunumunun ekran görüntüleri<br>• 6: C-Serisi 140<br>• 7: klasik araç kolajı<br>• 8: "Neler mi başardık" ekranı<br>• 9: Halit Bolkan, MB Müzesi önünde<br>• `ic_iletisim_eposta.png`: İç İletişim e-postası<br>• `s_serisi_dunya_promiyeri.webp`: S-Serisi Dünya Prömiyeri |
| `140_Yil_Devir/assets/deck/` | Destede kullanılan tüm kesilmiş görseller, videolar ve kareler:<br>• videolar: `classic.mp4`, `bosphorus.mp4`, `glc_film.mp4`, `kampanya_film.mp4`, `places_full.mp4`, `de_vertical.mp4`, `tile_*.mp4`<br>• araba siluetleri: `car1886…car2026`<br>• fotoğraflar: `c_acikhava`, `c_redcarpet`, `c_stage`, `c_group`, `c_places`, `f_muze_halit`, `f_melis`, `f_kamp1/2`, `de_f_train`, `tile_c200`, `p2_image*` |
| `140_Yil_Devir/assets/360_kartlar/` | 360° turundaki 3:2 fotoğraf kartları: Açıkhava, 140 Places, Doğu Ekspresi, Dijital Kampanya, C 200, İç İletişim, S-Serisi, MB Müzesi. |
| `140_Yil_Devir/scripts/` | Üretim scriptleri (python-pptx 1.0.2):<br>• `build.py` + `anim.py`: ana deste ve animasyon XML yardımcısı<br>• `common.py`: yardımcı fonksiyonlar<br>• `build360_tur.py`: 360° tur<br>İçlerindeki dosya yolları eski oturumun geçici klasörünü gösteriyor; kullanmadan önce yolları bu repo klasörlerine çevir. |

## 3. Ana deste (6 slayt), son durum

1. **Kapak**: "Mercedes-Benz'in 140 Yıllık İnovasyon Yolculuğu"; 1886'dan 2026'ya araç siluetleri.
2. **Manifesto**: "140 yıldır otomobilin tarihini yazıyoruz. Şimdi sıra 360° iletişimde." ve Carl Benz alıntısı.
3. **140 Years of Innovation**: giriş metni. Alt kısımda Redesign dosyasından taşınan araba-timeline animasyonu var (araç 1886'dan 2026'ya gidiyor). Kullanıcının isteği: araç değişimi ve gidiş hızı referanstakiyle birebir aynı olacak.
4. **360° İletişim**: dört grup:
   - 01 Ürün İletişimi & Lansmanlar
   - 02 Marka Deneyimi & İş Birlikleri ("140 Year Festival" ve "Kırmızı Çocuklar Derneği Bağışı" dahil)
   - 03 Medya & Dijital İletişim
   - 04 Müşteri Deneyimi & İç İletişim
   - Arkada akan fotoğraf duvarı var; Halit Bolkan'ın müze fotoğrafı da eklendi.
5. **Neler mi başardık? (KPI)**: sayaçlar ve video kareleri. "Filmi izlemek için tıklayın" özelliği kullanıcının isteğiyle kaldırıldı.
6. **Teşekkürler**: "140 yıl. Ve yolculuk devam ediyor."

Kullanıcı sonra kendi tarafında bu desteden kendi final versiyonunu (Opt3) oluşturdu. Yeni işler onun üzerine ekleniyor.

## 4. Şu anki iş: 360° Tur slaytı (`ODMD_140_Years_360_Tur.pptx`)

Kullanıcının Opt3 slaytı:
- koyu lacivert/gri gradyan arka plan
- Georgia başlık
- dönen iki halka
- ortada daire içinde Boğaz videosu
- 0'dan 360°'ye sayan sayaç
- çemberin etrafında 16 kalem

Benim yaptıklarım (hepsi kullanıcının onayıyla):
- Alttaki fotoğraf şeridi kaldırıldı.
- Orta grup (halkalar, video, noktalar) yaklaşık %80'e küçültüldü ve ortalandı. Kalem yazılarının boyutu aynı kaldı.
- **Otomatik tur:** video başladıktan **3 sn sonra** başlıyor. Saat yönünde, **kalem başına 0,5 sn**. Tıklama yok.
- Her kalemde o kalemin **fotoğraf kartı**, çemberi saran ikinci bir halka üzerinde kendi yerine açılıyor (ortadan dışarı kayarak). Kartlar **ekranda kalıyor**. Yan yana kartlar kısmen üst üste binebilir, ama aynı noktaya yığılmıyor.
- Kart özellikleri:
  - 2,1 × 1,35 inç
  - **ince** (0,5 pt), hafif saydam beyaz çerçeve
  - yumuşak gölge
  - **üzerinde yazı yok**
- **Aktif kalem vurgusu:** kalemin yazısı kalınlaşıp açık turkuaz bir **ışıltı (glow)** alıyor; noktası da parlıyor. Bu vurgu **kartların altında** kalıyor.
- Video ve sayaç Opt3'teki gibi duruyor.

16 kalem, saat yönünde, tepeden başlayarak. ✔ = fotoğrafı var, ✘ = henüz yok, numaralı koyu kart gösteriliyor.

| No | Kalem | Fotoğraf |
|---|---|---|
| 1 | OneWeb/CRM | ✘ |
| 2 | Açıkhava | ✔ |
| 3 | 140 PLACES | ✔ |
| 4 | 140. Yıl Doğu Ekspresi Tren Yolculuğu | ✔ |
| 5 | Dijital Kampanya & iş birlikleri | ✔ (Motorwagen stüdyo karesi) |
| 6 | C 200 4MATIC 140th Year Edition | ✔ |
| 7 | Sektörel medya | ✘ |
| 8 | İç İletişim | ✔ (e-postadan, düşük çözünürlük) |
| 9 | SEO & SEM | ✘ |
| 10 | Şirket Etkinliği | ✘ |
| 11 | Sanat İş Birliği | ✘ |
| 12 | Müşteri & Acente Etkinlikleri | ✘ |
| 13 | S-Serisi Dünya Prömiyeri | ✔ |
| 14 | Klasik Araç Sergileme | ✘ |
| 15 | MB Müzesi Stuttgart | ✔ |
| 16 | Özel İndirimler | ✘ |

**Sıradaki iş:** Kullanıcı eksik fotoğrafları gönderecek. Hangisinin hangi kaleme ait olduğunu söyleyecek. Bazı kalemlerin fotoğrafı hiç olmayacak; onlar numaralı kartla kalabilir. Fotoğraflar gelince numaralı kartın yerine yazısız fotoğraf kartı konacak. Tasarımın geri kalanına dokunulmayacak.

**Açık konu:** Kullanıcı bir ara "videoyu oynatamadım" dedi. Video dosyada duruyor ve otomatik oynatma ayarı hiç değişmedi: 200 ms'de başlıyor, 7,5 sn, sessiz, döngüde. Kullanıcıya hangi programda açtığı soruldu, cevap henüz gelmedi. PowerPoint slayt gösterisinde oynaması gerekir; oynamıyorsa video yeniden yerleştirilmeli.

## 5. Kullanıcının zevki ve kuralları (EN ÖNEMLİ BÖLÜM)

Bunları kullanıcı tek tek söyledi. Bir daha söyletme.

**Tasarım**
- Profesyonel, editoryal ve sinematik bir his isteniyor. Referans tarzlar: "Townhall – AMG GT Comm Deck" ve "ODMD Yeni Elektrikli GLC & GLB Lansmanı" desteleri. Kopya değil, o kalitede olacak.
- **Fotoğrafların üstüne hiçbir şey koyma:** beyaz kutu, etiket, yazı, şerit yok. Kullanıcı bunu "hiçbir şekilde" diye vurguladı ve bunu kendin fark etmen gerektiğini söyledi.
- Bir şeyi öne çıkaracaksan büyük beyaz şekil kullanma; **ışıltı, parlaklık, ince vurgu** kullan.
- Beyaz çerçeveler **ince** olsun.
- **Siyah arka plan istemiyor.** **Kırık beyaz (krem, F4F3F0 gibi) kesinlikle yok.** Beyaz kullanılacaksa saf beyaz (FFFFFF). (Bu kural 2027 sunumunda söylendi ama genel tercih.)
- Ani sert geçişler ve keskin bantlar sevilmiyor ("keskin bant demedim").
- Düşük çözünürlüklü görseli büyütüp bulanık gösterme. Gerekirse görseli daha küçük kullan veya katmanla.
- Görseller "lak diye" konmasın; aralara serpiştirilsin, kreatif yerleşsin.
- 6 slayt korunsun. Yeni slayt ekleyip desteyi dağıtma; bir fikir gerekiyorsa mevcut slayta yerleştir.
- Kaynak slaytlarda neyin ne olduğu yazmıyorsa o görsele açıklama yazma.

**Animasyon**
- Kendiliğinden oynasın, tıklama gerekmesin.
- Hızlı ve dinamik olsun. Kullanıcı yavaş akışları sürekli hızlandırdı (1,3 sn → 0,8 sn → 0,5 sn).
- Arka planda akan görseller çok karanlık ya da çok yavaş olmasın; işler görünsün.

**Çalışma şekli**
- Kullanıcı bir şey istediğinde sadece o değişsin; "başka hiçbir şeyi değiştirme" der.
- Her dosyayı göndermeden önce:
  1. **PowerPoint'te açılacağından emin ol.** Bir keresinde `<a:effectLst>` iki kez yazıldı ve dosya "PowerPoint can't read this" hatası verdi. python-pptx'te `shape.shadow.inherit = False` zaten boş bir `effectLst` ekler; ikincisini ekleme, mevcut olanı kullan.
  2. XML'de tekrar eden çocuk etiketi, yanlış eleman sırası, çakışan `cTn id` ve olmayan şekle giden `spTgt` olup olmadığını kontrol et.
  3. Ekran görüntüsüyle görsel kontrol yap.
- LibreOffice önizlemesi animasyonları ve yazı ışıltısını göstermez. Kullanıcıya bunu belirt; PowerPoint'te oynatılarak test edilmediğini dürüstçe söyle.
- Dosyayı her seferinde aynı isimle, indirilebilir şekilde gönder.

## 6. Teknik notlar

- Slayt 13,333 × 7,5 inç.
- Fontlar:
  - Opt3 slaytı: Georgia ve Arial
  - Benim destem: 'MB Corpo A Title Cond Office' (başlık) ve 'MB Corpo S Text Office (Light)'
- Renkler: lacivert/gri gradyan arka plan; vurgu turkuaz 1F7C84 veya açık turkuaz ışıltı 9FD8E0.
- Animasyon yazımı (bkz. `scripts/anim.py`):
  - Tüm efektler `withEffect` olarak ve id'si 4 olan otomatik başlayan grup içinde yer alır.
  - Mevcut bir slayta eklerken yeni `cTn` id'leri en büyük id + 1'den başlatılır.
  - Yazı içeren şekiller `bldP` ile `bldLst`'e eklenir; mevcut `grpId`'ler korunur.
- 360° turdaki kart yerleşimi:
  - Merkez (6,67; 4,2), yarıçaplar RX 5,3 ve RY 2,54, üs 2,6 olan bir süper-elips.
  - 16 eşit yay aralığı; 1 ile 16 saat 12'ye simetrik.
  - Doğu Ekspresi kartı, uzun yazıyı kapatmasın diye 0,36 inç yukarı alındı.
