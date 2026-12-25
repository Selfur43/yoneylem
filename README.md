# 6.4 Iki asamali yoneylen arastirmasi uygulamasi

## GitHub / Streamlit Community Cloud
1. `app.py`, `model.py`, `requirements.txt` ve ornek `.xlsx` dosyasini ayni GitHub deposuna koyun.
2. Streamlit Community Cloud'da depoyu secin; giris dosyasi `app.py`.
3. Uygulamaya Excel'i yukleyin ve **Modeli coz** secin.
4. Plan, malzeme, kapasite ve lot cizelgesini Excel olarak indirin.

## Sinirlar (kritik)
Bu uygulama **Word'deki denklemlerin birebir dogrulanmis matematiksel esdegeri degildir**. MILP planlama ve CP-SAT cizelgeleme iskeletini gercek cozuculerle uygular. Asagidaki farklar kapatilmalidir:
- Gecikme yasinin FIFO ayrisimi ve `L_itd` degiskeni tam modellenmedi; yas cezasinin yaklasimi kullanildi.
- Iki asama arasinda kesit, kanitlanmis fiziksel kapasite kesiti degil; ihtiyatli hedef azaltma kuralidir.
- CP-SAT lot miktarlarini ilk asama hedefinden sabit turetir; eksik hedef karar degiskeni optimize edilmez.
- Sira bagimli `s_ij kh` matrisi mevcut olsa da ikinci asamada sabit 55 dakika capraz-urun ayari kullanilir.
- `w_khlθ` ayrik zaman aktivite degiskeni yerine optional interval ve cumulative/no-overlap esitligi kullanilir.
- `M_B`, `M_L`, `M_U` agirliklarinin leksikografik onceligi matematiksel olarak garanti edilmez.
- Excel'in orijinal `GIRDI_MERKEZI` ile yeni parametre sayfalari arasindaki cakismalar otomatik uzlastirilmaz; yeni sayfalar esas alinir.
- Bu senaryo sentetiktir; tesis icin dogrulanmis parametreler ve kabul testleri gerekir.

## Komutlar
`pip install -r requirements.txt`
`streamlit run app.py`

## Test
`python smoke_test.py`

## 25.12.2026 veri uyum guncellemesi
- ornek_veri.xlsx: yuklenen calisma kitabinin GIRDI_MERKEZI ile MATERIAL_MASTER, MATERIAL_RECEIPTS ve BOM_FULL sayfalari uzlastirildi.
- Test senaryosu: Aşama 1 ve H1-H4 Aşama 2 icin OPTIMAL sonuc.
- UYARI: Word 6.4 (1)-(20) denklemleriyle birebir matematiksel esdegerlik iddia edilmez. Yasa bagli backlog, tam sira bagimli hazirlik, zaman indeksli w ve eksik hedef u kararinin tam optimizasyonu halen farklidir. Matematiksel modeldeki tanim belirsizlikleri de giderilmelidir.

## Denklem bazli denetim ve ek test
- `equation_audit.py`: Word (1)-(20) denklem kapsami ve bilinen farklar.
- `validation_test.py`: Yuklenen ornek Excel ile cozum, lot sureleri ve pozisyon cakismama kontrolu.
- `python validation_test.py` ile calistirilir.

**ONEMLI:** Bu paket Word'deki 20 denklemin birebir nihai modeli olarak onaylanmamistir.
Ozellikle yas bazli gecikme kohortlari, serbest lot miktari q_b, U_i ceza optimizasyonu,
secili ardisik lotlarin tam sira-bagimli hazirligi, zaman indeksli w_khl_theta ve
matematiksel olarak kanitlanmis iki-asamali geri besleme tamamlanmamistir.
Bu eksikler giderilmeden gercek fabrika planlama kararlari icin kullanilmamalidir.


### Son guncelleme ve dogruluk siniri
- Sabit 55 dakikalik gecis kaldirildi; SEQ_SETUP tablosundan urun gecis yonu, secili kalip ve makine bazinda sure alinir.
- Bu paket Word 6.4 denklemlerinin tamamiyla birebir matematiksel esdegerlik iddia ETMEZ. Yas bazli gecikme kohortlari, degisken lot buyuklugu q_b, optimize edilen U_i, zaman indeksli w ve kanitlanmis geri besleme kesmeleri eksiktir.
- Ornek veri sentetiktir; kullanicinin orijinal Excel parametreleri uygulanamaz olabilir.


### Yas bazli gecikme (bu surum)
`model.py` Stage 1 icinde `L_{i,origin,t}` (kalan siparis), `F_{i,origin,t}` (karsilanan siparis), FIFO gecis ikilileri, toplam `B_it` baglantisi ve `BACKLOG_AGE` tablosundan yas cezasi uygulanir. Baslangic gecikmesi H1 icin 2 haftalik kabul edilir; farkli baslangic yaslari icin Excel veri sozlesmesi genisletilmelidir. Streamlit sonuclarinda `Gecikme_Yas` sayfasi bulunur. Bu guncelleme diger model eksiklerini gidermez.

### q_b degisken lot miktari guncellemesi
- `stage2()` her lot icin tamsayili `q_<lot>` CP-SAT karar degiskeni olusturur.
- `MOLD_MASTER` min/max lot sinirlari yalniz secilen kalip atamasina uygulanir.
- `CURE_TIME` sureleri secilen makineye gore `ceil(q_b * tau_ih)` olarak hesaplanir (tau 0.001 dakika hassasiyetine yuvarlanir).
- Her urun-hafta icin lot miktarlari toplami birinci asama uretim hedefine esittir.
- Lot slot sayisi hala hedef / maksimum kalip kapasitesinden onceden uretilir. `U_i`, zaman indeksli `w` ve geri besleme icin Word modelinin tam esdegerligi henuz kanitlanmamistir.
- `python test_q.py` ile q_b sinirlari, miktar dengesi ve sureleri dogrulanir.
