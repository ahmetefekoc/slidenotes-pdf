# SlideNotes PDF — PPT / PPTX → Orijinal PDF Dönüştürücü

PowerPoint (`.ppt` ve `.pptx`) sunumlarını yazı tipleri, tablolar, grafikler ve sayfa düzeni bozulmadan aslına sadık PDF belgelerine dönüştüren web uygulaması.

## Neden Bozulma Olmaz?

- **LibreOffice Impress Headless Motoru**: `.ppt` (eski ikili OLE2 formatı) ve `.pptx` (OOXML) sunumlarını gerçek ofis motoruyla işler.
- **Office Metrik Uyumlu Yazı Tipleri**: `Carlito` (Calibri), `Caladea` (Cambria) ve `Liberation` (Arial, Times New Roman, Courier New) yazı tipleri ile `fontconfig/30-office-metric-aliases.conf` kuralları sayesinde satır kırılmaları ve metin kutuları kaymaz; Türkçe karakterler (`ğ, ş, ı, İ, ö, ü, ç`) sorunsuz görünür.
- **Kayıpsız (Lossless) PDF Çıktısı**: Varsayılan olarak `UseLosslessCompression=true`, `ReduceImageResolution=false` ve `EmbedStandardFonts=true` seçenekleriyle görseller sıkıştırılmadan ve vektörler bozulmadan dışa aktarılır.
- **İzole İş Profilleri**: Her dönüştürme işi kendi geçici profil klasöründe çalışır; eşzamanlı dönüşümlerde çakışma olmaz ve geçici dosyalar otomatik temizlenir.

## Özellikler

- `.ppt` ve `.pptx` sürükle-bırak & çoklu dosya dönüştürme
- İki kalite modu: **Orijinal (Kayıpsız)** ve **Dengeli (300 DPI)**
- İsteğe bağlı **Konuşmacı notlarını dahil et** ve **PDF/A-2b** arşiv çıkışı
- Sayfa içi canlı **PDF Önizleme** paneli (indirmeden önce doğrulama)
- Birden fazla dosya için **Tümünü ZIP İndir**
- Tek tıkla test için dahili **Örnek sunumla dene** aracı

## GitHub Actions ile Kullanım

### 1. Doğrudan Actions Üzerinden PDF Dönüştürme (`PPT / PPTX → PDF Dönüştür`)
1. GitHub reposunda **Actions → PPT / PPTX → PDF Dönüştür → Run workflow** bölümünü açın.
2. Dönüştürmek istediğiniz `.ppt`/`.pptx` dosyasının direkt linkini (`source_url`) veya repo içindeki klasör/dosya yolunu (`repo_path`) girin (boş bırakırsanız örnek sunum dönüştürülür).
3. Kalite (`lossless` / `balanced`), konuşmacı notları ve `PDF/A-2b` seçeneklerini belirleyip çalıştırın.
4. İşlem tamamlandığında **Artifacts → `SlideNotes-PDF-Output`** altından PDF çıktısını indirin.

### 2. Hazır Docker İmajı (`CI Test & Docker Image`)
Her `main` push'unda LibreOffice dönüştürme testleri çalışır ve hazır Docker imajı GitHub Container Registry'ye yayınlanır:

```bash
docker run -p 3000:3000 ghcr.io/ahmetefekoc/slidenotes-pdf:latest
```

## Docker ile Çalıştırma (Önerilen)

```bash
docker compose up --build
```

Uygulama `http://localhost:3000` adresinde açılır.

## Render / Railway / Fly.io Yayını

Repoda hazır `Dockerfile` ve `render.yaml` bulunur. Render üzerinde **New → Blueprint** ile repoyu bağladığınızda doğrudan yayına alınabilir.

## Yerel Geliştirme (Linux)

```bash
sudo apt-get install -y libreoffice-impress fonts-crosextra-carlito fonts-crosextra-caladea fonts-liberation fonts-dejavu-core poppler-utils
npm install
npm start
```

## Testler

```bash
npm test
```
