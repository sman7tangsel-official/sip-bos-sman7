/**
 * Memproses foto dari kamera HP atau galeri:
 * 1. Mengekstrak informasi waktu perangkat & file lastModified
 * 2. Menghasilkan Base64 File Asli (Raw)
 * 3. Menghasilkan Base64 File Watermark dengan cap identitas sekolah & timestamp
 */
export async function processAuditPhoto(file, metaInfo) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error('Gagal membaca file foto.'));

    reader.onload = (event) => {
      const dataUrlAsli = event.target.result;
      const base64Asli = dataUrlAsli.split(',')[1];

      // Deteksi sumber waktu pengambilan foto secara jujur untuk keperluan audit
      let waktuAmbilPerangkat = '';
      let sumberWaktuAmbil = '';

      if (metaInfo.isLiveCamera) {
        waktuAmbilPerangkat = new Date().toISOString();
        sumberWaktuAmbil = 'KAMERA_LANGSUNG_BROWSER (Waktu Perangkat Klien)';
      } else if (file.lastModified) {
        waktuAmbilPerangkat = new Date(file.lastModified).toISOString();
        sumberWaktuAmbil = 'METADATA_FILE_PERANGKAT (Tidak Terverifikasi Server)';
      } else {
        waktuAmbilPerangkat = 'TIDAK_TERSEDIA';
        sumberWaktuAmbil = 'TIDAK_DIKETAHUI';
      }

      const img = new Image();
      img.onload = () => {
        const canvas = document.createElement('canvas');
        const maxWidth = 1600;
        const scale = img.width > maxWidth ? maxWidth / img.width : 1;
        canvas.width = img.width * scale;
        canvas.height = img.height * scale;

        const ctx = canvas.getContext('2d');
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);

        // Gambar Banner Watermark di bagian bawah foto
        const bannerHeight = Math.max(95, Math.floor(canvas.height * 0.14));
        ctx.fillStyle = 'rgba(15, 23, 42, 0.82)'; // Navy gelap semi-transparan
        ctx.fillRect(0, canvas.height - bannerHeight, canvas.width, bannerHeight);

        // Garis aksen emas
        ctx.fillStyle = '#D97706';
        ctx.fillRect(0, canvas.height - bannerHeight, canvas.width, 4);

        const fontSize = Math.max(13, Math.floor(bannerHeight * 0.18));
        ctx.fillStyle = '#FFFFFF';
        ctx.font = `bold ${fontSize}px sans-serif`;

        const padX = 20;
        const startY = canvas.height - bannerHeight + fontSize + 10;
        const lineGap = fontSize + 6;

        ctx.fillText(`SMAN 7 KOTA TANGERANG SELATAN | SIP-BOS DOCUMENTARY`, padX, startY);
        ctx.font = `${fontSize - 1}px sans-serif`;
        ctx.fillText(`Ref: ${metaInfo.nomorRef} | Jenis: ${metaInfo.jenisFoto} | Lokasi: ${metaInfo.lokasi || '-'}`, padX, startY + lineGap);
        ctx.fillText(`Waktu Perangkat: ${waktuAmbilPerangkat} (${sumberWaktuAmbil})`, padX, startY + lineGap * 2);
        ctx.fillText(`Pengunggah: ${metaInfo.namaPengunggah} (${metaInfo.rolePengunggah})`, padX, startY + lineGap * 3);

        const dataUrlWatermark = canvas.toDataURL('image/jpeg', 0.85);
        const base64Watermark = dataUrlWatermark.split(',')[1];

        resolve({
          base64Asli,
          base64Watermark,
          previewWatermark: dataUrlWatermark,
          mimeType: file.type || 'image/jpeg',
          waktuAmbilPerangkat,
          sumberWaktuAmbil,
          metadataExif: JSON.stringify({
            originalName: file.name,
            fileSize: file.size,
            dimensions: `${img.width}x${img.height}`
          })
        });
      };
      img.src = dataUrlAsli;
    };

    reader.readAsDataURL(file);
  });
}