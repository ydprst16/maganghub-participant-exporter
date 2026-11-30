# MagangHub Participant Exporter

## Tujuan

Script `maganghub_scraper.py` membantu operator penyelenggara
MagangHub mengambil data profil peserta yang dapat diakses oleh akun
organizer, lalu menyimpannya ke Excel dan JSON untuk kebutuhan
administrasi atau evaluasi seleksi.

## Data yang diekspor

-   Nama peserta
-   Perguruan tinggi, program studi, dan IPK
-   Domisili dan telepon
-   Pengalaman kerja
-   Keahlian dan bahasa
-   Sertifikasi, pelatihan, dan prestasi
-   Status PDDikti, posisi yang dilamar, status lamaran, dan Application
    ID

Data yang tidak tersedia pada profil peserta akan dibiarkan kosong.

## Persiapan

Pastikan komputer operator sudah memiliki Python 3.10 atau lebih baru.
Buka Command Prompt/Terminal pada folder kerja, kemudian jalankan:

``` bash
pip install playwright openpyxl
playwright install chromium
```

Simpan `maganghub_scraper.py.py` di folder kerja operator.

## Cara menjalankan

1.  Jalankan script:

    ``` bash
    python maganghub_scraper.py.py
    ```

2.  Browser Chromium akan terbuka pada halaman login Kemnaker.

3.  Login menggunakan akun resmi operator penyelenggara. Selesaikan OTP
    atau CAPTCHA jika diminta.

4.  Tunggu sampai proses login dan pengalihan halaman selesai, lalu
    kembali ke terminal dan tekan **ENTER**.

5.  Script membuka halaman **Selection** di MagangHub. Tunggu daftar
    peserta selesai dimuat.

6.  Jika daftar menggunakan pagination, buka setiap halaman yang ingin
    disertakan. Jika menggunakan infinite scroll, gulir hingga peserta
    yang diperlukan sudah dimuat.

7.  Setelah selesai memuat daftar, kembali ke terminal dan tekan
    **ENTER** untuk memulai pengambilan detail peserta.

8.  Tunggu sampai proses selesai. Jangan tutup browser atau terminal
    selama proses berjalan.

## Lokasi hasil

Secara bawaan, file hasil disimpan pada **folder kerja saat perintah
Python dijalankan**, bukan selalu folder tempat script berada.

File yang dihasilkan:

-   `maganghub_peserta_YYYYMMDD_HHMMSS.xlsx`
-   `maganghub_peserta_YYYYMMDD_HHMMSS.json`
-   `maganghub_errors_YYYYMMDD_HHMMSS.json` jika ada data yang gagal
    diambil

Untuk menentukan folder khusus, ubah bagian penentuan output pada script
menjadi, misalnya:

``` python
OUTPUT_DIR = Path(r"D:\Data MagangHub\Hasil")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
xlsx_path = OUTPUT_DIR / f"maganghub_peserta_{timestamp}.xlsx"
json_path = OUTPUT_DIR / f"maganghub_peserta_{timestamp}.json"
```

Pada bagian penyimpanan file error, gunakan:

``` python
OUTPUT_DIR / f"maganghub_errors_{timestamp}.json"
```

## Catatan operasional dan keamanan

-   Gunakan hanya akun organizer resmi dan data yang memang menjadi
    kewenangan operator.
-   Hasil ekspor berisi data pribadi peserta. Simpan di lokasi yang
    dibatasi aksesnya dan gunakan hanya untuk tujuan
    penyelenggaraan/seleksi yang sah.
-   Jangan membagikan password, OTP, token Bearer, cookie, atau URL yang
    memuat token.
-   Script tidak melewati OTP, CAPTCHA, atau pembatasan akses.
-   Jumlah peserta yang terambil bergantung pada response daftar yang
    berhasil diamati. Operator perlu memuat halaman/pagination yang
    diperlukan sebelum menekan ENTER.
-   Periksa jumlah data pada file Excel dan file error setelah proses
    selesai. Data kosong atau gagal tidak boleh dianggap sebagai data
    peserta yang tidak memiliki informasi; lakukan pengecekan di
    aplikasi bila diperlukan.
-   Jangan menjalankan pengambilan berulang secara berlebihan. Hentikan
    proses jika aplikasi menampilkan pembatasan atau gangguan.

## Troubleshooting singkat

**Browser masih melakukan redirect setelah login**\
Tunggu hingga proses pengalihan selesai sebelum menekan ENTER. Jika
kembali ke halaman login, jalankan ulang script dan login kembali.

**Application ID terdeteksi 0**\
Pastikan daftar peserta sudah tampil dan halaman/pagination yang
diperlukan sudah dibuka. Script hanya mendeteksi ID dari response
GraphQL yang diamati selama halaman digunakan.

**Ada peserta yang gagal diambil**\
Periksa file `maganghub_errors_*.json`, pastikan sesi login masih aktif,
lalu coba kembali seperlunya.

------------------------------------------------------------------------

Dokumen ini merupakan panduan penggunaan teknis bagi operator. Ikuti
ketentuan internal penyelenggara dan kebijakan perlindungan data peserta
yang berlaku.
