# Pipeline data formasi CPNS SSCASN

Pipeline ini mengambil daftar event dan data formasi dari API publik yang
digunakan halaman [Daftar Formasi SSCASN](https://sscasn.bkn.go.id/daftar-formasi/).
Data diunduh per event, tanpa otomasi browser atau scraping HTML, karena halaman
memuat daftar lengkapnya dari endpoint JSON.

## Menjalankan

Pipeline memerlukan Python 3.9+ dan paket `openpyxl`. Dashboard memerlukan
`pandas` dan `streamlit`; seluruh dependensi dapat dipasang sekaligus:

```powershell
python -m pip install -r requirements.txt
```

```powershell
python .\cpns_pipeline.py
```

## Dashboard analisis formasi

Dashboard lokal berbasis Streamlit membaca workbook Excel dari folder `data\`.
Instal dependensi dari `requirements.txt`, lalu jalankan:

```powershell
python -m streamlit run .\dashboard.py
```

Path workbook dapat diubah dari sidebar dashboard. Dashboard menampilkan
ringkasan instansi, kuota, rentang penghasilan, lokasi, kualifikasi pendidikan,
dan persyaratan rinci untuk formasi yang dipilih. Waktu update ditampilkan dari
sheet **Ringkasan** pada workbook. Kuota dan penghasilan bukan prediksi peluang
kelulusan; jumlah pelamar dan persaingan aktual tidak tersedia di data.

Untuk memakai workbook terbaru, arahkan field path di sidebar ke file Excel
yang diinginkan. Google Drive dapat menyinkronkan folder dashboard dan data,
tetapi aplikasi Streamlit tetap perlu dijalankan di komputer atau dideploy ke
layanan hosting.

Default hanya menyimpan formasi CPNS. Untuk jenis pengadaan lain atau semua jenis:

```powershell
python .\cpns_pipeline.py --jenis-pengadaan PPPK
python .\cpns_pipeline.py --jenis-pengadaan semua
```

Untuk membatasi ke satu event, gunakan ID event yang ditampilkan endpoint daftar
event. Opsi lain:

```powershell
python .\cpns_pipeline.py --event-id <ID_EVENT>
python .\cpns_pipeline.py --output-dir .\hasil --delay 1.5
```

## Keluaran

Setiap eksekusi membuat empat file bertimestamp di folder `data\` (atau folder
yang diberikan lewat `--output-dir`):

- `formasi_*.xlsx`: workbook Excel ternormalisasi dengan sheet **Formasi**,
  **Pendidikan**, **Persyaratan**, dan **Ringkasan**.
- `formasi_*.json`: data formasi lengkap, termasuk persyaratan bertingkat.
- `formasi_*.csv`: kolom formasi; persyaratan disimpan sebagai JSON dalam satu sel.
- `ringkasan_*.json`: jumlah record dan kebutuhan, diringkas per event, instansi,
  jenis pengadaan, dan jenis formasi.

Di sheet **Formasi**, satu baris mewakili satu record; kolom pendidikan dan
persyaratan yang berulang dipindahkan ke sheet terpisah. Hubungkan tabel melalui
`Formasi.id` ke `Pendidikan.formasi_id` atau `Persyaratan.formasi_id`. Satu baris
di **Pendidikan** mewakili satu pilihan pendidikan; satu baris di **Persyaratan**
mewakili satu persyaratan. Header dan filter tersedia di tiap sheet data.
Sheet **Ringkasan** berisi total kebutuhan serta agregasi per kategori. JSON dan
CSV mentah tetap disediakan untuk kompatibilitas dan pemrosesan lanjutan.

Saat pipeline berjalan, terminal menampilkan status setiap tahap dan progres
baris tiap 1.000 record. Tahap penyimpanan XLSX menampilkan status mulai dan
selesai; selama kompresi workbook, tidak ada persentase progres dari pustaka Excel.

`jumlah` menunjukkan total kebutuhan pada satu record, sehingga ringkasan total
mengakumulasikan nilai tersebut—bukan menghitung banyaknya record sebagai kuota.

## Catatan operasional

- Endpoint dan skema API dapat berubah; kegagalan API dilaporkan, bukan dianggap
  sebagai hasil kosong.
- Permintaan dilakukan berurutan dengan jeda 1 detik antar-event. Error jaringan
  dan HTTP sementara dicoba ulang secara terbatas, dengan menghormati header
  `Retry-After`.
- Gunakan data untuk analisis, validasi informasi penting ke situs resmi, dan
  jangan membebani layanan dengan menjalankan banyak salinan pipeline bersamaan.

## Airflow Docker

DAG berada di `D:\belajar\data engineer\dags\cpns_formasi_dag.py`, dipicu manual
dari Airflow UI, dan menulis file ke `D:\belajar\analisa cpns\data`. Compose
Airflow memetakan folder DAG tersebut ke container dan memasang `openpyxl` pada
image. Setelah perubahan Compose atau Dockerfile, terapkan konfigurasi dengan:

```powershell
docker compose --project-directory "<AIRFLOW_PROJECT>" `
  --env-file "<AIRFLOW_PROJECT>\.env" `
  -f "<AIRFLOW_PROJECT>\docker\docker-compose-airflow.yml" `
  up -d --no-deps --build scheduler webserver
```

Ganti `<AIRFLOW_PROJECT>` dengan folder `mini_project_1` Airflow Anda.

Jalankan pengujian lokal dengan:

```powershell
python -m unittest discover -s tests -v
```
