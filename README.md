# Akuisisi Barang Bukti Elektronik (BE) — Dead Acquisition / Forensic Disk Imaging

Panduan *copy-paste* PowerShell + FTK Imager untuk akuisisi **dead / off** (media sudah terlepas dan tidak menyala) pada media penyimpanan seperti flashdisk atau disk: identifikasi, *write protection*, **physical imaging RAW/DD dan E01**, **logical acquisition AD1**, verifikasi hash bertingkat, pemeriksaan awal, serta salinan Master/Working dan verifikasinya.

> **Cara pakai singkat:** jalankan Langkah 1 s.d. 13 **berurutan**, di **satu jendela PowerShell yang sama** (jangan ditutup). Blok kode cukup di-*copy* utuh, di-*paste* ke PowerShell, lalu tekan **Enter**. Langkah yang dikerjakan di **FTK Imager** (GUI) ditandai 🖱️ dan disajikan sebagai tabel isian.

| Identitas dokumen | |
|---|---|
| Penyusun | Direktorat Penelusuran dan Pengamanan Aset |
| Jenis akuisisi | *Dead acquisition* — media sudah terlepas dan tidak menyala (*off*) |
| Sumber materi | Modul 2B Praktikum Forensic Disk Imaging (Program Pelatihan Forensik Digital) |
| Acuan kompetensi | SKKNI Kepmenaker No. 47 Tahun 2022 (Forensik Digital), Unit 007 dan 011 |
| Skenario contoh | Perkara **DF-001**, barang bukti **BE-003-USB01** |
| Seri panduan | [AkuisisiBE](https://github.com/FraimDinan/AkuisisiBE) — *live response* · [AkuisisiDisk](https://github.com/FraimDinan/AkuisisiDisk) — *dead acquisition / disk imaging* |
| Versi | 1.2 — 3 Desember 2026 (penyeragaman format seri; perbaikan hasil uji) |

---

## Daftar Isi

1. [Prinsip Dasar](#prinsip-dasar)
2. [Arti Label & Simbol](#arti-label--simbol)
3. [Skenario Latihan DF-001](#skenario-latihan-df-001)
4. [Persiapan](#persiapan)
5. [Langkah 1 — Buka PowerShell sebagai Administrator](#langkah-1--buka-powershell-sebagai-administrator)
6. [Langkah 2 — Isi Variabel Perkara & Fungsi Bantu](#langkah-2--isi-variabel-perkara--fungsi-bantu)
7. [Langkah 3 — Buat Struktur Folder & Mulai Perekaman](#langkah-3--buat-struktur-folder--mulai-perekaman)
8. [Langkah 4 — Hash Tools (FTK Imager)](#langkah-4--hash-tools-ftk-imager)
9. [Langkah 5 — Write Protection (Sebelum Media Sumber Dihubungkan)](#langkah-5--write-protection-sebelum-media-sumber-dihubungkan)
10. [Langkah 6 — Hubungkan & Identifikasi Media Sumber](#langkah-6--hubungkan--identifikasi-media-sumber)
11. [Langkah 7 — Physical Imaging RAW/DD](#langkah-7--physical-imaging-rawdd)
12. [Langkah 8 — Physical Imaging E01](#langkah-8--physical-imaging-e01)
13. [Langkah 9 — Logical Acquisition AD1](#langkah-9--logical-acquisition-ad1)
14. [Langkah 10 — Pemeriksaan Awal & Ekspor File](#langkah-10--pemeriksaan-awal--ekspor-file)
15. [Langkah 11 — Hash Manifest](#langkah-11--hash-manifest)
16. [Langkah 12 — Salinan Master & Working + Verifikasi](#langkah-12--salinan-master--working--verifikasi)
17. [Langkah 13 — Finalisasi](#langkah-13--finalisasi)
18. [Referensi Cepat: Format & Verifikasi](#referensi-cepat-format--verifikasi)
19. [Struktur Hasil Akhir](#struktur-hasil-akhir)
20. [Formulir](#formulir)
21. [Pemecahan Masalah](#pemecahan-masalah)
22. [Perubahan dari Skrip Asli](#perubahan-dari-skrip-asli)
23. [Evaluasi & Knowledge Check](#evaluasi--knowledge-check)
24. [Dasar Hukum & Standar](#dasar-hukum--standar)

---

## Prinsip Dasar

| Prinsip | Penerapan dalam panduan ini |
|---|---|
| **Write protection lebih dulu** (aspek kritis Unit 011, KUK 1.5) | Write blocker **dipasang dan aktif sebelum** media sumber dihubungkan. Tanpa itu Windows dapat menulis ke sumber, misalnya metadata volume, *System Volume Information*, atau prompt *format/repair*. |
| **Cakupan yang tepat** | *Physical imaging* (RAW/E01) mengambil **seluruh blok yang dapat diakses**, termasuk tabel partisi, *slack*, dan *unallocated*. *Logical* (AD1) hanya mengambil objek terpilih. |
| **Integritas (keutuhan)** | Verifikasi bertingkat: **hash akuisisi** (sumber vs aliran data image), **hash kontainer** (tiap file/segmen), dan **hash salinan** (Original vs Master vs Working). Algoritma utama **SHA-256**, ditambah MD5/SHA-1 bawaan FTK. |
| **Verifikasi independen** | Hash aliran data RAW dihitung ulang dengan PowerShell (.NET), **di luar FTK**, lalu dibandingkan otomatis dengan hash akuisisi yang dilaporkan FTK. E01 dibandingkan silang terhadap RAW. |
| **Dapat diaudit (*auditability*)** | Sesi direkam (`Start-Transcript`), setiap aktivitas dicatat bertimestamp lokal dan UTC ke `acquisition_log.csv`, dan laporan FTK disimpan utuh. |
| **Dapat diulang (*repeatability*)** | Versi dan hash FTK Imager, parameter imaging, identitas media, dan konfigurasi write blocker dicatat, sehingga pemeriksa lain dapat mengulang dan menilai proses yang sama. |
| **Preservasi** | Master (arsip, akses terbatas) dan Working (pemeriksaan), keduanya diverifikasi hash. Media asli dikembalikan ke *custodian* dan tercatat di *Chain of Custody*. |

> ⚠️ **Batas pembuktian yang wajib dipahami dan dicatat di Berita Acara:**
> * *Hash match* membuktikan **kesamaan data** antar-objek yang dibandingkan. Hash match **tidak** membuktikan bahwa tidak ada *read error*, bahwa seluruh kejadian benar, atau siapa pelakunya.
> * `IsReadOnly = True` di PowerShell **bukan** bukti tunggal efektivitas *hardware write blocker*. Efektivitas dibuktikan dengan **uji validasi** write blocker pada media uji, bukan pada BE.
> * File berstatus *deleted* **tidak dijamin** dapat dipulihkan utuh, karena isinya bisa sudah tertimpa (*overwrite*) atau dibersihkan oleh TRIM pada SSD.
> * MD5 dan SHA-1 sudah memiliki serangan *collision* yang dipublikasikan (MD5: Wang dkk., 2004; SHA-1: Stevens dkk./*SHAttered*, 2017). Karena itu **SHA-256** (NIST FIPS 180-4) dipakai sebagai nilai utama, sedangkan MD5/SHA-1 tetap dicatat untuk kompatibilitas laporan FTK dan laboratorium.

---

## Arti Label & Simbol

Label dan simbol berikut dipakai seragam di seluruh seri panduan akuisisi. Tidak semua label muncul di setiap panduan.

| Label di PowerShell | Warna | Arti | Tindakan |
|---|---|---|---|
| `[OK]` | Hijau | Pemeriksaan/langkah berhasil | Lanjutkan |
| `[STOP]` | Merah | Syarat tidak terpenuhi | **Jangan lanjut** sebelum diperbaiki |
| `[PERINGATAN]` | Kuning | Ada hal yang perlu diperhatikan, proses masih bisa lanjut | Periksa, lalu catat di Berita Acara |
| `[GAGAL]` | Merah | Satu item gagal diambil, proses tetap berjalan | Catat pesan error-nya |
| `[LEWATI]` | Kuning | Item tidak tersedia/nonaktif di sistem tersebut | Catat di Berita Acara |
| `[INFO]` | Cyan | Informasi pendukung | Baca dan catat bila relevan |
| `[LOG]` | Cyan | Aktivitas tercatat ke log akuisisi | — |
| `MATCH` / `MISMATCH` | Hijau / Merah | Nilai hash sama / berbeda | `MISMATCH`: jangan hapus/timpa hasil; periksa & dokumentasikan |

| Simbol | Arti |
|---|---|
| ✏️ | Ubah isian sebelum blok dijalankan |
| ✅ | Checkpoint: syarat untuk lanjut ke langkah berikutnya |
| ⏳ | Proses memerlukan waktu; jangan diganggu |
| 📝 | Catat nilai/hasil di Berita Acara |
| ⚠️ | Keterbatasan atau risiko yang wajib dipahami |
| 🔴 | Aspek kritis penilaian/pembuktian |
| 🔒 | Data rahasia; batasi akses |
| 💡 | Tips |
| 📌 | Catatan penting tentang artefak |
| 🖱️ | Langkah dikerjakan di aplikasi GUI (bukan PowerShell) |

---

## Skenario Latihan DF-001

| Item | Keterangan |
|---|---|
| **Dugaan** | Penyalinan dokumen internal perusahaan tanpa izin |
| **Objek** | Flashdisk **BE-003-USB01**, ditemukan bersama laptop BE-003, sudah terlepas, FAT32 (atau sesuai dataset) |
| **Dataset** | `Documents`, `Images`, `Notes` (semua fiktif). Beberapa file sengaja dihapus, mis. `confidential.txt`, `draft_laporan.pdf`, `backup_data.zip` |
| **Peran peserta** | *Digital Evidence First Responder*: **akuisisi dan preservasi**, bukan menyimpulkan pelaku |
| **Target** | RAW dan E01 terverifikasi, AD1 dari image RAW, laporan, Master/Working copy |

**Pemetaan SKKNI Unit 011 (J.62FDG00.011.1):**

| KUK | Kriteria (ringkas) | Langkah di panduan ini |
|---|---|---|
| 1.1–1.2 | Akuisisi non-volatile; pastikan kondisi *off* | Persiapan, Langkah 6 |
| 1.3–1.4 | Identitas media; alternatif bila media tidak dapat dilepas | Langkah 6, Formulir |
| 1.5 | Pemasangan *write-protect* | **Langkah 5** (aspek kritis) |
| 2.1 | Imaging dengan *tools* tervalidasi | Langkah 4, 7, 8 |
| 2.2 | Verifikasi dengan hash atau yang setara | Langkah 7b, 8b, 11 |
| 2.3–2.4 | Penyimpanan aman; salinan sesuai kebutuhan | Langkah 12, 13 |

---

## Persiapan

**Workstation forensik**

- [ ] Windows 10/11, RAM ≥ 8 GB disarankan, **hak Administrator**.
- [ ] **FTK Imager** (Exterro/AccessData) terinstal. Hash SHA-256 `FTK Imager.exe` dan versinya **sudah dicatat di kantor/lab** sebagai rujukan.
- [ ] PowerShell 5.1 atau 7.x (bawaan Windows sudah cukup).

**Media**

- [ ] **Media sumber**: flashdisk atau virtual disk latihan 1 GB (maksimal 4 GB setelah diuji).
- [ ] **Media tujuan**: disk **terpisah**, kosong ≥ **32 GB**, file system **NTFS/exFAT**. FAT32 **tidak bisa** menyimpan file ≥ 4 GiB, sehingga RAW satu file dari sumber 4 GB bisa gagal.
- [ ] Perkiraan kebutuhan ruang ≈ **4 × kapasitas sumber** + cadangan: RAW (1×) + E01 (≤ 1×) + Master E01 (≤ 1×) + Working E01 (≤ 1×) + AD1 + laporan.

**Proteksi & administrasi**

- [ ] *Hardware write blocker* yang sesuai *interface* (USB/SATA/NVMe), **sudah divalidasi** pada media uji (bukan pada BE). Catat merek, model, firmware.
- [ ] Kamera, label BE, kantong/segel, formulir identifikasi BE, laporan akuisisi, *Chain of Custody*.
- [ ] Dataset dan *image* cadangan (RAW/E01/AD1 terverifikasi beserta hash rujukan) untuk antisipasi media rusak atau waktu habis.

**Topologi akuisisi:**

```
[ Media sumber ] ──► [ Write blocker ] ──► [ Workstation: FTK Imager + PowerShell ] ──► [ Media tujuan ]
  BE-003-USB01        aktif SEBELUM           baca saja dari sumber                     RAW, E01, AD1,
  (dilindungi)        koneksi                                                           hash, log (dapat ditulis)
```

**Sebelum mengetik apa pun:**

1. Pastikan **kewenangan** (surat perintah atau otorisasi praktikum) dan ruang lingkup.
2. Foto BE dari beberapa sisi; catat merek, model, *serial number*, kapasitas, *interface*, kondisi fisik, dan status terlepas.
3. **Jangan** hubungkan media sumber dulu. Hubungkan **media tujuan** saja dan catat huruf drive-nya (mis. `E:`).

---

## Langkah 1 — Buka PowerShell sebagai Administrator

Tekan **Win + X** → **Windows PowerShell (Admin)** / **Terminal (Admin)** → klik **Yes** pada UAC.

> Hak Administrator **wajib**: FTK Imager memerlukannya untuk membaca *physical drive*, dan `Get-Disk`/`mountvol` memerlukannya untuk identifikasi dan pengaturan *automount*.
> FTK Imager yang nanti dibuka **dari jendela ini** (Langkah 7) ikut berjalan sebagai Administrator.

---

## Langkah 2 — Isi Variabel Perkara & Fungsi Bantu

### 2a. Variabel & pemeriksaan awal

> ✏️ **Ubah 4 baris pertama** sesuai perkara, lalu copy-paste seluruh blok.

```powershell
# ======== UBAH SESUAI PERKARA ========
$DestDrive = "E:"                         # media TUJUAN (BUKAN media bukti!)
$CaseID    = "DF-001"                     # nomor perkara / LP
$BEID      = "BE-003-USB01"               # nomor barang bukti
$Examiner  = "NAMA / PANGKAT / NRP"       # identitas pemeriksa
# =====================================

$Case = "$DestDrive\$CaseID\$BEID"
$FTKExe = @(
  "C:\Program Files\AccessData\FTK Imager\FTK Imager.exe",
  "C:\Program Files\Exterro\FTK Imager\FTK Imager.exe",
  "C:\Program Files (x86)\AccessData\FTK Imager\FTK Imager.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1

# --- Pemeriksaan awal ---
$IsAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($IsAdmin) { Write-Host "[OK] Berjalan sebagai Administrator" -ForegroundColor Green } else { Write-Host "[STOP] Bukan Administrator! Tutup & buka ulang PowerShell (Admin)." -ForegroundColor Red }
if (Test-Path "$DestDrive\") { Write-Host "[OK] Media tujuan ditemukan: $DestDrive" -ForegroundColor Green } else { Write-Host "[STOP] Drive $DestDrive tidak ditemukan!" -ForegroundColor Red }
if ($env:SystemDrive -eq $DestDrive) { Write-Host "[PERINGATAN] Media tujuan = drive sistem workstation. Modul mensyaratkan disk tujuan terpisah." -ForegroundColor Yellow }
$DestVol = Get-Volume -DriveLetter $DestDrive.TrimEnd(':') -ErrorAction SilentlyContinue
if ($DestVol.FileSystem -in 'NTFS','exFAT','ReFS') { Write-Host "[OK] File system tujuan: $($DestVol.FileSystem)" -ForegroundColor Green } else { Write-Host "[STOP] File system tujuan '$($DestVol.FileSystem)' tidak disarankan (FAT32 maks. 4 GiB per file)." -ForegroundColor Red }
$FreeBytes = (Get-PSDrive $DestDrive.TrimEnd(':')).Free
if ($FreeBytes -ge 32GB) { Write-Host ("[OK] Ruang kosong tujuan: {0:N2} GB" -f ($FreeBytes/1GB)) -ForegroundColor Green } else { Write-Host ("[PERINGATAN] Ruang kosong hanya {0:N2} GB (< 32 GB). Cek lagi di Langkah 6." -f ($FreeBytes/1GB)) -ForegroundColor Yellow }
if ($FTKExe) { Write-Host "[OK] FTK Imager: $FTKExe (versi $((Get-Item $FTKExe).VersionInfo.ProductVersion))" -ForegroundColor Green } else { Write-Host "[STOP] FTK Imager.exe tidak ditemukan. Isi manual: `$FTKExe = 'C:\...\FTK Imager.exe'" -ForegroundColor Red }
if (Test-Path $Case) { Write-Host "[PERINGATAN] Folder $Case sudah ada. Untuk akuisisi baru gunakan folder kasus baru (abaikan jika sedang melanjutkan sesi)." -ForegroundColor Yellow }
```

✅ Lanjut **hanya jika** tidak ada `[STOP]`.

### 2b. Fungsi bantu

Blok ini hanya **mendefinisikan** fungsi, belum menjalankan apa pun. Copy-paste seluruhnya.

```powershell
# Catat aktivitas ke acquisition_log.csv (waktu lokal + UTC)
function Write-AcqLog {
    param([string]$Aktivitas, [string]$Hasil = "")
    $log = "$Case\01_Documentation\acquisition_log.csv"
    [PSCustomObject]@{
        WaktuLokal = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss zzz')
        WaktuUTC   = (Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss')
        Petugas    = $Examiner
        Aktivitas  = $Aktivitas
        Hasil      = $Hasil
    } | Export-Csv $log -Append -NoTypeInformation -Encoding UTF8
    Write-Host "[LOG] $Aktivitas $Hasil" -ForegroundColor Cyan
}

# Hash ALIRAN DATA utuh dari satu/lebih file segmen (dibaca berurutan) -> MD5, SHA1, SHA256 sekaligus
function Get-StreamHash {
    param([string[]]$Files)
    $h = [ordered]@{
        MD5    = [System.Security.Cryptography.MD5]::Create()
        SHA1   = [System.Security.Cryptography.SHA1]::Create()
        SHA256 = [System.Security.Cryptography.SHA256]::Create()
    }
    $grand = ($Files | ForEach-Object { (Get-Item $_).Length } | Measure-Object -Sum).Sum
    $buf = New-Object byte[] (4MB); [long]$total = 0; $i = 0
    foreach ($f in $Files) {
        $fs = [System.IO.File]::OpenRead($f)
        try {
            while (($n = $fs.Read($buf, 0, $buf.Length)) -gt 0) {
                foreach ($alg in $h.Values) { [void]$alg.TransformBlock($buf, 0, $n, $null, 0) }
                $total += $n; $i++
                if ($i % 16 -eq 0 -and $grand -gt 0) { Write-Progress -Activity "Hash aliran data" -Status (Split-Path $f -Leaf) -PercentComplete ([math]::Min(100, $total * 100 / $grand)) }
            }
        } finally { $fs.Close() }
    }
    Write-Progress -Activity "Hash aliran data" -Completed
    $out = [ordered]@{ Bytes = $total }
    foreach ($k in $h.Keys) {
        [void]$h[$k].TransformFinalBlock($buf, 0, 0)
        $out[$k] = ([BitConverter]::ToString($h[$k].Hash) -replace '-', '')
    }
    [PSCustomObject]$out
}

# Baca hash akuisisi & status verifikasi dari laporan teks FTK Imager (*.txt)
function Get-FtkReport {
    param([string]$ReportPath)
    $t = Get-Content $ReportPath -Raw
    $g = { param($p) $m = [regex]::Match($t, $p); if ($m.Success) { $m.Groups[1].Value.Trim() } else { "" } }
    [PSCustomObject]@{
        Laporan          = Split-Path $ReportPath -Leaf
        MD5              = (& $g 'MD5 checksum:\s*([0-9a-fA-F]{32})').ToUpper()
        SHA1             = (& $g 'SHA1 checksum:\s*([0-9a-fA-F]{40})').ToUpper()
        SHA256           = (& $g 'SHA-?256 checksum:\s*([0-9a-fA-F]{64})').ToUpper()
        JumlahVerified   = ([regex]::Matches($t, '(?i):\s*verified')).Count
        AkuisisiMulai    = & $g '(?im)Acquisition started:\s*(.+)$'
        AkuisisiSelesai  = & $g '(?im)Acquisition finished:\s*(.+)$'
        BadBlock         = & $g '(?im)^\s*(.*bad (?:block|sector).*)$'
    }
}

# Baca 8 byte awal file -> tipe berdasarkan signature, cocokkan dengan ekstensi
function Get-FileSignature {
    param([string]$Path)
    $fs = [System.IO.File]::OpenRead($Path)
    try { $b = New-Object byte[] 8; $n = $fs.Read($b, 0, 8) } finally { $fs.Close() }
    $hex = if ($n -gt 0) { ($b[0..($n - 1)] | ForEach-Object { $_.ToString('X2') }) -join ' ' } else { "" }
    $tipe = switch -Regex ($hex) {
        '^25 50 44 46 2D'          { 'PDF' }
        '^FF D8 FF'                { 'JPEG' }
        '^89 50 4E 47 0D 0A 1A 0A' { 'PNG' }
        '^50 4B 03 04'             { 'ZIP/OOXML' }
        '^D0 CF 11 E0 A1 B1 1A E1' { 'OLE2' }
        '^47 49 46 38'             { 'GIF' }
        '^4D 5A'                   { 'MZ (Windows executable)' }
        default                    { 'Tidak dikenali' }
    }
    $map = @{ pdf='PDF'; jpg='JPEG'; jpeg='JPEG'; png='PNG'; gif='GIF'; zip='ZIP/OOXML'; docx='ZIP/OOXML'; xlsx='ZIP/OOXML'; pptx='ZIP/OOXML'; doc='OLE2'; xls='OLE2'; ppt='OLE2'; exe='MZ (Windows executable)'; dll='MZ (Windows executable)' }
    $ext = [IO.Path]::GetExtension($Path).TrimStart('.').ToLower()
    $sesuai = if ($map.ContainsKey($ext)) { if ($map[$ext] -eq $tipe) { 'SESUAI' } else { 'TIDAK SESUAI' } } else { 'Tidak ada acuan' }
    [PSCustomObject]@{ Hex = $hex; Tipe = $tipe; Kesesuaian = $sesuai }
}
Write-Host "[OK] Fungsi bantu siap: Write-AcqLog, Get-StreamHash, Get-FtkReport, Get-FileSignature" -ForegroundColor Green
```

> 💡 Jika jendela PowerShell tidak sengaja tertutup: buka lagi sebagai Admin, jalankan ulang **Langkah 2a dan 2b** (serta baris `$SourceDisk = ...` dari Langkah 6b bila sudah sampai sana), lalu mulai transkrip baru dengan `Start-Transcript -Path "$Case\01_Documentation\transcript_lanjutan_$(Get-Date -Format 'yyyyMMdd_HHmmss').txt"` dan lanjutkan dari langkah terakhir yang belum selesai. **Catat kejadian ini di Berita Acara.**

---

## Langkah 3 — Buat Struktur Folder & Mulai Perekaman

```powershell
$Folders = "01_Documentation","02_RAW","03_E01","04_AD1","05_Hash","06_Exported_Files"
foreach ($f in $Folders) { New-Item -ItemType Directory -Path "$Case\$f" -Force | Out-Null }

# Rekam seluruh sesi (audit trail)
$TranscriptPath = "$Case\01_Documentation\transcript_$(Get-Date -Format 'yyyyMMdd_HHmmss').txt"
Start-Transcript -Path $TranscriptPath

# Catatan identitas akuisisi
@"
=== INFORMASI AKUISISI (DEAD ACQUISITION) ===
Nomor Perkara       : $CaseID
Nomor BE            : $BEID
Pemeriksa           : $Examiner
Mulai (lokal)       : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss zzz')
Mulai (UTC)         : $((Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss')) UTC
Workstation         : $env:COMPUTERNAME
Akun yang dipakai   : $env:USERDOMAIN\$env:USERNAME
Versi OS            : $((Get-CimInstance Win32_OperatingSystem).Caption) build $((Get-CimInstance Win32_OperatingSystem).BuildNumber)
Versi PowerShell    : $($PSVersionTable.PSVersion)
FTK Imager          : $FTKExe
Versi FTK Imager    : $((Get-Item $FTKExe).VersionInfo.ProductVersion)
Media tujuan        : $DestDrive ($($DestVol.FileSystem), label '$($DestVol.FileSystemLabel)')
"@ | Out-File "$Case\01_Documentation\case_info.txt" -Encoding UTF8

Write-AcqLog "Mulai sesi akuisisi" "Folder kasus: $Case"
Get-ChildItem $Case
```

> Folder `Master` dan `Working` **sengaja belum dibuat** di sini. Folder tersebut dibuat di Langkah 12, karena modul mensyaratkan subfolder salinan belum ada sebelum penyalinan (mencegah tercampur dengan hasil lama).

---

## Langkah 4 — Hash Tools (FTK Imager)

Hash dan versi *tools* dicatat untuk menunjukkan bahwa alat yang dipakai adalah **alat yang sama dengan yang telah divalidasi** dan tidak dimodifikasi (KUK 2.1).

```powershell
Get-FileHash $FTKExe -Algorithm SHA256 |
  Select-Object Algorithm, Hash, Path, @{n='Versi';e={(Get-Item $FTKExe).VersionInfo.ProductVersion}} |
  Export-Csv "$Case\05_Hash\tools_SHA256.csv" -NoTypeInformation

Import-Csv "$Case\05_Hash\tools_SHA256.csv" | Format-List
Write-AcqLog "Hash FTK Imager dicatat" (Import-Csv "$Case\05_Hash\tools_SHA256.csv").Hash
```

✅ **Bandingkan** hash yang tampil dengan hash rujukan dari lab. Jika **berbeda → STOP**: jangan pakai *tools* tersebut, lalu laporkan.

---

## Langkah 5 — Write Protection (Sebelum Media Sumber Dihubungkan)

> 🔴 **Aspek kritis (bobot 20/100).** Pada langkah ini media sumber **masih belum dihubungkan**.

### 5a. Rekam daftar disk SEBELUM koneksi sumber

Daftar ini dipakai di Langkah 6 untuk mengenali disk mana yang **baru muncul**. Dengan begitu pemilihan disk tidak mengandalkan tebakan nomor disk.

```powershell
$DisksBefore = Get-Disk | Select-Object Number, FriendlyName, SerialNumber, BusType, Size, IsReadOnly, PartitionStyle
$DisksBefore | Format-Table -AutoSize | Out-String -Width 4096 | Out-File "$Case\01_Documentation\disk_sebelum_koneksi.txt" -Encoding UTF8
$DisksBefore | Format-Table -AutoSize
Write-AcqLog "Daftar disk sebelum koneksi sumber direkam" "$(@($DisksBefore).Count) disk"
```

### 5b. (Disarankan) Nonaktifkan *automount* volume baru

Dengan *automount* nonaktif, Windows tidak otomatis me-*mount* volume pada media sumber, sehingga tidak memberi huruf drive dan tidak memunculkan prompt *format*. FTK Imager tetap dapat membaca *Physical Drive*. Langkah ini **mengurangi risiko**, tetapi **bukan pengganti** write blocker.

```powershell
mountvol /N
$AutomountDisabled = $true
Write-AcqLog "Automount volume baru dinonaktifkan (mountvol /N)" "Diaktifkan kembali di Langkah 13"
```

> Jika workstation lab memang sudah dikonfigurasi *automount* nonaktif secara permanen, lewati blok ini.

### 5c. 🖱️ Pasang hardware write blocker

| # | Tindakan | Keterangan |
|---|---|---|
| 1 | **Pilih** | Write blocker sesuai *interface* sumber (USB/SATA/NVMe). Perangkat dan konfigurasinya **sudah tervalidasi**. |
| 2 | **Uji** | Uji pada **media uji khusus** sebelum praktikum. **Jangan pernah melakukan uji tulis pada BE.** |
| 3 | **Aktifkan** | Pastikan mode *write-blocking* aktif sesuai manual (lampu/indikator/switch). |
| 4 | **Hubungkan** | Ikuti urutan pemasangan dan pemberian daya sesuai manual. Hubungkan write blocker ke workstation, lalu BE ke write blocker. |
| 5 | **Periksa** | Media terbaca; catat merek, model, firmware, status, dan hasil uji (blok 5d). |

### 5d. Catat konfigurasi write blocker

> ✏️ Isi 6 baris pertama, lalu copy-paste.

```powershell
$WB_Merek    = "ISI MEREK"
$WB_Model    = "ISI MODEL"
$WB_Serial   = "ISI SN WRITE BLOCKER"
$WB_Firmware = "ISI VERSI FIRMWARE"
$WB_Status   = "Write-block AKTIF (indikator ...)"
$WB_Uji      = "Diuji pada media uji tgl ... - penulisan ditolak (lulus)"

@"
=== WRITE PROTECTION CHECKLIST ===
Waktu (lokal)    : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss zzz')
Jenis            : Hardware write blocker
Merek / Model    : $WB_Merek / $WB_Model
Serial number    : $WB_Serial
Firmware         : $WB_Firmware
Status proteksi  : $WB_Status
Hasil uji        : $WB_Uji
Automount        : $(if ($AutomountDisabled) { 'Dinonaktifkan (mountvol /N)' } else { 'Tidak diubah' })
"@ | Out-File "$Case\01_Documentation\write_blocker_checklist.txt" -Encoding UTF8

Write-AcqLog "Write blocker terpasang & aktif" "$WB_Merek $WB_Model FW $WB_Firmware"
```

> Tidak ada hardware write blocker? Lihat [Alternatif write protection](#alternatif-write-protection).

---

## Langkah 6 — Hubungkan & Identifikasi Media Sumber

### 6a. Hubungkan sumber melalui write blocker, lalu deteksi disk baru

> ⚠️ Jika Windows menampilkan **"You need to format the disk…"** atau **"Scan and fix"**, klik **Cancel**. **Jangan** *format/initialize/repair* sumber. Catat kejadian ini.

```powershell
Start-Sleep -Seconds 5
$DisksAfter = Get-Disk | Select-Object Number, FriendlyName, SerialNumber, BusType, Size, IsReadOnly, PartitionStyle
$DisksAfter | Format-Table -AutoSize | Out-String -Width 4096 | Out-File "$Case\01_Documentation\disk_setelah_koneksi.txt" -Encoding UTF8

$Baru = Compare-Object $DisksBefore $DisksAfter -Property Number, SerialNumber, Size -PassThru | Where-Object SideIndicator -eq '=>'
if ($Baru) {
    Write-Host "`nDisk BARU terdeteksi (kandidat media sumber):" -ForegroundColor Green
    $Baru | Format-Table Number, FriendlyName, SerialNumber, BusType, @{n='SizeGB';e={[math]::Round($_.Size/1GB,3)}}, IsReadOnly, PartitionStyle -AutoSize
} else {
    Write-Host "[STOP] Tidak ada disk baru. Periksa koneksi, daya, write blocker, driver." -ForegroundColor Red
}
```

✅ Cocokkan **kapasitas, model, dan serial** dengan data fisik BE (foto/label), **bukan hanya nomor disk**.
> Contoh umum: Disk 0 = SSD internal, Disk 1 = media tujuan, Disk 2 = flashdisk latihan.
> Melalui write blocker, `FriendlyName`/`SerialNumber` kadang menampilkan identitas write blocker. Jika demikian, catat keduanya dan andalkan kapasitas serta identitas fisik BE.

### 6b. Tetapkan disk sumber & pemeriksaan keamanan

> ✏️ Ubah angka `$SourceDisk` sesuai hasil 6a.

```powershell
$SourceDisk = 2     # <-- NOMOR DISK SUMBER hasil 6a

$SysDisk  = (Get-Partition -DriveLetter $env:SystemDrive.TrimEnd(':')).DiskNumber
$DestDisk = (Get-Partition -DriveLetter $DestDrive.TrimEnd(':')).DiskNumber
$Src      = Get-Disk -Number $SourceDisk
$SrcBytes = [long]$Src.Size

if ($SourceDisk -eq $SysDisk) { Write-Host "[STOP] Disk $SourceDisk adalah DISK SISTEM workstation!" -ForegroundColor Red } elseif ($SourceDisk -eq $DestDisk) { Write-Host "[STOP] Disk $SourceDisk adalah MEDIA TUJUAN!" -ForegroundColor Red } else { Write-Host "[OK] Disk $SourceDisk bukan disk sistem ($SysDisk) dan bukan media tujuan ($DestDisk)" -ForegroundColor Green }

if ($Src.IsReadOnly) { Write-Host "[INFO] IsReadOnly = True (indikasi pendukung, BUKAN bukti tunggal write blocking)" -ForegroundColor Cyan } else { Write-Host "[PERINGATAN] IsReadOnly = False. Pastikan proteksi hardware aktif; tidak semua write blocker melaporkan read-only ke OS." -ForegroundColor Yellow }

$FreeBytes = (Get-PSDrive $DestDrive.TrimEnd(':')).Free
$Need = $SrcBytes * 4 + 2GB
"Ukuran sumber : {0:N0} byte ({1:N2} GB)" -f $SrcBytes, ($SrcBytes/1GB)
"Ruang kosong  : {0:N2} GB  | Perkiraan kebutuhan : {1:N2} GB" -f ($FreeBytes/1GB), ($Need/1GB)
if ($FreeBytes -ge $Need) { Write-Host "[OK] Ruang media tujuan cukup" -ForegroundColor Green } else { Write-Host "[STOP] Ruang media tujuan TIDAK cukup!" -ForegroundColor Red }

Write-Host "`nPada FTK Imager pilih: \\.\PHYSICALDRIVE$SourceDisk" -ForegroundColor Cyan

# Simpan identifikasi lengkap (query baca-saja)
& {
  "===== Get-Disk ====="; Get-Disk -Number $SourceDisk | Format-List *
  "===== Get-PhysicalDisk ====="; Get-PhysicalDisk | Where-Object DeviceId -eq "$SourceDisk" | Format-List *
  "===== Get-Partition ====="; Get-Partition -DiskNumber $SourceDisk -ErrorAction SilentlyContinue | Format-Table -AutoSize
} | Out-String -Width 4096 | Out-File "$Case\01_Documentation\source_identification.txt" -Encoding UTF8

Write-AcqLog "Identifikasi media sumber" "Disk $SourceDisk | $($Src.FriendlyName) | SN $($Src.SerialNumber) | $SrcBytes byte | $($Src.BusType) | ReadOnly=$($Src.IsReadOnly)"
```

✅ Lanjut **hanya jika** tidak ada `[STOP]`. Lengkapi [Formulir Identifikasi BE](#formulir).

---

## Langkah 7 — Physical Imaging RAW/DD

### 7a. 🖱️ Buat RAW di FTK Imager

Buka FTK Imager dari jendela yang sama agar berjalan sebagai Administrator:

```powershell
Start-Process $FTKExe
Write-AcqLog "FTK Imager dibuka" $FTKExe
```

**File → Create Disk Image…**

| Layar | Isian | Catatan |
|---|---|---|
| Select Source | **Physical Drive** | Mencakup seluruh blok yang dapat diakses |
| Source Drive | `\\.\PHYSICALDRIVE<nomor $SourceDisk>` | Cocokkan kapasitas, model, serial. **Jangan** pilih disk sistem/tujuan |
| Create Image → **Add…** → Image Type | **Raw (dd)** | RAW = aliran blok data mentah |
| Evidence Item Information | Case `DF-001`, Evidence `BE-003-USB01`, Examiner, Notes `Physical imaging dengan write blocker` | Pada RAW, info kasus disimpan di **laporan pendamping**, bukan di dalam data |
| Image Destination Folder | `E:\DF-001\BE-003-USB01\02_RAW` | Harus di media tujuan |
| Image Filename | `BE-003-USB01_RAW` | Tanpa ekstensi |
| Image Fragment Size (MB) | **0** (satu file, jika versi mendukung) | Jika tersegmentasi, **pertahankan semua segmen** |
| ☑ Verify images after they are created | **Aktif** | |

Sebelum klik **Start**, jalankan:

```powershell
Write-AcqLog "RAW: mulai imaging" "Sumber \\.\PHYSICALDRIVE$SourceDisk -> $Case\02_RAW"
```

Selama proses: **jangan** cabut media atau menjalankan aplikasi yang tidak perlu. Catat *read error* / *bad sector* / pesan *tools*. Setelah selesai, cek jendela **Drive/Image Verify Results** (Match/Mismatch) dan **foto layar**-nya.

### 7b. Verifikasi independen RAW (PowerShell)

Blok ini melakukan empat hal: (1) inventaris segmen, (2) membandingkan total ukuran dengan kapasitas sumber, (3) hash **kontainer** per segmen, dan (4) menghitung ulang hash **aliran data utuh** lalu membandingkannya dengan hash akuisisi di laporan FTK.

⏳ Langkah ini membaca seluruh image (±1–3 menit per 4 GB, tergantung media).

```powershell
Write-AcqLog "RAW: imaging & verifikasi FTK selesai"

# (1) Inventaris segmen RAW (.001, .002, ...)
$RawSegs = @(Get-ChildItem "$Case\02_RAW" -File | Where-Object { $_.Extension -match '^\.\d{3}$' } | Sort-Object Name)
$RawSegs | Format-Table Name, Length -AutoSize

# (2) Total ukuran vs sumber
$RawTotal = ($RawSegs | Measure-Object Length -Sum).Sum
"Total RAW : {0:N0} byte | Sumber : {1:N0} byte" -f $RawTotal, $SrcBytes
if ($RawTotal -eq $SrcBytes) { Write-Host "[OK] Ukuran RAW = ukuran sumber" -ForegroundColor Green } else { Write-Host "[PERINGATAN] Ukuran berbeda. Periksa laporan FTK (read error/area tak terbaca) dan catat." -ForegroundColor Yellow }

# (3) Hash kontainer per segmen (integritas file)
$RawSegs | Get-FileHash -Algorithm SHA256 | Select-Object Algorithm, Hash, Path |
  Export-Csv "$Case\05_Hash\RAW_SHA256.csv" -NoTypeInformation

# (4) Hash aliran data utuh + bandingkan dengan laporan FTK
Write-Host "Menghitung hash aliran data RAW (MD5, SHA-1, SHA-256) ..."
$RawStream = Get-StreamHash -Files $RawSegs.FullName
$RawReport = Get-ChildItem "$Case\02_RAW" -Filter *.txt | Select-Object -First 1
$RawFtk    = Get-FtkReport $RawReport.FullName

$RawCmp = foreach ($a in 'MD5','SHA1','SHA256') {
    $f = $RawFtk.$a
    [PSCustomObject]@{
        Algoritma        = $a
        FTK_Akuisisi     = if ($f) { $f } else { '(tidak ada di laporan FTK)' }
        PowerShell_Aliran= $RawStream.$a
        Status           = if (-not $f) { 'NILAI TAMBAHAN' } elseif ($f -eq $RawStream.$a) { 'MATCH' } else { 'MISMATCH' }
    }
}
$RawCmp | Export-Csv "$Case\05_Hash\RAW_stream_verification.csv" -NoTypeInformation
$RawCmp | ForEach-Object {
    $c = @{ 'MATCH'='Green'; 'MISMATCH'='Red'; 'NILAI TAMBAHAN'='Cyan' }[$_.Status]
    Write-Host ("[{0}] {1,-6} {2}" -f $_.Status, $_.Algoritma, $_.PowerShell_Aliran) -ForegroundColor $c
}
$RawFtk | Format-List Laporan, JumlahVerified, AkuisisiMulai, AkuisisiSelesai, BadBlock
Write-AcqLog "RAW: verifikasi independen" ("MD5 {0} | SHA1 {1} | SHA256 aliran {2}" -f ($RawCmp[0].Status), ($RawCmp[1].Status), $RawStream.SHA256)
```

✅ **Checkpoint RAW:** MD5 dan SHA-1 berstatus **`[MATCH]`**, `JumlahVerified` ≥ 2, tidak ada *bad block* yang belum dicatat.
📝 **Tulis di Berita Acara:** MD5, SHA-1 (hash akuisisi FTK) dan **SHA-256 aliran data** (`RawStream.SHA256`) sebagai hash data sumber.

> **Mengapa hash aliran data, bukan hash file saja?** Jika RAW tersegmentasi (`.001`, `.002`, …), hash tiap segmen hanya membuktikan keutuhan **file segmen**. Hash yang setara dengan **hash disk sumber** adalah hash seluruh segmen yang dibaca berurutan sebagai satu aliran, dan itulah yang dihitung `Get-StreamHash`. Jika RAW hanya satu file `.001`, kedua nilai SHA-256 akan sama.

---

## Langkah 8 — Physical Imaging E01

### 8a. 🖱️ Buat E01 di FTK Imager

**File → Create Disk Image… → Physical Drive → (sumber yang sama) → Add… → E01**

| Layar | Isian | Catatan |
|---|---|---|
| Source | `\\.\PHYSICALDRIVE<nomor $SourceDisk>` (tetap terproteksi) | Untuk latihan, RAW dan E01 dibuat dari sumber yang sama |
| Image Type | **E01** | Format EWF: metadata kasus, hash tersimpan, *checksum* per *chunk*, kompresi *lossless* |
| Evidence Item Information | Case `DF-001`, Evidence `BE-003-USB01`, Examiner, Notes | Tersimpan **di dalam** image E01 |
| Destination Folder | `E:\DF-001\BE-003-USB01\03_E01` | |
| Image Filename | `BE-003-USB01_E01` | |
| Image Fragment Size | **650 MB** (contoh) | Menghasilkan segmen `.E01`, `.E02`, … |
| Compression | **3 / moderat** (contoh) | Trade-off: hemat ruang ↔ beban CPU & waktu |
| ☑ Verify images after they are created | **Aktif** | |
| Encryption | Tidak digunakan | |

> Parameter *fragment size* dan *compression* **bukan ketentuan wajib SKKNI**. Pilih sesuai versi, kapasitas, dan kebutuhan, lalu **catat**.
> Pada kasus nyata, satu image terverifikasi dapat dijadikan sumber format turunan. Hal ini mengurangi jumlah akses ke BE asli.

```powershell
Write-AcqLog "E01: mulai imaging" "Sumber \\.\PHYSICALDRIVE$SourceDisk -> $Case\03_E01"
```

Klik **Start**. Setelah selesai, foto jendela hasil verifikasi.

### 8b. Inventaris segmen, hash kontainer & cek silang RAW–E01

```powershell
Write-AcqLog "E01: imaging & verifikasi FTK selesai"

# Segmen E01 (.E01..E99, .EAA..) - case-sensitive agar .exe dsb. tidak ikut
$E01Segs = @(Get-ChildItem "$Case\03_E01" -File | Where-Object { $_.Extension -cmatch '^\.E(\d{2}|[A-Z]{2})$' } | Sort-Object Name)
$E01Segs | Format-Table Name, Length -AutoSize

# Kelengkapan urutan segmen (untuk <= 99 segmen)
$Expected = 1..$E01Segs.Count | Where-Object { $_ -le 99 } | ForEach-Object { ".E{0:D2}" -f $_ }
$Missing  = $Expected | Where-Object { $_ -notin $E01Segs.Extension }
if (-not $Missing) { Write-Host "[OK] Segmen lengkap & berurutan: $($E01Segs.Count) segmen" -ForegroundColor Green } else { Write-Host "[STOP] Segmen hilang/tidak berurutan: $($Missing -join ', ')" -ForegroundColor Red }

$E01Total = ($E01Segs | Measure-Object Length -Sum).Sum
"Total E01 : {0:N0} byte | Sumber : {1:N0} byte | Rasio : {2:P1}" -f $E01Total, $SrcBytes, ($E01Total / $SrcBytes)

# Hash kontainer per segmen
$E01Segs | Get-FileHash -Algorithm SHA256 | Select-Object Algorithm, Hash, Path |
  Export-Csv "$Case\05_Hash\E01_SHA256.csv" -NoTypeInformation

# Cek silang: hash data (hasil dekode) E01 vs hash akuisisi RAW
$E01Report = Get-ChildItem "$Case\03_E01" -Filter *.txt | Select-Object -First 1
$E01Ftk    = Get-FtkReport $E01Report.FullName
$X = foreach ($a in 'MD5','SHA1') {
    [PSCustomObject]@{
        Algoritma   = $a
        E01_FTK     = $E01Ftk.$a
        RAW_FTK     = $RawFtk.$a
        RAW_Aliran  = $RawStream.$a
        Status      = if ($E01Ftk.$a -and ($E01Ftk.$a -eq $RawFtk.$a) -and ($RawFtk.$a -eq $RawStream.$a)) { 'MATCH' } else { 'MISMATCH' }
    }
}
$X | Export-Csv "$Case\05_Hash\RAW_vs_E01_crosscheck.csv" -NoTypeInformation
$X | ForEach-Object { Write-Host ("[{0}] {1,-5} {2}" -f $_.Status, $_.Algoritma, $_.E01_FTK) -ForegroundColor $(if ($_.Status -eq 'MATCH') { 'Green' } else { 'Red' }) }
$E01Ftk | Format-List Laporan, JumlahVerified, AkuisisiMulai, AkuisisiSelesai, BadBlock
Write-AcqLog "E01: inventaris & cek silang" "$($E01Segs.Count) segmen | $E01Total byte | MD5 $($X[0].Status) | SHA1 $($X[1].Status)"
```

✅ **Checkpoint E01:** segmen lengkap, cek silang **`[MATCH]`**. Artinya data disk yang didekode dari E01 **identik** dengan data RAW dan dengan data sumber.
📝 Catat di laporan akuisisi: jumlah segmen, ukuran total, *fragment size*, tingkat kompresi, waktu mulai/selesai.

> **Kompresi E01 bersifat *lossless*:** data disk dapat direkonstruksi tanpa pengurangan informasi.
> Rasio kompresi bergantung isi: blok nol, pola berulang, dan teks mudah dikompresi, sedangkan JPEG/MP4/ZIP/data terenkripsi sulit dikompresi.
> Contoh teoritis: sumber 4 GB dengan pengurangan 40% menghasilkan ±2,4 GB sebelum *overhead*.

---

## Langkah 9 — Logical Acquisition AD1

AD1 dibuat **dari image RAW yang telah diverifikasi**, bukan dari BE asli. Dengan begitu akses ke BE berkurang dan sumbernya sudah terbukti utuh.

### 9a. 🖱️ Tambahkan image & pilih objek

**File → Add Evidence Item… → Image File →** pilih `02_RAW\BE-003-USB01_RAW.001` (segmen pertama).

| Objek pada Evidence Tree | Pilihan | Alasan |
|---|---|---|
| `Documents` | ✅ Dipilih | Relevan dengan dugaan penyalinan dokumen |
| `Notes` | ✅ Dipilih | Relevan |
| `Images` | ❌ Tidak | Di luar ruang lingkup latihan |
| `[unallocated]` | ❌ Tidak termasuk | AD1 adalah kontainer logis |

Klik kanan tiap objek terpilih → **Add to Custom Content Image (AD1)** (nama menu sesuai versi).

### 9b. 🖱️ Buat Custom Content Image

**File → Create Custom Content Image…** (atau opsi ekspor yang tersedia)

| Isian | Nilai |
|---|---|
| Case / Evidence | `DF-001` / `BE-003-USB01` |
| Destination | `E:\DF-001\BE-003-USB01\04_AD1` |
| Filename | `BE-003-USB01_LOGICAL` |
| Selected Content | `Documents`, `Notes` |
| Verification | Aktif jika tersedia |

```powershell
Write-AcqLog "AD1: mulai pembuatan kontainer logis" "Sumber: RAW terverifikasi; cakupan: Documents, Notes"
```

### 9c. Hash AD1

```powershell
Write-AcqLog "AD1: selesai"
Get-ChildItem "$Case\04_AD1" -File | Format-Table Name, Length -AutoSize
# Semua file di 04_AD1 (segmen .ad1/.ad2/... + laporan pendamping)
Get-ChildItem "$Case\04_AD1" -File | Get-FileHash -Algorithm SHA256 | Select-Object Algorithm, Hash, Path |
  Export-Csv "$Case\05_Hash\AD1_SHA256.csv" -NoTypeInformation
Import-Csv "$Case\05_Hash\AD1_SHA256.csv" | Format-Table Hash, Path -AutoSize
Write-AcqLog "AD1: hash kontainer dicatat" "$((Get-ChildItem "$Case\04_AD1" -File).Count) file"
```

📝 Catat konfigurasi, versi, cakupan, jumlah segmen, dan **keterbatasan**: AD1 **tidak** memuat *unallocated*, *slack*, dan tabel partisi.

---

## Langkah 10 — Pemeriksaan Awal & Ekspor File

Gunakan **salinan image terverifikasi** (E01 atau RAW), bukan BE asli.

### 10a. 🖱️ Buka image di FTK Imager

| # | Tindakan | Yang diperiksa/dicatat |
|---|---|---|
| 1 | **File → Add Evidence Item → Image File** | Pilih `.E01` (segmen awal); pastikan seluruh segmen ada di folder yang sama |
| 2 | **Evidence Tree** | Partisi, *file system* (mis. FAT32), `[root]`, direktori `Documents`/`Images`/`Notes`, `[unallocated]` |
| 3 | **File List** | Nama, ukuran, status (*Active*/*Deleted*), metadata waktu yang tersedia |
| 4 | **Preview / Hex View** | Byte awal (*file signature*) file terpilih |
| 5 | **Export Files** | Klik kanan file → *Export Files…* → `06_Exported_Files\dari_E01` |

Ilustrasi (bukan *screenshot* aplikasi):

```
Evidence Tree                     File List
▾ BE-003-USB01_E01.E01            Laporan_Keuangan.pdf   Active
  ▾ Partition 1 [FAT32]           Data_Karyawan.xlsx     Active
    ▾ [root]                      draft_laporan.pdf      Deleted  (ikon bertanda X)
       Documents
       Images                     Hex View
       Notes                      00000000  25 50 44 46 2D 31 2E 37   %PDF-1.7
    [unallocated]
```

> **Intact vs deleted:** `Laporan_Keuangan.pdf` masih tercatat dan dapat diakses. `draft_laporan.pdf` mungkin tampil dengan penanda *deleted*.
> Penanda *deleted* **bukan bukti isi utuh**. Catat nama, lokasi, status, ukuran, dan metadata apa adanya.

Jika file yang sama ada di AD1, tambahkan juga AD1 sebagai *evidence item* dan ekspor ke folder **lain**: `06_Exported_Files\dari_AD1`. **Jangan menimpa** hasil ekspor sebelumnya.

### 10b. Hash, signature, dan perbandingan hasil ekspor

```powershell
$Exp = Get-ChildItem "$Case\06_Exported_Files" -File -Recurse | ForEach-Object {
    $s = Get-FileSignature $_.FullName
    [PSCustomObject]@{
        Sumber     = $_.Directory.Name
        Nama       = $_.Name
        Ukuran     = $_.Length
        SHA256     = (Get-FileHash $_.FullName -Algorithm SHA256).Hash
        Signature  = $s.Hex
        Terdeteksi = $s.Tipe
        Kesesuaian = $s.Kesesuaian
    }
}
$Exp | Export-Csv "$Case\05_Hash\Exported_Files_SHA256.csv" -NoTypeInformation
$Exp | Format-Table Sumber, Nama, Ukuran, Terdeteksi, Kesesuaian -AutoSize

# File bernama sama dari E01 dan AD1 -> konten harus identik
$Exp | Group-Object Nama | Where-Object Count -gt 1 | ForEach-Object {
    if (@($_.Group.SHA256 | Select-Object -Unique).Count -eq 1) { Write-Host "[MATCH]    $($_.Name) (E01 = AD1)" -ForegroundColor Green }
    else { Write-Host "[MISMATCH] $($_.Name) -> periksa & dokumentasikan" -ForegroundColor Red }
}
$Exp | Where-Object Kesesuaian -eq 'TIDAK SESUAI' | ForEach-Object { Write-Host "[PERINGATAN] $($_.Nama): ekstensi tidak sesuai signature ($($_.Terdeteksi))" -ForegroundColor Yellow }
Write-AcqLog "Pemeriksaan awal & ekspor" "$(@($Exp).Count) file diekspor & di-hash"
```

**Tabel *file signature*** (byte awal; **bukan** identifikasi format yang mutlak):

| Format | Byte awal (hex) |
|---|---|
| PDF | `25 50 44 46 2D` (`%PDF-`) |
| JPEG | `FF D8 FF` |
| PNG | `89 50 4E 47 0D 0A 1A 0A` |
| ZIP / OOXML (docx, xlsx, pptx) | `50 4B 03 04` (`PK..`) |
| OLE2 (doc, xls, ppt lama) | `D0 CF 11 E0 A1 B1 1A E1` |
| GIF | `47 49 46 38` (`GIF8`) |
| Windows executable | `4D 5A` (`MZ`) |

> `TIDAK SESUAI` (mis. file `.pdf` dengan signature `MZ`) adalah **indikasi** penyamaran ekstensi yang perlu didalami di laboratorium. Indikasi ini **bukan kesimpulan**.

---

## Langkah 11 — Hash Manifest

Menghitung **SHA-256 dan MD5** untuk setiap file bukti dalam satu manifest.

⏳ Untuk image berukuran besar, langkah ini memerlukan beberapa menit.

```powershell
$EvidenceFolders = "$Case\02_RAW","$Case\03_E01","$Case\04_AD1","$Case\06_Exported_Files"
Get-ChildItem -Path $EvidenceFolders -File -Recurse | ForEach-Object {
    Write-Host "Hashing: $($_.Name)"
    [PSCustomObject]@{
        File         = $_.FullName.Replace("$Case\", "")
        SizeBytes    = $_.Length
        SHA256       = (Get-FileHash $_.FullName -Algorithm SHA256).Hash
        MD5          = (Get-FileHash $_.FullName -Algorithm MD5).Hash
        LastWriteUTC = $_.LastWriteTimeUtc.ToString('yyyy-MM-dd HH:mm:ss')
    }
} | Export-Csv "$Case\05_Hash\hash_manifest.csv" -NoTypeInformation

Import-Csv "$Case\05_Hash\hash_manifest.csv" | Format-Table File, SizeBytes, SHA256 -AutoSize
Write-AcqLog "Hash manifest dibuat" "SHA256 manifest: $((Get-FileHash "$Case\05_Hash\hash_manifest.csv" -Algorithm SHA256).Hash)"
```

---

## Langkah 12 — Salinan Master & Working + Verifikasi

- **Master** = salinan arsip; penyimpanan aman, akses terbatas, **tidak dibuka/dianalisis**.
- **Working** = salinan untuk pemeriksaan di laboratorium.
- Image set utama dalam simulasi ini adalah **E01** (seluruh segmen + laporan).

> 💡 Idealnya Master disimpan di **media terpisah**. Untuk itu, ubah `$MasterRoot` ke drive lain, mis. `"F:\$CaseID\$BEID\Master"`.

```powershell
$MasterRoot  = "$Case\Master"
$WorkingRoot = "$Case\Working"

if ((Test-Path "$MasterRoot\E01") -or (Test-Path "$WorkingRoot\E01")) {
    Write-Host "[STOP] Subfolder E01 sudah ada di Master/Working. JANGAN menimpa; gunakan folder baru & catat." -ForegroundColor Red
} else {
    New-Item -ItemType Directory -Path $MasterRoot, $WorkingRoot -Force | Out-Null
    Write-Host "Menyalin ke Master ..."
    Copy-Item "$Case\03_E01" "$MasterRoot\E01" -Recurse -ErrorAction Stop
    Write-Host "Menyalin Master ke Working ..."
    Copy-Item "$MasterRoot\E01" "$WorkingRoot\E01" -Recurse -ErrorAction Stop
    Write-AcqLog "Master & Working copy dibuat" "$MasterRoot\E01 ; $WorkingRoot\E01"
}

# --- Verifikasi: Original vs Master vs Working ---
$Orig = @(Get-ChildItem "$Case\03_E01" -File)
$RefE01 = @{}; Import-Csv "$Case\05_Hash\E01_SHA256.csv" | ForEach-Object { $RefE01[(Split-Path $_.Path -Leaf)] = $_.Hash }
$Verification = foreach ($File in $Orig) {
    Write-Host "Verifikasi $($File.Name) ..."
    $mP = "$MasterRoot\E01\$($File.Name)"; $wP = "$WorkingRoot\E01\$($File.Name)"
    $o = (Get-FileHash $File.FullName -Algorithm SHA256).Hash
    $m = if (Test-Path $mP) { (Get-FileHash $mP -Algorithm SHA256).Hash } else { 'TIDAK ADA' }
    $w = if (Test-Path $wP) { (Get-FileHash $wP -Algorithm SHA256).Hash } else { 'TIDAK ADA' }
    $r = if ($RefE01.ContainsKey($File.Name)) { $RefE01[$File.Name] } else { '-' }
    [PSCustomObject]@{
        File      = $File.Name
        Referensi = $r
        Original  = $o
        Master    = $m
        Working   = $w
        Status    = if ((($r -eq '-') -or ($r -eq $o)) -and ($o -eq $m) -and ($m -eq $w)) { 'MATCH' } else { 'MISMATCH' }
    }
}
$Verification | Export-Csv "$Case\05_Hash\Copy_Verification.csv" -NoTypeInformation
$Verification | ForEach-Object {
    if ($_.Status -eq 'MATCH') { Write-Host "[MATCH]    $($_.File)" -ForegroundColor Green }
    else { Write-Host "[MISMATCH] $($_.File) -> periksa & dokumentasikan" -ForegroundColor Red }
}

# --- Kelengkapan daftar file: tidak boleh ada file hilang/tambahan ---
$nO = @($Orig | ForEach-Object Name)
$nM = @(Get-ChildItem "$MasterRoot\E01" -File | ForEach-Object Name)
$nW = @(Get-ChildItem "$WorkingRoot\E01" -File | ForEach-Object Name)
"Jumlah file -> Original: {0} | Master: {1} | Working: {2}" -f $nO.Count, $nM.Count, $nW.Count
$Tambahan = @($nM + $nW | Where-Object { $_ -notin $nO } | Select-Object -Unique)
if (($nO.Count -eq $nM.Count) -and ($nM.Count -eq $nW.Count) -and ($Tambahan.Count -eq 0)) { Write-Host "[OK] Daftar file identik" -ForegroundColor Green } else { Write-Host "[PERINGATAN] Daftar file berbeda. Tambahan: $($Tambahan -join ', ')" -ForegroundColor Yellow }

Write-AcqLog "Verifikasi salinan" "$(@($Verification | Where-Object Status -eq 'MATCH').Count)/$($Orig.Count) MATCH"
```

✅ Semua harus **`[MATCH]`** dan daftar file identik. Kolom `Referensi` berisi hash segmen dari Langkah 8b (`-` untuk file laporan). Dengan begitu perubahan pada image asli **setelah** akuisisi, termasuk selama pemeriksaan awal di Langkah 10, ikut terdeteksi.
Jika ada `[MISMATCH]`: **jangan hapus/timpa** hasil dan laporan lama. Periksa algoritma, objek, cakupan, dan kelengkapan segmen; evaluasi media/kabel tujuan. Ulangi penyalinan **secara terdokumentasi** ke folder baru, lalu eskalasi bila media rusak.

---

## Langkah 13 — Finalisasi

```powershell
# Aktifkan kembali automount bila dinonaktifkan di Langkah 5b
if ($AutomountDisabled) { mountvol /E; Write-AcqLog "Automount volume baru diaktifkan kembali (mountvol /E)" }

Write-AcqLog "Akuisisi selesai"
"Selesai (lokal)     : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss zzz')" | Out-File "$Case\01_Documentation\case_info.txt" -Append -Encoding UTF8
"Selesai (UTC)       : $((Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss')) UTC" | Out-File "$Case\01_Documentation\case_info.txt" -Append -Encoding UTF8
Stop-Transcript

# Hash dokumentasi (transcript, case_info, acquisition_log, checklist, identifikasi)
Get-ChildItem "$Case\01_Documentation" -File | Get-FileHash -Algorithm SHA256 |
  Select-Object Algorithm, Hash, Path |
  Export-Csv "$Case\05_Hash\documentation_SHA256.csv" -NoTypeInformation

# ===== Ringkasan untuk Berita Acara =====
Write-Host "`n========== RINGKASAN UNTUK BERITA ACARA ==========" -ForegroundColor Cyan
Get-Content "$Case\01_Documentation\case_info.txt"
Write-Host "`n--- Media sumber ---" -ForegroundColor Cyan
"Disk $SourceDisk | $($Src.FriendlyName) | SN $($Src.SerialNumber) | $SrcBytes byte | $($Src.BusType)"
Write-Host "--- Hash data sumber (aliran RAW) ---" -ForegroundColor Cyan
"MD5    : $($RawStream.MD5)"; "SHA-1  : $($RawStream.SHA1)"; "SHA-256: $($RawStream.SHA256)"
Write-Host "--- Verifikasi RAW (FTK vs PowerShell) ---" -ForegroundColor Cyan
Import-Csv "$Case\05_Hash\RAW_stream_verification.csv" | Format-Table Algoritma, Status -AutoSize
Write-Host "--- Cek silang RAW vs E01 ---" -ForegroundColor Cyan
Import-Csv "$Case\05_Hash\RAW_vs_E01_crosscheck.csv" | Format-Table Algoritma, Status -AutoSize
Write-Host "--- Verifikasi Master/Working ---" -ForegroundColor Cyan
Import-Csv "$Case\05_Hash\Copy_Verification.csv" | Format-Table File, Status -AutoSize
Write-Host "--- SHA-256 hash_manifest.csv ---" -ForegroundColor Cyan
(Get-FileHash "$Case\05_Hash\hash_manifest.csv" -Algorithm SHA256).Hash
```

**Setelah itu:**

1. Foto layar ringkasan di atas.
2. Salin nilai hash ke **Berita Acara**, **Laporan Akuisisi**, dan formulir **Chain of Custody**.
3. Tutup FTK Imager. Lepaskan **media sumber** sesuai urutan manual write blocker, lalu kembalikan ke *custodian* dan catat di CoC.
4. Lepas media tujuan dengan **Safely Remove Hardware** (jangan dicabut langsung).
5. Segel & beri label: media sumber, media Master, media Working. Simpan sesuai ketentuan.

---

## Referensi Cepat: Format & Verifikasi

### RAW vs E01 vs AD1

| Aspek | RAW/DD | E01 | AD1 |
|---|---|---|---|
| Seluruh blok terbaca | Ya | Ya | Tidak |
| Tabel partisi / *slack* | Dapat tercakup | Dapat tercakup | Umumnya tidak |
| *Unallocated* / *deleted* | Berpotensi tercakup | Berpotensi tercakup | Terbatas |
| Metadata kasus di dalam image | Tidak (laporan pendamping) | Ya | Ya |
| Kompresi | Tidak (RAW biasa) | *Lossless* | Didukung |
| File terpilih | Tercakup | Tercakup | Ya |
| Fungsi | *Physical* | *Physical* | *Logical* |

> Bandingkan **cakupan**, bukan sekadar ukuran file.

### Tiga tingkat verifikasi

| Tingkat | Yang dibandingkan | Di panduan ini |
|---|---|---|
| **Acquisition verification** | Hash data yang dibaca dari sumber ↔ hash aliran data image | Verify FTK + `RAW_stream_verification.csv` + `RAW_vs_E01_crosscheck.csv` |
| **Container hashing** | Hash tiap file/segmen kontainer, untuk pemantauan integritas | `RAW_SHA256.csv`, `E01_SHA256.csv`, `AD1_SHA256.csv`, `hash_manifest.csv` |
| **Copy verification** | Original ↔ Master ↔ Working | `Copy_Verification.csv` |

### Hash mana yang harus identik?

*Asumsi: algoritma sama, sumber stabil, cakupan identik.*

| Objek A | Objek B | Ekspektasi | Alasan |
|---|---|---|---|
| Data disk sumber | Data RAW utuh (aliran) | **Identik** | RAW = salinan bit-per-bit |
| Data disk sumber | Data disk yang didekode dari E01 | **Identik** | Kompresi E01 *lossless* |
| Data RAW utuh | **File** kontainer E01 | Umumnya **berbeda** | E01 berisi header, metadata, *checksum*, data terkompresi |
| File kontainer E01 | Salinan file yang sama | **Identik** | Salinan byte-per-byte |
| File aktif dari RAW | File aktif yang sama dari AD1 | **Identik** jika konten sama | Yang di-hash adalah konten file |
| Kontainer RAW | Kontainer AD1 | Umumnya **berbeda** | Cakupan dan struktur berbeda |

### Segmentasi E01

```
BE-003-USB01_E01.E01  →  .E02  →  .E03  →  .E04 …
  (segmen awal)          (lanjutan, jika diperlukan)
```

> Seluruh segmen merupakan **satu image set**. Jangan memisahkan, mengganti nama, atau menghapus segmen; tanpa satu segmen pun image tidak dapat diverifikasi atau dibuka utuh.

---

## Struktur Hasil Akhir

```
E:\DF-001\BE-003-USB01\
├── 01_Documentation\   case_info.txt, transcript_*.txt, acquisition_log.csv,
│                       write_blocker_checklist.txt, source_identification.txt,
│                       disk_sebelum_koneksi.txt, disk_setelah_koneksi.txt, foto/formulir
├── 02_RAW\             BE-003-USB01_RAW.001 (+ segmen lain bila ada), laporan *.001.txt
├── 03_E01\             BE-003-USB01_E01.E01, .E02, …, laporan *.E01.txt
├── 04_AD1\             BE-003-USB01_LOGICAL.ad1 (+ segmen/laporan pendamping)
├── 05_Hash\            tools_SHA256.csv, RAW_SHA256.csv, RAW_stream_verification.csv,
│                       E01_SHA256.csv, RAW_vs_E01_crosscheck.csv, AD1_SHA256.csv,
│                       Exported_Files_SHA256.csv, hash_manifest.csv,
│                       Copy_Verification.csv, documentation_SHA256.csv
├── 06_Exported_Files\  dari_E01\…, dari_AD1\…
├── Master\E01\         image set E01 lengkap + laporan   (ARSIP — jangan dibuka)
└── Working\E01\        image set E01 lengkap + laporan   (untuk pemeriksaan)
```

---

## Formulir

### Identifikasi barang bukti (isi **sebelum** koneksi, sertakan referensi foto)

| Parameter | Hasil | Parameter | Hasil |
|---|---|---|---|
| Case ID | | Evidence ID | |
| Petugas | | Tanggal / waktu | |
| Jenis media | | Merek / model | |
| Serial number | | Kapasitas | |
| Interface | | Kondisi fisik | |
| Status daya | | File system (setelah akses aman) | |
| Pemilik / lokasi | | Referensi foto | |

### Laporan akuisisi — proses (satu laporan per format: RAW, E01, AD1)

| Parameter | Hasil | Parameter | Hasil |
|---|---|---|---|
| Metode / format | | Tools dan versi | |
| Write blocker / versi | | Status proteksi | |
| Media sumber / tujuan | | Nama file / segmen | |
| Fragment size | | Compression level | |
| Waktu mulai | | Waktu selesai | |
| Ukuran image | | Read error / bad sector | |
| Lokasi penyimpanan | | Kendala / tindakan | |

### Laporan akuisisi — verifikasi

| Parameter | Hasil | Parameter | Hasil |
|---|---|---|---|
| Algoritma hash | | Objek / cakupan | |
| Acquisition hash | | Verification hash | |
| Hasil perbandingan | | Hash kontainer / segmen | |
| Master copy | | Working copy | |
| Verifikasi salinan | | Kendala / keterbatasan | |

### Acquisition log (contoh; isi dengan waktu aktual dari `acquisition_log.csv`)

| Waktu | Aktivitas | Hasil |
|---|---|---|
| 10.35 | Identifikasi dan write protection | Foto, label, status proteksi |
| 10.45 | RAW acquisition + verify | RAW image dan log |
| 11.00 | E01 acquisition + verify | E01 set dan log |
| 11.15 | AD1 dari RAW terverifikasi | Kontainer logis |
| 11.25 | SHA-256 | Hash manifest |
| 11.35 | Pemeriksaan awal | Struktur dan file terpilih |
| 11.45 | Master / working copy | Copy verification |

### Chain of custody (contoh)

| Waktu | Evidence ID | Dari → Kepada | Aktivitas |
|---|---|---|---|
| 10.35 | BE-003-USB01 | Custodian → Petugas A | Penyerahan media |
| 11.45 | BE-003-USB01 | Petugas A → Custodian | Pengembalian asli |
| 11.50 | BE-003-USB01-E01-M | Petugas A → Custodian | Simpan master |
| 11.55 | BE-003-USB01-E01-W | Petugas A → Petugas B | Serahkan working |

### Alternatif write protection

| Ketersediaan | Pendekatan |
|---|---|
| Hardware write blocker | **Utama.** Media fisik; *interface* dan konfigurasi tervalidasi |
| Software write blocker | Hanya mekanisme yang **telah diuji/divalidasi** (lihat catatan di bawah) |
| Keduanya tidak tersedia | Virtual disk latihan *read-only* dari hypervisor; **simulasi** (pisahkan dari penilaian aspek kritis) |
| Hanya forensic image | Latihan image turunan dan verifikasi image |

> **Catatan software write blocker (registry `StorageDevicePolicies\WriteProtect`):** kebijakan ini hanya berlaku untuk perangkat USB *mass storage* yang terpasang **setelah** kebijakan aktif, dan perilakunya dapat berbeda antar-versi Windows. Kebijakan ini juga **ikut memblokir media tujuan USB** bila media tujuan dicabut lalu dipasang ulang. Gunakan **hanya** jika sudah diuji pada media uji di workstation yang sama, catat konfigurasinya, dan kembalikan ke kondisi semula setelah selesai. Hardware write blocker tetap menjadi pilihan utama.

---

## Pemecahan Masalah

| Gejala | Penyebab umum | Solusi |
|---|---|---|
| Media sumber tidak terdeteksi (6a: `[STOP]`) | Koneksi, daya, *interface*, kompatibilitas write blocker | Periksa sesuai prosedur dan manual write blocker; catat |
| Windows meminta *format* / *scan and fix* | Volume tidak dikenali / FS rusak | **Cancel.** Jangan *format/initialize/repair* sumber. Catat di Berita Acara |
| FTK tidak menampilkan *Physical Drive* | Tidak berjalan sebagai Admin / driver | Buka FTK dari PowerShell Admin (`Start-Process $FTKExe`); periksa driver |
| Write blocker bermasalah (indikator mati/error) | Konfigurasi/perangkat | **Hentikan akuisisi**, evaluasi konfigurasi, catat |
| `There is not enough space on the disk` | Media tujuan penuh / FAT32 | Siapkan media tujuan lain (NTFS/exFAT); **catat perubahan** |
| Imaging sangat lambat / *bad sector* | Media rusak/aus | Catat; evaluasi risiko; untuk pelatihan gunakan dataset cadangan |
| `RAW_stream_verification` **MISMATCH** | Segmen hilang/urutan salah, file rusak, sumber tidak stabil | Pastikan semua segmen ada & nama tidak diubah; periksa laporan FTK; **jangan hapus** hasil; catat & eskalasi |
| Cek silang RAW vs E01 **MISMATCH** | *Read error* berbeda di tiap pembacaan, sumber berubah (proteksi gagal), atau objek yang dibandingkan keliru | Periksa *bad block* di kedua laporan dan status write blocker; dokumentasikan |
| Segmen E01 hilang (8b: `[STOP]`) | Salah salin/hapus | Jangan buat ulang dengan menimpa. Ambil dari salinan terverifikasi (hash per segmen) atau akuisisi ulang terdokumentasi |
| E01 tidak dapat dibuka | Segmen tidak lengkap, file rusak, versi *tools* | Periksa segmen, hash, versi *tools*, dan laporan |
| `Get-FtkReport` mengembalikan hash kosong | Format laporan berbeda antar-versi FTK | Buka laporan `.txt` secara manual, lalu salin hash akuisisi ke Berita Acara |
| *Deleted file* tidak terlihat | Entri sudah tertimpa / FS berbeda | Catat keterbatasan; gunakan dataset cadangan yang telah diuji |
| `The term '...' is not recognized` / variabel kosong | Jendela PowerShell tertutup | Jalankan ulang **Langkah 2a + 2b** (+ `$SourceDisk`), mulai transkrip baru |
| `Copy_Verification` **MISMATCH** / `TIDAK ADA` | Penyalinan terputus, media/kabel bermasalah | Jangan timpa; salin ulang ke folder baru secara terdokumentasi |
| Waktu praktikum hampir habis | — | Prioritaskan **satu physical image lengkap + verifikasi + dokumentasi**; format lain didemonstrasikan |

---

## Perubahan dari Skrip Asli

| # | Skrip asli (Modul 2B) | Versi ini | Alasan |
|---|---|---|---|
| 1 | Banyak *backtick* (`` ` ``) untuk lanjut baris | Tanpa *backtick*; baris dipotong setelah `\|` | *Backtick* rawan gagal saat di-*paste* bila ada spasi tersembunyi |
| 2 | `$Case` dan variabel tersebar di beberapa slide | Satu blok variabel + pemeriksaan awal (Langkah 2a) | Konsisten; mudah dilanjutkan bila jendela tertutup |
| 3 | Tanpa cek Admin, *file system*, dan ruang tujuan | Ada pemeriksaan otomatis `[OK]/[STOP]` | Mencegah akuisisi gagal di tengah jalan; FAT32 tidak memuat file ≥ 4 GiB |
| 4 | Identifikasi disk hanya `Get-Disk` | *Snapshot* sebelum/sesudah koneksi + penolakan otomatis disk sistem/tujuan | Mencegah salah pilih sumber; identitas disimpan ke file |
| 5 | Hash RAW hanya per file kontainer | + **hash aliran data utuh** (MD5/SHA-1/SHA-256) yang dibandingkan otomatis dengan laporan FTK | Verifikasi independen di luar FTK; sesuai catatan modul bahwa "hash segmen bukan hash aliran data utuh" |
| 6 | Tidak ada perbandingan RAW vs E01 | Cek silang otomatis RAW ↔ E01 | Membuktikan tabel ekspektasi "data sumber = data E01 terdekode" |
| 7 | Filter E01 `-match '^\.E[0-9A-Z]{2,}$'` | `-cmatch '^\.E(\d{2}\|[A-Z]{2})$'` + cek urutan segmen | `-match` tidak peka huruf besar/kecil sehingga `.exe` ikut cocok; segmen hilang kini terdeteksi |
| 8 | Verifikasi salinan berhenti (*error*) bila satu file tidak ada; file tambahan tak terdeteksi | Status `TIDAK ADA`/`MISMATCH` + perbandingan daftar & jumlah file | Sesuai catatan modul: "tidak boleh ada file hilang/tambahan" |
| 9 | Tidak ada perekaman sesi | `Start-Transcript` + `acquisition_log.csv` (lokal & UTC) + `case_info.txt` | *Audit trail* untuk pembuktian |
| 10 | *Tools* tidak di-hash | Hash & versi FTK Imager dicatat | Membuktikan alat yang dipakai sama dengan alat yang divalidasi |
| 11 | Write blocker hanya di checklist kertas | + `write_blocker_checklist.txt` + opsi `mountvol /N` | Dokumentasi aspek kritis; mengurangi risiko *automount* |
| 12 | Hash ekspor dibandingkan manual | Hash + *file signature* + deteksi ekstensi tidak sesuai, otomatis | Lebih cepat & konsisten; mendukung materi *file signature* |
| 13 | Tidak ada manifest gabungan | `hash_manifest.csv` (SHA-256 + MD5) seluruh bukti | Satu acuan untuk Berita Acara dan laboratorium |

---

## Evaluasi & Knowledge Check

**Rubrik keterampilan (100 poin; ambang internal 75/100 dan aspek kritis wajib terpenuhi):**

| Indikator | Bobot | Indikator | Bobot |
|---|---|---|---|
| Identifikasi / dokumentasi | 10 | Logical AD1 | 10 |
| Media tujuan | 5 | Hashing / verifikasi | 15 |
| **Write protection (kritis)** | **20** | Pemeriksaan awal | 5 |
| RAW imaging | 10 | Master / working | 5 |
| E01 imaging | 15 | Log / chain of custody | 5 |

**Knowledge check (dengan kunci ringkas):**

1. **Cakupan:** *Source Type* apa untuk seluruh blok? Apa beda E01 dan RAW?
   → **Physical Drive**. RAW adalah aliran blok mentah tanpa metadata. E01 (EWF) menyimpan data yang sama ditambah metadata kasus, hash media, *checksum* per *chunk*, kompresi *lossless*, dan segmentasi.
2. **Proteksi:** Apa fungsi write blocker? Kapan harus aktif?
   → Meneruskan perintah baca dan **memblokir perintah tulis** ke media sumber. Write blocker harus aktif **sebelum** media sumber dihubungkan ke workstation.
3. **Integritas:** Mengapa hash file E01 berbeda dari hash disk?
   → File E01 adalah **kontainer** (header, metadata, data terkompresi, *checksum*). Yang setara dengan hash disk adalah hash **data hasil dekode** E01, yaitu nilai yang dihitung FTK saat *verify*.
4. **Kelengkapan:** Apa yang dilakukan jika segmen E01 hilang?
   → Image set tidak dapat diverifikasi atau dibuka utuh. Jangan menimpa hasil. Pulihkan dari salinan yang hash per segmennya cocok dengan `E01_SHA256.csv`. Jika tidak ada, lakukan akuisisi ulang secara terdokumentasi (bila sumber masih tersedia) dan catat di Berita Acara.

---

## Dasar Hukum & Standar

- **UU ITE** (UU No. 11/2008 jo. UU No. 19/2016 jo. UU No. 1/2024) — **Pasal 5**: informasi/dokumen elektronik dan hasil cetaknya merupakan alat bukti hukum yang sah; **Pasal 6**: sah sepanjang dapat diakses, ditampilkan, **dijamin keutuhannya**, dan dapat dipertanggungjawabkan → dipenuhi melalui *write protection*, verifikasi hash bertingkat, verifikasi salinan, dan *audit trail*.
- **SKKNI — Kepmenaker No. 47 Tahun 2022** (Forensik Digital) — **Unit 007** (pengumpulan, pelabelan, kondisi *off*; hlm. cetak 40–43) dan **Unit 011** (akuisisi non-volatile: *write-protect*, imaging dengan *tools* tervalidasi, verifikasi hash, penyimpanan & salinan; hlm. cetak 57–61).
- **SNI ISO/IEC 27037:2014** (adopsi ISO/IEC 27037:2012) — Pedoman identifikasi, pengumpulan, akuisisi, dan preservasi bukti digital (prinsip *relevance, reliability, sufficiency*; *auditability, repeatability, reproducibility, justifiability*).
- **NIST CFTT** — *Computer Forensics Tool Testing*: metodologi dan hasil uji *disk imaging tools* dan *write blocker*.
- **NIST SP 800-86** — *Guide to Integrating Forensic Techniques into Incident Response*.
- **NIST FIPS 180-4** — *Secure Hash Standard* (SHA-1/SHA-256).
- **Exterro FTK Imager** — dokumentasi *tools* (exterro.com/digital-forensics-software/ftk-imager).
- **Microsoft PowerShell `Get-FileHash`** — learn.microsoft.com/powershell/module/microsoft.powershell.utility/get-filehash

---

*Dokumen ini adalah panduan teknis lapangan dan bukan pengganti prosedur resmi. Prosedur administrasi penyidikan (surat perintah, penyitaan, berita acara) tetap mengikuti ketentuan dan SOP yang berlaku di satuan masing-masing.*
