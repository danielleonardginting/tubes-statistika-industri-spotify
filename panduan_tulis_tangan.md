# Panduan Perhitungan Manual (Tulis Tangan) Sesuai Materi Dosen (`Slide W9`-`W13`)

Dokumen ini adalah lembar contekan perhitungan manual siap bagi untuk 5 anggota tim (plus 1 lembar bonus Korelasi Pearson sesuai `Slide W13`). Seluruh notasi, urutan 6 tahap uji hipotesis, rumus jalan pintas One-Way ANOVA (`T•ⱼ`, `T••`, `SST`, `SSK`, `SSE`), format tabel Chi-Square (`o`, `e`, `v`), dan uji prasyarat F rasio 2 variansi telah diselaraskan 100% dengan slide kuliah Bu Istifa Shania Putri dan bersumber langsung dari `hasil_analisis.json` (`random_state=42`, `ddof=1`).

> **Pembagian Kerja & Penamaan File Scan (simpan ke folder `lampiran_tulis_tangan/`):**
> 1. Lembar 1 (Slovin & Stratified) -> `01_slovin_stratified.png` (atau `.jpg`)
> 2. Lembar 2 (Uji Hipotesis 1: Uji F Variansi + Uji t' Kasus e + CI 95%) -> `02_uji_hipotesis_1.png`
> 3. Lembar 3 (Uji Hipotesis 2: Uji z 1 Proporsi + CI 95%) -> `03_uji_hipotesis_2.png`
> 4. Lembar 4 (One-Way ANOVA: `SST`, `SSK`, `SSE`, `MSK`, `MSE`, `F_hitung`) -> `04_anova_manual.png`
> 5. Lembar 5 (Uji Chi-Square Independensi 3 × 2) -> `05_chisquare_manual.png`
> 6. Lembar 6 (Bonus `Slide W13`: Korelasi Pearson `danceability` vs `valence` & Uji t)

---
## Lembar 1: Perhitungan Ukuran Sampel Slovin & Alokasi Stratified Random Sampling

### Diketahui
- Populasi bersih 8 genre utama: `N = 7.906` lagu
- Batas galat pengambilan sampel (margin of error): `e = 5% = 0,05` (`e² = 0,0025`)
- Jumlah strata genre: `k = 8` (`acoustic`, `ambient`, `classical`, `edm`, `hip-hop`, `jazz`, `metal`, `pop`)

### Langkah Pengerjaan
**A. Menentukan Ukuran Sampel Minimum (Rumus Slovin):**
```
n = N / (1 + N × e²)
n = 7906 / (1 + 7906 × 0,05²)
n = 7906 / (1 + 7906 × 0,0025)
n = 7906 / (1 + 19,7650)
n = 7906 / 20,7650
n = 380,7368
Dibulatkan ke atas (ceiling) -> n = 381 sampel
```

**B. Alokasi Proporsional per Strata (`nₕ = (Nₕ / N) × n`, metode Largest Remainder):**

| Genre (`track_genre`) | `Nₕ` | Proporsi (`Nₕ / N`) | `nₕ` Eksak | Floor | Sisa | Alokasi Final (`nₕ`) |
|---|---:|---:|---:|---:|---:|---:|
| acoustic | 1000 | 0,1265 (12,65%) | 48,1912 | 48 | 0,1912 | **48** |
| ambient | 999 | 0,1264 (12,64%) | 48,1431 | 48 | 0,1431 | **48** |
| classical | 933 | 0,1180 (11,80%) | 44,9624 | 44 | 0,9624 | **45** |
| edm | 993 | 0,1256 (12,56%) | 47,8539 | 47 | 0,8539 | **48** |
| hip-hop | 991 | 0,1253 (12,53%) | 47,7575 | 47 | 0,7575 | **48** |
| jazz | 999 | 0,1264 (12,64%) | 48,1431 | 48 | 0,1431 | **48** |
| metal | 998 | 0,1262 (12,62%) | 48,0949 | 48 | 0,0949 | **48** |
| pop | 993 | 0,1256 (12,56%) | 47,8539 | 47 | 0,8539 | **48** |
| **Total** | **7906** | **1,0000 (100,00%)** | **381,0000** | **377** | **+4** | **381** |

### Konfirmasi Output Python & Makna Operasional
- Output Python (`analisis_spotify.py`, `random_state = 42`): `n = 381` tepat (`45` lagu `classical`, masing-masing `48` lagu untuk 7 genre lain).
- **Kesimpulan:** Seluruh delapan genre terwakili secara proporsional sehingga pengujian antargenre untuk Persona 1 bebas dari bias ukuran kelompok.

### Checklist Kerapian Scan (Lembar 1)
- [ ] Tulis di kertas HVS polos atau folio bergaris rapi memakai pulpen hitam/biru gelap.
- [ ] Garis bawah atau beri kotak pada hasil akhir `n = 381` dan kolom `Alokasi Final (nₕ)`.
- [ ] Scan tegak lurus, pencahayaan merata, simpan sebagai `lampiran_tulis_tangan/01_slovin_stratified.png` (atau `.jpg`).

---
## Lembar 2: Uji Hipotesis 1 (`popularity` Eksplisit vs Non-Eksplisit + CI 95%)
*Mengikuti alur `Slide W10` hal. 14 & 16 (Uji F Rasio 2 Variansi) lalu `Slide W10` hal. 4 Kasus (e) (Uji `t'`)*

### Diketahui
Misalkan `μ₁` = rata-rata `popularity` lagu eksplisit (`explicit = True`) dan `μ₂` = rata-rata `popularity` lagu non-eksplisit (`explicit = False`). Dari sampel `n = 381` (`ddof = 1`):
- Grup 1 (Eksplisit): `n₁ = 31`, `x̄₁ = 44,0323`, `s₁ = 36,6456`, `s₁² = 1.342,8989`, `s₁²/n₁ = 43,3193`
- Grup 2 (Non-Eksplisit): `n₂ = 350`, `x̄₂ = 35,6171`, `s₂ = 28,7602`, `s₂² = 827,1481`, `s₂²/n₂ = 2,3633`
- Taraf keberartian: `α = 0,05` (uji dua sisi: `α/2 = 0,025`); nilai hipotesis selisih `d₀ = 0`.

### Langkah Pengerjaan
**Bagian A: Uji Prasyarat Kesamaan Dua Variansi (Uji Statistik F, `Slide W10` hal. 14 & 16)**
1. `H₀ : σ₁² = σ₂²`
2. `H₁ : σ₁² ≠ σ₂²` (uji dua sisi)
3. `α = 0,05` (`α/2 = 0,025`); `v₁ = n₁ − 1 = 30`; `v₂ = n₂ − 1 = 349`
4. Daerah kritis: tolak `H₀` jika `f < f_(0,975)(30, 349)` atau `f > f_(0,025)(30, 349)`. Batas kritis: `f_bawah = 1 / f_(0,025)(349, 30) = 0,551` dan `f_atas = 1,609`.
5. Perhitungan:
   ```
   f = s₁² / s₂² = 1.342,8989 / 827,1481 = 1,6235
   ```
6. Keputusan: **Tolak H0** (`1,6235 > 1,609`, `p-value = 0,0456`). Kesimpulan prasyarat: variansi kedua kelompok berbeda (`σ₁² ≠ σ₂²`), sehingga uji 2 rataan memakai **Kasus (e): Uji `t'`** (`Slide W10` hal. 4).

**Bagian B: Uji 2 Rataan Kasus (e) (`σ₁ ≠ σ₂` tidak diketahui, `Slide W10` hal. 4)**
1. `H₀ : μ₁ − μ₂ = 0` (atau `μ₁ = μ₂`)
2. `H₁ : μ₁ − μ₂ ≠ 0` (atau `μ₁ ≠ μ₂`, uji dua sisi)
3. `α = 0,05` (`α/2 = 0,025`)
4. Daerah kritis: `t' < −t_(0,025; v)` atau `t' > t_(0,025; v)`, bila `t' = [(x̄₁ − x̄₂) − d₀] / √(s₁²/n₁ + s₂²/n₂)`.
   Hitung derajat kebebasan `v` terlebih dahulu:
   ```
   v = (s₁²/n₁ + s₂²/n₂)² / [ (s₁²/n₁)² / (n₁ − 1) + (s₂²/n₂)² / (n₂ − 1) ]
     = (43,3193 + 2,3633)² / [ (43,3193)² / 30 + (2,3633)² / 349 ]
     = (45,6826)² / [ 62,5521 + 0,0160 ]
     = 2.086,9000 / 62,5681 = 33,3540  (dibulatkan v ≈ 33 untuk tabel t)
   ```
   Dari tabel t: `t_(0,025; 33) = 2,035` (presisi eksak `v = 33,3540` -> `t_kritis = 2,034`). Daerah kritis: tolak `H₀` jika `t' < −2,034` atau `t' > 2,034`.
5. Perhitungan `t'` dan Selang Kepercayaan 95%:
   ```
   x̄₁ − x̄₂ = 44,0323 − 35,6171 = 8,4151
   SE       = √(43,3193 + 2,3633) = √(45,6826) = 6,7589
   t'       = (8,4151 − 0) / 6,7589 = 1,2450

   Selang Kepercayaan 95% (μ₁ − μ₂):
   CI 95%   = (x̄₁ − x̄₂) ± t_(0,025; v) × SE
            = 8,4151 ± (2,0337 × 6,7589)
            = 8,4151 ± 13,7455
            = [-5,3304 ; 22,1606]
   ```
6. Keputusan: **Gagal menolak H0** (`−2,034 < 1,2450 < 2,034`, dan CI 95% memuat nilai `0`).

### Konfirmasi Nilai Tabel & Output Python
- SciPy (`ttest_ind(..., equal_var=False)`): `t' = 1,2450`, `v = 33,3540`, `p-value = 0,2218`, selisih manual vs Python = `0,0000`.
- **Kesimpulan Kontekstual (Persona 1 & 2):** Belum cukup bukti statistik bahwa rata-rata popularitas lagu eksplisit berbeda dari non-eksplisit. Kebijakan filter brand safety Persona 1 tidak mengorbankan popularitas rata-rata, dan penambahan lirik eksplisit oleh tim A&R (Persona 2) bukan jaminan peningkatan popularitas.

### Checklist Kerapian Scan (Lembar 2)
- [ ] Tuliskan Bagian A (Uji F Variansi) sebelum Bagian B (Uji `t'`) agar alur pemilihan Kasus (e) persis seperti `Slide W10`.
- [ ] Beri kotak pada nilai `f = 1,6235`, `v = 33,3540`, `t' = 1,2450`, dan `CI 95%`.
- [ ] Simpan scan sebagai `lampiran_tulis_tangan/02_uji_hipotesis_1.png` (atau `.jpg`).

---
## Lembar 3: Uji Hipotesis 2 (Uji Proporsi Sampel Besar `danceability ≥ 0,5` + CI 95%)
*Mengikuti format `Slide W10` hal. 9-10 (Latihan Uji Proporsi Sampel Besar)*

### Diketahui
- Ukuran sampel: `n = 381` (sampel besar; syarat `n × p₀ = 190,5 ≥ 5` dan `n × q₀ = 190,5 ≥ 5` terpenuhi)
- Banyak lagu dengan `danceability ≥ 0,5`: `x = 217`
- Proporsi acuan: `p₀ = 0,50`, sehingga `q₀ = 1 − p₀ = 0,50`
- Proporsi sampel: `p̂ = x / n = 217 / 381 = 0,5696` (`56,96%`), `q̂ = 1 − p̂ = 0,4304`

### Langkah Pengerjaan
1. `H₀ : p = 0,50` (atau `p ≤ 0,50`, proporsi lagu dengan `danceability ≥ 0,5` tidak melebihi 50%)
2. `H₁ : p > 0,50` (proporsi melebihi 50%; uji satu sisi kanan)
3. `α = 0,05`
4. Daerah kritis: `z > z_(0,05) = 1,645`, bila `z = (p̂ − p₀) / √(p₀ q₀ / n)`
5. Perhitungan `z` dan Selang Kepercayaan 95%:
   ```
   p̂  = 217 / 381 = 0,5696
   SE₀ = √(p₀ q₀ / n) = √((0,50)(0,50) / 381) = √(0,000656) = 0,0256
   z   = (0,5696 − 0,5000) / 0,0256 = 0,0696 / 0,0256 = 2,7153

   Selang Kepercayaan 95% Proporsi (p):
   SE(p̂)  = √(p̂ q̂ / n) = √((0,5696)(0,4304) / 381) = 0,0254
   CI 95% (dua sisi) = 0,5696 ± (1,960 × 0,0254) = 0,5696 ± 0,0497
                     = [0,5198 ; 0,6193]
   Batas bawah CI 95% satu sisi = 0,5696 − (1,645 × 0,0254) = 0,5278
   ```
6. Keputusan: **Tolak H0** (`2,7153 > 1,645`, `p-value = 0,0033 < 0,05`).

### Konfirmasi Nilai Tabel & Output Python
- Statsmodels (`proportions_ztest(..., prop_var=0.5, alternative='larger')`): `z = 2,7153`, `p-value = 0,0033`, selisih manual vs Python = `0,0000`.
- **Kesimpulan Kontekstual (Persona 1):** Cukup bukti statistik bahwa proporsi lagu ber-`danceability ≥ 0,5` pada delapan genre utama melebihi 50% (estimasi 51,98%-61,93%). Inventaris lagu ritmis memadai untuk playlist aktivitas dan olahraga.

### Checklist Kerapian Scan (Lembar 3)
- [ ] Pastikan penyebut `z` memakai `p₀ q₀ = (0,50)(0,50)` dan penyebut CI memakai `p̂ q̂`.
- [ ] Gambar sketsa kecil kurva normal dengan daerah penolakan ekor kanan `z > 1,645` seperti `Slide W10` hal. 5.
- [ ] Simpan scan sebagai `lampiran_tulis_tangan/03_uji_hipotesis_2.png` (atau `.jpg`).

---
## Lembar 4: Perhitungan Manual One-Way ANOVA (`energy` Antar 8 Genre)
*Mengikuti notasi dan rumus jalan pintas ukuran sampel berbeda pada `Slide W12` hal. 13-15 & 21-23*

### Diketahui
- Jumlah perlakuan (genre): `k = 8`, total sampel: `N = 381` (ukuran sampel berbeda: `classical` `nⱼ = 45`, 7 genre lain `nⱼ = 48`).
- Jumlah seluruh data: `T•• = 200,8291` (rataan total `ȳ•• = 0,5271`).
- Jumlah kuadrat seluruh data: `∑∑ yᵢⱼ² = 136,5914`.

| Kelompok Genre (`j`) | `nⱼ` | Jumlah (`T•ⱼ`) | Rataan (`ȳ•ⱼ`) | `T•ⱼ² / nⱼ` |
|---|---:|---:|---:|---:|
| acoustic | 48 | 24,1465 | 0,5031 | 12,1469 |
| ambient | 48 | 11,7917 | 0,2457 | 2,8967 |
| classical | 45 | 9,0986 | 0,2022 | 1,8396 |
| edm | 48 | 36,3390 | 0,7571 | 27,5109 |
| hip-hop | 48 | 32,5860 | 0,6789 | 22,1218 |
| jazz | 48 | 16,2133 | 0,3378 | 5,4765 |
| metal | 48 | 40,4020 | 0,8417 | 34,0067 |
| pop | 48 | 30,2520 | 0,6302 | 19,0663 |
| **Total** | **`N = 381`** | **`T•• = 200,8291`** | **`ȳ•• = 0,5271`** | **`∑(T•ⱼ²/nⱼ) = 125,0656`** |

### Langkah Pengerjaan (`Slide W12` hal. 14-15)
1. `H₀ : μ₁ = μ₂ = μ₃ = μ₄ = μ₅ = μ₆ = μ₇ = μ₈` (rata-rata `energy` kedelapan genre sama)
2. `H₁ : paling sedikit ada dua rata-rata energy genre yang tidak sama`
3. `α = 0,05`; `v₁ = k − 1 = 8 − 1 = 7`; `v₂ = N − k = 381 − 8 = 373`
4. Daerah kritis: `F(0,05; 7; 373) = 2,034` -> tolak `H₀` jika `F_hitung > 2,034`
5. Perhitungan Jumlah Kuadrat (`SST`, `SSK`, `SSE`) dan Tabel One-Way ANOVA:
   ```
   Faktor koreksi = T••² / N = (200,8291)² / 381 = 105,8591
   SST = ∑∑ yᵢⱼ² − T••² / N = 136,5914 − 105,8591 = 30,7323
   SSK = ∑(T•ⱼ² / nⱼ) − T••² / N = 125,0656 − 105,8591 = 19,2065
   SSE = SST − SSK = 30,7323 − 19,2065 = 11,5258
   Cek: SSK + SSE = 19,2065 + 11,5258 = 30,7323 = SST (cocok)

   MSK = SSK / (k − 1) = 19,2065 / 7 = 2,7438
   MSE = S² = SSE / (N − k) = 11,5258 / 373 = 0,0309
   F_hitung = MSK / MSE = 2,7438 / 0,0309 = 88,7945
   ```

   **Tabel ANOVA One-Way (`Slide W12` hal. 15):**

   | Sumber Variansi | `SS` | `v` | `MS` | `F_hitung` |
   |---|---:|---:|---:|---:|
   | Perlakuan | 19,2065 | 7 | 2,7438 | **88,7945** |
   | Error | 11,5258 | 373 | 0,0309 | - |
   | Total | 30,7323 | 380 | - | - |

6. Keputusan: **Tolak H0** karena `F_hitung = 88,7945 > F_tabel = 2,034`.

### Konfirmasi Nilai Tabel & Output Python
- SciPy `f_oneway` & Statsmodels `anova_lm`: `F = 88,7945`, `p-value = 1.6740e-75` (identik dengan perhitungan manual).
- Catatan pelengkap (`Slide W12` hal. 27): perhitungan manual cukup sampai Tabel ANOVA dan keputusan Uji F; uji lanjut Tukey HSD di Python melacak bahwa 23 dari 28 pasangan genre berbeda signifikan.
- **Kesimpulan Kontekstual (Persona 1 & 2):** Rata-rata tingkat `energy` kedelapan genre tidak sama, memvalidasi segmentasi playlist lintas intensitas (tinggi, sedang, tenang).

### Checklist Kerapian Scan (Lembar 4)
- [ ] Pastikan memakai notasi dosen **`SSK`**, **`SSE`**, **`SST`**, **`MSK`**, **`MSE`**, **`v`** (bukan `SSB`/`SSW`).
- [ ] Tulis baris pengecekan `SSK + SSE = SST` dan tabel ANOVA 5 kolom rapi dengan penggaris.
- [ ] Simpan scan sebagai `lampiran_tulis_tangan/04_anova_manual.png` (atau `.jpg`).

---
## Lembar 5: Perhitungan Manual Uji Chi-Square Independensi (Tabel 3 × 2)
*Mengikuti format Langkah 0-6 dan tabel 6 kolom pada `Slide W11` hal. 5-15*

### Diketahui (Langkah 0)
- Pada tabel kontingensi awal 8 × 2 (`r = 8`, `k = 2`), terdapat **8 dari 16 sel (50,00%)** yang melanggar syarat `e ≥ 5` (nilai terkecil `e_min = 3,6614`).
- Sesuai prosedur `Slide W11` hal. 14 & 20, 8 genre digabung ke 3 kelompok genre makro (`r = 3`, `k = 2`, `n = 381`):
  - Baris 1: `High-Intensity (Hip-Hop, EDM, Metal)` -> `o₁₁ = 116`, `o₁₂ = 28`, `n₁ₒ = 144`
  - Baris 2: `Mainstream & Acoustic (Pop, Acoustic)` -> `o₂₁ = 93`, `o₂₂ = 3`, `n₂ₒ = 96`
  - Baris 3: `Calm & Instrumental (Jazz, Ambient, Classical)` -> `o₃₁ = 141`, `o₃₂ = 0`, `n₃ₒ = 141`
  - Total Kolom: `nₒ₁ (Non-Eksplisit) = 350`, `nₒ₂ (Eksplisit) = 31`, `n = 381`.
- Ditanya: apakah kelompok genre berhubungan/berkaitan dengan status konten eksplisit? (Kata kunci *berkaitan* -> **Uji Independensi**).

### Langkah Pengerjaan (`Slide W11` hal. 5, 13-15)
1. `H₀ : kelompok genre dan status explicit saling bebas (tidak berhubungan)`
2. `H₁ : kelompok genre dan status explicit tidak saling bebas (berhubungan)`
3. `α = 0,05`
4. Derajat kebebasan `v = (r − 1)(k − 1) = (3 − 1)(2 − 1) = 2` -> `χ²_(0,05 ; 2) = 5,991`. Daerah kritis: tolak `H₀` jika `χ²_hitung > 5,991`.
5. Hitung frekuensi harapan `eᵢⱼ = (nᵢₒ × nₒⱼ) / n`, cek semua `e ≥ 5`, lalu hitung `χ²`:
   ```
   e_11 = (144 × 350) / 381 = 132,2835  (>= 5)
   e_12 = (144 × 31) / 381 = 11,7165  (>= 5)
   e_21 = (96 × 350) / 381 = 88,1890  (>= 5)
   e_22 = (96 × 31) / 381 = 7,8110  (>= 5)
   e_31 = (141 × 350) / 381 = 129,5276  (>= 5)
   e_32 = (141 × 31) / 381 = 11,4724  (>= 5)
   ```

   **Tabel Perhitungan Chi-Square (`Slide W11` hal. 11 & 15):**

   | Sel (Kelompok Genre, Explicit) | `o` | `e` | `o − e` | `(o − e)²` | `(o − e)² / e` |
   |---|---:|---:|---:|---:|---:|
   | High-Intensity, Non-Eksplisit | 116 | 132,2835 | -16,2835 | 265,1512 | 2,0044 |
   | High-Intensity, Eksplisit | 28 | 11,7165 | 16,2835 | 265,1512 | 22,6305 |
   | Mainstream & Acoustic, Non-Eksplisit | 93 | 88,1890 | 4,8110 | 23,1459 | 0,2625 |
   | Mainstream & Acoustic, Eksplisit | 3 | 7,8110 | -4,8110 | 23,1459 | 2,9632 |
   | Calm & Instrumental, Non-Eksplisit | 141 | 129,5276 | 11,4724 | 131,6169 | 1,0161 |
   | Calm & Instrumental, Eksplisit | 0 | 11,4724 | -11,4724 | 131,6169 | 11,4724 |
   | **Jumlah** | **381** | **381,0000** | **0,0000** | - | **`χ² = 40,3492`** |

6. Keputusan: **Tolak H0** karena `χ²_hitung = 40,3492 > χ²_(0,05 ; 2) = 5,991`.

### Konfirmasi Nilai Tabel & Output Python
- SciPy (`chi2_contingency(ct3, correction=False)`): `χ² = 40,3492`, `v = 2`, `p-value = 1.7309e-09`, selisih manual vs Python = `0,0000`.
- **Kesimpulan Kontekstual (Persona 1 & 2):** Terdapat keterkaitan erat antara kelompok genre dan status konten eksplisit. Sebanyak 28 dari 31 lagu eksplisit terkonsentrasi pada kelompok High-Intensity sehingga moderasi brand safety dapat difokuskan ke segmen tersebut.

### Checklist Kerapian Scan (Lembar 5)
- [ ] Tulis catatan singkat pelanggaran syarat `e < 5` pada tabel 8 × 2 sebelum menyusun tabel 3 × 2.
- [ ] Pakai notasi huruf kecil `o`, `e`, `r`, `k`, `v`, dan tabel 6 kolom persis `Slide W11`.
- [ ] Simpan scan sebagai `lampiran_tulis_tangan/05_chisquare_manual.png` (atau `.jpg`).

---
## Lembar 6 (Bonus `Slide W13`): Perhitungan Manual Korelasi Pearson (`danceability` vs `valence`) & Uji t
*Mengikuti rumus cepat `Sₓₓ, Sᵧᵧ, Sₓᵧ`, `r`, `r²`, dan Uji t Korelasi pada `Slide W13` hal. 5-8 & 11-12*

### Diketahui
Misalkan `x = danceability` dan `y = valence` pada sampel `n = 381`:
- `∑x = 201,1756` (`x̄ = 0,5280`), `∑x² = 119,2306`
- `∑y = 164,2825` (`ȳ = 0,4312`), `∑y² = 91,8099`
- `∑xy = 96,2265`

### Langkah Pengerjaan
**(a) Menghitung `Sₓₓ`, `Sᵧᵧ`, `Sₓᵧ`, `r`, dan Tafsirannya (Walpole, `Slide W13` hal. 5):**
```
Sₓₓ = ∑x² − (∑x)² / n = 119,2306 − (201,1756)² / 381 = 13,0058
Sᵧᵧ = ∑y² − (∑y)² / n = 91,8099 − (164,2825)² / 381 = 20,9733
Sₓᵧ = ∑xy − (∑x)(∑y) / n = 96,2265 − (201,1756 × 164,2825) / 381 = 9,4820
r   = Sₓᵧ / √(Sₓₓ × Sᵧᵧ) = 9,4820 / √(13,0058 × 20,9733) = 0,5741
r²  = (0,5741)² = 0,3296 = 32,96%
```
Tafsiran Walpole: `r = 0,5741` berada pada interval `0,40 - 0,599` -> hubungan linier **Positif, Cukup**.

**(b) Uji Hipotesis Korelasi (Uji t, `Slide W13` hal. 8 & 12):**
1. `H₀ : ρ = 0` (tidak ada hubungan linier signifikan)
2. `H₁ : ρ ≠ 0` (ada hubungan linier signifikan)
3. `α = 0,05`; `v = n − 2 = 381 − 2 = 379` -> `t_(0,025 ; 379) = 1,966`
4. Daerah kritis: tolak `H₀` jika `|t_hitung| > 1,966`
5. Perhitungan:
   ```
   t = r √(n − 2) / √(1 − r²) = 0,5741 × √(379) / √(1 − 0,3296) = 13,6507
   ```
6. Keputusan: **Tolak H0** (`13,6507 > 1,966`, `p-value = 8.7154e-35`).
   Kesimpulan: terdapat hubungan linier positif signifikan tingkat **Cukup** antara `danceability` dan `valence` (32,96% variasi `valence` dijelaskan secara linier oleh `danceability`).
