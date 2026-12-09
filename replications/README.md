# Cadangan: 10 Replikasi

Folder ini **cadangan** untuk menjawab pertanyaan dosen soal confidence interval dan jumlah replikasi. Report dan slide utama memakai 1 run dari `models/`; isi folder ini tidak ditampilkan kecuali ditanya.

## Isi

| Path | Isi |
|---|---|
| `A_existing/`, `B_proposed_1/`, `C_proposed_2/` | Cfg `*_10rep.cfg` + log dan `.rep` hasil 10 replikasi (semua replikasi dalam satu file per jenis log) |
| `Replication_Analysis.ipynb` | KPI per replikasi, 95% CI, cek jumlah replikasi (n*), paired-t dengan Bonferroni, grafik |
| `results/` | Tabel hasil dalam CSV |
| `figures/` | Boxplot, B vs C per replikasi, rata-rata dengan CI |

## Beda dengan cfg di `models/`

Hanya 2 baris di bagian `Simulation`:

```
Simulation GlobalSubstreamSeed { [Simulation].ReplicationNumber }   # aslinya { 1 }
Simulation NumberOfReplications { 10 }                               # baris baru
```

- Replikasi 1 identik dengan run tunggal di `models/`.
- Replikasi ke-i memakai angka acak yang sama di ketiga model (common random numbers), jadi perbandingan memakai paired-t.

## Hasil utama (95% CI, n = 10)

| KPI | A – Existing | B – Proposed 1 | C – Proposed 2 |
|---|---|---|---|
| Mean cycle time, all (min) | 92.23 ± 1.93 | 13.14 ± 0.18 | 12.69 ± 0.05 |
| Mean cycle time, Economy (min) | 112.83 ± 1.65 | 13.18 ± 0.09 | 13.09 ± 0.07 |
| Mean cycle time, Priority (min) | 79.89 ± 3.47 | 13.04 ± 0.41 | 11.79 ± 0.04 |
| Total average queue (pax) | 469.75 ± 15.31 | 4.00 ± 0.92 | 1.80 ± 0.31 |
| Throughput (%) | 18.31 ± 0.36 | 94.36 ± 0.56 | 94.54 ± 0.58 |

B vs C (paired-t, Bonferroni 98.3%): C **signifikan lebih baik**. Overall cycle time −0.45 min (CI 0.28 s.d. 0.62), Economy −0.09 min, Priority −1.26 min (10/10 replikasi), total antrian −2.2 pax. Throughput tidak berbeda (p = 0.09). Di C, Priority 1.30 min lebih cepat dari Economy (p < 0.001); di B tidak berbeda (p = 0.40).

## Menjalankan ulang

Buka cfg di JaamSim lalu Run (10 replikasi berjalan otomatis), atau tanpa GUI:

```
JaamSim2026-05.exe Proposed_System_1_10rep.cfg -b -h
```

Lalu `Run All` di `Replication_Analysis.ipynb`.
