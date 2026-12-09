# Parameter Tambahan

Parameter/asumsi di luar soal. Setiap kali menambah asumsi di model, tambahkan satu baris di sini.

| Parameter | Nilai | Alasan | Dipakai di model |
|---|---|---|---|
| Target utilisasi desain | <= 85% | Dasar jumlah server: c = ceil(λ·E[S] / 0,85). Hasil: 12 desk Eco, 3 desk Prio, 6 lane Reg, 3 lane Prio, 3 gate | B, C |
| Check-in gabungan, Priority duluan | Ke-15 desk melayani dua kelas: ambil dari `PrioCheckInQueue` kalau ada antrian, kalau kosong dari `EcoCheckInQueue` (non-preemptive). Waktu layanan ikut kelas penumpang | Pooling: tidak ada desk menganggur selama masih ada yang antri, dan fast-track Priority benar-benar lebih cepat tanpa tambah server | C |
| Security gabungan, Priority duluan | Ke-9 lane melayani dua kelas: ambil dari `PrioSecurityQueue` kalau ada antrian, kalau kosong dari `EcoSecurityQueue` (non-preemptive) | Sama seperti check-in | C |
| Durasi run | 4 jam (240 menit) | Sistem terminating | A, B, C |
| Warm-up | 0 (tanpa warm-up) | Sistem terminating, mulai dari kondisi kosong | A, B, C |
| Waktu jalan ke check-in | Triangular(min 1, mode 2, max 3) menit | Sesuai cfg (`WalkToCheckInDist`) | A, B, C |
| Waktu jalan check-in ke security | Triangular(min 1, mode 2, max 4) menit | Sesuai cfg (`WalkToSecurityDist`) | A, B, C |
| Waktu jalan security ke lounge/gate | Triangular(min 2, mode 4, max 6) menit | Sesuai cfg (`WalkToLoungeDist`) | A, B, C |
|  |  |  |  |
