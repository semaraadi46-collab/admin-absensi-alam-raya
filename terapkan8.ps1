# Perbaikan Excel 2: judul kolom tidak tertutup filter, jam pulang < jam masuk ditandai 'Periksa', posisi gulir tetap.
$ErrorActionPreference = 'Stop'
if (-not (Test-Path 'laporan.html')) { "laporan.html tidak ditemukan. Jalankan dari folder admin-alam-raya."; return }
$p = (Resolve-Path 'laporan.html').Path
$t = [IO.File]::ReadAllText($p)
if ($t.Contains('function xlsDurasi') -eq $false) { "Perbaikan Excel pertama belum terpasang, file tidak diubah"; return }
if ($t.Contains('topLeftCell')) { "Sudah pernah diterapkan, file tidak diubah"; return }
$d = @(
  @('if (d < 0) d += 1440;', 'if (d < 0) return -1;', 1),
  @('durasi: d === null ? ''-'' : d / 1440,', 'durasi: d === null ? ''-'' : (d < 0 ? ''Periksa'' : d / 1440),', 1),
  @('if (key === ''pulang'' && r.pulang === ''Belum Pulang'') return ''FFFEE2E2'';', 'if (key === ''pulang'' && r.pulang === ''Belum Pulang'') return ''FFFEE2E2'';
                        if (key === ''durasi'' && r.durasi === ''Periksa'') return ''FFFED7AA'';', 1),
  @('per[k] = { nama: k, hadir: 0, sakit: 0, izin: 0, belum: 0, menit: 0 };', 'per[k] = { nama: k, hadir: 0, sakit: 0, izin: 0, belum: 0, cek: 0, menit: 0 };', 1),
  @('if (r._d === null) p.belum++; else p.menit += r._d;', 'if (r._d === null) p.belum++; else if (r._d < 0) p.cek++; else p.menit += r._d;', 1),
  @('var tot = { hadir: 0, sakit: 0, izin: 0, belum: 0, menit: 0 };', 'var tot = { hadir: 0, sakit: 0, izin: 0, belum: 0, cek: 0, menit: 0 };', 1),
  @('tot.belum += p.belum; tot.menit += p.menit;', 'tot.belum += p.belum; tot.cek += p.cek; tot.menit += p.menit;', 1),
  @('belum: p.belum, jam: p.menit / 1440 };', 'belum: p.belum, cek: p.cek, jam: p.menit / 1440 };', 1),
  @('{ header: ''Belum Pulang'', key: ''belum'', width: 15, align: ''center'' },', '{ header: ''Belum Pulang'', key: ''belum'', width: 18, align: ''center'' },
                    { header: ''Perlu Dicek'', key: ''cek'', width: 16, align: ''center'' },', 1),
  @('belum: tot.belum, jam: tot.menit / 1440 } });', 'belum: tot.belum, cek: tot.cek, jam: tot.menit / 1440 } });', 1),
  @('{ header: ''No'', key: ''no'', width: 6, align: ''center'' },', '{ header: ''No'', key: ''no'', width: 8, align: ''center'' },', 4),
  @('{ header: ''Tanggal'', key: ''tanggal'', width: 13,', '{ header: ''Tanggal'', key: ''tanggal'', width: 15,', 1),
  @('{ header: ''Jam Masuk'', key: ''masuk'', width: 11,', '{ header: ''Jam Masuk'', key: ''masuk'', width: 15,', 1),
  @('{ header: ''Jam Pulang'', key: ''pulang'', width: 14,', '{ header: ''Jam Pulang'', key: ''pulang'', width: 16,', 1),
  @('{ header: ''Total Jam Kerja'', key: ''durasi'', width: 13,', '{ header: ''Total Jam Kerja'', key: ''durasi'', width: 19,', 1),
  @('{ header: ''Hari Hadir'', key: ''hadir'', width: 13,', '{ header: ''Hari Hadir'', key: ''hadir'', width: 16,', 1),
  @('{ header: ''Sakit'', key: ''sakit'', width: 10,', '{ header: ''Sakit'', key: ''sakit'', width: 12,', 1),
  @('{ header: ''Izin'', key: ''izin'', width: 10,', '{ header: ''Izin'', key: ''izin'', width: 12,', 1),
  @('{ header: ''Total Jam Kerja'', key: ''jam'', width: 16,', '{ header: ''Total Jam Kerja'', key: ''jam'', width: 19,', 1),
  @('{ views: [{ state: ''frozen'', ySplit: 5 }] }', '{ views: [{ state: ''frozen'', xSplit: 0, ySplit: 5, topLeftCell: ''A6'', activeCell: ''A6'' }] }', 1)
)
$ok = $true
foreach ($x in $d) { $c = ([regex]::Matches($t, [regex]::Escape($x[0]))).Count; "Ditemukan $c x (harus $($x[2]))"; if ($c -ne $x[2]) { $ok = $false } }
if (-not $ok) { "Ada yang tidak sesuai jumlahnya, file TIDAK diubah"; return }
Copy-Item $p "$env:USERPROFILE\Desktop\laporan-cadangan-excel2.html"
foreach ($x in $d) { $t = $t.Replace($x[0], $x[1]) }
[IO.File]::WriteAllText($p, $t, (New-Object Text.UTF8Encoding($false)))
"Berhasil. Cadangan: $env:USERPROFILE\Desktop\laporan-cadangan-excel2.html"
