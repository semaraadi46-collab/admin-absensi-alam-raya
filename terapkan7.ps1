# Perbaikan Excel: tampilan profesional untuk Rekapitulasi Laporan (ExcelJS dimuat saat tombol diklik).
$ErrorActionPreference = 'Stop'
if (-not (Test-Path 'laporan.html')) { "laporan.html tidak ditemukan. Jalankan dari folder admin-alam-raya."; return }
$p = (Resolve-Path 'laporan.html').Path
$t = [IO.File]::ReadAllText($p)
if ($t.Contains('function xlsBangun')) { "Sudah pernah diterapkan, file tidak diubah"; return }

$js = @'
function muatExcelJs() {
            return new Promise(function (ok, gagal) {
                if (window.ExcelJS) return ok();
                var s = document.createElement('script');
                s.src = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';
                s.onload = function () { ok(); };
                s.onerror = function () { gagal(new Error('Pustaka Excel gagal dimuat. Periksa koneksi internet.')); };
                document.head.appendChild(s);
            });
        }
        function xlsMenit(s) {
            var x = String(s || '').match(/^(\d{1,2}):(\d{2})/);
            return x ? (+x[1]) * 60 + (+x[2]) : null;
        }
        function xlsDurasi(masuk, pulang) {
            var a = xlsMenit(masuk), b = xlsMenit(pulang);
            if (a === null || b === null) return null;
            var d = b - a;
            if (d < 0) d += 1440;
            return d;
        }
        function xlsKlien(raw) {
            var s = (raw && raw !== '-') ? String(raw).trim() : '';
            var m = s.match(/\[KUNJUNGAN:\s*([^\]]+)\]/i);
            var ket = s.replace(/\[KUNJUNGAN:\s*[^\]]+\]/gi, '').replace(/^[\s\-\u2013:|]+/, '').trim();
            return { klien: m ? m[1].trim() : '', ket: ket };
        }
        function xlsSheet(wb, nama, judul, kolom, baris, opsi) {
            opsi = opsi || {};
            var n = kolom.length;
            var ws = wb.addWorksheet(nama, { views: [{ state: 'frozen', ySplit: 5 }] });
            ws.columns = kolom.map(function (k) { return { key: k.key, width: k.width }; });
            var tipis = { style: 'thin', color: { argb: 'FF94A3B8' } };
            var brd = { top: tipis, left: tipis, bottom: tipis, right: tipis };
            var tgl = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
            ws.mergeCells(1, 1, 1, n);
            ws.getCell(1, 1).value = 'CV. ALAM RAYA';
            ws.getCell(1, 1).font = { bold: true, size: 15, color: { argb: 'FF1E3A5F' } };
            ws.mergeCells(2, 1, 2, n);
            ws.getCell(2, 1).value = judul;
            ws.getCell(2, 1).font = { bold: true, size: 12 };
            ws.mergeCells(3, 1, 3, n);
            ws.getCell(3, 1).value = 'Dicetak: ' + tgl;
            ws.getCell(3, 1).font = { italic: true, size: 9, color: { argb: 'FF64748B' } };
            kolom.forEach(function (k, i) {
                var c = ws.getCell(5, i + 1);
                c.value = k.header;
                c.font = { bold: true, size: 10, color: { argb: 'FFFFFFFF' } };
                c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
                c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
                c.border = brd;
            });
            ws.getRow(5).height = 28;
            baris.forEach(function (r, ri) {
                var row = ws.getRow(6 + ri);
                kolom.forEach(function (k, i) {
                    var c = row.getCell(i + 1);
                    var v = r[k.key];
                    c.value = (v === undefined || v === null || v === '') ? '-' : v;
                    c.border = brd;
                    c.font = { size: 10 };
                    c.alignment = { vertical: 'top', horizontal: k.align || 'left', wrapText: true };
                    if (k.fmt && typeof c.value === 'number') c.numFmt = k.fmt;
                    if (ri % 2 === 1) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
                    if (opsi.warna) {
                        var w = opsi.warna(r, k.key);
                        if (w) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: w } };
                    }
                });
            });
            var last = 5 + baris.length;
            if (opsi.total) {
                last++;
                var tr = ws.getRow(last);
                kolom.forEach(function (k, i) {
                    var c = tr.getCell(i + 1);
                    var v = opsi.total[k.key];
                    c.value = (v === undefined || v === null) ? '' : v;
                    c.font = { bold: true, size: 10 };
                    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFCCFBF1' } };
                    c.border = brd;
                    c.alignment = { vertical: 'middle', horizontal: k.align || 'left' };
                    if (k.fmt && typeof c.value === 'number') c.numFmt = k.fmt;
                });
            }
            ws.autoFilter = { from: { row: 5, column: 1 }, to: { row: 5 + baris.length, column: n } };
            ws.pageSetup = {
                paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0,
                horizontalCentered: true, printTitlesRow: '5:5',
                margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.6, header: 0.3, footer: 0.3 }
            };
            ws.headerFooter.oddFooter = '&LCV. Alam Raya&CHalaman &P dari &N&R&D';
            return ws;
        }
        function xlsBangun(category, data, judul) {
            var wb = new ExcelJS.Workbook();
            wb.creator = 'CV. Alam Raya';
            wb.created = new Date();
            if (category === 'absensi') {
                var warnaStatus = { 'Hadir': 'FFDCFCE7', 'Sakit': 'FFFEF3C7', 'Izin': 'FFDBEAFE' };
                var rows = data.map(function (it, i) {
                    var kk = xlsKlien(it.rencanaKerja);
                    var d = xlsDurasi(it.jamMasuk, it.jamPulang);
                    var foto = [it.fotoMasuk ? 'Masuk' : '', it.fotoPulang ? 'Pulang' : ''].filter(Boolean).join(', ');
                    return {
                        no: i + 1, nama: it.Nama || '-', tanggal: it.Tanggal || '-', status: it.Status || '-',
                        masuk: it.jamMasuk || '-', pulang: it.jamPulang || '-',
                        durasi: d === null ? '-' : d / 1440,
                        klien: kk.klien || '-', gpsMasuk: it.gpsMasuk || '-', gpsPulang: it.gpsPulang || '-',
                        foto: foto || '-', ket: kk.ket || '-', _d: d
                    };
                });
                xlsSheet(wb, 'Rekap Absensi', judul, [
                    { header: 'No', key: 'no', width: 6, align: 'center' },
                    { header: 'Nama Karyawan', key: 'nama', width: 22 },
                    { header: 'Tanggal', key: 'tanggal', width: 13, align: 'center' },
                    { header: 'Status', key: 'status', width: 13, align: 'center' },
                    { header: 'Jam Masuk', key: 'masuk', width: 11, align: 'center' },
                    { header: 'Jam Pulang', key: 'pulang', width: 14, align: 'center' },
                    { header: 'Total Jam Kerja', key: 'durasi', width: 13, align: 'center', fmt: '[h]:mm' },
                    { header: 'Lokasi / Klien', key: 'klien', width: 26 },
                    { header: 'Koordinat Masuk', key: 'gpsMasuk', width: 26 },
                    { header: 'Koordinat Pulang', key: 'gpsPulang', width: 26 },
                    { header: 'Foto', key: 'foto', width: 14, align: 'center' },
                    { header: 'Keterangan', key: 'ket', width: 36 }
                ], rows, {
                    warna: function (r, key) {
                        if (key === 'status') return warnaStatus[r.status] || null;
                        if (key === 'pulang' && r.pulang === 'Belum Pulang') return 'FFFEE2E2';
                        return null;
                    }
                });
                var per = {}, urut = [];
                rows.forEach(function (r) {
                    var k = String(r.nama).trim();
                    if (!per[k]) { per[k] = { nama: k, hadir: 0, sakit: 0, izin: 0, belum: 0, menit: 0 }; urut.push(k); }
                    var p = per[k];
                    if (r.status === 'Sakit') p.sakit++;
                    else if (r.status === 'Izin') p.izin++;
                    else {
                        p.hadir++;
                        if (r._d === null) p.belum++; else p.menit += r._d;
                    }
                });
                urut.sort(function (a, b) { return a.localeCompare(b); });
                var tot = { hadir: 0, sakit: 0, izin: 0, belum: 0, menit: 0 };
                var rk = urut.map(function (k, i) {
                    var p = per[k];
                    tot.hadir += p.hadir; tot.sakit += p.sakit; tot.izin += p.izin; tot.belum += p.belum; tot.menit += p.menit;
                    return { no: i + 1, nama: p.nama, hadir: p.hadir, sakit: p.sakit, izin: p.izin, belum: p.belum, jam: p.menit / 1440 };
                });
                xlsSheet(wb, 'Ringkasan per Karyawan', 'Ringkasan Kehadiran per Karyawan - ' + judul, [
                    { header: 'No', key: 'no', width: 6, align: 'center' },
                    { header: 'Nama Karyawan', key: 'nama', width: 28 },
                    { header: 'Hari Hadir', key: 'hadir', width: 13, align: 'center' },
                    { header: 'Sakit', key: 'sakit', width: 10, align: 'center' },
                    { header: 'Izin', key: 'izin', width: 10, align: 'center' },
                    { header: 'Belum Pulang', key: 'belum', width: 15, align: 'center' },
                    { header: 'Total Jam Kerja', key: 'jam', width: 16, align: 'center', fmt: '[h]:mm' }
                ], rk, { total: { nama: 'TOTAL', hadir: tot.hadir, sakit: tot.sakit, izin: tot.izin, belum: tot.belum, jam: tot.menit / 1440 } });
            } else if (category === 'tugas') {
                xlsSheet(wb, 'Rekap Penugasan', judul, [
                    { header: 'No', key: 'no', width: 6, align: 'center' },
                    { header: 'Nama Tugas', key: 'tugas', width: 32 },
                    { header: 'Pelanggan / Klien', key: 'pel', width: 26 },
                    { header: 'Penanggung Jawab', key: 'pj', width: 22 },
                    { header: 'Status', key: 'status', width: 16, align: 'center' },
                    { header: 'Tanggal Selesai', key: 'tgl', width: 18, align: 'center' },
                    { header: 'Ringkasan Laporan', key: 'lap', width: 55 }
                ], data.map(function (it, i) {
                    return { no: i + 1, tugas: it['Nama Tugas'], pel: it['Pelanggan'], pj: it['Penanggung Jawab'], status: it.Status, tgl: it['Tanggal Selesai'], lap: it.Laporan };
                }));
            } else {
                xlsSheet(wb, 'Data Pelanggan', judul, [
                    { header: 'No', key: 'no', width: 6, align: 'center' },
                    { header: 'Nama Pelanggan / Perusahaan', key: 'nama', width: 48 },
                    { header: 'Nomor Telepon', key: 'tel', width: 24 }
                ], data.map(function (it, i) { return { no: i + 1, nama: it['Nama Pelanggan'], tel: it.Telepon }; }));
            }
            return wb;
        }
        async function exportToExcel() {
            if (!globalReportData || globalReportData.length === 0) {
                showNotification("Informasi", "Tidak ada data untuk diunduh ke Excel!");
                return;
            }
            const category = document.getElementById('reportCategory').value;
            try { await muatExcelJs(); }
            catch (e) { showNotification("Informasi", e.message + " Memakai format Excel sederhana."); return exportToExcelLama(); }
            try {
                const judul = document.getElementById('reportTitle').innerText;
                const wb = xlsBangun(category, globalReportData, judul);
                let namaFile = "Laporan_Arsip_CV_Alam_Raya.xlsx";
                if (category === 'absensi') namaFile = "Rekap_Absensi_Karyawan.xlsx";
                else if (category === 'tugas') namaFile = "Rekap_Penugasan_Klien.xlsx";
                else if (category === 'pelanggan') namaFile = "Data_Pelanggan.xlsx";
                const buf = await wb.xlsx.writeBuffer();
                const a = document.createElement('a');
                a.href = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
                a.download = namaFile;
                document.body.appendChild(a); a.click(); a.remove();
            } catch (e) {
                showNotification("Gagal", "Gagal membuat Excel: " + e.message);
            }
        }
        function exportToExcelLama() {
'@.TrimEnd()

$a = 'function exportToExcel() {'
$c = ([regex]::Matches($t, [regex]::Escape($a))).Count
"Ditemukan $c x : $a"
if ($c -ne 1) { "File TIDAK diubah"; return }
Copy-Item $p "$env:USERPROFILE\Desktop\laporan-cadangan-excel.html"
$t = $t.Replace($a, $js)
[IO.File]::WriteAllText($p, $t, (New-Object Text.UTF8Encoding($false)))
"Berhasil. Cadangan: $env:USERPROFILE\Desktop\laporan-cadangan-excel.html"
