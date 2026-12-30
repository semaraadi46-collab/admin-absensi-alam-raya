# Perbaikan Excel Maintenance: tampilan profesional (ExcelJS dimuat saat tombol diklik).
$ErrorActionPreference = 'Stop'
if (-not (Test-Path 'maintenance.html')) { "maintenance.html tidak ditemukan. Jalankan dari folder admin-alam-raya."; return }
$p = (Resolve-Path 'maintenance.html').Path
$t = [IO.File]::ReadAllText($p)
if ($t.Contains('function xlsBangunMaintenance')) { "Sudah pernah diterapkan, file tidak diubah"; return }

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
        function xlsSheet(wb, nama, judul, kolom, baris, opsi) {
            opsi = opsi || {};
            var n = kolom.length;
            var ws = wb.addWorksheet(nama, { views: [{ state: 'frozen', xSplit: 0, ySplit: 5, topLeftCell: 'A6', activeCell: 'A6' }] });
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
            ws.getRow(5).height = 30;
            baris.forEach(function (r, ri) {
                var row = ws.getRow(6 + ri);
                kolom.forEach(function (k, i) {
                    var c = row.getCell(i + 1);
                    var v = r[k.key];
                    c.value = (v === undefined || v === null || v === '') ? '-' : v;
                    c.border = brd;
                    c.font = { size: 10 };
                    c.alignment = { vertical: 'top', horizontal: k.align || 'left', wrapText: true };
                    if (ri % 2 === 1) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
                    if (opsi.warna) {
                        var w = opsi.warna(r, k.key);
                        if (w) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: w } };
                    }
                });
            });
            if (opsi.total) {
                var tr = ws.getRow(6 + baris.length);
                kolom.forEach(function (k, i) {
                    var c = tr.getCell(i + 1);
                    var v = opsi.total[k.key];
                    c.value = (v === undefined || v === null) ? '' : v;
                    c.font = { bold: true, size: 10 };
                    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFCCFBF1' } };
                    c.border = brd;
                    c.alignment = { vertical: 'middle', horizontal: k.align || 'left' };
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
        function xlsJudulMaintenance() {
            var m = document.getElementById('fMonth').value;
            var j = 'Rekap Laporan Maintenance STP';
            if (m) {
                var p = m.split('-');
                var nb = new Date(+p[0], +p[1] - 1).toLocaleString('id-ID', { month: 'long' });
                j += ' - ' + nb.charAt(0).toUpperCase() + nb.slice(1) + ' ' + p[0];
            }
            var d1 = document.getElementById('fDate'), d2 = document.getElementById('fDateEnd');
            var f = function (x) { return x.split('-').reverse().join('-'); };
            if (d1 && d1.value) j += ' (Tanggal ' + f(d1.value) + (d2 && d2.value ? ' s/d ' + f(d2.value) : '') + ')';
            var w = document.getElementById('fWorker').value;
            if (w && w !== 'ALL') j += ' - Pelaksana: ' + w;
            var c = document.getElementById('fSearch').value.trim();
            if (c) j += ' - Customer: ' + c;
            return j;
        }
        function xlsBangunMaintenance(data, judul) {
            var wb = new ExcelJS.Workbook();
            wb.creator = 'CV. Alam Raya';
            wb.created = new Date();
            var rows = data.map(function (r, i) {
                var bad = notOkItems(r);
                return {
                    no: i + 1, tanggal: r.tanggal, pelaksana: who(r), customer: r.nama_customer, servis: r._p.noServis,
                    masuk: r._p.timeIn, keluar: r._p.timeOut,
                    before: list(r.foto_before_list).length, after: list(r.foto_after_list).length,
                    status: bad.length ? 'Ada NOT OK' : 'Semua OK', jml: bad.length,
                    item: bad.map(function (b) { return b.unit + ' ' + b.kode + ' ' + b.nama; }).join('; ') || '-',
                    desk: r._p.deskripsi, komen: r.customer_comment || '', mengetahui: r.nama_engineering || '',
                    gps: r.koordinat_gps || '', kode: r.hash_verifikasi || '', _bad: bad.length > 0
                };
            });
            xlsSheet(wb, 'Rekap Maintenance', judul, [
                { header: 'No', key: 'no', width: 8, align: 'center' },
                { header: 'Tanggal', key: 'tanggal', width: 15, align: 'center' },
                { header: 'Pelaksana', key: 'pelaksana', width: 18 },
                { header: 'Customer', key: 'customer', width: 22 },
                { header: 'No. Servis', key: 'servis', width: 16, align: 'center' },
                { header: 'Jam Masuk', key: 'masuk', width: 13, align: 'center' },
                { header: 'Jam Keluar', key: 'keluar', width: 13, align: 'center' },
                { header: 'Foto Before', key: 'before', width: 13, align: 'center' },
                { header: 'Foto After', key: 'after', width: 13, align: 'center' },
                { header: 'Status Checklist', key: 'status', width: 18, align: 'center' },
                { header: 'Jumlah NOT OK', key: 'jml', width: 16, align: 'center' },
                { header: 'Item NOT OK', key: 'item', width: 30 },
                { header: 'Deskripsi Pekerjaan', key: 'desk', width: 40 },
                { header: 'Komentar Customer', key: 'komen', width: 26 },
                { header: 'Mengetahui', key: 'mengetahui', width: 20 }
            ], rows, {
                warna: function (r, key) {
                    if (key === 'status') return r._bad ? 'FFFEE2E2' : 'FFDCFCE7';
                    return null;
                }
            });
            var per = {}, urut = [];
            rows.forEach(function (r) {
                var k = String(r.pelaksana || '-').trim();
                if (!per[k]) { per[k] = { nama: k, kunj: 0, ok: 0, bad: 0, b: 0, a: 0 }; urut.push(k); }
                var p = per[k];
                p.kunj++; if (r._bad) p.bad++; else p.ok++;
                p.b += r.before; p.a += r.after;
            });
            urut.sort(function (a, b) { return a.localeCompare(b); });
            var tot = { kunj: 0, ok: 0, bad: 0, b: 0, a: 0 };
            var rk = urut.map(function (k, i) {
                var p = per[k];
                tot.kunj += p.kunj; tot.ok += p.ok; tot.bad += p.bad; tot.b += p.b; tot.a += p.a;
                return { no: i + 1, nama: p.nama, kunj: p.kunj, ok: p.ok, bad: p.bad, b: p.b, a: p.a };
            });
            xlsSheet(wb, 'Ringkasan per Pelaksana', 'Ringkasan Kunjungan per Pelaksana - ' + judul, [
                { header: 'No', key: 'no', width: 8, align: 'center' },
                { header: 'Pelaksana', key: 'nama', width: 28 },
                { header: 'Jumlah Kunjungan', key: 'kunj', width: 20, align: 'center' },
                { header: 'Semua OK', key: 'ok', width: 14, align: 'center' },
                { header: 'Ada NOT OK', key: 'bad', width: 16, align: 'center' },
                { header: 'Total Foto Before', key: 'b', width: 20, align: 'center' },
                { header: 'Total Foto After', key: 'a', width: 20, align: 'center' }
            ], rk, { total: { nama: 'TOTAL', kunj: tot.kunj, ok: tot.ok, bad: tot.bad, b: tot.b, a: tot.a } });
            xlsSheet(wb, 'Detail Verifikasi', 'Detail Verifikasi Kunjungan - ' + judul, [
                { header: 'No', key: 'no', width: 8, align: 'center' },
                { header: 'Tanggal', key: 'tanggal', width: 15, align: 'center' },
                { header: 'Customer', key: 'customer', width: 26 },
                { header: 'Koordinat GPS', key: 'gps', width: 34 },
                { header: 'Kode Verifikasi', key: 'kode', width: 70 }
            ], rows);
            return wb;
        }
        async function exportExcel() {
            if (!shown.length) { notify('Informasi', 'Tidak ada data untuk diunduh!'); return; }
            try { await muatExcelJs(); }
            catch (e) { notify('Informasi', e.message + ' Memakai format Excel sederhana.'); return exportExcelLama(); }
            try {
                var wb = xlsBangunMaintenance(shown, xlsJudulMaintenance());
                var buf = await wb.xlsx.writeBuffer();
                var a = document.createElement('a');
                a.href = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
                a.download = 'Rekap_Maintenance_STP_' + document.getElementById('fMonth').value + '.xlsx';
                document.body.appendChild(a); a.click(); a.remove();
            } catch (e) { notify('Gagal', 'Gagal membuat Excel: ' + e.message); }
        }
        function exportExcelLama() {
'@.TrimEnd()

$a = 'function exportExcel() {'
$c = ([regex]::Matches($t, [regex]::Escape($a))).Count
"Ditemukan $c x : $a"
if ($c -ne 1) { "File TIDAK diubah"; return }
Copy-Item $p "$env:USERPROFILE\Desktop\maintenance-cadangan-excel.html"
$t = $t.Replace($a, $js)
[IO.File]::WriteAllText($p, $t, (New-Object Text.UTF8Encoding($false)))
"Berhasil. Cadangan: $env:USERPROFILE\Desktop\maintenance-cadangan-excel.html"
