    document.addEventListener('DOMContentLoaded', () => {
        const now = new Date();
        const year = now.getFullYear();
        const month = String(now.getMonth() + 1).padStart(2, '0');
        const periodStr = `${year}-${month}`;
        const filterInput = document.getElementById('filterPeriode');
        if (filterInput) filterInput.value = periodStr;
        updateMonthPickerLabel();

        setInterval(updateClock, 1000);
        updateClock();

        loadDashboardData();
        initTrendCard();
    });

    /* ==========================================================
       TOAST NOTIFICATION — Push Visual
       Tampil otomatis di halaman setelah respons backend diterima.
       Tidak menampilkan kode, JSON, debug, URL, atau halaman embed.
       ========================================================== */

    function showToast(message, type = 'success') {
        let container = document.getElementById('toastContainer');
        if (!container) {
            container = document.createElement('div');
            container.id = 'toastContainer';
            container.className = 'brut-toast-container';
            container.setAttribute('role', 'region');
            container.setAttribute('aria-live', 'polite');
            container.setAttribute('aria-label', 'Notifikasi');
            document.body.appendChild(container);
        }

        const isError = type === 'error';
        const icon = isError ? '✕' : '✓';
        const lifetime = isError ? 6000 : 4500;

        const toast = document.createElement('div');
        toast.className = 'brut-toast ' + (isError ? 'brut-toast-error' : 'brut-toast-success');
        toast.setAttribute('role', isError ? 'alert' : 'status');
        toast.innerHTML = `
      <span class="brut-toast-icon" aria-hidden="true">${icon}</span>
      <span class="brut-toast-msg"></span>
      <span class="brut-toast-progress" style="animation-duration:${lifetime}ms"></span>
    `;
        // Tetapkan pesan sebagai textContent agar tidak ada HTML/injeksi tak terduga
        toast.querySelector('.brut-toast-msg').textContent = String(message);

        container.appendChild(toast);

        let dismissed = false;
        const dismiss = () => {
            if (dismissed) return;
            dismissed = true;
            toast.classList.add('toast-out');
            setTimeout(() => { toast.remove(); }, 300);
        };

        const timer = setTimeout(dismiss, lifetime);
        toast.addEventListener('click', () => { clearTimeout(timer); dismiss(); });
    }

    /**
     * Saring pesan dari backend agar tidak pernah menampilkan konten teknis.
     * Bila pesan mengandung kata kunci error / debug, gunakan fallback.
     */
    function sanitizeMessage(rawMsg, fallbackMsg) {
        if (!rawMsg || typeof rawMsg !== 'string') return fallbackMsg;
        const trimmed = rawMsg.trim();
        if (!trimmed) return fallbackMsg;
        if (trimmed.length > 160) return fallbackMsg;

        const lower = trimmed.toLowerCase();
        const technicalMarkers = [
            'typeerror', 'referenceerror', 'syntaxerror', 'rangeerror',
            'cannot read', 'is not a function', 'is not defined',
            'undefined', 'null', 'exception', 'stack trace',
            'spreadsheet aktif', 'script properties', 'google.script',
            'http', 'https', 'url', 'json', 'code.gs', 'line ', 'at object'
        ];
        for (let i = 0; i < technicalMarkers.length; i++) {
            if (lower.includes(technicalMarkers[i])) return fallbackMsg;
        }
        return trimmed;
    }

    /**
     * Tampilkan toast sesuai status respons backend.
     * Mengembalikan true bila proses sukses.
     */
    function notifyResult(res, options) {
        const ok = !!(res && res.success === true);
        const backendMsg = (res && typeof res.message === 'string') ? res.message : '';
        const successFallback = options.successMsg || 'Proses berhasil diselesaikan.';
        const errorFallback = options.errorMsg || 'Proses gagal. Silakan coba kembali.';
        const displayMsg = ok
            ? sanitizeMessage(backendMsg, successFallback)
            : sanitizeMessage(backendMsg, errorFallback);
        showToast(displayMsg, ok ? 'success' : 'error');
        return ok;
    }

    function updateMonthPickerLabel() {
        const input = document.getElementById('filterPeriode');
        const label = document.getElementById('filterPeriodeLabel');
        if (!input || !label) return;
        const match = String(input.value || '').match(/^(\d{4})-(\d{2})$/);
        if (!match) {
            label.textContent = 'Pilih Bulan';
            return;
        }
        const dateObj = new Date(Number(match[1]), Number(match[2]) - 1, 1);
        label.textContent = dateObj.toLocaleDateString('id-ID', { month: 'long', year: 'numeric' });
    }

    function openMonthPicker() {
        const input = document.getElementById('filterPeriode');
        if (!input) return;
        if (typeof input.showPicker === 'function') {
            input.showPicker();
        } else {
            input.focus();
            input.click();
        }
    }

    function handlePeriodeChange() {
        updateMonthPickerLabel();
        loadDashboardData();
    }

    function updateClock() {
        const now = new Date();
        const clockEl = document.getElementById('liveClock');
        if (clockEl) {
            clockEl.innerText = now.toLocaleString('id-ID', {
                dateStyle: 'medium',
                timeStyle: 'medium'
            });
        }
    }

    function openModal(id) {
        const el = document.getElementById(id);
        if (el) el.classList.remove('hidden');
    }

    function closeModal(id) {
        const el = document.getElementById(id);
        if (el) el.classList.add('hidden');
    }

    function formatRupiah(num) {
        return new Intl.NumberFormat('id-ID', { style: 'currency', currency: 'IDR', maximumFractionDigits: 0 }).format(num || 0);
    }

    /* ── Helper API Proxy (Vercel Serverless -> GAS) ── */
    let _activeRequests = 0;

    function setLoadingState(isLoading) {
        _activeRequests = Math.max(0, _activeRequests + (isLoading ? 1 : -1));
        document.body.classList.toggle('is-loading', _activeRequests > 0);
        document.body.setAttribute('aria-busy', _activeRequests > 0 ? 'true' : 'false');
    }

    async function callBackend(action, payload = {}, options = {}) {
        const { trackLoading = true } = options;
        if (trackLoading) setLoadingState(true);

        try {
            const response = await fetch('/api/proxy', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                },
                body: JSON.stringify({ action, payload }),
            });

            let result;
            try {
                result = await response.json();
            } catch {
                throw new Error(`Response server tidak valid (HTTP ${response.status}).`);
            }

            if (!response.ok || !result || result.status === 'error') {
                throw new Error((result && result.message) || `HTTP ${response.status}`);
            }

            return result.data;
        } finally {
            if (trackLoading) setLoadingState(false);
        }
    }

    /* ── Absen Cepat ── */
    async function handleQuickAbsen(type) {
        try {
            const res = await callBackend('recordQuickAbsen', { type });
            const ok = notifyResult(res, {
                successMsg: 'Data absensi berhasil disimpan.',
                errorMsg: 'Data absensi gagal diproses. Silakan coba kembali.'
            });
            if (ok) await loadDashboardData();
        } catch (err) {
            showToast(err.message || 'Data absensi gagal diproses. Silakan coba kembali.', 'error');
        }
    }

    let currentDashboardLogs = [];

    function renderLogTable() {
        const tbody = document.getElementById('tableBodyLog');
        if (!tbody) return;

        if (!currentDashboardLogs || currentDashboardLogs.length === 0) {
            tbody.innerHTML = `<tr><td colspan="6" class="p-8 text-center font-mono text-xs font-bold uppercase tracking-widest text-[var(--color-text-subtle)]">Belum ada data absensi pada periode ini.</td></tr>`;
            return;
        }

        const filterJenis = document.getElementById('filterJenisPotongan') ? document.getElementById('filterJenisPotongan').value : 'Semua';

        tbody.innerHTML = currentDashboardLogs.map(log => {
            const potVal = formatRupiah(log.potonganDisiplinRp);
            const telatNum = Number(log.terlambat || 0);
            const telatVal = (log.terlambat !== undefined && log.terlambat !== null) ? `${log.terlambat} mnt` : '0 mnt';
            const potKinVal = formatRupiah(log.potonganKinerjaRp);

            let cellPotongan = '';
            if (filterJenis === 'Pot. Disiplin') {
                cellPotongan = `<span class="eink-badge" title="Pot. Disiplin (40%): ${log.pctDisiplin || 0}%"><span style="opacity:0.55">DIS</span> <span style="font-weight:700">${potVal}</span></span>`;
            } else if (filterJenis === 'Pot. Kinerja (60%)') {
                cellPotongan = `<span class="eink-badge eink-badge-acid" title="Pot. Kinerja (60%): ${log.pctKinerja || 0}%"><span style="opacity:0.55">KIN</span> <span style="font-weight:700">${potKinVal}</span></span>`;
            } else {
                cellPotongan = `
          <div class="flex flex-wrap items-center gap-1.5">
            <span class="eink-badge" title="Pot. Disiplin (40%): ${log.pctDisiplin || 0}%">
              <span style="opacity:0.55">DIS</span> <span style="font-weight:700">${potVal}</span>
            </span>
            <span class="eink-badge eink-badge-acid" title="Pot. Kinerja (60%): ${log.pctKinerja || 0}%">
              <span style="opacity:0.55">KIN</span> <span style="font-weight:700">${potKinVal}</span>
            </span>
          </div>
        `;
            }

            const telatDisplay = telatNum > 0
                ? `<span class="eink-badge eink-badge-danger"><i class="fa-solid fa-triangle-exclamation text-[9px]"></i> ${telatVal}</span>`
                : `<span style="color: var(--color-text-subtle); font-weight:700;">0 MNT</span>`;

            return `
        <tr class="transition">
          <td style="font-weight:700; white-space:nowrap;">${log.tanggal || '—'}</td>
          <td style="color: var(--color-text-muted);">${log.masuk || '—'}</td>
          <td style="color: var(--color-text-muted);">${log.pulang || '—'}</td>
          <td style="color: var(--color-text-muted);">${log.durasi || '—'}</td>
          <td>${telatDisplay}</td>
          <td>${cellPotongan}</td>
        </tr>
      `;
        }).join('');
    }

    async function loadDashboardData() {
        const periodeEl = document.getElementById('filterPeriode');
        const periode = periodeEl ? periodeEl.value : '';
        const tbody = document.getElementById('tableBodyLog');
        if (tbody) {
            tbody.innerHTML = `<tr><td colspan="6" class="p-8 text-center font-mono text-xs font-bold uppercase tracking-widest text-[var(--color-text-subtle)]">Memuat data presensi...</td></tr>`;
        }

        try {
            const res = await callBackend('getDashboardData', { periode });
            if (!res || !res.success) {
                const errMsg = (res && res.message) ? res.message : "Gagal memuat data dari pembukuan.";
                if (tbody) {
                    tbody.innerHTML = `<tr><td colspan="6" class="p-8 text-center signal-red font-bold uppercase text-xs tracking-widest">[ERROR] ${errMsg}</td></tr>`;
                }
                return;
            }

                const summary = res.summary;
                const stats = res.stats || { hadir: 0, terlambat: 0, totalHariAbsensi: 0, totalHariKerjaBerjalan: 0, sisaHariKerja: 0, rasioHariKerja: 0, totalDurasiKerja: '0 jam', totalWorkMinutes: 0, totalItemLaporan: 0, avgDurasiKerja: '0 Jam', potonganDisiplinRp: 0, potonganKinerjaRp: 0, potonganTppRp: 0, gajiBersih: 0 };

                const hadirEl = document.getElementById('statHadir');
                if (hadirEl) {
                    hadirEl.innerHTML = `${stats.hadir} <span class="font-body text-xs font-bold uppercase" style="color: var(--color-text-muted);">Hari</span>`;
                }

                const terlambatEl = document.getElementById('statTerlambat');
                if (terlambatEl) {
                    terlambatEl.innerHTML = `${stats.terlambat} <span class="font-body text-xs font-bold uppercase" style="color: var(--color-text-muted);">Kali</span>`;
                    if (Number(stats.terlambat) > 0) {
                        terlambatEl.classList.add('signal-red');
                    } else {
                        terlambatEl.classList.remove('signal-red');
                    }
                }

                const totalHariAbsensi = Number(stats.totalHariAbsensi ?? (summary && summary.totalHariAbsensi) ?? 0);
                const totalHariKerjaBerjalan = Number(stats.totalHariKerjaBerjalan ?? (summary && summary.totalHariKerjaBerjalan) ?? 0);
                const sisaHariKerja = Number(stats.sisaHariKerja ?? (summary && summary.sisaHariKerja) ?? Math.max(0, totalHariKerjaBerjalan - totalHariAbsensi));
                const rasioHariKerja = stats.rasioHariKerja !== undefined
                    ? stats.rasioHariKerja
                    : (summary && summary.rasioHariKerja !== undefined
                        ? summary.rasioHariKerja
                        : (totalHariKerjaBerjalan > 0 ? Math.round((totalHariAbsensi / totalHariKerjaBerjalan) * 1000) / 10 : 0));

                const totalWorkMinutes = totalHariAbsensi * 360;
                const totalJam = Math.floor(totalWorkMinutes / 60);
                const totalItemLaporan = stats.totalItemLaporan !== undefined
                    ? stats.totalItemLaporan
                    : (summary && summary.totalItemLaporan !== undefined ? summary.totalItemLaporan : totalHariAbsensi * 2);

                if (document.getElementById('statTotalDurasi')) {
                    document.getElementById('statTotalDurasi').innerText = `${totalJam}`;
                }
                if (document.getElementById('statTotalMenit')) {
                    document.getElementById('statTotalMenit').innerText = `${totalWorkMinutes.toLocaleString('id-ID')}`;
                }
                if (document.getElementById('statItemLaporan')) {
                    document.getElementById('statItemLaporan').innerText = `${totalItemLaporan} ITEM LAPORAN`;
                }
                if (document.getElementById('statRasioHariKerja')) {
                    document.getElementById('statRasioHariKerja').innerText = `${rasioHariKerja}%`;
                }
                if (document.getElementById('statRasioHariKerjaInfo')) {
                    document.getElementById('statRasioHariKerjaInfo').innerText = `Sisa ${sisaHariKerja} hari kerja`;
                }
                const avgDurasi = stats.avgDurasiKerja || (summary && summary.avgDurasiKerja) || '0 Jam';
                if (document.getElementById('statAvgDurasi')) {
                    document.getElementById('statAvgDurasi').innerText = avgDurasi;
                }

                const potDisiplinRp = (summary && summary.potonganDisiplinRp !== undefined) ? summary.potonganDisiplinRp : (stats.potonganDisiplinRp || 0);
                const potKinerjaRp = (summary && summary.potonganKinerjaRp !== undefined) ? summary.potonganKinerjaRp : (stats.potonganKinerjaRp || 0);
                const potTppRp = (summary && summary.potonganTppRp !== undefined) ? summary.potonganTppRp : (stats.potonganTppRp !== undefined ? stats.potonganTppRp : (potDisiplinRp + potKinerjaRp));
                const gajiBersihRp = (summary && summary.gajiBersih !== undefined) ? summary.gajiBersih : (stats.gajiBersih || 0);

                const pctDis = (summary && summary.pctDisiplin !== undefined) ? summary.pctDisiplin : (stats.totalPctDisiplin || 0);
                const pctKin = (summary && summary.pctKinerja !== undefined) ? summary.pctKinerja : (stats.pctKinerja || 0);

                if (document.getElementById('statPotDisiplin')) {
                    document.getElementById('statPotDisiplin').innerText = formatRupiah(potDisiplinRp);
                }
                if (document.getElementById('statPctDisiplin')) {
                    document.getElementById('statPctDisiplin').innerText = `${pctDis}% DISIPLIN`;
                }
                if (document.getElementById('statPotKinerja')) {
                    document.getElementById('statPotKinerja').innerText = formatRupiah(potKinerjaRp);
                }
                if (document.getElementById('statPctKinerja')) {
                    document.getElementById('statPctKinerja').innerText = `${pctKin}% KINERJA`;
                }

                const avgMasuk = (summary && summary.avgJamMasuk) || (stats.avgJamMasuk) || '-';
                const avgPulang = (summary && summary.avgJamPulang) || (stats.avgJamPulang) || '-';
                if (document.getElementById('statAvgJamMasuk')) {
                    document.getElementById('statAvgJamMasuk').innerText = avgMasuk !== '-' ? avgMasuk : '—';
                }
                if (document.getElementById('statAvgJamPulang')) {
                    document.getElementById('statAvgJamPulang').innerText = avgPulang !== '-' ? avgPulang : '—';
                }

                if (document.getElementById('statGajiBersih')) {
                    document.getElementById('statGajiBersih').innerText = formatRupiah(gajiBersihRp);
                }
                if (document.getElementById('statTotalPotTppInfo')) {
                    document.getElementById('statTotalPotTppInfo').innerText = `POT. TPP: ${formatRupiah(potTppRp)}`;
                }

                if (summary) {
                    const tppVal = summary.tppPegawai || summary.totalTunjangan || summary.gajiPokok || 0;
                    if (tppVal > 0 && document.getElementById('inputTppPegawai')) {
                        document.getElementById('inputTppPegawai').value = tppVal;
                    }
                    if (summary.potonganBpjs !== undefined && summary.potonganBpjs !== null && document.getElementById('inputPotonganBpjs')) {
                        document.getElementById('inputPotonganBpjs').value = summary.potonganBpjs;
                    }
                }

            const porsiDisiplin = (summary && summary.porsiDisiplin) || 0;
            const porsiKinerja = (summary && summary.porsiKinerja) || 0;
            currentDashboardLogs = (res.logs || []).map(log => ({
                ...log,
                potonganDisiplinRp: log.potonganDisiplinRp !== undefined
                    ? Number(log.potonganDisiplinRp)
                    : Math.round(porsiDisiplin * (Number(log.pctDisiplin || 0) / 100)),
                potonganKinerjaRp: log.potonganKinerjaRp !== undefined
                    ? Number(log.potonganKinerjaRp)
                    : Math.round(porsiKinerja * (Number(log.pctKinerja || 0) / 100)),
            }));
            renderLogTable();
        } catch (err) {
            if (tbody) {
                tbody.innerHTML = `<tr><td colspan="6" class="p-8 text-center signal-red font-bold uppercase text-xs tracking-widest">[ERROR] Koneksi backend gagal: ${err.message || err}</td></tr>`;
            }
        }
    }

    /* ── Pengolahan Bulk Data Absensi ── */
    async function submitBulkData() {
        const rawText = document.getElementById('bulkRawInput').value.trim();
        const jamAcuan = document.getElementById('bulkJamAcuan').value;
        const periode = document.getElementById('filterPeriode').value;

        if (!rawText) {
            showToast('Data mentah masih kosong. Tempel data absensi terlebih dahulu.', 'error');
            return;
        }

        const lines = rawText.split('\n');
        const rawEntries = [];
        lines.forEach(line => {
            const trimmed = line.trim();
            if (!trimmed) return;
            const parts = trimmed.split(/\t+|\s{2,}|\s+/);
            rawEntries.push({
                tanggal: parts[0] || '',
                waktuMasuk: parts[1] || '',
                waktuPulang: parts[2] || '',
                statusCustom: parts[3] || 'Hadir'
            });
        });

        try {
            const res = await callBackend('processBulkRawAbsensi', {
                periode: periode,
                jamMasukAcuan: jamAcuan,
                rawEntries: rawEntries
            });
            const ok = notifyResult(res, {
                successMsg: 'Pengolahan data absensi berhasil diselesaikan.',
                errorMsg: 'Data absensi gagal diproses. Silakan coba kembali.'
            });
            if (ok) {
                closeModal('modalBulk');
                document.getElementById('bulkRawInput').value = '';
                await loadDashboardData();
            }
        } catch (err) {
            showToast(err.message || 'Data absensi gagal diproses. Silakan coba kembali.', 'error');
        }
    }

    /* ── Simpan Parameter Keuangan ── */
    async function handleSaveKeuangan(e) {
        e.preventDefault();
        const tppInput = document.getElementById('inputTppPegawai');
        const tppVal = tppInput ? Number(tppInput.value) : 0;

        const payload = {
            periode: document.getElementById('filterPeriode').value,
            tppPegawai: tppVal,
            totalTunjangan: tppVal,
            gajiPokok: tppVal,
            potonganBpjs: Number(document.getElementById('inputPotonganBpjs').value || 0)
        };

        try {
            const res = await callBackend('saveMonthlyParameters', payload);
            const ok = notifyResult(res, {
                successMsg: 'Data keuangan berhasil disimpan.',
                errorMsg: 'Data keuangan gagal disimpan. Silakan coba kembali.'
            });
            if (ok) {
                closeModal('modalKeuangan');
                await loadDashboardData();
            }
        } catch (err) {
            showToast(err.message || 'Data keuangan gagal disimpan. Silakan coba kembali.', 'error');
        }
    }

    function handlePengajuanJenisChange() {
        const jenis = document.getElementById('pengajuanJenis').value;
        const wrapper = document.getElementById('wrapperHariTanpaLaporan');
        if (jenis === 'Tidak Isi Laporan') {
            wrapper.classList.remove('hidden');
            updateHariTanpaLaporanFromDates();
        } else {
            wrapper.classList.add('hidden');
        }
    }

    function updateHariTanpaLaporanFromDates() {
        const jenis = document.getElementById('pengajuanJenis').value;
        if (jenis !== 'Tidak Isi Laporan') return;
        const tglMulai = document.getElementById('pengajuanTanggalMulai').value;
        const tglSelesai = document.getElementById('pengajuanTanggalSelesai').value;
        const inputHari = document.getElementById('pengajuanHariTanpaLaporan');
        if (tglMulai && tglSelesai && inputHari) {
            const d1 = new Date(tglMulai + 'T00:00:00');
            const d2 = new Date(tglSelesai + 'T00:00:00');
            if (!isNaN(d1.getTime()) && !isNaN(d2.getTime()) && d2 >= d1) {
                const diffDays = Math.round((d2 - d1) / (1000 * 60 * 60 * 24)) + 1;
                inputHari.value = diffDays;
            }
        }
    }

    /* ── Kirim Pengajuan Khusus ── */
    async function handleSavePengajuan(e) {
        e.preventDefault();
        const tglMulai = document.getElementById('pengajuanTanggalMulai').value;
        const tglSelesai = document.getElementById('pengajuanTanggalSelesai').value;
        const jenis = document.getElementById('pengajuanJenis').value;

        if (!tglMulai || !tglSelesai) {
            showToast('Harap isi tanggal mulai dan tanggal selesai pengajuan.', 'error');
            return;
        }
        if (tglMulai > tglSelesai) {
            showToast('Tanggal mulai tidak boleh melebihi tanggal selesai.', 'error');
            return;
        }

        let jumlahHari = 0;
        if (jenis === 'Tidak Isi Laporan') {
            const inputHari = document.getElementById('pengajuanHariTanpaLaporan');
            jumlahHari = inputHari ? parseInt(inputHari.value, 10) : 0;
            if (isNaN(jumlahHari) || jumlahHari <= 0) {
                showToast('Jumlah hari tidak isi laporan belum valid (minimal 1 hari).', 'error');
                return;
            }
        }

        const payload = {
            tanggalMulai: tglMulai,
            tanggalSelesai: tglSelesai,
            jenis: jenis,
            alasan: document.getElementById('pengajuanAlasan').value,
            jumlahHari: jumlahHari
        };

        try {
            const res = await callBackend('submitPengajuanKhusus', payload);
            const ok = notifyResult(res, {
                successMsg: 'Pengajuan berhasil dikirim.',
                errorMsg: 'Pengajuan gagal diproses. Silakan coba kembali.'
            });
            if (ok) {
                closeModal('modalPengajuan');
                document.getElementById('pengajuanAlasan').value = '';
                const inputHari = document.getElementById('pengajuanHariTanpaLaporan');
                if (inputHari) inputHari.value = '1';
                const wrapper = document.getElementById('wrapperHariTanpaLaporan');
                if (wrapper) wrapper.classList.add('hidden');
                document.getElementById('pengajuanJenis').value = 'Dinas Luar';
                await loadDashboardData();
            }
        } catch (err) {
            showToast(err.message || 'Pengajuan gagal diproses. Silakan coba kembali.', 'error');
        }
    }

    // ==========================================================
    // TREND CARD — Fetch + Render (Brutalist Edition)
    // ==========================================================

    let _trendData = null;

    function initTrendCard() {
        const yearSel = document.getElementById('trendYear');
        if (!yearSel) return;
        const now = new Date();
        const curYear = now.getFullYear();
        for (let y = curYear; y >= curYear - 4; y--) {
            const opt = document.createElement('option');
            opt.value = y;
            opt.textContent = y;
            if (y === curYear) opt.selected = true;
            yearSel.appendChild(opt);
        }
        loadYearlyTrend();
    }

    async function loadYearlyTrend() {
        const yearSel = document.getElementById('trendYear');
        const year = yearSel ? parseInt(yearSel.value) : new Date().getFullYear();

        setTrendProgress(35);
        _trendData = null;
        clearTrendChart();

        try {
            const res = await callBackend('getYearlyTrendData', { year }, { trackLoading: false });
            setTrendProgress(100);
            if (res && res.success && res.months) {
                _trendData = res.months;
                renderTrendChart();
            } else {
                showTrendEmpty(true);
            }
            setTimeout(() => setTrendProgress(0), 600);
        } catch (err) {
            setTrendProgress(0);
            showTrendEmpty(true);
            console.warn('Gagal load tren:', err.message || err);
        }
    }

    function renderTrendChart() {
        if (!_trendData) return;
        const metric = document.getElementById('trendMetric').value;
        showTrendEmpty(false);

        const configs = {
            totalPotongan: {
                title: 'Tren Total Potongan TPP',
                getValue: m => m.totalPotongan,
                format: v => formatRupiah(v),
                label: 'Pot. TPP'
            },
            avgDurasi: {
                title: 'Tren Avg Durasi Kerja',
                getValue: m => m.avgDurasiMenit,
                format: v => {
                    if (v === 0) return '—';
                    const h = Math.floor(v / 60);
                    const mn = v % 60;
                    return mn > 0 ? `${h}j ${mn}m` : `${h} Jam`;
                },
                label: 'Avg Durasi'
            },
            gajiBersih: {
                title: 'Tren Gaji Bersih',
                getValue: m => m.gajiBersih,
                format: v => {
                    const k = Math.round((Number(v) || 0) / 1000);
                    return `Rp${k.toLocaleString('id-ID')}K`;
                },
                label: 'Gaji Bersih'
            }
        };

        const cfg = configs[metric] || configs.totalPotongan;
        const values = _trendData.map(m => cfg.getValue(m));
        const maxVal = Math.max(...values, 1);
        const nonZeroVals = values.filter(v => v > 0);
        const minNonZero = nonZeroVals.length ? Math.min(...nonZeroVals) : 0;
        const avgVal = nonZeroVals.length ? nonZeroVals.reduce((a, b) => a + b, 0) / nonZeroVals.length : 0;

        const titleEl = document.getElementById('trendCardTitle');
        if (titleEl) titleEl.textContent = cfg.title;

        document.getElementById('trendValMax').textContent = nonZeroVals.length ? cfg.format(Math.max(...nonZeroVals)) : '—';
        document.getElementById('trendValAvg').textContent = nonZeroVals.length ? cfg.format(Math.round(avgVal)) : '—';
        document.getElementById('trendValMin').textContent = nonZeroVals.length ? cfg.format(minNonZero) : '—';

        drawTrendBars(_trendData, values, maxVal, cfg);

        const labelsEl = document.getElementById('trendMonthLabels');
        if (labelsEl) {
            labelsEl.innerHTML = _trendData.map((m, i) => {
                const isActive = values[i] > 0;
                return `<span class="font-mono text-[10px] font-bold uppercase tracking-wider ${isActive ? 'text-[var(--color-primary)]' : 'text-[var(--color-text-subtle)]'}">${m.label}</span>`;
            }).join('');
        }
    }

    function drawTrendBars(months, values, maxVal, cfg) {
        const svg = document.getElementById('trendChartSvg');
        if (!svg) return;

        const W = 720, H = 140;
        const padLeft = 6, padRight = 6, padTop = 22, padBottom = 4;
        const chartW = W - padLeft - padRight;
        const chartH = H - padTop - padBottom;
        const barCount = months.length;
        const gap = 6;
        const barW = Math.floor((chartW - gap * (barCount - 1)) / barCount);

        let svgContent = '';

        for (let gl = 0; gl <= 4; gl++) {
            const y = padTop + chartH - (chartH / 4) * gl;
            svgContent += `<line x1="${padLeft}" y1="${y}" x2="${W - padRight}" y2="${y}" stroke="var(--color-secondary)" stroke-width="0.8" stroke-dasharray="2 4" opacity="0.25"/>`;
        }

        let maxIdx = -1;
        let maxSeen = 0;
        values.forEach((v, i) => { if (v > maxSeen) { maxSeen = v; maxIdx = i; } });

        months.forEach((m, i) => {
            const val = values[i];
            const ratio = maxVal > 0 ? val / maxVal : 0;
            const barH = Math.max(ratio * chartH, val > 0 ? 4 : 2);
            const x = padLeft + i * (barW + gap);
            const y = padTop + chartH - barH;
            const hasData = val > 0;
            const isMax = i === maxIdx && val > 0;

            svgContent += `<rect x="${x}" y="${padTop}" width="${barW}" height="${chartH}" fill="var(--color-background)" stroke="var(--color-primary)" stroke-width="1" opacity="0.6"/>`;

            if (hasData) {
                const fillColor = isMax ? 'var(--color-accent)' : 'var(--color-primary)';
                svgContent += `<rect x="${x}" y="${y}" width="${barW}" height="${barH}" fill="${fillColor}" stroke="var(--color-primary)" stroke-width="2"/>`;

                if (ratio >= 0.12) {
                    const labelY = y - 5;
                    const valLabel = cfg.format(val);
                    let shortLabel = valLabel;
                    if (!shortLabel.endsWith('K') && shortLabel.length > 7) shortLabel = shortLabel.replace('Rp\u00a0', '').replace(/\.000$/, 'k').replace(/\.(\d{3})k$/, ',$1k').slice(0, 8);
                    svgContent += `<text x="${x + barW / 2}" y="${labelY}" text-anchor="middle" font-size="9" fill="var(--color-primary)" font-weight="700" font-family="'Courier New', Courier, monospace">${shortLabel}</text>`;
                }
            }
        });

        svg.innerHTML = svgContent;
    }

    function clearTrendChart() {
        const svg = document.getElementById('trendChartSvg');
        if (svg) svg.innerHTML = '';
        const labelsEl = document.getElementById('trendMonthLabels');
        if (labelsEl) labelsEl.innerHTML = '';
        document.getElementById('trendValMax').textContent = '—';
        document.getElementById('trendValAvg').textContent = '—';
        document.getElementById('trendValMin').textContent = '—';
        const titleEl = document.getElementById('trendCardTitle');
        if (titleEl) titleEl.textContent = 'Memuat Tren...';
    }

    function showTrendEmpty(show) {
        const el = document.getElementById('trendEmptyState');
        const wrapper = document.getElementById('trendChartWrapper');
        const strip = document.getElementById('trendSummaryStrip');
        const labels = document.getElementById('trendMonthLabels');
        if (el) el.classList.toggle('hidden', !show);
        if (wrapper) wrapper.style.display = show ? 'none' : '';
        if (strip) strip.style.display = show ? 'none' : '';
        if (labels) labels.style.display = show ? 'none' : '';
    }

    function setTrendProgress(pct) {
        const bar = document.getElementById('trendLoadingProgress');
        if (bar) bar.style.width = pct + '%';
    }
