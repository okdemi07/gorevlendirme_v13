// ---- Ağ / kütüphane yardımcıları (hücresel veri güvenliği) ----
    function fetchWithTimeout(resource, options = {}, timeoutMs = 12000) {
      const ctrl = new AbortController();
      const id = setTimeout(() => ctrl.abort(), timeoutMs);
      const opts = Object.assign({}, options, { signal: ctrl.signal });
      return fetch(resource, opts)
        .catch(err => {
          if (err && (err.name === 'AbortError' || ctrl.signal.aborted)) {
            const e = new Error('Bağlantı zaman aşımı (' + Math.round(timeoutMs / 1000) + ' sn). Hücresel veri yavaş olabilir veya adres engelli olabilir.');
            e.name = 'AbortError';
            throw e;
          }
          throw err;
        })
        .finally(() => clearTimeout(id));
    }

    function loadScriptOnce(src, globalCheck) {
      return new Promise((resolve, reject) => {
        try {
          if (typeof globalCheck === 'function' && globalCheck()) {
            resolve();
            return;
          }
        } catch (_) {}
        const existing = document.querySelector('script[data-lazy-src="' + src.replace(/"/g, '') + '"]');
        if (existing) {
          // Zaten yüklenmişse load tekrar tetiklenmez
          if (existing.dataset.loaded === '1') {
            try {
              if (typeof globalCheck === 'function' && globalCheck()) { resolve(); return; }
            } catch (_) {}
            resolve();
            return;
          }
          if (existing.dataset.failed === '1') {
            reject(new Error('Script yüklenemedi: ' + src));
            return;
          }
          existing.addEventListener('load', () => resolve());
          existing.addEventListener('error', () => reject(new Error('Script yüklenemedi: ' + src)));
          return;
        }
        const s = document.createElement('script');
        s.src = src;
        s.async = true;
        s.dataset.lazySrc = src;
        s.onload = () => {
          s.dataset.loaded = '1';
          resolve();
        };
        s.onerror = () => {
          s.dataset.failed = '1';
          reject(new Error('Script yüklenemedi: ' + src));
        };
        document.head.appendChild(s);
      });
    }

    let __xlsxReady = null;
    async function ensureXLSX() {
      if (typeof XLSX !== 'undefined') return XLSX;
      if (!__xlsxReady) {
        __xlsxReady = (async () => {
          const urls = [
            'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js',
            'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',
            'https://unpkg.com/xlsx@0.18.5/dist/xlsx.full.min.js'
          ];
          let lastErr = null;
          for (const url of urls) {
            try {
              await loadScriptOnce(url, () => typeof XLSX !== 'undefined');
              if (typeof XLSX !== 'undefined') return XLSX;
            } catch (e) { lastErr = e; }
          }
          __xlsxReady = null;
          throw lastErr || new Error('Excel kütüphanesi yüklenemedi. İnternet bağlantısını kontrol edin.');
        })();
      }
      return __xlsxReady;
    }

    let __jspdfReady = null;
    async function ensureJsPDF() {
      const getCtor = () => {
        if (window.jspdf && typeof window.jspdf.jsPDF === 'function') return window.jspdf.jsPDF;
        if (typeof window.jsPDF === 'function') return window.jsPDF;
        if (window.jspdf && window.jspdf.default && typeof window.jspdf.default.jsPDF === 'function') return window.jspdf.default.jsPDF;
        return null;
      };
      const existing = getCtor();
      if (existing) return existing;
      if (!__jspdfReady) {
        __jspdfReady = (async () => {
          const urls = [
            'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js',
            'https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js',
            'https://unpkg.com/jspdf@2.5.1/dist/jspdf.umd.min.js'
          ];
          let lastErr = null;
          for (const url of urls) {
            try {
              await loadScriptOnce(url, () => !!getCtor());
              const ctor = getCtor();
              if (ctor) return ctor;
            } catch (e) { lastErr = e; }
          }
          __jspdfReady = null;
          throw lastErr || new Error('PDF kütüphanesi yüklenemedi. İnternet bağlantısını kontrol edin.');
        })();
      }
      return __jspdfReady;
    }

    // ========== DATA LAYER ==========
    const DAYS = ['Pazartesi','Salı','Çarşamba','Perşembe','Cuma'];
    const DAY_MAP = { 1:'Pazartesi', 2:'Salı', 3:'Çarşamba', 4:'Perşembe', 5:'Cuma' };

    function localDateStr(d) {
      const x = d ? new Date(d) : new Date();
      const y = x.getFullYear();
      const m = String(x.getMonth() + 1).padStart(2, '0');
      const day = String(x.getDate()).padStart(2, '0');
      return y + '-' + m + '-' + day;
    }

    // Dayanıklı depolama: localStorage → sessionStorage → bellek
    const __memStore = Object.create(null);
    let __storageMode = null; // 'local' | 'session' | 'memory'
    let __storageWarned = false;

    function probeStorage(store) {
      if (!store) return false;
      try {
        const k = '__cdf_probe__';
        store.setItem(k, '1');
        const ok = store.getItem(k) === '1';
        store.removeItem(k);
        return ok;
      } catch (e) {
        return false;
      }
    }

    function resolveStorageMode() {
      if (__storageMode) return __storageMode;
      try {
        if (probeStorage(window.localStorage)) {
          __storageMode = 'local';
          return __storageMode;
        }
      } catch (_) {}
      try {
        if (probeStorage(window.sessionStorage)) {
          __storageMode = 'session';
          return __storageMode;
        }
      } catch (_) {}
      __storageMode = 'memory';
      return __storageMode;
    }

    function activeStore() {
      const mode = resolveStorageMode();
      if (mode === 'local') {
        try { return window.localStorage; } catch (_) { return null; }
      }
      if (mode === 'session') {
        try { return window.sessionStorage; } catch (_) { return null; }
      }
      return null;
    }

    function lsGet(key) {
      // Bellek her zaman yedek
      const memVal = Object.prototype.hasOwnProperty.call(__memStore, key) ? __memStore[key] : null;
      try {
        const mode = resolveStorageMode();
        if (mode === 'local') {
          try {
            const v = window.localStorage.getItem(key);
            if (v != null) return v;
          } catch (_) {}
          // local bozulduysa session dene
          try {
            const v = window.sessionStorage.getItem(key);
            if (v != null) return v;
          } catch (_) {}
        } else if (mode === 'session') {
          try {
            const v = window.sessionStorage.getItem(key);
            if (v != null) return v;
          } catch (_) {}
        }
      } catch (_) {}
      return memVal;
    }

    function lsSet(key, val) {
      const str = String(val);
      __memStore[key] = str;

      // Mode henüz seçilmediyse seç
      let mode = resolveStorageMode();

      const tryWrite = (store) => {
        if (!store) return false;
        try {
          store.setItem(key, str);
          return true;
        } catch (e) {
          // Kota dolduysa veya geçici hata — bir kez temizleyip tekrar dene
          try {
            if (e && (e.name === 'QuotaExceededError' || e.code === 22)) {
              // Eski cdf_ olmayan anahtarlara dokunma; probe artığı temizle
              try { store.removeItem('__cdf_probe__'); } catch (_) {}
              store.setItem(key, str);
              return true;
            }
          } catch (_) {}
          return false;
        }
      };

      if (mode === 'local') {
        if (tryWrite(window.localStorage)) return true;
        // local yazılamadı → session'a düş
        __storageMode = 'session';
        mode = 'session';
      }
      if (mode === 'session') {
        if (tryWrite(window.sessionStorage)) return true;
        __storageMode = 'memory';
      }

      // Sadece bellek kaldı — sessizce devam (uyarı en fazla bir kez, alert yok)
      if (!__storageWarned) {
        __storageWarned = true;
        try {
          console.info('Depolama kısıtlı; veriler oturum boyunca bellekte tutuluyor. Kalıcılık için dosyayı Chrome/Edge ile bilgisayardan açın veya Senkron & Yedek kullanın.');
        } catch (_) {}
      }
      return false;
    }

    function storageAvailable() {
      const mode = resolveStorageMode();
      return mode === 'local' || mode === 'session';
    }

    function load(key, def) {
      try {
        const raw = lsGet('cdf_' + key);
        if (raw == null || raw === '') return def;
        return JSON.parse(raw) ?? def;
      } catch {
        return def;
      }
    }
    function saveLocalOnly(key, val) {
      lsSet('cdf_' + key, JSON.stringify(val));
      lsSet('cdf_lastModified', String(Date.now()));
    }
    function save(key, val) {
      saveLocalOnly(key, val);
      scheduleCloudPush();
    }

    let teachers = load('teachers', []);
    let lessons = load('lessons', []);
    let dutyByDay = load('dutyByDay', {});
    let assignments = load('assignments', []);
    let absentByDate = load('absentByDate', {});
    let absentRanges = load('absentRanges', []);
    let absentSkipLessonsByDate = load('absentSkipLessonsByDate', {});
    let dutyAbsentPeriodsByDate = load('dutyAbsentPeriodsByDate', {});
    let manualReportEntries = load('manualReportEntries', []);
    if (!Array.isArray(manualReportEntries)) manualReportEntries = [];
    let excludedReportKeys = load('excludedReportKeys', []);
    if (!Array.isArray(excludedReportKeys)) excludedReportKeys = [];
    if (!Array.isArray(absentRanges)) absentRanges = [];
    // Bağımsız görev sayacı (adalet). Yoksa mevcut atamalardan bir kez türetilir.
    let dutyCounts = load('dutyCounts', null);
    if (!dutyCounts || typeof dutyCounts !== 'object' || Array.isArray(dutyCounts)) {
      dutyCounts = {};
      assignments.forEach(a => {
        if (a && a.dutyId) dutyCounts[a.dutyId] = (dutyCounts[a.dutyId] || 0) + 1;
      });
      try { saveLocalOnly('dutyCounts', dutyCounts); } catch (_) {}
    }
    let activeDutyDay = 'Pazartesi';
    let currentPage = 'dashboard';

    function uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2,7); }

    function getSnapshotPayload() {
      return {
        version: 1,
        updatedAt: Number(lsGet('cdf_lastModified') || Date.now()),
        teachers: load('teachers', []),
        lessons: load('lessons', []),
        dutyByDay: load('dutyByDay', {}),
        assignments: load('assignments', []),
        absentByDate: load('absentByDate', {}),
        absentRanges: load('absentRanges', absentRanges || []),
        absentSkipLessonsByDate: load('absentSkipLessonsByDate', absentSkipLessonsByDate || {}),
        dutyAbsentPeriodsByDate: load('dutyAbsentPeriodsByDate', dutyAbsentPeriodsByDate || {}),
        manualReportEntries: load('manualReportEntries', manualReportEntries || []),
        excludedReportKeys: load('excludedReportKeys', excludedReportKeys || []),
        dutyCounts: load('dutyCounts', dutyCounts || {}),
        schoolConfig: load('schoolConfig', null),
        printConfig: load('printConfig', null)
      };
    }

    function applySnapshotPayload(snap, fromCloud = false) {
      if (!snap || typeof snap !== 'object') return false;
      if (Array.isArray(snap.teachers)) { teachers = snap.teachers; saveLocalOnly('teachers', teachers); }
      if (Array.isArray(snap.lessons)) { lessons = snap.lessons; saveLocalOnly('lessons', lessons); }
      if (snap.dutyByDay && typeof snap.dutyByDay === 'object') { dutyByDay = snap.dutyByDay; saveLocalOnly('dutyByDay', dutyByDay); }
      if (Array.isArray(snap.assignments)) { assignments = snap.assignments; saveLocalOnly('assignments', assignments); }
      if (snap.absentByDate && typeof snap.absentByDate === 'object') { absentByDate = snap.absentByDate; saveLocalOnly('absentByDate', absentByDate); }
      if (Array.isArray(snap.absentRanges)) { absentRanges = snap.absentRanges; saveLocalOnly('absentRanges', absentRanges); }
      if (snap.absentSkipLessonsByDate && typeof snap.absentSkipLessonsByDate === 'object') { absentSkipLessonsByDate = snap.absentSkipLessonsByDate; saveLocalOnly('absentSkipLessonsByDate', absentSkipLessonsByDate); }
      if (snap.dutyAbsentPeriodsByDate && typeof snap.dutyAbsentPeriodsByDate === 'object') { dutyAbsentPeriodsByDate = snap.dutyAbsentPeriodsByDate; saveLocalOnly('dutyAbsentPeriodsByDate', dutyAbsentPeriodsByDate); }
      if (Array.isArray(snap.manualReportEntries)) { manualReportEntries = snap.manualReportEntries; saveLocalOnly('manualReportEntries', manualReportEntries); }
      if (Array.isArray(snap.excludedReportKeys)) { excludedReportKeys = snap.excludedReportKeys; saveLocalOnly('excludedReportKeys', excludedReportKeys); }
      if (snap.dutyCounts && typeof snap.dutyCounts === 'object' && !Array.isArray(snap.dutyCounts)) {
        dutyCounts = snap.dutyCounts;
        saveLocalOnly('dutyCounts', dutyCounts);
      }
      if (snap.schoolConfig) { saveLocalOnly('schoolConfig', snap.schoolConfig); }
      if (snap.printConfig) { saveLocalOnly('printConfig', snap.printConfig); }

      const remoteTs = Number(snap.updatedAt || Date.now());
      lsSet('cdf_lastModified', String(remoteTs));
      if (fromCloud) {
        lsSet('cdf_lastSyncedAt', String(Date.now()));
      }
      refreshActivePageView();
      updateSyncStatusUI();
      return true;
    }

    function refreshActivePageView() {
      if (currentPage === 'dashboard') renderDashboard();
      if (currentPage === 'school') loadSchoolConfigToForm();
      if (currentPage === 'teachers') renderTeachers();
      if (currentPage === 'schedule') renderSchedule();
      if (currentPage === 'duty') renderDutyPage();
      if (currentPage === 'assign') { initAssignDate(); renderAssignPage(); }
      if (currentPage === 'history') renderHistory();
      if (currentPage === 'reports') renderReportsPage();
      if (currentPage === 'sync') renderSyncPage();
    }

    // ========== CLOUD SYNC (SUPABASE & FIREBASE) ==========
    let syncConfig = load('syncConfig', {
      enabled: false,
      provider: 'firebase',
      code: '',
      sbUrl: '',
      sbKey: '',
      fbUrl: ''
    });
    let cloudPushTimer = null;
    let cloudPollTimer = null;
    let isSyncingNow = false;

    function isCloudConfigured() {
      if (!syncConfig || !syncConfig.code || !syncConfig.code.trim()) return false;
      if (syncConfig.provider === 'firebase') {
        return Boolean((syncConfig.fbUrl || '').trim());
      }
      return Boolean((syncConfig.sbUrl || '').trim() && (syncConfig.sbKey || '').trim());
    }

    function setSyncIndicator(state, text) {
      const timeStr = (() => {
        const t = Number(lsGet('cdf_lastSyncedAt') || 0);
        if (!t) return '';
        return new Date(t).toLocaleTimeString('tr-TR', { hour: '2-digit', minute: '2-digit' });
      })();
      ['sidebar-sync-dot', 'page-sync-dot', 'mobile-sync-dot'].forEach(id => {
        const el = document.getElementById(id);
        if (!el) return;
        el.className = 'sync-dot' + (state ? ' ' + state : '');
      });
      const sbLabel = document.getElementById('sidebar-sync-label');
      if (sbLabel) sbLabel.textContent = text;
      const sbTime = document.getElementById('sidebar-sync-time');
      if (sbTime) sbTime.textContent = timeStr;
      const pgStatus = document.getElementById('page-sync-status');
      if (pgStatus) pgStatus.textContent = text + (timeStr ? ` · ${timeStr}` : '');
      const mbText = document.getElementById('mobile-sync-text');
      if (mbText) mbText.textContent = state === 'synced' ? 'Bulut' : 'Yerel';
    }

    function updateSyncStatusUI() {
      if (!syncConfig.enabled || !isCloudConfigured()) {
        setSyncIndicator('', 'Yerel Mod');
        return;
      }
      if (isSyncingNow) {
        setSyncIndicator('syncing', 'Eşitleniyor...');
        return;
      }
      setSyncIndicator('synced', 'Bulut Aktif');
    }

    function logSync(msg) {
      const el = document.getElementById('sync-log');
      if (el) el.textContent = `[${new Date().toLocaleTimeString('tr-TR')}] ${msg}`;
    }

    function sanitizeCode(code) {
      return encodeURIComponent(String(code || '').trim());
    }

    function normalizeFirebaseBase(url) {
      let u = String(url || '').trim();
      u = u.replace(/\/+$/, '');
      u = u.replace(/\.json$/i, '');
      u = u.replace(/\/gorevlendirme_sync.*$/i, '');
      u = u.replace(/\/+$/, '');
      return u;
    }

    async function cloudFetchRecord() {
      const code = String(syncConfig.code || '').trim();
      if (!code || !isCloudConfigured()) return null;

      if (syncConfig.provider === 'firebase') {
        const base = normalizeFirebaseBase(syncConfig.fbUrl);
        const url = `${base}/gorevlendirme_sync/${sanitizeCode(code)}.json`;
        const res = await fetchWithTimeout(url, { cache: 'no-store' }, 12000);
        if (!res.ok) {
          let hint = '';
          if (res.status === 401 || res.status === 403) {
            hint = ' — Rules okumaya kapalı olabilir. {"rules":{".read":true,".write":true}} yayınlayın.';
          }
          throw new Error('Firebase okuma hatası (' + res.status + ')' + hint);
        }
        const data = await res.json();
        if (!data || typeof data !== 'object') return null;
        return data.payload ? data.payload : data;
      } else {
        const base = String(syncConfig.sbUrl).trim().replace(/\/+$/, '');
        const key = String(syncConfig.sbKey).trim();
        const url = `${base}/rest/v1/gorevlendirme_sync?sync_code=eq.${sanitizeCode(code)}&select=payload,updated_at`;
        const res = await fetchWithTimeout(url, {
          cache: 'no-store',
          headers: {
            'apikey': key,
            'Authorization': 'Bearer ' + key
          }
        }, 12000);
        if (!res.ok) throw new Error('Supabase okuma hatası (' + res.status + ')');
        const rows = await res.json();
        if (!Array.isArray(rows) || !rows.length) return null;
        return rows[0].payload || null;
      }
    }

    async function cloudWriteRecord(payload) {
      const code = String(syncConfig.code || '').trim();
      if (!code || !isCloudConfigured()) return false;

      if (syncConfig.provider === 'firebase') {
        const base = normalizeFirebaseBase(syncConfig.fbUrl);
        const url = `${base}/gorevlendirme_sync/${sanitizeCode(code)}.json`;
        const res = await fetchWithTimeout(url, {
          method: 'PUT',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ payload, updatedAt: payload.updatedAt })
        }, 15000);
        if (!res.ok) {
          let hint = '';
          if (res.status === 401 || res.status === 403) {
            hint = ' — Veritabanı kuralları yazmaya izin vermiyor. Firebase Console → Realtime Database → Rules içinde test için {"rules":{".read":true,".write":true}} kullanın ve Publish edin. URL’nin sonunda / olmasın.';
          }
          throw new Error('Firebase yazma hatası (' + res.status + ')' + hint);
        }
        return true;
      } else {
        const base = String(syncConfig.sbUrl).trim().replace(/\/+$/, '');
        const key = String(syncConfig.sbKey).trim();
        const url = `${base}/rest/v1/gorevlendirme_sync?on_conflict=sync_code`;
        const res = await fetchWithTimeout(url, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            'apikey': key,
            'Authorization': 'Bearer ' + key,
            'Prefer': 'resolution=merge-duplicates,return=minimal'
          },
          body: JSON.stringify([{
            sync_code: code,
            payload,
            updated_at: new Date(payload.updatedAt || Date.now()).toISOString()
          }])
        }, 15000);
        if (!res.ok) throw new Error('Supabase yazma hatası (' + res.status + ')');
        return true;
      }
    }

    async function pushToCloud(showAlert = false) {
      if (!isCloudConfigured()) {
        if (showAlert) alert('Önce bulut sağlayıcı ve senkronizasyon kodunu girin.');
        return;
      }
      isSyncingNow = true;
      updateSyncStatusUI();
      try {
        const snap = getSnapshotPayload();
        snap.updatedAt = Date.now();
        lsSet('cdf_lastModified', String(snap.updatedAt));
        await cloudWriteRecord(snap);
        lsSet('cdf_lastSyncedAt', String(Date.now()));
        isSyncingNow = false;
        updateSyncStatusUI();
        logSync('Buluta gönderildi.');
        if (showAlert) alert('Veriler buluta başarıyla gönderildi.');
      } catch (err) {
        isSyncingNow = false;
        setSyncIndicator('error', 'Senkron Hatası');
        logSync('Gönderme hatası: ' + (err && (err.name === 'AbortError' || err.name === 'TimeoutError') ? 'Bağlantı zaman aşımı (hücresel/ağ yavaş olabilir)' : (err && err.message ? err.message : err)));
        if (showAlert) alert('Buluta gönderilemedi: ' + err.message);
      }
    }

    async function pullFromCloud(showAlert = false) {
      if (!isCloudConfigured()) {
        if (showAlert) alert('Önce bulut sağlayıcı ve senkronizasyon kodunu girin.');
        return;
      }
      isSyncingNow = true;
      updateSyncStatusUI();
      try {
        const remote = await cloudFetchRecord();
        isSyncingNow = false;
        if (!remote) {
          updateSyncStatusUI();
          logSync('Bulutta bu kod için henüz kayıt yok.');
          if (showAlert) alert('Bulutta bu senkronizasyon koduyla kayıtlı veri bulunamadı.');
          return;
        }
        const localTs = Number(lsGet('cdf_lastModified') || 0);
        const remoteTs = Number(remote.updatedAt || 0);
        if (showAlert || remoteTs > localTs) {
          applySnapshotPayload(remote, true);
          logSync('Buluttan güncel veriler çekildi.');
          if (showAlert) alert('Buluttaki veriler bu cihaza aktarıldı.');
        } else {
          lsSet('cdf_lastSyncedAt', String(Date.now()));
          updateSyncStatusUI();
          logSync('Yerel veriler zaten güncel.');
        }
      } catch (err) {
        isSyncingNow = false;
        setSyncIndicator('error', 'Senkron Hatası');
        logSync('Çekme hatası: ' + err.message);
        if (showAlert) alert('Buluttan çekilemedi: ' + err.message);
      }
    }

    function scheduleCloudPush() {
      if (!syncConfig.enabled || !isCloudConfigured()) return;
      clearTimeout(cloudPushTimer);
      setSyncIndicator('syncing', 'Kaydediliyor...');
      cloudPushTimer = setTimeout(() => {
        pushToCloud(false);
      }, 600);
    }

    function startCloudPolling() {
      clearInterval(cloudPollTimer);
      if (!syncConfig.enabled || !isCloudConfigured()) return;
      cloudPollTimer = setInterval(() => {
        if (document.hidden || isSyncingNow) return;
        cloudFetchRecord()
          .then(remote => {
            if (!remote) return;
            const localTs = Number(lsGet('cdf_lastModified') || 0);
            const remoteTs = Number(remote.updatedAt || 0);
            if (remoteTs > localTs) {
              applySnapshotPayload(remote, true);
              logSync('Diğer cihazdaki değişiklik otomatik yansıtıldı.');
            }
          })
          .catch(() => {});
      }, 8000);
    }

    function onSyncProviderChange() {
      const prov = document.getElementById('sync-provider')?.value || 'firebase';
      const sb = document.getElementById('sync-supabase-fields');
      const fb = document.getElementById('sync-firebase-fields');
      if (sb) sb.style.display = prov === 'supabase' ? '' : 'none';
      if (fb) fb.classList.toggle('hidden', prov !== 'firebase');
    }

    function readSyncFormIntoConfig() {
      const en = document.getElementById('sync-enabled');
      const prov = document.getElementById('sync-provider');
      const code = document.getElementById('sync-code');
      const sbUrl = document.getElementById('sync-sb-url');
      const sbKey = document.getElementById('sync-sb-key');
      const fbUrl = document.getElementById('sync-fb-url');
      syncConfig = {
        enabled: en ? Boolean(en.checked) : Boolean(syncConfig.enabled),
        provider: prov ? prov.value : (syncConfig.provider || 'firebase'),
        code: code ? code.value.trim() : (syncConfig.code || ''),
        sbUrl: sbUrl ? sbUrl.value.trim() : (syncConfig.sbUrl || ''),
        sbKey: sbKey ? sbKey.value.trim() : (syncConfig.sbKey || ''),
        fbUrl: fbUrl ? fbUrl.value.trim() : (syncConfig.fbUrl || '')
      };
      return syncConfig;
    }

    function onSyncEnabledToggle() {
      readSyncFormIntoConfig();
      saveLocalOnly('syncConfig', syncConfig);
      if (syncConfig.enabled && isCloudConfigured()) {
        startCloudPolling();
        logSync('Otomatik eşitleme açıldı — önce bulut ile karşılaştırılıyor...');
        reconcileWithCloud({ showAlert: false, reason: 'enable' });
      } else {
        clearInterval(cloudPollTimer);
        cloudPollTimer = null;
        if (syncConfig.enabled && !isCloudConfigured()) {
          logSync('Otomatik eşitleme işaretli; önce URL ve senkron kodunu girip Kaydet ve Eşitle’ye basın.');
        } else {
          logSync('Otomatik eşitleme kapatıldı (yerel mod).');
        }
      }
      updateSyncStatusUI();
    }

    function renderSyncPage() {
      const en = document.getElementById('sync-enabled');
      if (en) en.checked = Boolean(syncConfig.enabled);
      const prov = document.getElementById('sync-provider');
      if (prov) prov.value = syncConfig.provider || 'firebase';
      const code = document.getElementById('sync-code');
      if (code) code.value = syncConfig.code || '';
      const sbUrl = document.getElementById('sync-sb-url');
      if (sbUrl) sbUrl.value = syncConfig.sbUrl || '';
      const sbKey = document.getElementById('sync-sb-key');
      if (sbKey) sbKey.value = syncConfig.sbKey || '';
      const fbUrl = document.getElementById('sync-fb-url');
      if (fbUrl) fbUrl.value = syncConfig.fbUrl || '';
      onSyncProviderChange();
      updateSyncStatusUI();
    }

    function snapshotRichness(snap) {
      if (!snap || typeof snap !== 'object') return 0;
      const t = Array.isArray(snap.teachers) ? snap.teachers.length : 0;
      const l = Array.isArray(snap.lessons) ? snap.lessons.length : 0;
      const a = Array.isArray(snap.assignments) ? snap.assignments.length : 0;
      const d = snap.dutyByDay && typeof snap.dutyByDay === 'object'
        ? Object.values(snap.dutyByDay).reduce((n, arr) => n + (Array.isArray(arr) ? arr.length : 0), 0)
        : 0;
      return t + l + a + d;
    }

    async function reconcileWithCloud(opts) {
      const showAlert = Boolean(opts && opts.showAlert);
      const reason = (opts && opts.reason) || '';
      if (!isCloudConfigured()) {
        if (showAlert) alert('Önce bulut sağlayıcı ve senkronizasyon kodunu girin.');
        return;
      }
      try {
        isSyncingNow = true;
        updateSyncStatusUI();
        const remote = await cloudFetchRecord();
        const localSnap = getSnapshotPayload();
        const localTs = Number(lsGet('cdf_lastModified') || localSnap.updatedAt || 0);
        const remoteTs = Number(remote && remote.updatedAt || 0);
        const localRich = snapshotRichness(localSnap);

        const preferPullFirst = reason === 'enable' || reason === 'save' || reason === 'init';

        if (!remote) {
          isSyncingNow = false;
          if (localRich > 0) {
            await pushToCloud(false);
            logSync('Bulutta kayıt yoktu; yerel veriler yüklendi.');
            if (showAlert) alert('Bulutta henüz veri yoktu. Bu cihazdaki veriler buluta yüklendi.');
          } else {
            updateSyncStatusUI();
            logSync('Bulutta ve yerelde veri yok.');
            if (showAlert) alert('Bulutta bu kod için kayıt yok. Yerel veri de boş.');
          }
          return;
        }

        if (preferPullFirst) {
          applySnapshotPayload(remote, true);
          isSyncingNow = false;
          updateSyncStatusUI();
          logSync('Buluttaki veriler programa alındı.');
          if (showAlert) {
            alert('Buluttaki veriler programa yüklendi.\n\nBundan sonra yaptığınız değişiklikler otomatik olarak buluta yazılır.');
          }
          return;
        }

        if (remoteTs > localTs) {
          applySnapshotPayload(remote, true);
          isSyncingNow = false;
          updateSyncStatusUI();
          logSync('Buluttaki daha güncel veriler alındı.');
          return;
        }

        if (localTs > remoteTs && localRich > 0) {
          isSyncingNow = false;
          await pushToCloud(false);
          logSync('Yerel güncel veriler buluta gönderildi.');
          return;
        }

        isSyncingNow = false;
        updateSyncStatusUI();
        logSync('Veriler zaten uyumlu.');
      } catch (err) {
        isSyncingNow = false;
        setSyncIndicator('error', 'Senkron Hatası');
        logSync('Eşitleme hatası: ' + (err && (err.name === 'AbortError' || err.name === 'TimeoutError') ? 'Bağlantı zaman aşımı (hücresel/ağ yavaş olabilir)' : (err && err.message ? err.message : err)));
        if (showAlert) alert('Bulut eşitlemesi sırasında hata: ' + err.message);
      }
    }

    async function saveSyncConfigAndConnect() {
      readSyncFormIntoConfig();
      saveLocalOnly('syncConfig', syncConfig);
      updateSyncStatusUI();

      if (!syncConfig.enabled) {
        clearInterval(cloudPollTimer);
        cloudPollTimer = null;
        logSync('Otomatik bulut senkronizasyonu kapatıldı; yerel mod aktif.');
        alert('Ayarlar kaydedildi (Yerel Mod).');
        return;
      }
      if (!isCloudConfigured()) {
        alert('Lütfen bulut bağlantı bilgilerini ve ortak senkronizasyon kodunu eksiksiz girin.');
        return;
      }
      startCloudPolling();
      await reconcileWithCloud({ showAlert: true, reason: 'save' });
    }

    // ========== MANUAL JSON BACKUP / RESTORE ==========
    function exportBackupJson() {
      const snap = getSnapshotPayload();
      snap.exportedAt = new Date().toISOString();
      const blob = new Blob([JSON.stringify(snap, null, 2)], { type: 'application/json;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const stamp = new Date().toISOString().slice(0, 10);
      a.href = url;
      a.download = `gorevlendirme_yedek_${stamp}.json`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }

    function importBackupJson(ev) {
      const file = ev.target.files?.[0];
      if (!file) return;
      ev.target.value = '';
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const parsed = JSON.parse(String(e.target.result || ''));
          if (!parsed || typeof parsed !== 'object' || (!Array.isArray(parsed.teachers) && !Array.isArray(parsed.lessons) && !Array.isArray(parsed.assignments))) {
            return alert('Geçersiz yedek dosyası formatı.');
          }
          if (!confirm('Mevcut verilerin üzerine JSON yedeği yüklenecek. Devam etmek istiyor musunuz?')) return;
          parsed.updatedAt = Date.now();
          applySnapshotPayload(parsed, false);
          scheduleCloudPush();
          alert('JSON yedeği başarıyla geri yüklendi.');
        } catch (err) {
          alert('JSON okuma hatası: ' + err.message);
        }
      };
      reader.readAsText(file, 'utf-8');
    }

    // ========== NAV ==========
    function showPage(name) {
      currentPage = name;
      document.querySelectorAll('.page').forEach(p => p.classList.add('hidden'));
      const pageEl = document.getElementById('page-' + name);
      if (pageEl) pageEl.classList.remove('hidden');
      document.querySelectorAll('.sidebar-link').forEach(b => b.classList.remove('active'));
      const link = document.querySelector(`[data-page="${name}"]`);
      if (link) link.classList.add('active');
      closeSidebar();
      try { refreshActivePageView(); } catch (err) { console.warn('Sayfa yenileme:', err); }
      try { window.scrollTo({ top: 0, behavior: 'auto' }); } catch (_) { try { window.scrollTo(0, 0); } catch (__) {} }
    }

    function toggleSidebar() {
      const sb = document.getElementById('sidebar');
      const ov = document.getElementById('sidebar-overlay');
      const open = sb.classList.toggle('open');
      if (open) ov.classList.add('show'); else ov.classList.remove('show');
    }
    function closeSidebar() {
      document.getElementById('sidebar')?.classList.remove('open');
      document.getElementById('sidebar-overlay')?.classList.remove('show');
    }

    // ========== DASHBOARD ==========
    function renderDashboard() {
      document.getElementById('stat-teachers').textContent = teachers.length;
      document.getElementById('stat-lessons').textContent = lessons.length;
      const allDuty = new Set();
      Object.values(dutyByDay).forEach(ids => ids.forEach(id => allDuty.add(id)));
      document.getElementById('stat-duty').textContent = allDuty.size;
      const today = localDateStr();
      document.getElementById('stat-today').textContent = assignments.filter(a => a.date === today).length;
    }

    // ========== TEACHERS ==========
    function renderTeachers() {
      const tbody = document.getElementById('teachers-tbody');
      const empty = document.getElementById('teachers-empty');
      if (!teachers.length) {
        tbody.innerHTML = '';
        empty.classList.remove('hidden');
        return;
      }
      empty.classList.add('hidden');
      const sorted = trSortByName(teachers, t => t.name);
      tbody.innerHTML = sorted.map(t => `
        <tr class="border-t border-stone-100 hover:bg-stone-50">
          <td class="px-5 py-3 font-medium">${esc(t.name)}</td>
          <td class="px-5 py-3 text-stone-500">${esc(t.branch || '—')}</td>
          <td class="px-5 py-3">${getDutyCount(t.id)}</td>
          <td class="px-5 py-3">
            <button onclick="editTeacher('${t.id}')" class="text-brand text-xs font-medium mr-3">Düzenle</button>
            <button onclick="deleteTeacher('${t.id}')" class="text-red-500 text-xs font-medium">Sil</button>
          </td>
        </tr>
      `).join('');
    }

    function openTeacherModal(id) {
      document.getElementById('teacher-modal').classList.remove('hidden');
      document.getElementById('teacher-modal').classList.add('flex');
      if (id) {
        const t = teachers.find(x => x.id === id);
        document.getElementById('teacher-modal-title').textContent = 'Öğretmen Düzenle';
        document.getElementById('teacher-id').value = id;
        document.getElementById('teacher-name').value = t.name;
        document.getElementById('teacher-branch').value = t.branch || '';
      } else {
        document.getElementById('teacher-modal-title').textContent = 'Öğretmen Ekle';
        document.getElementById('teacher-id').value = '';
        document.getElementById('teacher-name').value = '';
        document.getElementById('teacher-branch').value = '';
      }
    }
    function closeTeacherModal() {
      document.getElementById('teacher-modal').classList.add('hidden');
      document.getElementById('teacher-modal').classList.remove('flex');
    }
    function saveTeacher() {
      const id = document.getElementById('teacher-id').value;
      const name = document.getElementById('teacher-name').value.trim();
      const branch = document.getElementById('teacher-branch').value.trim();
      if (!name) return alert('Ad soyad gerekli');
      const dup = teachers.find(t => t.id !== id && namesEqual(t.name, name));
      if (dup) return alert('Bu ad soyad zaten kayıtlı: ' + dup.name);
      if (id) {
        const t = teachers.find(x => x.id === id);
        t.name = name; t.branch = branch;
      } else {
        teachers.push({ id: uid(), name, branch });
      }
      save('teachers', teachers);
      closeTeacherModal();
      renderTeachers();
      renderDashboard();
    }
    function editTeacher(id) { openTeacherModal(id); }
    function deleteTeacher(id) {
      if (!confirm('Bu öğretmeni silmek istediğinize emin misiniz?')) return;
      teachers = teachers.filter(t => t.id !== id);
      lessons = lessons.filter(l => l.teacherId !== id);
      for (const day of Object.keys(dutyByDay)) {
        dutyByDay[day] = (dutyByDay[day] || []).filter(tid => tid !== id);
      }
      for (const date of Object.keys(absentByDate)) {
        absentByDate[date] = (absentByDate[date] || []).filter(tid => tid !== id);
        if (!absentByDate[date].length) delete absentByDate[date];
      }
      absentRanges = (absentRanges || []).filter(r => r.teacherId !== id);
      assignments = assignments.filter(a => a.absentId !== id && a.dutyId !== id);
      if (dutyCounts[id] != null) { delete dutyCounts[id]; persistDutyCounts(); }
      save('teachers', teachers);
      save('lessons', lessons);
      save('dutyByDay', dutyByDay);
      save('absentByDate', absentByDate);
      save('absentRanges', absentRanges);
      save('assignments', assignments);
      renderTeachers();
      renderDashboard();
    }
    function clearAllTeachers() {
      if (!teachers.length) return alert('Silinecek öğretmen yok.');
      if (!confirm('Tüm öğretmenler silinecek (' + teachers.length + ' kişi).\n\nİlgili ders programı, nöbetçi listeleri ve görevlendirmeler de temizlenir. Emin misiniz?')) return;
      teachers = [];
      lessons = [];
      dutyByDay = {};
      absentByDate = {};
      absentRanges = [];
      assignments = [];
      dutyCounts = {};
      save('teachers', teachers);
      save('lessons', lessons);
      save('dutyByDay', dutyByDay);
      save('absentByDate', absentByDate);
      save('absentRanges', absentRanges);
      save('assignments', assignments);
      save('dutyCounts', dutyCounts);
      renderTeachers();
      renderDashboard();
      alert('Tüm öğretmenler ve bağlı kayıtlar silindi.');
    }

    // ========== SCHEDULE ==========
    function populateTeacherFilter() {
      const sel = document.getElementById('filter-teacher');
      if (!sel) return;
      const prev = sel.value;
      const sorted = trSortByName(teachers, t => t.name);
      sel.innerHTML = '<option value="">Tüm Öğretmenler</option>' +
        sorted.map(t => `<option value="${t.id}">${esc(t.name)}</option>`).join('');
      if (prev && teachers.some(t => t.id === prev)) sel.value = prev;
    }
    function renderSchedule() {
      populateTeacherFilter();
      const dayFilter = document.getElementById('filter-day')?.value || '';
      const teacherFilter = document.getElementById('filter-teacher')?.value || '';
      let list = [...lessons];
      if (dayFilter) list = list.filter(l => l.day === dayFilter);
      if (teacherFilter) list = list.filter(l => l.teacherId === teacherFilter);
      list.sort((a,b) => DAYS.indexOf(a.day) - DAYS.indexOf(b.day) || a.period - b.period || trCompare(a.className, b.className));
      const tbody = document.getElementById('schedule-tbody');
      const empty = document.getElementById('schedule-empty');
      if (!list.length) {
        tbody.innerHTML = '';
        empty.classList.remove('hidden');
        return;
      }
      empty.classList.add('hidden');
      tbody.innerHTML = list.map(l => {
        const t = teachers.find(x => x.id === l.teacherId);
        return `
          <tr class="border-t border-stone-100 hover:bg-stone-50">
            <td class="px-5 py-3">${l.day}</td>
            <td class="px-5 py-3">${l.period}. Ders</td>
            <td class="px-5 py-3 font-medium">${t ? esc(t.name) : '?'}</td>
            <td class="px-5 py-3 text-stone-500">${esc(l.className)}</td>
            <td class="px-5 py-3 text-stone-600">${esc(l.subject || '—')}</td>
            <td class="px-5 py-3">
              <button onclick="editLesson('${l.id}')" class="text-brand text-xs font-medium mr-3">Düzenle</button>
              <button onclick="deleteLesson('${l.id}')" class="text-red-500 text-xs font-medium">Sil</button>
            </td>
          </tr>
        `;
      }).join('');
    }

    function openLessonModal(id) {
      const sel = document.getElementById('lesson-teacher');
      const sorted = trSortByName(teachers, t => t.name);
      sel.innerHTML = sorted.map(t => `<option value="${t.id}">${esc(t.name)}</option>`).join('');
      document.getElementById('lesson-modal').classList.remove('hidden');
      document.getElementById('lesson-modal').classList.add('flex');
      if (id) {
        const l = lessons.find(x => x.id === id);
        document.getElementById('lesson-modal-title').textContent = 'Ders Düzenle';
        document.getElementById('lesson-id').value = id;
        document.getElementById('lesson-day').value = l.day;
        document.getElementById('lesson-period').value = l.period;
        document.getElementById('lesson-teacher').value = l.teacherId;
        document.getElementById('lesson-class').value = l.className || '';
        document.getElementById('lesson-subject').value = l.subject || '';
      } else {
        document.getElementById('lesson-modal-title').textContent = 'Ders Ekle';
        document.getElementById('lesson-id').value = '';
        document.getElementById('lesson-class').value = '';
        document.getElementById('lesson-subject').value = '';
      }
    }
    function closeLessonModal() {
      document.getElementById('lesson-modal').classList.add('hidden');
      document.getElementById('lesson-modal').classList.remove('flex');
    }
    function saveLesson() {
      const id = document.getElementById('lesson-id').value;
      const day = document.getElementById('lesson-day').value;
      const period = +document.getElementById('lesson-period').value;
      const teacherId = document.getElementById('lesson-teacher').value;
      const className = document.getElementById('lesson-class').value.trim();
      const subject = (document.getElementById('lesson-subject')?.value || '').trim();
      if (!teacherId || !className) return alert('Öğretmen ve sınıf gerekli');
      if (id) {
        const l = lessons.find(x => x.id === id);
        Object.assign(l, { day, period, teacherId, className, subject });
      } else {
        lessons.push({ id: uid(), day, period, teacherId, className, subject });
      }
      save('lessons', lessons);
      closeLessonModal();
      renderSchedule();
      renderDashboard();
    }
    function editLesson(id) { openLessonModal(id); }
    function deleteLesson(id) {
      if (!confirm('Bu ders kaydını silmek istediğinize emin misiniz?')) return;
      lessons = lessons.filter(l => l.id !== id);
      save('lessons', lessons);
      renderSchedule();
      renderDashboard();
    }
    function clearAllLessons() {
      if (!lessons.length) return alert('Silinecek ders kaydı yok.');
      if (!confirm('Tüm ders programı silinecek (' + lessons.length + ' kayıt). Emin misiniz?')) return;
      lessons = [];
      save('lessons', lessons);
      renderSchedule();
      renderDashboard();
      alert('Tüm ders programı silindi.');
    }
    function clearFilteredTeacherLessons() {
      const teacherId = document.getElementById('filter-teacher')?.value || '';
      if (!teacherId) {
        return clearAllLessons();
      }
      const t = teachers.find(x => x.id === teacherId);
      const name = t ? t.name : 'Seçili öğretmen';
      const count = lessons.filter(l => l.teacherId === teacherId).length;
      if (!count) return alert(name + ' için silinecek ders yok.');
      if (!confirm(name + ' öğretmenine ait ' + count + ' ders silinecek. Emin misiniz?')) return;
      lessons = lessons.filter(l => l.teacherId !== teacherId);
      save('lessons', lessons);
      const sel = document.getElementById('filter-teacher');
      if (sel) sel.value = '';
      renderSchedule();
      renderDashboard();
      alert(name + ' dersleri silindi.');
    }

    // ========== DUTY (weekly by day) ==========
    function getDutyForDate(dateStr) {
      const d = new Date(dateStr + 'T12:00:00');
      const dayName = DAY_MAP[d.getDay()];
      if (!dayName) return [];
      return dutyByDay[dayName] || [];
    }

    function renderDutyPage() {
      document.getElementById('duty-day-tabs').innerHTML = DAYS.map(day => `
        <button onclick="selectDutyDay('${day}')"
          class="px-4 py-2 rounded-xl text-sm font-medium transition ${day === activeDutyDay ? 'bg-brand text-white' : 'bg-white border border-stone-200 hover:bg-stone-50'}">
          ${day}
          <span class="ml-1 text-xs opacity-70">(${(dutyByDay[day] || []).length})</span>
        </button>
      `).join('');
      renderDutyList();
      renderDutySummary();
    }

    function selectDutyDay(day) {
      collectCurrentDutyChecks();
      activeDutyDay = day;
      renderDutyPage();
    }

    function renderDutyList() {
      document.getElementById('duty-active-day-label').textContent = activeDutyDay;
      const selected = new Set(dutyByDay[activeDutyDay] || []);
      const sorted = trSortByName(teachers, t => t.name);
      document.getElementById('duty-list').innerHTML = sorted.length
        ? sorted.map(t => `
          <label class="flex items-center gap-3 p-3 rounded-xl border border-stone-200 hover:bg-stone-50 cursor-pointer">
            <input type="checkbox" value="${t.id}" ${selected.has(t.id) ? 'checked' : ''} class="duty-cb rounded border-stone-300 text-brand focus:ring-brand" />
            <div>
              <div class="font-medium text-sm">${esc(t.name)}</div>
              <div class="text-xs text-stone-400">${esc(t.branch || '')}</div>
            </div>
          </label>
        `).join('')
        : '<p class="text-stone-400 text-sm">Önce öğretmen ekleyin.</p>';
    }

    function collectCurrentDutyChecks() {
      const ids = [...document.querySelectorAll('.duty-cb:checked')].map(c => c.value);
      dutyByDay[activeDutyDay] = ids;
    }

    function saveCurrentDutyDay() {
      collectCurrentDutyChecks();
      save('dutyByDay', dutyByDay);
      renderDutyPage();
      renderDashboard();
      alert(activeDutyDay + ' nöbetçi listesi kaydedildi.');
    }

    function saveAllDuty() {
      collectCurrentDutyChecks();
      save('dutyByDay', dutyByDay);
      renderDutyPage();
      renderDashboard();
      alert('Tüm günlerin nöbetçi listesi kaydedildi.');
    }

    function renderDutySummary() {
      document.getElementById('duty-week-summary').innerHTML = DAYS.map(day => {
        const ids = dutyByDay[day] || [];
        const names = ids.map(id => {
          const t = teachers.find(x => x.id === id);
          return t ? t.name : id;
        });
        return `
          <div class="flex flex-col sm:flex-row sm:items-start gap-2 p-3 rounded-xl border border-stone-100">
            <div class="w-28 font-medium text-sm shrink-0">${day}</div>
            <div class="flex-1 text-sm text-stone-600">
              ${names.length ? names.map(n => `<span class="inline-block bg-green-50 text-green-800 px-2 py-0.5 rounded-lg mr-1 mb-1">${esc(n)}</span>`).join('') : '<span class="text-stone-400">Nöbetçi seçilmedi</span>'}
            </div>
          </div>
        `;
      }).join('');
    }

    // ========== ASSIGN ==========
    function initAssignDate() {
      const inp = document.getElementById('assign-date');
      if (!inp.value) inp.value = localDateStr();
      onAssignDateChange();
    }
    function onAssignDateChange() {
      const date = document.getElementById('assign-date').value;
      const d = new Date(date + 'T12:00:00');
      const dayName = DAY_MAP[d.getDay()] || '';
      document.getElementById('assign-day-label').value = dayName || 'Hafta sonu';
      syncAbsentRangesToDates();
      renderAssignPage();
    }

    function eachDateInclusive(fromStr, toStr, fn) {
      let d = new Date(fromStr + 'T12:00:00');
      const end = new Date(toStr + 'T12:00:00');
      if (isNaN(d.getTime()) || isNaN(end.getTime()) || d > end) return;
      while (d <= end) {
        const y = d.getFullYear();
        const m = String(d.getMonth() + 1).padStart(2, '0');
        const day = String(d.getDate()).padStart(2, '0');
        fn(y + '-' + m + '-' + day);
        d.setDate(d.getDate() + 1);
      }
    }

    function rangesCoveringDate(dateStr) {
      return (absentRanges || []).filter(r => r && r.from && r.to && r.from <= dateStr && dateStr <= r.to);
    }

    function syncAbsentRangesToDates() {
      (absentRanges || []).forEach(r => {
        if (!r || !r.teacherId || !r.from || !r.to) return;
        eachDateInclusive(r.from, r.to, (ds) => {
          const list = absentByDate[ds] || [];
          if (!list.includes(r.teacherId)) {
            list.push(r.teacherId);
            absentByDate[ds] = list;
          }
        });
      });
      saveLocalOnly('absentByDate', absentByDate);
    }

    function addAbsentRange() {
      const teacherId = document.getElementById('leave-teacher')?.value;
      const from = document.getElementById('leave-from')?.value;
      const daysRaw = document.getElementById('leave-days')?.value;
      const days = parseInt(String(daysRaw || '').trim(), 10);
      if (!teacherId) return alert('Öğretmen seçin.');
      if (!from) return alert('Başlangıç tarihini girin.');
      if (!days || days < 1) return alert('Kaç gün gelmeyeceğini yazın (en az 1).');
      if (days > 365) return alert('En fazla 365 gün girebilirsiniz.');

      // Bitiş = başlangıç + (gün - 1)
      const start = new Date(from + 'T12:00:00');
      if (isNaN(start.getTime())) return alert('Geçersiz başlangıç tarihi.');
      const end = new Date(start);
      end.setDate(end.getDate() + (days - 1));
      const y = end.getFullYear();
      const mo = String(end.getMonth() + 1).padStart(2, '0');
      const da = String(end.getDate()).padStart(2, '0');
      const to = y + '-' + mo + '-' + da;

      const t = teachers.find(x => x.id === teacherId);
      const dup = (absentRanges || []).some(r => r.teacherId === teacherId && r.from === from && r.to === to);
      if (dup) return alert('Bu öğretmen için aynı dönem zaten kayıtlı.');

      absentRanges.push({ id: uid(), teacherId, from, to, days });
      save('absentRanges', absentRanges);
      syncAbsentRangesToDates();
      scheduleCloudPush();
      // Formu boşalt
      const leaveSel = document.getElementById('leave-teacher');
      const leaveFromEl = document.getElementById('leave-from');
      const leaveDaysEl = document.getElementById('leave-days');
      if (leaveSel) leaveSel.value = '';
      if (leaveFromEl) leaveFromEl.value = '';
      if (leaveDaysEl) leaveDaysEl.value = '';
      renderAssignPage();
      alert((t ? t.name : 'Öğretmen') + ' ' + formatTrDate(from) + ' tarihinden itibaren ' + days + ' gün gelmeyen olarak işaretlendi.\n(' + formatTrDate(from) + ' – ' + formatTrDate(to) + ')\nHer gün ayrı ayrı işaretlemenize gerek yok.');
    }

    function removeAbsentRange(rangeId) {
      const r = (absentRanges || []).find(x => x.id === rangeId);
      if (!r) return;
      if (!confirm('Bu izin/rapor aralığı silinsin mi?\n(İlgili günlerdeki gelmeyen işareti de kaldırılır; o günlerde elle işaretlediğiniz diğer gelmeyenler kalır.)')) return;

      const affectedDates = [];
      eachDateInclusive(r.from, r.to, (ds) => {
        affectedDates.push(ds);
        const stillCovered = (absentRanges || []).some(x => x.id !== rangeId && x.teacherId === r.teacherId && x.from <= ds && ds <= x.to);
        if (stillCovered) return;
        let list = absentByDate[ds] || [];
        list = list.filter(id => id !== r.teacherId);
        if (list.length) absentByDate[ds] = list;
        else delete absentByDate[ds];
      });
      absentRanges = (absentRanges || []).filter(x => x.id !== rangeId);
      save('absentRanges', absentRanges);
      let skipChanged = false;
      affectedDates.forEach(ds => {
        const list = absentByDate[ds] || [];
        if (!list.includes(r.teacherId)) {
          if (absentSkipLessonsByDate[ds] && absentSkipLessonsByDate[ds][r.teacherId]) {
            delete absentSkipLessonsByDate[ds][r.teacherId];
            if (!Object.keys(absentSkipLessonsByDate[ds]).length) delete absentSkipLessonsByDate[ds];
            skipChanged = true;
          }
          if (dutyAbsentPeriodsByDate[ds] && dutyAbsentPeriodsByDate[ds][r.teacherId]) {
            delete dutyAbsentPeriodsByDate[ds][r.teacherId];
            if (!Object.keys(dutyAbsentPeriodsByDate[ds]).length) delete dutyAbsentPeriodsByDate[ds];
            save('dutyAbsentPeriodsByDate', dutyAbsentPeriodsByDate);
          }
        }
      });
      if (skipChanged) save('absentSkipLessonsByDate', absentSkipLessonsByDate);
      save('absentByDate', absentByDate);
      renderAssignPage();
    }

    function cleanupFinishedAbsentRanges() {
      const today = localDateStr();
      const before = (absentRanges || []).length;
      // Bitiş tarihi geçmiş kayıtları listeden kaldır (geçmiş gün işaretleri absentByDate'te kalabilir)
      absentRanges = (absentRanges || []).filter(r => r && r.to && r.to >= today);
      if (absentRanges.length !== before) {
        save('absentRanges', absentRanges);
      }
    }

    function renderLeaveRangesList() {
      const el = document.getElementById('leave-ranges-list');
      if (!el) return;
      cleanupFinishedAbsentRanges();
      const today = localDateStr();
      const sorted = [...(absentRanges || [])].sort((a, b) => (b.to || '').localeCompare(a.to || '') || (a.from || '').localeCompare(b.from || ''));
      if (!sorted.length) {
        el.innerHTML = '<p class="text-xs text-stone-400">Kayıtlı çok günlük izin/rapor yok.</p>';
        return;
      }
      el.innerHTML = sorted.map(r => {
        const t = teachers.find(x => x.id === r.teacherId);
        const active = r.from <= today && today <= r.to;
        const upcoming = today < r.from;
        const badge = active
          ? '<span class="text-xs px-2 py-0.5 rounded-lg bg-amber-100 text-amber-800">Devam ediyor</span>'
          : '<span class="text-xs px-2 py-0.5 rounded-lg bg-blue-50 text-blue-900">Yaklaşan</span>';
        return `
          <div class="flex items-start justify-between gap-3 p-3 rounded-xl border border-stone-200 ${active ? 'bg-amber-50 border-amber-200' : 'bg-stone-50'}">
            <div class="min-w-0">
              <div class="text-sm font-medium">${t ? esc(t.name) : '?'}</div>
              <div class="text-xs text-stone-500 mt-0.5">${(() => { const d = r.days || (Math.round((new Date(r.to + 'T12:00:00') - new Date(r.from + 'T12:00:00')) / 86400000) + 1); return formatTrDate(r.from) + ' · ' + d + ' gün' + (r.to ? ' (bitiş: ' + formatTrDate(r.to) + ')' : ''); })()}</div>
            </div>
            <div class="flex items-center gap-2 shrink-0">
              ${badge}
              <button type="button" onclick="removeAbsentRange('${r.id}')" class="text-xs text-red-600 font-medium px-2 py-1 rounded-lg hover:bg-red-50">Sil</button>
            </div>
          </div>
        `;
      }).join('');
    }

    function populateLeaveTeacherSelect() {
      const sel = document.getElementById('leave-teacher');
      if (!sel) return;
      const prev = sel.value;
      const sorted = trSortByName(teachers, t => t.name);
      sel.innerHTML = sorted.length
        ? ('<option value="">Öğretmen seçin</option>' + sorted.map(t => `<option value="${t.id}">${esc(t.name)}</option>`).join(''))
        : '<option value="">Öğretmen yok</option>';
      // Kullanıcı seçimini koru; yoksa boş bırak (otomatik doldurma yok)
      if (prev && teachers.some(t => t.id === prev)) sel.value = prev;
      else sel.value = '';
      // Başlangıç ve kaç gün alanlarına dokunma — boş kalsın
    }

    function renderAssignPage() {
      const date = document.getElementById('assign-date').value;
      syncAbsentRangesToDates();
      const absentSet = new Set(absentByDate[date] || []);
      const covering = rangesCoveringDate(date);
      const rangeByTeacher = {};
      covering.forEach(r => { if (!rangeByTeacher[r.teacherId]) rangeByTeacher[r.teacherId] = r; });
      const dutyIds = getDutyForDate(date);

      populateLeaveTeacherSelect();
      renderLeaveRangesList();

      const sortedTeachers = trSortByName(teachers, t => t.name);
      document.getElementById('absent-list').innerHTML = sortedTeachers.map(t => {
        const checked = absentSet.has(t.id);
        const range = rangeByTeacher[t.id];
        const hint = range
          ? `<span class="text-xs text-amber-700 block">Rapor/izin: ${formatTrDate(range.from)} · ${(range.days || (Math.round((new Date(range.to + 'T12:00:00') - new Date(range.from + 'T12:00:00')) / 86400000) + 1))} gün</span>`
          : '';
        return `
        <label class="flex items-start gap-3 p-2.5 rounded-lg hover:bg-stone-50 cursor-pointer ${range ? 'bg-amber-50' : ''}">
          <input type="checkbox" value="${t.id}" ${checked ? 'checked' : ''} onchange="toggleAbsent('${t.id}')" class="rounded border-stone-300 text-brand mt-0.5" />
          <span class="text-sm flex-1">
            <span class="font-medium">${esc(t.name)}</span>
            ${hint}
          </span>
        </label>`;
      }).join('') || '<p class="text-stone-400 text-sm">Öğretmen yok</p>';

      const dutyTeachers = dutyIds
        .map(id => teachers.find(x => x.id === id))
        .filter(Boolean)
        .sort((a, b) => trCompare(a.name, b.name));
      document.getElementById('assign-duty-list').innerHTML = dutyTeachers.length
        ? dutyTeachers.map(t => {
            const br = t.branch ? ` (${esc(t.branch)})` : '';
            return `<div class="text-sm p-2.5 bg-green-50 text-green-800 rounded-lg">${esc(t.name)}${br}</div>`;
          }).join('')
        : '<p class="text-stone-400 text-sm">Bu gün için nöbetçi seçilmemiş. Nöbetçi Öğretmenler sayfasından ilgili güne ekleyin.</p>';

      renderAbsentPeriodsPanel();
      renderAssignResults();
    }

    function getAbsentDayLessons(date, dayName, teacherId) {
      return lessons
        .filter(l => l.day === dayName && l.teacherId === teacherId)
        .sort((a, b) => a.period - b.period || trCompare(a.className, b.className));
    }

    function getSelectedAbsentLessonIds(date, dayName, teacherId) {
      const dayLessons = getAbsentDayLessons(date, dayName, teacherId);
      const skipped = new Set((absentSkipLessonsByDate && absentSkipLessonsByDate[date] && absentSkipLessonsByDate[date][teacherId]) || []);
      return dayLessons.filter(l => !skipped.has(l.id)).map(l => l.id);
    }

    function getMaxDayPeriods(dayName) {
      let maxP = 8;
      lessons.forEach(l => {
        if (!dayName || l.day === dayName) {
          const p = Number(l.period);
          if (!isNaN(p) && p > maxP) maxP = p;
        }
      });
      return Math.min(12, maxP);
    }

    function getDutyAbsentPeriodsSet(date, teacherId) {
      const arr = (dutyAbsentPeriodsByDate && dutyAbsentPeriodsByDate[date] && dutyAbsentPeriodsByDate[date][teacherId]) || [];
      return new Set(arr.map(Number).filter(n => !isNaN(n)));
    }

    function toggleDutyAbsentPeriod(teacherId, period, isAbsentChecked) {
      const date = document.getElementById('assign-date')?.value;
      if (!date) return;
      if (!dutyAbsentPeriodsByDate[date]) dutyAbsentPeriodsByDate[date] = {};
      const cur = new Set((dutyAbsentPeriodsByDate[date][teacherId] || []).map(Number));
      const p = Number(period);
      if (isAbsentChecked) cur.add(p);
      else cur.delete(p);

      if (cur.size) dutyAbsentPeriodsByDate[date][teacherId] = [...cur].sort((a, b) => a - b);
      else delete dutyAbsentPeriodsByDate[date][teacherId];
      if (!Object.keys(dutyAbsentPeriodsByDate[date]).length) delete dutyAbsentPeriodsByDate[date];

      save('dutyAbsentPeriodsByDate', dutyAbsentPeriodsByDate);
      renderAbsentPeriodsPanel();
      renderAssignResults();
    }

    function setDutyAbsentAllPeriods(teacherId, markAllAbsent) {
      const date = document.getElementById('assign-date')?.value;
      const dayName = document.getElementById('assign-day-label')?.value;
      if (!date) return;
      if (!dutyAbsentPeriodsByDate[date]) dutyAbsentPeriodsByDate[date] = {};
      if (!markAllAbsent) {
        delete dutyAbsentPeriodsByDate[date][teacherId];
      } else {
        const maxP = getMaxDayPeriods(dayName);
        const allP = [];
        for (let p = 1; p <= maxP; p++) allP.push(p);
        dutyAbsentPeriodsByDate[date][teacherId] = allP;
      }
      if (!Object.keys(dutyAbsentPeriodsByDate[date]).length) delete dutyAbsentPeriodsByDate[date];
      save('dutyAbsentPeriodsByDate', dutyAbsentPeriodsByDate);
      renderAbsentPeriodsPanel();
      renderAssignResults();
    }

    function renderAbsentPeriodsPanel() {
      const wrap = document.getElementById('absent-periods-list');
      if (!wrap) return;

      const date = document.getElementById('assign-date')?.value;
      const dayName = document.getElementById('assign-day-label')?.value;
      const absentIds = absentByDate[date] || [];

      if (!dayName || dayName === 'Hafta sonu') {
        wrap.innerHTML = '<p class="text-sm text-stone-400">Hafta içi bir tarih seçin.</p>';
        return;
      }
      if (!absentIds.length) {
        wrap.innerHTML = '<p class="text-sm text-stone-400">Henüz gelmeyen öğretmen işaretlenmedi.</p>';
        return;
      }

      const dutyIdsSet = new Set(getDutyForDate(date));
      const maxP = getMaxDayPeriods(dayName);

      const orderedAbsent = absentIds
        .map(id => teachers.find(t => t.id === id))
        .filter(Boolean)
        .sort((a, b) => trCompare(a.name, b.name));

      wrap.innerHTML = orderedAbsent.map(t => {
        const dayLessons = getAbsentDayLessons(date, dayName, t.id);
        const isDuty = dutyIdsSet.has(t.id);
        const skipped = new Set((absentSkipLessonsByDate && absentSkipLessonsByDate[date] && absentSkipLessonsByDate[date][t.id]) || []);

        const ownLessonsHtml = dayLessons.length
          ? `
            <div class="flex items-center justify-between gap-2 mb-2 flex-wrap">
              <div class="font-medium text-sm">${esc(t.name)} <span class="text-xs text-stone-400">(${dayLessons.length} ders)</span></div>
              <div class="flex gap-2 text-xs">
                <button type="button" onclick="setTeacherAbsentPeriods('${t.id}', true)" class="text-brand font-medium hover:underline">Hepsini Seç</button>
                <button type="button" onclick="setTeacherAbsentPeriods('${t.id}', false)" class="text-stone-500 font-medium hover:underline">Hepsini Kaldır</button>
              </div>
            </div>
            <div class="flex flex-wrap gap-2">${dayLessons.map(l => {
              const checked = !skipped.has(l.id);
              return `
                <label class="flex items-center gap-2 px-3 py-2 rounded-xl border text-xs cursor-pointer transition ${
                  checked ? 'bg-green-50 border-brand text-stone-800' : 'bg-stone-50 border-stone-200 text-stone-400 line-through'
                }">
                  <input type="checkbox" ${checked ? 'checked' : ''}
                    onchange="toggleAbsentLesson('${t.id}', '${l.id}', this.checked)"
                    class="rounded border-stone-300 text-brand" />
                  <span class="font-semibold">${l.period}. Ders</span>
                  <span>${esc(l.className)}${l.subject ? ' · ' + esc(l.subject) : ''}</span>
                </label>
              `;
            }).join('')}</div>
          `
          : `
            <div class="flex items-center justify-between gap-2">
              <span class="text-sm font-medium">${esc(t.name)}</span>
              <span class="text-xs text-stone-400">${dayName} günü dersi yok</span>
            </div>
          `;

        let dutySectionHtml = '';
        if (isDuty) {
          const absentDutySet = getDutyAbsentPeriodsSet(date, t.id);
          const periodChips = [];
          for (let p = 1; p <= maxP; p++) {
            const isOff = absentDutySet.has(p);
            const ownAtP = dayLessons.filter(l => Number(l.period) === p);
            const ownLabel = ownAtP.length ? ` (${ownAtP.map(x => x.className).join(',')})` : '';
            periodChips.push(`
              <label class="flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border text-xs cursor-pointer transition ${
                isOff
                  ? 'bg-red-50 border-red-300 text-red-700 font-medium'
                  : 'bg-emerald-50 border-emerald-300 text-emerald-800'
              }" title="${isOff ? 'Okulda değil (atama yapılmaz)' : 'Okulda (boş ders ataması yapılabilir)'}">
                <input type="checkbox" ${isOff ? 'checked' : ''}
                  onchange="toggleDutyAbsentPeriod('${t.id}', ${p}, this.checked)"
                  class="rounded border-stone-300 text-red-600" />
                <span>${p}. Ders${esc(ownLabel)}</span>
              </label>
            `);
          }

          dutySectionHtml = `
            <div class="mt-3 pt-3 border-t border-amber-200">
              <div class="flex items-center gap-2 px-3 py-2 rounded-lg bg-amber-100/80 text-amber-900 text-xs font-medium mb-2.5">
                <span>⚠️ Uyarı: ${esc(t.name)} bugün NÖBETÇİ öğretmen. Okulda olmadığı saatleri işaretleyin; işaretlenmeyen saatlerde boş ders ataması yapılabilir.</span>
              </div>
              <div class="flex items-center justify-between gap-2 mb-2 flex-wrap">
                <span class="text-xs font-semibold text-stone-700">Okulda Olmadığı Saatler (İşaretli = Yok / İşaretsiz = Okulda)</span>
                <div class="flex gap-2 text-xs">
                  <button type="button" onclick="setDutyAbsentAllPeriods('${t.id}', true)" class="text-red-700 font-medium hover:underline">Tümünü Yok İşaretle</button>
                  <button type="button" onclick="setDutyAbsentAllPeriods('${t.id}', false)" class="text-emerald-700 font-medium hover:underline">Tümünü Okulda Yap</button>
                </div>
              </div>
              <div class="flex flex-wrap gap-1.5">${periodChips.join('')}</div>
            </div>
          `;
        }

        return `
          <div class="p-4 rounded-xl border ${isDuty ? 'border-amber-300 bg-amber-50/40' : 'border-stone-200'}">
            ${ownLessonsHtml}
            ${dutySectionHtml}
          </div>
        `;
      }).join('');
    }

    function toggleAbsentLesson(teacherId, lessonId, isChecked) {
      const date = document.getElementById('assign-date')?.value;
      if (!date) return;
      if (!absentSkipLessonsByDate[date]) absentSkipLessonsByDate[date] = {};
      const cur = new Set(absentSkipLessonsByDate[date][teacherId] || []);
      if (isChecked) cur.delete(lessonId);
      else cur.add(lessonId);

      if (cur.size) absentSkipLessonsByDate[date][teacherId] = [...cur];
      else delete absentSkipLessonsByDate[date][teacherId];
      if (!Object.keys(absentSkipLessonsByDate[date]).length) delete absentSkipLessonsByDate[date];

      save('absentSkipLessonsByDate', absentSkipLessonsByDate);
      renderAbsentPeriodsPanel();
    }

    function setTeacherAbsentPeriods(teacherId, selectAll) {
      const date = document.getElementById('assign-date')?.value;
      const dayName = document.getElementById('assign-day-label')?.value;
      if (!date || !dayName) return;
      if (!absentSkipLessonsByDate[date]) absentSkipLessonsByDate[date] = {};
      if (selectAll) delete absentSkipLessonsByDate[date][teacherId];
      else absentSkipLessonsByDate[date][teacherId] = getAbsentDayLessons(date, dayName, teacherId).map(l => l.id);
      if (!Object.keys(absentSkipLessonsByDate[date]).length) delete absentSkipLessonsByDate[date];
      save('absentSkipLessonsByDate', absentSkipLessonsByDate);
      renderAbsentPeriodsPanel();
    }

    function setAllAbsentPeriods(selectAll) {
      const date = document.getElementById('assign-date')?.value;
      const dayName = document.getElementById('assign-day-label')?.value;
      const absentIds = absentByDate[date] || [];
      if (!date || !dayName) return;
      if (selectAll) {
        delete absentSkipLessonsByDate[date];
      } else {
        absentSkipLessonsByDate[date] = {};
        absentIds.forEach(tid => {
          absentSkipLessonsByDate[date][tid] = getAbsentDayLessons(date, dayName, tid).map(l => l.id);
        });
      }
      save('absentSkipLessonsByDate', absentSkipLessonsByDate);
      renderAbsentPeriodsPanel();
    }

    function toggleAbsent(tid) {
      const date = document.getElementById('assign-date').value;
      let list = absentByDate[date] || [];
      if (list.includes(tid)) {
        const covered = rangesCoveringDate(date).some(r => r.teacherId === tid);
        if (covered) {
          if (!confirm('Bu öğretmen çok günlük izin/rapor kaydında.\nSadece bugünkü işareti kaldırmak istiyor musunuz?\n(Aralık kaydı silinmez; diğer günler işaretli kalır.)')) {
            renderAssignPage();
            return;
          }
        }
        list = list.filter(x => x !== tid);
      } else {
        list.push(tid);
      }
      if (list.length) absentByDate[date] = list;
      else delete absentByDate[date];
      if (!list.includes(tid)) {
        if (absentSkipLessonsByDate[date] && absentSkipLessonsByDate[date][tid]) {
          delete absentSkipLessonsByDate[date][tid];
          if (!Object.keys(absentSkipLessonsByDate[date]).length) delete absentSkipLessonsByDate[date];
          save('absentSkipLessonsByDate', absentSkipLessonsByDate);
        }
        if (dutyAbsentPeriodsByDate[date] && dutyAbsentPeriodsByDate[date][tid]) {
          delete dutyAbsentPeriodsByDate[date][tid];
          if (!Object.keys(dutyAbsentPeriodsByDate[date]).length) delete dutyAbsentPeriodsByDate[date];
          save('dutyAbsentPeriodsByDate', dutyAbsentPeriodsByDate);
        }
      }
      save('absentByDate', absentByDate);
      renderAssignPage();
    }
        function getHistoricalDutyCounts() {
      const counts = {};
      teachers.forEach(t => { counts[t.id] = dutyCounts[t.id] || 0; });
      return counts;
    }

    function getDutyCount(id) {
      if (!id) return 0;
      return dutyCounts[id] || 0;
    }

    function persistDutyCounts() {
      save('dutyCounts', dutyCounts);
    }

    function setDutyCount(id, n, deferSave) {
      if (!id) return;
      const v = Math.max(0, parseInt(n, 10) || 0);
      if (v === 0) delete dutyCounts[id];
      else dutyCounts[id] = v;
      if (!deferSave) persistDutyCounts();
    }

    function adjustDutyCount(id, delta) {
      if (!id || !delta) return;
      setDutyCount(id, getDutyCount(id) + delta, true);
      // Toplu atamalarda sık çağrılır; en sonda kaydetmek için bayrak
      if (!adjustDutyCount._timer) {
        adjustDutyCount._timer = setTimeout(() => {
          adjustDutyCount._timer = null;
          persistDutyCounts();
        }, 0);
      }
    }

    function getAbsentBlockedPeriodRange(date, dayName, teacherId) {
      const dayLessons = lessons.filter(l => l.day === dayName && l.teacherId === teacherId);
      if (!dayLessons.length) return null;
      const skipped = new Set((absentSkipLessonsByDate && absentSkipLessonsByDate[date] && absentSkipLessonsByDate[date][teacherId]) || []);
      const absentLessons = dayLessons.filter(l => !skipped.has(l.id));
      if (!absentLessons.length) return null;
      const periods = absentLessons.map(l => Number(l.period)).filter(n => !isNaN(n));
      if (!periods.length) return null;
      return {
        min: Math.min(...periods),
        max: Math.max(...periods),
        allDay: absentLessons.length === dayLessons.length
      };
    }

    function isDutyTeacherAvailableForPeriod(date, dayName, teacherId, period, absentIds) {
      if (!absentIds.includes(teacherId)) return true;
      const dutyIds = getDutyForDate(date);
      const p = Number(period);
      if (dutyIds.includes(teacherId)) {
        const offSet = getDutyAbsentPeriodsSet(date, teacherId);
        if (offSet.size > 0) {
          return !offSet.has(p);
        }
        // Nöbetçi gelmeyen olarak işaretlenmiş ama henüz saat seçilmemişse:
        // Kendi dersleri varsa ve hiçbiri skip edilmemişse tam gün yok say, yoksa okulda kabul et
        const dayLessons = lessons.filter(l => l.day === dayName && l.teacherId === teacherId);
        if (!dayLessons.length) return false;
        const skipped = new Set((absentSkipLessonsByDate && absentSkipLessonsByDate[date] && absentSkipLessonsByDate[date][teacherId]) || []);
        const absentLessons = dayLessons.filter(l => !skipped.has(l.id));
        if (absentLessons.length === dayLessons.length) return false;
        return true;
      }
      const range = getAbsentBlockedPeriodRange(date, dayName, teacherId);
      if (!range) return true;
      if (range.allDay) return false;
      return p < range.min || p > range.max;
    }

    function getEligibleDutyForSlot(date, dayName, period, absentIds, excludeDutyIds = []) {
      const dutyIds = getDutyForDate(date);
      const busy = {};
      lessons.filter(l => l.day === dayName).forEach(l => {
        if (!busy[l.teacherId]) busy[l.teacherId] = new Set();
        busy[l.teacherId].add(l.period);
      });
      dutyIds.forEach(did => {
        if (!absentIds.includes(did)) return;
        const offSet = getDutyAbsentPeriodsSet(date, did);
        if (offSet.size > 0) {
          if (!busy[did]) busy[did] = new Set();
          offSet.forEach(p => busy[did].add(p));
          return;
        }
        const range = getAbsentBlockedPeriodRange(date, dayName, did);
        if (!range) return;
        if (!busy[did]) busy[did] = new Set();
        if (range.allDay) {
          for (let p = 1; p <= 12; p++) busy[did].add(p);
          return;
        }
        for (let p = range.min; p <= range.max; p++) {
          busy[did].add(p);
        }
      });
      const targetPeriod = Number(period);
      const taken = new Set(
        assignments
          .filter(a => a.date === date && Number(a.period) === targetPeriod && a.dutyId)
          .map(a => a.dutyId)
      );
      excludeDutyIds.forEach(id => taken.add(id));

      return dutyIds.filter(did => {
        if (!isDutyTeacherAvailableForPeriod(date, dayName, did, targetPeriod, absentIds)) return false;
        if (busy[did] && busy[did].has(targetPeriod)) return false;
        if (taken.has(did)) return false;
        return true;
      });
    }

    function renderAssignResults() {
      const date = document.getElementById('assign-date').value;
      const dayName = document.getElementById('assign-day-label').value;
      const list = assignments.filter(a => a.date === date).sort((a,b) => a.period - b.period || trCompare(a.className, b.className));
      const tbody = document.getElementById('assign-results');
      const empty = document.getElementById('assign-empty');
      if (!list.length) {
        tbody.innerHTML = '';
        empty.classList.remove('hidden');
        return;
      }
      empty.classList.add('hidden');
      const absentIds = absentByDate[date] || [];

      // O gün her nöbetçinin kaç görev aldığı (manuel listede parantez için)
      const dayLoad = {};
      assignments.forEach(x => {
        if (x.date === date && x.dutyId) {
          dayLoad[x.dutyId] = (dayLoad[x.dutyId] || 0) + 1;
        }
      });

      // Ders programına göre o gün/saat meşgul olan öğretmenler
      const busyByPeriod = {};
      lessons.filter(l => l.day === dayName).forEach(l => {
        if (!busyByPeriod[l.teacherId]) busyByPeriod[l.teacherId] = new Set();
        busyByPeriod[l.teacherId].add(Number(l.period));
      });

      tbody.innerHTML = list.map(a => {
        const absent = teachers.find(t => t.id === a.absentId);

        // Aynı saatte başka satıra atanmış nöbetçiler (bu satırın kendi atananı hariç)
        const takenElsewhere = new Set(
          assignments
            .filter(x => x.date === date && Number(x.period) === Number(a.period) && x.dutyId && x.id !== a.id)
            .map(x => x.dutyId)
        );

        // Liste: nöbetçiler — gelmeyen değil + ders programında bu saati boş
        // Aynı saatte başka sınıfa atanmış olsa bile gösterilir (kırmızı ✕ ile)
        const dutyIds = getDutyForDate(date);
        const optionTeachers = dutyIds
          .filter(id => {
            if (!isDutyTeacherAvailableForPeriod(date, dayName, id, a.period, absentIds)) return false;
            if (busyByPeriod[id] && busyByPeriod[id].has(Number(a.period))) return false;
            return true;
          })
          .map(id => teachers.find(x => x.id === id))
          .filter(Boolean);

        // Mevcut atanan listede yoksa (ör. sonradan gelmeyen / dersi var) yine de ekle
        if (a.dutyId && !optionTeachers.some(t => t.id === a.dutyId)) {
          const cur = teachers.find(x => x.id === a.dutyId);
          if (cur) optionTeachers.push(cur);
        }

        optionTeachers.sort((x, y) => {
          const cx = takenElsewhere.has(x.id) ? 1 : 0;
          const cy = takenElsewhere.has(y.id) ? 1 : 0;
          if (cx !== cy) return cx - cy; // çakışmasızlar üstte
          const dl = (dayLoad[x.id] || 0) - (dayLoad[y.id] || 0);
          if (dl !== 0) return dl;
          return trCompare(x.name, y.name);
        });

        const optionHtml = [
          `<option value="">— Boş —</option>`,
          ...optionTeachers.map(t => {
            const id = t.id;
            const load = dayLoad[id] || 0;
            const conflict = takenElsewhere.has(id);
            // Native <option> rengi tarayıcıda sınırlı; ✕ + metin ile belirginleştir
            const label = conflict
              ? ('✕ ' + t.name + ' (' + load + ')')
              : (t.name + ' (' + load + ')');
            return `<option value="${id}" ${a.dutyId === id ? 'selected' : ''} ${conflict ? 'style="color:#dc2626"' : ''}>${esc(label)}</option>`;
          })
        ].join('');

        return `
          <tr class="border-t border-stone-100 ${!a.dutyId ? 'bg-amber-50' : ''}">
            <td class="px-5 py-3">${a.period}. Ders</td>
            <td class="px-5 py-3">${absent ? esc(absent.name) : '?'}</td>
            <td class="px-5 py-3 text-stone-500">${esc(a.className)}${a.subject ? ' <span class="text-xs text-stone-400">(' + esc(a.subject) + ')</span>' : ''}</td>
            <td class="px-5 py-3">
              <select onchange="changeAssignment('${a.id}', this.value)" class="border border-stone-200 rounded-lg px-2 py-1.5 text-sm w-full max-w-xs ${a.dutyId ? 'text-brand font-medium' : 'text-amber-700'}">
                ${optionHtml}
              </select>
            </td>
            <td class="px-5 py-3">
              <button onclick="removeAssignment('${a.id}')" class="text-red-500 text-xs">Kaldır</button>
            </td>
          </tr>
        `;
      }).join('');
      buildPrintDocument();
    }

    function formatTrDate(iso) {
      if (!iso) return '';
      const [y,m,d] = iso.split('-');
      return `${d}.${m}.${y}`;
    }

    const DEFAULT_SCHOOL = {
      header1: 'T.C.',
      kaymakamlik: 'AKÇAABAT KAYMAKAMLIĞI',
      mudurluk: 'Yaylacık Ortaokulu Müdürlüğü',
      muhatap: 'YAYLACIK ORTAOKULU ÖĞRETMENLERİNE',
      sayi: '30091251-100/',
      imza: 'Oktay DEMİR',
      unvan: 'Müdür Yrd.'
    };

    function getSchoolConfig() {
      const stored = load('schoolConfig', null);
      if (!stored) {
        const old = load('printConfig', null);
        if (old) {
          const migrated = { ...DEFAULT_SCHOOL };
          if (old.header) {
            const lines = String(old.header).replace(/\\n/g, '\n').split('\n').map(s => s.trim()).filter(Boolean);
            if (lines[0]) migrated.header1 = lines[0];
            if (lines[1]) migrated.kaymakamlik = lines[1];
            if (lines[2]) migrated.mudurluk = lines[2];
          }
          if (old.sayi) migrated.sayi = old.sayi;
          if (old.imza) migrated.imza = old.imza;
          if (old.unvan) migrated.unvan = old.unvan;
          save('schoolConfig', migrated);
          return migrated;
        }
        return { ...DEFAULT_SCHOOL };
      }
      return { ...DEFAULT_SCHOOL, ...stored };
    }

    function loadSchoolConfigToForm() {
      const cfg = getSchoolConfig();
      const set = (id, val) => { const el = document.getElementById(id); if (el) el.value = val || ''; };
      set('school-header1', cfg.header1);
      set('school-kaymakamlik', cfg.kaymakamlik);
      set('school-mudurluk', cfg.mudurluk);
      set('school-muhatap', cfg.muhatap);
      set('school-sayi', cfg.sayi);
      set('school-imza', cfg.imza);
      set('school-unvan', cfg.unvan);
      set('school-mudur', cfg.mudur);
    }

    function saveSchoolConfig() {
      const cfg = {
        header1: (document.getElementById('school-header1')?.value || '').trim() || DEFAULT_SCHOOL.header1,
        kaymakamlik: (document.getElementById('school-kaymakamlik')?.value || '').trim() || DEFAULT_SCHOOL.kaymakamlik,
        mudurluk: (document.getElementById('school-mudurluk')?.value || '').trim() || DEFAULT_SCHOOL.mudurluk,
        muhatap: (document.getElementById('school-muhatap')?.value || '').trim() || DEFAULT_SCHOOL.muhatap,
        sayi: (document.getElementById('school-sayi')?.value || '').trim() || DEFAULT_SCHOOL.sayi,
        imza: (document.getElementById('school-imza')?.value || '').trim() || DEFAULT_SCHOOL.imza,
        unvan: (document.getElementById('school-unvan')?.value || '').trim() || DEFAULT_SCHOOL.unvan,
        mudur: (document.getElementById('school-mudur')?.value || '').trim()
      };
      save('schoolConfig', cfg);
      alert('Okul bilgileri kaydedildi. Yazdırma ve PDF şablonunda kullanılacak.');
    }

    function resetSchoolConfig() {
      if (!confirm('Tüm okul bilgileri varsayılana dönecek. Emin misiniz?')) return;
      save('schoolConfig', { ...DEFAULT_SCHOOL });
      loadSchoolConfigToForm();
      alert('Varsayılan okul bilgileri yüklendi.');
    }

    function buildPrintDocument() {
      const date = document.getElementById('assign-date').value;
      const list = assignments.filter(a => a.date === date).sort((a,b) => a.period - b.period || trCompare(a.className, b.className));
      const tarih = formatTrDate(date) || formatTrDate(localDateStr());
      const cfg = getSchoolConfig();
      const header = [cfg.header1, cfg.kaymakamlik, cfg.mudurluk].filter(Boolean).join('\n');
      const el = (id) => document.getElementById(id);
      if (el('print-header')) el('print-header').textContent = header;
      if (el('print-sayi')) el('print-sayi').textContent = cfg.sayi || '';
      if (el('print-tarih')) el('print-tarih').textContent = tarih;
      if (el('print-muhatap')) el('print-muhatap').textContent = cfg.muhatap || '';
      if (el('print-imza-ad')) el('print-imza-ad').textContent = cfg.imza || '';
      if (el('print-imza-unvan')) el('print-imza-unvan').textContent = cfg.unvan || '';

      if (el('print-body')) {
        el('print-body').innerHTML =
          `<p style="text-align:justify; text-indent:1.2cm; margin-bottom:8px;">Aşağıda belirtilen öğretmenimiz <strong>${tarih}</strong> tarihinde sevkli/izinli/raporlu/görevli olması sebebiyle aşağıdaki çizelgede belirtilen sınıflara rehber öğretmen olarak görevlendirildiniz.</p>` +
          `<p style="text-align:justify; text-indent:1.2cm; margin-bottom:10px;">Bilgilerinizi ve gereğini rica ederim.</p>`;
      }

      const tbody = document.getElementById('print-table-body');
      if (!list.length) {
        tbody.innerHTML = `<tr><td colspan="5" style="text-align:center;padding:16px;">Görevlendirme kaydı yok</td></tr>`;
        return;
      }
      tbody.innerHTML = list.map(a => {
        const duty = teachers.find(t => t.id === a.dutyId);
        const absent = teachers.find(t => t.id === a.absentId);
        return `<tr>
          <td class="print-name">${absent ? esc(absent.name) : ''}</td>
          <td class="print-name">${duty ? esc(duty.name) : ''}</td>
          <td style="text-align:center; white-space:nowrap;">${a.period}. Ders</td>
          <td class="print-name">${esc(a.className || '')}</td>
          <td></td>
        </tr>`;
      }).join('');
    }

    function prepareAndPrint() {
      try {
        buildPrintDocument();
        const doc = document.getElementById('print-document');
        if (doc) {
          doc.style.display = 'block';
        }
        setTimeout(() => {
          window.print();
          if (doc) doc.style.display = '';
        }, 100);
      } catch (err) {
        console.error(err);
        alert('Yazdırma hazırlanırken hata: ' + err.message);
      }
    }

    async function downloadAssignPdf() {
      try {
        buildPrintDocument();
        try { await ensureJsPDF(); } catch (libErr) {
          alert(libErr.message || 'PDF kütüphanesi yüklenemedi.');
          return;
        }
        const date = document.getElementById('assign-date')?.value || localDateStr();
        const list = assignments
          .filter(a => a.date === date)
          .sort((a, b) => a.period - b.period || trCompare(a.className, b.className));
        if (!list.length) {
          if (!confirm('Bu tarihte görevlendirme kaydı yok. Yine de boş şablonu PDF olarak indirmek istiyor musunuz?')) return;
        }

        const cfg = getSchoolConfig();
        const tarih = formatTrDate(date) || formatTrDate(localDateStr());
        const filename = 'gorevlendirme_' + date + '.pdf';

        const btn = document.getElementById('btn-download-pdf');
        const prevLabel = btn ? btn.innerHTML : '';
        if (btn) {
          btn.disabled = true;
          btn.innerHTML = 'PDF hazırlanıyor…';
        }
        const restoreBtn = () => {
          if (btn) {
            btn.disabled = false;
            btn.innerHTML = prevLabel;
          }
        };

        function getJsPDF() {
          if (window.jspdf && typeof window.jspdf.jsPDF === 'function') return window.jspdf.jsPDF;
          if (typeof window.jsPDF === 'function') return window.jsPDF;
          if (window.jspdf && window.jspdf.default && typeof window.jspdf.default.jsPDF === 'function') {
            return window.jspdf.default.jsPDF;
          }
          return null;
        }

        function arrayBufferToBase64(buffer) {
          const bytes = new Uint8Array(buffer);
          const chunk = 0x8000;
          let binary = '';
          for (let i = 0; i < bytes.length; i += chunk) {
            binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
          }
          return btoa(binary);
        }

        async function loadPdfFonts(pdf) {
          if (window.__pdfFontReady) {
            pdf.addFileToVFS('Arial.ttf', window.__pdfFontRegular);
            pdf.addFileToVFS('Arial-Bold.ttf', window.__pdfFontBold);
            pdf.addFont('Arial.ttf', 'Arial', 'normal');
            pdf.addFont('Arial-Bold.ttf', 'Arial', 'bold');
            return;
          }
          const regularUrl = 'https://cdn.jsdelivr.net/gh/liberationfonts/liberation-fonts@2.1.5/liberation-sans/LiberationSans-Regular.ttf';
          const boldUrl = 'https://cdn.jsdelivr.net/gh/liberationfonts/liberation-fonts@2.1.5/liberation-sans/LiberationSans-Bold.ttf';
          const fallbackReg = 'https://cdn.jsdelivr.net/npm/dejavu-fonts-ttf@2.37.3/ttf/DejaVuSans.ttf';
          const fallbackBold = 'https://cdn.jsdelivr.net/npm/dejavu-fonts-ttf@2.37.3/ttf/DejaVuSans-Bold.ttf';

          async function fetchFont(url) {
            const res = await fetchWithTimeout(url, { mode: 'cors' }, 20000);
            if (!res.ok) throw new Error('Font indirilemedi: ' + url);
            return arrayBufferToBase64(await res.arrayBuffer());
          }

          let regularB64, boldB64;
          try {
            [regularB64, boldB64] = await Promise.all([fetchFont(regularUrl), fetchFont(boldUrl)]);
          } catch (e) {
            console.warn('Liberation font yüklenemedi, DejaVu deneniyor', e);
            [regularB64, boldB64] = await Promise.all([fetchFont(fallbackReg), fetchFont(fallbackBold)]);
          }

          window.__pdfFontRegular = regularB64;
          window.__pdfFontBold = boldB64;
          window.__pdfFontReady = true;

          pdf.addFileToVFS('Arial.ttf', regularB64);
          pdf.addFileToVFS('Arial-Bold.ttf', boldB64);
          pdf.addFont('Arial.ttf', 'Arial', 'normal');
          pdf.addFont('Arial-Bold.ttf', 'Arial', 'bold');
        }

        function fitText(pdf, text, maxW) {
          let t = String(text == null ? '' : text);
          if (!t) return '';
          if (pdf.getTextWidth(t) <= maxW) return t;
          while (t.length > 1 && pdf.getTextWidth(t + '…') > maxW) {
            t = t.slice(0, -1);
          }
          return t + '…';
        }

        async function buildWithJsPDF(JsPDF) {
          const pdf = new JsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
          await loadPdfFonts(pdf);

          const pageW = pdf.internal.pageSize.getWidth();
          const pageH = pdf.internal.pageSize.getHeight();
          const margin = 12;
          const contentW = pageW - margin * 2;
          let y = margin;

          const n = list.length;
          const bodySize = n > 18 ? 8.5 : n > 12 ? 9 : n > 8 ? 9.5 : 10;
          const tableSize = n > 18 ? 7.5 : n > 12 ? 8 : n > 8 ? 8.5 : 9;
          const headerSize = bodySize + 0.5;
          const lineH = bodySize * 0.45;

          pdf.setFont('Arial', 'bold');
          pdf.setFontSize(headerSize);
          const headerLines = [cfg.header1, cfg.kaymakamlik, cfg.mudurluk].filter(Boolean);
          headerLines.forEach(line => {
            pdf.text(String(line), pageW / 2, y, { align: 'center' });
            y += lineH + 0.6;
          });
          y += 2.5;

          pdf.setFontSize(bodySize);
          const leftX = margin;
          const rightX = pageW - margin;
          pdf.setFont('Arial', 'bold');
          pdf.text('Sayı', leftX, y);
          pdf.setFont('Arial', 'normal');
          pdf.text(':  ' + (cfg.sayi || ''), leftX + 16, y);
          pdf.text('Tarih: ' + tarih, rightX, y, { align: 'right' });
          y += lineH + 1;
          pdf.setFont('Arial', 'bold');
          pdf.text('Konu', leftX, y);
          pdf.setFont('Arial', 'normal');
          pdf.text(':  Görevlendirme', leftX + 16, y);
          y += lineH + 3.5;

          pdf.setFont('Arial', 'bold');
          pdf.setFontSize(bodySize + 0.5);
          pdf.text(String(cfg.muhatap || ''), pageW / 2, y, { align: 'center' });
          y += lineH + 3.5;

          pdf.setFont('Arial', 'normal');
          pdf.setFontSize(bodySize);
          const p1 = 'Aşağıda belirtilen öğretmenimiz ' + tarih + ' tarihinde sevkli/izinli/raporlu/görevli olması sebebiyle aşağıdaki çizelgede belirtilen sınıflara rehber öğretmen olarak görevlendirildiniz.';
          const p2 = 'Bilgilerinizi ve gereğini rica ederim.';
          const firstLineIndent = 12;

          function drawIndentedParagraph(text, startY) {
            const firstMax = contentW - firstLineIndent;
            let lo = 0, hi = text.length, best = 0;
            while (lo <= hi) {
              const mid = (lo + hi) >> 1;
              if (pdf.getTextWidth(text.slice(0, mid)) <= firstMax) { best = mid; lo = mid + 1; }
              else hi = mid - 1;
            }
            let breakAt = best;
            if (best < text.length) {
              const sp = text.lastIndexOf(' ', best);
              if (sp > best * 0.4) breakAt = sp;
            }
            const first = text.slice(0, breakAt).trimEnd();
            const rest = text.slice(breakAt).trimStart();
            pdf.text(first, margin + firstLineIndent, startY);
            let yy = startY + lineH + 0.5;
            if (rest) {
              pdf.splitTextToSize(rest, contentW).forEach(line => {
                pdf.text(line, margin, yy);
                yy += lineH + 0.5;
              });
            }
            return yy;
          }

          y = drawIndentedParagraph(p1, y);
          y += 1.5;
          y = drawIndentedParagraph(p2, y);
          y += 5;

          pdf.setFont('Arial', 'bold');
          pdf.setFontSize(bodySize);
          const sigX = pageW - margin - 5;
          pdf.text(String(cfg.imza || ''), sigX, y, { align: 'right' });
          y += lineH + 0.6;
          pdf.setFont('Arial', 'normal');
          pdf.text(String(cfg.unvan || ''), sigX, y, { align: 'right' });
          y += lineH + 4;

          const colW = [
            contentW * 0.27,
            contentW * 0.27,
            contentW * 0.13,
            contentW * 0.21,
            contentW * 0.12
          ];
          const headers = ['GELMEYEN ÖĞRETMEN', 'GÖREVLENDİRİLEN ÖĞRETMEN', 'DERS SAATİ', 'SINIF', 'İMZA'];
          const rowsNeeded = Math.max(list.length, 1);
          const avail = pageH - margin - y - 1;
          const minRowH = 5.2;
          const idealRowH = Math.max(minRowH, tableSize * 0.65 + 2);
          const useRowH = Math.min(idealRowH, Math.max(minRowH, avail / (rowsNeeded + 1)));
          const useTableSize = useRowH < 6 ? Math.min(tableSize, 7.5) : tableSize;

          function drawRow(cells, isHeader, yy) {
            let x = margin;
            pdf.setDrawColor(0);
            pdf.setLineWidth(0.25);
            pdf.setFont('Arial', isHeader ? 'bold' : 'normal');
            pdf.setFontSize(isHeader ? Math.max(useTableSize - 0.5, 7) : useTableSize);
            for (let i = 0; i < 5; i++) {
              pdf.rect(x, yy, colW[i], useRowH);
              const pad = 1.2;
              const maxW = colW[i] - pad * 2;
              const label = fitText(pdf, cells[i], maxW);
              const cx = x + colW[i] / 2;
              const cy = yy + useRowH / 2;
              pdf.text(label, cx, cy, { align: 'center', baseline: 'middle' });
              x += colW[i];
            }
          }

          drawRow(headers, true, y);
          y += useRowH;

          if (!list.length) {
            drawRow(['Görevlendirme kaydı yok', '', '', '', ''], false, y);
          } else {
            list.forEach(a => {
              if (y + useRowH > pageH - margin + 0.5) return;
              const absent = teachers.find(t => t.id === a.absentId);
              const duty = teachers.find(t => t.id === a.dutyId);
              drawRow([
                absent ? absent.name : '',
                duty ? duty.name : '',
                (a.period != null ? a.period + '. Ders' : ''),
                a.className || '',
                ''
              ], false, y);
              y += useRowH;
            });
          }

          pdf.save(filename);
        }

        async function runPdf(JsPDF) {
          if (!JsPDF) {
            restoreBtn();
            alert('PDF kütüphanesi yüklenemedi. İnternet bağlantınızı kontrol edip sayfayı yenileyin.');
            return;
          }
          try {
            await buildWithJsPDF(JsPDF);
          } catch (e) {
            console.error(e);
            alert('PDF oluşturulurken hata: ' + (e && e.message ? e.message : e));
          } finally {
            restoreBtn();
          }
        }

        let JsPDF = getJsPDF();
        if (JsPDF) {
          runPdf(JsPDF);
          return;
        }

        let tries = 0;
        const timer = setInterval(() => {
          tries++;
          JsPDF = getJsPDF();
          if (JsPDF || tries >= 20) {
            clearInterval(timer);
            runPdf(JsPDF);
          }
        }, 100);
      } catch (err) {
        console.error(err);
        const btn = document.getElementById('btn-download-pdf');
        if (btn) btn.disabled = false;
        alert('PDF indirme hatası: ' + err.message);
      }
    }

    function changeAssignment(id, newDutyId) {
      const a = assignments.find(x => x.id === id);
      if (!a) return;
      const prev = a.dutyId || null;
      const next = newDutyId || null;
      a.dutyId = next;
      if (prev) adjustDutyCount(prev, -1);
      if (next) adjustDutyCount(next, 1);
      save('assignments', assignments);
      renderAssignResults();
      renderDashboard();
    }

    function runAutoAssign() {
      const date = document.getElementById('assign-date').value;
      const dayName = document.getElementById('assign-day-label').value;
      if (!dayName || dayName === 'Hafta sonu') return alert('Lütfen bir hafta içi günü seçin.');

      const absentIds = absentByDate[date] || [];

      // 1) Artık gelmeyen olmayan (gelmiş) öğretmenlerin bugünkü görevlendirme satırlarını sil
      let removedReturned = 0;
      assignments = assignments.filter(a => {
        if (a.date !== date) return true;
        if (absentIds.includes(a.absentId)) return true;
        // Gelmeyen listesinde yok → gelmiş sayılır, satır kalkar
        if (a.dutyId) adjustDutyCount(a.dutyId, -1);
        removedReturned++;
        return false;
      });

      if (!absentIds.length) {
        if (removedReturned > 0) {
          save('assignments', assignments);
          renderAssignResults();
          renderDashboard();
          alert('Gelen öğretmenlerin görevlendirmeleri silindi: ' + removedReturned + ' satır.\nYeni gelmeyen seçilmediği için ek atama yapılmadı.');
          return;
        }
        return alert('Önce gelmeyen öğretmenleri seçin.');
      }

      const maxDayP = getMaxDayPeriods(dayName);
      const dutyIds = getDutyForDate(date).filter(id => {
        if (!absentIds.includes(id)) return true;
        const offSet = getDutyAbsentPeriodsSet(date, id);
        if (offSet.size > 0) {
          // En az bir saatte okulda ise nöbetçi havuzunda kalsın
          for (let p = 1; p <= maxDayP; p++) {
            if (!offSet.has(p)) return true;
          }
          return false;
        }
        const dayLessons = lessons.filter(l => l.day === dayName && l.teacherId === id);
        if (!dayLessons.length) return false;
        const skipped = new Set((absentSkipLessonsByDate && absentSkipLessonsByDate[date] && absentSkipLessonsByDate[date][id]) || []);
        const absentLessons = dayLessons.filter(l => !skipped.has(l.id));
        return absentLessons.length < dayLessons.length;
      });
      if (!dutyIds.length) {
        if (removedReturned > 0) {
          save('assignments', assignments);
          renderAssignResults();
          renderDashboard();
        }
        return alert('Bu gün için (gelmeyenler hariç) nöbetçi öğretmen yok.');
      }

      const busy = {};
      lessons.filter(l => l.day === dayName).forEach(l => {
        if (!busy[l.teacherId]) busy[l.teacherId] = new Set();
        busy[l.teacherId].add(l.period);
      });

      const fullHist = getHistoricalDutyCounts();
      const histCount = {};
      dutyIds.forEach(id => { histCount[id] = fullHist[id] || 0; });

      const dayLoad = {};
      dutyIds.forEach(id => { dayLoad[id] = 0; });
      const assignedThisPeriod = {};

      function trackAssign(period, dutyId) {
        if (!dutyId) return;
        dayLoad[dutyId] = (dayLoad[dutyId] || 0) + 1;
        if (!assignedThisPeriod[period]) assignedThisPeriod[period] = new Set();
        assignedThisPeriod[period].add(dutyId);
      }
      function untrackAssign(period, dutyId) {
        if (!dutyId) return;
        if (dayLoad[dutyId]) dayLoad[dutyId] = Math.max(0, dayLoad[dutyId] - 1);
        if (assignedThisPeriod[period]) assignedThisPeriod[period].delete(dutyId);
      }

      function eligibleCandidates(period) {
        return dutyIds.filter(did => {
          if (!isDutyTeacherAvailableForPeriod(date, dayName, did, period, absentIds)) return false;
          if (busy[did] && busy[did].has(period)) return false;
          if (assignedThisPeriod[period] && assignedThisPeriod[period].has(did)) return false;
          return true;
        });
      }

      function branchMatchesSubject(teacherBranch, subjectText, classNameText) {
        const b = trFold(teacherBranch || '');
        if (!b) return false;
        const s = trFold(subjectText || classNameText || '');
        if (!s) return false;
        return b === s;
      }

      function pickBalanced(period, subjectText, classNameText) {
        const candidates = eligibleCandidates(period);
        if (!candidates.length) return null;
        // 1. Öncelik: Günlük eşitlik (o gün en az görev almış olanlar, öncelik 0 olanlar)
        const minLoad = Math.min(...candidates.map(id => dayLoad[id] || 0));
        const zeroPool = candidates.filter(id => (dayLoad[id] || 0) === 0);
        let pool = zeroPool.length ? zeroPool : candidates.filter(id => (dayLoad[id] || 0) === minLoad);
        // 2. Öncelik: Günlük eşitlik havuzunda kendi branşına denk gelen boş ders varsa önce onu seç
        const branchMatched = pool.filter(id => {
          const t = teachers.find(x => x.id === id);
          return branchMatchesSubject(t?.branch, subjectText, classNameText);
        });
        if (branchMatched.length) pool = branchMatched;
        // 3. Öncelik: Geçmişe göre adalet (toplam geçmiş görev sayısı en az olan)
        pool.sort((a, b) => {
          const h = (histCount[a] || 0) - (histCount[b] || 0);
          if (h !== 0) return h;
          const ta = teachers.find(t => t.id === a);
          const tb = teachers.find(t => t.id === b);
          return trCompare(ta?.name || '', tb?.name || '');
        });
        const chosen = pool[0];
        trackAssign(period, chosen);
        histCount[chosen] = (histCount[chosen] || 0) + 1;
        return chosen;
      }

      function lessonKey(period, absentId, className) {
        return period + '|' + absentId + '|' + trFold(className || '');
      }

      const selectedAbsentLessons = lessons
        .filter(l => {
          if (l.day !== dayName || !absentIds.includes(l.teacherId)) return false;
          const allowedIds = new Set(getSelectedAbsentLessonIds(date, dayName, l.teacherId));
          return allowedIds.has(l.id);
        });

      const allowedKeys = new Set(
        selectedAbsentLessons.map(l => lessonKey(l.period, l.teacherId, l.className))
      );

      assignments = assignments.filter(a => {
        if (a.date !== date) return true;
        const k = lessonKey(a.period, a.absentId, a.className);
        if (absentIds.includes(a.absentId) && !allowedKeys.has(k)) {
          if (a.dutyId) adjustDutyCount(a.dutyId, -1);
          removedReturned++;
          return false;
        }
        return true;
      });

      const absentLessons = selectedAbsentLessons
        .sort((a, b) => a.period - b.period || trCompare(a.className, b.className));

      // Mevcut satırlar (hâlâ gelmeyen olanlar)
      const existingByKey = {};
      assignments.filter(a => a.date === date).forEach(a => {
        existingByKey[lessonKey(a.period, a.absentId, a.className)] = a;
      });

      // Geçerli önceki atamaları KORU — yüklerini say
      // Geçersiz (boş veya görevli de gelmeyen) satırları yeniden doldur
      let kept = 0;
      const slotsToFill = [];

      for (const lesson of absentLessons) {
        const key = lessonKey(lesson.period, lesson.teacherId, lesson.className);
        const existing = existingByKey[key];
        if (existing && existing.dutyId && dutyIds.includes(existing.dutyId) && isDutyTeacherAvailableForPeriod(date, dayName, existing.dutyId, lesson.period, absentIds)) {
          trackAssign(lesson.period, existing.dutyId);
          kept++;
          continue;
        }
        // Boş veya geçersiz görevli → doldurulacak (öncekini bozmadan sadece bu satır)
        if (existing && existing.dutyId) {
          // Görevli artık uygun değilse sayaçtan düş, satırı boşalt
          untrackAssign(lesson.period, existing.dutyId);
          adjustDutyCount(existing.dutyId, -1);
          existing.dutyId = null;
        }
        slotsToFill.push({
          period: lesson.period,
          absentId: lesson.teacherId,
          className: lesson.className,
          subject: lesson.subject || '',
          existing: existing || null
        });
      }

      // Aynı günde, bu turda dokunulmayan diğer korunmuş satırların yükü zaten track edildi
      // (yalnızca absentLessons döngüsündeki kept olanlar)

      if (!absentLessons.length && removedReturned === 0) {
        return alert('Seçilen gelmeyen öğretmenlerin bu günde dersi yok.');
      }
      if (!absentLessons.length) {
        save('assignments', assignments);
        renderAssignResults();
        renderDashboard();
        alert('Gelen öğretmen satırları silindi: ' + removedReturned + '.\nSeçili gelmeyenlerin bugün dersi yok.');
        return;
      }

      if (!slotsToFill.length) {
        save('assignments', assignments);
        renderAssignResults();
        renderDashboard();
        alert(
          'Yeni doldurulacak satır yok. Önceki atamalar korundu (' + kept + ').\n' +
          (removedReturned ? ('Gelen öğretmenlerden silinen: ' + removedReturned + ' satır.\n') : '') +
          'Tümünü yeniden dağıtmak için önce “Bugünkü Atamaları Temizle”yi kullanın.'
        );
        return;
      }

      // --- Çok kombinasyonlu arama + yerel takas iyileştirme (beam / multi-start + swap) ---
      const baseDayLoad = { ...dayLoad };
      const baseHistCount = { ...histCount };
      const baseAssigned = {};
      Object.keys(assignedThisPeriod).forEach(p => {
        baseAssigned[p] = new Set(assignedThisPeriod[p]);
      });

      const slotMeta = slotsToFill.map((s, idx) => {
        const isBranch = dutyIds.map(did => {
          const t = teachers.find(x => x.id === did);
          return branchMatchesSubject(t?.branch, s.subject, s.className);
        });
        const branchMap = {};
        dutyIds.forEach((did, i) => { branchMap[did] = isBranch[i]; });
        return {
          idx,
          period: s.period,
          absentId: s.absentId,
          className: s.className,
          subject: s.subject || '',
          existing: s.existing || null,
          branchMap
        };
      });

      function evaluatePlan(planIds) {
        const dLoad = { ...baseDayLoad };
        const hLoad = { ...baseHistCount };
        const pUsed = {};
        let unassigned = 0;
        let branchMatches = 0;
        let branchOnZeroOrMin = 0;

        for (let i = 0; i < slotMeta.length; i++) {
          const slot = slotMeta[i];
          const did = planIds[i];
          if (!did) {
            unassigned++;
            continue;
          }
          if (!pUsed[slot.period]) pUsed[slot.period] = new Set();
          if (baseAssigned[slot.period] && baseAssigned[slot.period].has(did)) return null;
          if (pUsed[slot.period].has(did)) return null;
          if (busy[did] && busy[did].has(slot.period)) return null;
          pUsed[slot.period].add(did);

          const curLoad = dLoad[did] || 0;
          if (slot.branchMap[did]) {
            branchMatches++;
            const periodCands = dutyIds.filter(cand =>
              !(busy[cand] && busy[cand].has(slot.period)) &&
              !(baseAssigned[slot.period] && baseAssigned[slot.period].has(cand)) &&
              !pUsed[slot.period].has(cand)
            );
            if (periodCands.length) {
              const minP = Math.min(...periodCands.map(c => dLoad[c] || 0));
              if (curLoad <= minP) branchOnZeroOrMin++;
            }
          }
          dLoad[did] = curLoad + 1;
          hLoad[did] = (hLoad[did] || 0) + 1;
        }

        const loads = dutyIds.map(id => dLoad[id] || 0);
        const maxLoad = loads.length ? Math.max(...loads) : 0;
        const minLoad = loads.length ? Math.min(...loads) : 0;
        const spread = maxLoad - minLoad;
        const sumSqLoad = loads.reduce((acc, v) => acc + v * v, 0);

        const hVals = dutyIds.map(id => hLoad[id] || 0);
        const sumSqHist = hVals.reduce((acc, v) => acc + v * v, 0);
        const maxHist = hVals.length ? Math.max(...hVals) : 0;

        // Lexicographic / weighted tuple (lower is better):
        // 1. unassigned (büyük ceza)
        // 2. spread & maxLoad & sumSqLoad (günlük eşitlik)
        // 3. -branchOnZeroOrMin & -branchMatches (eşit yükte branş eşleşmesi)
        // 4. sumSqHist & maxHist (geçmiş adalet)
        return {
          unassigned,
          spread,
          maxLoad,
          sumSqLoad,
          negBranchTier: -branchOnZeroOrMin,
          negBranchAll: -branchMatches,
          sumSqHist,
          maxHist,
          dLoad,
          hLoad
        };
      }

      function compareScore(a, b) {
        if (!a && !b) return 0;
        if (!a) return 1;
        if (!b) return -1;
        if (a.unassigned !== b.unassigned) return a.unassigned - b.unassigned;
        if (a.spread !== b.spread) return a.spread - b.spread;
        if (a.maxLoad !== b.maxLoad) return a.maxLoad - b.maxLoad;
        if (a.sumSqLoad !== b.sumSqLoad) return a.sumSqLoad - b.sumSqLoad;
        if (a.negBranchTier !== b.negBranchTier) return a.negBranchTier - b.negBranchTier;
        if (a.negBranchAll !== b.negBranchAll) return a.negBranchAll - b.negBranchAll;
        if (a.sumSqHist !== b.sumSqHist) return a.sumSqHist - b.sumSqHist;
        if (a.maxHist !== b.maxHist) return a.maxHist - b.maxHist;
        return 0;
      }

      // Basit deterministik PRNG (tekrarlanabilir ama çok kombinasyonlu arama)
      let seed = 20261219;
      for (let i = 0; i < date.length; i++) seed = (seed * 131 + date.charCodeAt(i)) >>> 0;
      function rand() {
        seed = (1664525 * seed + 1013904223) >>> 0;
        return seed / 4294967296;
      }

      function generateCandidatePlan(mode) {
        const plan = new Array(slotMeta.length).fill(null);
        const dLoad = { ...baseDayLoad };
        const hLoad = { ...baseHistCount };
        const pUsed = {};
        Object.keys(baseAssigned).forEach(p => { pUsed[p] = new Set(baseAssigned[p]); });

        const order = slotMeta.map((_, i) => i);
        if (mode === 'mrv') {
          order.sort((ia, ib) => {
            const sa = slotMeta[ia], sb = slotMeta[ib];
            const ca = dutyIds.filter(did => !(busy[did] && busy[did].has(sa.period)) && !(pUsed[sa.period] && pUsed[sa.period].has(did))).length;
            const cb = dutyIds.filter(did => !(busy[did] && busy[did].has(sb.period)) && !(pUsed[sb.period] && pUsed[sb.period].has(did))).length;
            if (ca !== cb) return ca - cb;
            return sa.period - sb.period || trCompare(sa.className, sb.className);
          });
        } else if (mode === 'branch-first') {
          order.sort((ia, ib) => {
            const sa = slotMeta[ia], sb = slotMeta[ib];
            const ba = dutyIds.some(did => !(busy[did] && busy[did].has(sa.period)) && sa.branchMap[did]) ? 0 : 1;
            const bb = dutyIds.some(did => !(busy[did] && busy[did].has(sb.period)) && sb.branchMap[did]) ? 0 : 1;
            if (ba !== bb) return ba - bb;
            return sa.period - sb.period || trCompare(sa.className, sb.className);
          });
        } else {
          // Karıştırılmış sıra
          for (let i = order.length - 1; i > 0; i--) {
            const j = Math.floor(rand() * (i + 1));
            [order[i], order[j]] = [order[j], order[i]];
          }
        }

        for (const i of order) {
          const slot = slotMeta[i];
          if (!pUsed[slot.period]) pUsed[slot.period] = new Set();
          const cands = dutyIds.filter(did =>
            !(busy[did] && busy[did].has(slot.period)) &&
            !pUsed[slot.period].has(did)
          );
          if (!cands.length) continue;

          const minL = Math.min(...cands.map(id => dLoad[id] || 0));
          const zeroPool = cands.filter(id => (dLoad[id] || 0) === 0);
          let pool = zeroPool.length ? zeroPool : cands.filter(id => (dLoad[id] || 0) === minL);

          const matched = pool.filter(id => slot.branchMap[id]);
          if (matched.length) pool = matched;

          pool.sort((a, b) => {
            const h = (hLoad[a] || 0) - (hLoad[b] || 0);
            if (h !== 0) return h;
            if (mode === 'random') return (rand() - 0.5);
            const ta = teachers.find(t => t.id === a);
            const tb = teachers.find(t => t.id === b);
            return trCompare(ta?.name || '', tb?.name || '');
          });

          const pickIdx = (mode === 'random' && pool.length > 1 && rand() < 0.35) ? 1 : 0;
          const chosen = pool[pickIdx];
          plan[i] = chosen;
          dLoad[chosen] = (dLoad[chosen] || 0) + 1;
          hLoad[chosen] = (hLoad[chosen] || 0) + 1;
          pUsed[slot.period].add(chosen);
        }
        return plan;
      }

      // 1) Farklı stratejilerle çok sayıda kombinasyon üret
      const candidatePlans = [];
      ['mrv', 'branch-first'].forEach(m => candidatePlans.push(generateCandidatePlan(m)));
      const trials = Math.min(180, Math.max(40, slotMeta.length * 10));
      for (let t = 0; t < trials; t++) {
        candidatePlans.push(generateCandidatePlan('random'));
      }

      let bestPlan = candidatePlans[0] || new Array(slotMeta.length).fill(null);
      let bestScore = evaluatePlan(bestPlan);
      for (const p of candidatePlans) {
        const sc = evaluatePlan(p);
        if (compareScore(sc, bestScore) < 0) {
          bestScore = sc;
          bestPlan = p;
        }
      }

      // 2) Yerel takas (1-opt swap) iyileştirme: iki slotun nöbetçilerini takaslayarak skoru daha da düşür
      let improved = true;
      let swapSteps = 0;
      while (improved && swapSteps < 300) {
        improved = false;
        swapSteps++;
        for (let i = 0; i < slotMeta.length; i++) {
          for (let j = i + 1; j < slotMeta.length; j++) {
            const a = bestPlan[i];
            const b = bestPlan[j];
            if (a === b) continue;
            const next = bestPlan.slice();
            next[i] = b;
            next[j] = a;
            const sc = evaluatePlan(next);
            if (compareScore(sc, bestScore) < 0) {
              bestPlan = next;
              bestScore = sc;
              improved = true;
            }
          }
        }
      }

      // Seçilen en iyi planı state'e uygula (const olduğu için içerik güncelle)
      Object.keys(dayLoad).forEach(k => delete dayLoad[k]);
      Object.assign(dayLoad, baseDayLoad);
      Object.keys(histCount).forEach(k => delete histCount[k]);
      Object.assign(histCount, baseHistCount);
      Object.keys(assignedThisPeriod).forEach(p => delete assignedThisPeriod[p]);
      Object.keys(baseAssigned).forEach(p => { assignedThisPeriod[p] = new Set(baseAssigned[p]); });

      const pending = slotMeta.map((slot, i) => {
        const chosen = bestPlan[i] || null;
        if (chosen) trackAssign(slot.period, chosen);
        return {
          period: slot.period,
          absentId: slot.absentId,
          className: slot.className,
          subject: slot.subject,
          existing: slot.existing,
          dutyId: chosen
        };
      });

      let filled = 0, updated = 0, empty = 0;
      for (const slot of pending) {
        if (slot.existing) {
          slot.existing.dutyId = slot.dutyId;
          if (slot.dutyId) {
            adjustDutyCount(slot.dutyId, 1);
            updated++;
          } else empty++;
        } else {
          assignments.push({
            id: uid(),
            date,
            day: dayName,
            period: slot.period,
            absentId: slot.absentId,
            dutyId: slot.dutyId,
            className: slot.className,
            subject: slot.subject || ''
          });
          if (slot.dutyId) {
            adjustDutyCount(slot.dutyId, 1);
            filled++;
          } else empty++;
        }
      }

      const loadSummary = dutyIds
        .map(id => {
          const t = teachers.find(x => x.id === id);
          return { name: t ? t.name : id, n: dayLoad[id] || 0 };
        })
        .sort((a, b) => b.n - a.n || trCompare(a.name, b.name));
      const loadText = loadSummary.map(x => x.name + ': ' + x.n).join('\n');

      save('assignments', assignments);
      renderAssignResults();
      renderDashboard();
      alert(
        'Görevlendirme tamamlandı.\n' +
        'Korunan önceki atama: ' + kept + '\n' +
        'Yeni satır: ' + filled + '\n' +
        'Doldurulan boş satır: ' + updated + '\n' +
        'Boş kalan: ' + empty + '\n' +
        (removedReturned ? ('Gelen öğretmenden silinen: ' + removedReturned + '\n') : '') +
        '\nBugünkü nöbetçi yükleri:\n' + loadText + '\n\n' +
        'Önceki atamalar bozulmadı; yalnızca yeni/boş satırlar ve gelen öğretmenlerin satırları işlendi.'
      );
    }

    function removeAssignment(id) {
      const a = assignments.find(x => x.id === id);
      if (a && a.dutyId) adjustDutyCount(a.dutyId, -1);
      assignments = assignments.filter(x => x.id !== id);
      save('assignments', assignments);
      renderAssignResults();
      renderDashboard();
    }
    function clearTodayAssignments() {
      const date = document.getElementById('assign-date').value;
      if (!confirm('Bu güne ait tüm görevlendirmeleri silmek istediğinize emin misiniz?\n(Görev sayılarından da düşer.)')) return;
      assignments.filter(a => a.date === date).forEach(a => {
        if (a.dutyId) adjustDutyCount(a.dutyId, -1);
      });
      assignments = assignments.filter(a => a.date !== date);
      save('assignments', assignments);
      renderAssignResults();
      renderDashboard();
    }

    // ========== HISTORY ==========
    function renderHistory() {
      const listEl = document.getElementById('fairness-list');
      if (!listEl) return;
      if (!teachers.length) {
        listEl.innerHTML = '<p class="text-stone-400 text-sm">Önce öğretmen ekleyin.</p>';
        return;
      }
      listEl.innerHTML = teachers
        .map(t => ({ t, c: getDutyCount(t.id) }))
        .sort((a,b) => b.c - a.c || trCompare(a.t.name, b.t.name))
        .map(({t,c}) => `
          <div class="flex items-center justify-between gap-2 p-3 rounded-xl border border-stone-200">
            <div class="min-w-0 flex-1">
              <div class="text-sm font-medium truncate">${esc(t.name)}</div>
              ${t.branch ? `<div class="text-xs text-stone-400 truncate">${esc(t.branch)}</div>` : ''}
            </div>
            <div class="flex items-center gap-2 shrink-0">
              <input type="number" min="0" step="1" value="${c}"
                onchange="editDutyCount('${t.id}', this.value)"
                class="w-16 border border-stone-200 rounded-lg px-2 py-1.5 text-sm text-center font-semibold text-brand" />
              <button type="button" onclick="editDutyCountPrompt('${t.id}')" class="text-xs text-brand font-medium px-2 py-1.5 rounded-lg hover:bg-green-50">Düzenle</button>
            </div>
          </div>
        `).join('');
    }

    function editDutyCount(teacherId, value) {
      setDutyCount(teacherId, value);
      renderHistory();
      renderDashboard();
      if (currentPage === 'teachers') renderTeachers();
    }

    function editDutyCountPrompt(teacherId) {
      const t = teachers.find(x => x.id === teacherId);
      if (!t) return;
      const cur = getDutyCount(teacherId);
      const raw = prompt(t.name + ' için görev sayısı:', String(cur));
      if (raw == null) return;
      const n = parseInt(String(raw).trim(), 10);
      if (Number.isNaN(n) || n < 0) return alert('Geçerli bir sayı girin (0 veya daha büyük).');
      editDutyCount(teacherId, n);
    }

    function clearAllDutyCounts() {
      if (!confirm('Tüm öğretmenlerin görev sayıları sıfırlanacak. Emin misiniz?')) return;
      dutyCounts = {};
      persistDutyCounts();
      renderHistory();
      renderDashboard();
      if (currentPage === 'teachers') renderTeachers();
    }

    function exportDutyCounts() {
      const rows = trSortByName(teachers, t => t.name).map(t => ({
        name: t.name,
        branch: t.branch || '',
        count: getDutyCount(t.id)
      }));
      const payload = {
        version: 1,
        type: 'dutyCounts',
        exportedAt: new Date().toISOString(),
        counts: rows
      };
      const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const stamp = new Date().toISOString().slice(0, 10);
      a.href = url;
      a.download = 'gorev_sayilari_yedek_' + stamp + '.json';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }

    function importDutyCounts(ev) {
      const file = ev.target.files && ev.target.files[0];
      if (!file) return;
      ev.target.value = '';
      if (!teachers.length) return alert('Önce öğretmen listesini ekleyin. Yedek isim eşleştirmesiyle yüklenir.');
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const parsed = JSON.parse(String(e.target.result || ''));
          let rows = [];
          if (parsed && Array.isArray(parsed.counts)) rows = parsed.counts;
          else if (Array.isArray(parsed)) rows = parsed;
          else if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
            // { "Ayşe Yılmaz": 3 } veya { dutyCounts: { id: n } } yedekleri
            if (parsed.dutyCounts && typeof parsed.dutyCounts === 'object') {
              // id bazlı — isim yoksa atla; snapshot tarzı
              let applied = 0, missing = 0;
              for (const [id, n] of Object.entries(parsed.dutyCounts)) {
                if (teachers.some(t => t.id === id)) {
                  setDutyCount(id, n);
                  applied++;
                } else missing++;
              }
              renderHistory();
              renderDashboard();
              return alert(applied + ' görev sayısı yüklendi.' + (missing ? ' ' + missing + ' eşleşmeyen id atlandı.' : ''));
            }
            rows = Object.entries(parsed).map(([name, count]) => ({ name, count }));
          }
          if (!rows.length) return alert('Geçersiz görev sayısı yedeği.');
          if (!confirm('Görev sayıları isim eşleştirmesiyle yüklenecek. Mevcut sayılar eşleşen öğretmenlerde üzerine yazılır. Devam?')) return;

          let applied = 0, skipped = 0;
          for (const row of rows) {
            const name = row && (row.name || row.ad || row.ogretmen || row.öğretmen);
            if (!name) { skipped++; continue; }
            const t = findTeacherByName(String(name));
            if (!t) { skipped++; continue; }
            const n = row.count != null ? row.count : (row.gorev != null ? row.gorev : row.görev);
            setDutyCount(t.id, n, true);
            applied++;
          }
          persistDutyCounts();
          renderHistory();
          renderDashboard();
          if (currentPage === 'teachers') renderTeachers();
          alert(applied + ' öğretmenin görev sayısı güncellendi.' + (skipped ? ' ' + skipped + ' satır eşleşmedi / atlandı.' : ''));
        } catch (err) {
          alert('JSON okuma hatası: ' + err.message);
        }
      };
      reader.readAsText(file, 'utf-8');
    }

    function clearAllHistory() {
      // Geriye dönük uyumluluk: eski buton çağrıları görev sayılarını sıfırlar
      clearAllDutyCounts();
    }

    // ========== IMPORT / EXPORT ==========
    function trNormalize(s) {
      try { return String(s || '').normalize('NFC'); }
      catch { return String(s || ''); }
    }
    function trLower(s) {
      return trNormalize(s)
        .replace(/İ/g, 'i')
        .replace(/I/g, 'ı')
        .replace(/Ğ/g, 'ğ')
        .replace(/Ü/g, 'ü')
        .replace(/Ş/g, 'ş')
        .replace(/Ö/g, 'ö')
        .replace(/Ç/g, 'ç')
        .toLocaleLowerCase('tr-TR');
    }
    function trUpper(s) {
      return trNormalize(s)
        .replace(/i/g, 'İ')
        .replace(/ı/g, 'I')
        .replace(/ğ/g, 'Ğ')
        .replace(/ü/g, 'Ü')
        .replace(/ş/g, 'Ş')
        .replace(/ö/g, 'Ö')
        .replace(/ç/g, 'Ç')
        .toLocaleUpperCase('tr-TR');
    }
    function trFold(s) {
      return trLower(s)
        .replace(/ı/g, 'i').replace(/ğ/g, 'g').replace(/ü/g, 'u')
        .replace(/ş/g, 's').replace(/ö/g, 'o').replace(/ç/g, 'c')
        .replace(/â/g, 'a').replace(/î/g, 'i').replace(/û/g, 'u')
        .replace(/ê/g, 'e').replace(/ô/g, 'o')
        .replace(/[^\S\r\n]+/g, ' ')
        .trim();
    }
    function normalizeHeader(h) {
      return trFold(h);
    }
    function namesEqual(a, b) {
      return trFold(a) === trFold(b);
    }
    function nameIncludes(hay, needle) {
      const h = trFold(hay);
      const n = trFold(needle);
      if (!n) return true;
      return h.includes(n);
    }
    function trCompare(a, b) {
      return String(a || '').localeCompare(String(b || ''), 'tr', {
        sensitivity: 'base',
        numeric: true,
        ignorePunctuation: true
      });
    }
    function trSortByName(arr, nameFn) {
      const get = nameFn || (x => x);
      return [...arr].sort((x, y) => trCompare(get(x), get(y)));
    }

    function decodeCsvBytes(bytes) {
      const utf8 = new TextDecoder('utf-8', { fatal: false }).decode(bytes);
      const looksBroken = (utf8.match(/\uFFFD/g) || []).length > 0
        || /Ã[§±¼½¾]|Ä[°±]|Å[Ÿ]/.test(utf8);
      if (!looksBroken) return utf8;
      try {
        return new TextDecoder('windows-1254', { fatal: false }).decode(bytes);
      } catch {
        try {
          return new TextDecoder('iso-8859-9', { fatal: false }).decode(bytes);
        } catch {
          return utf8;
        }
      }
    }

    async function readSpreadsheet(file) {
      await ensureXLSX();
      return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = (e) => {
          try {
            const data = new Uint8Array(e.target.result);
            const name = (file.name || '').toLowerCase();
            const isCsv = name.endsWith('.csv') || name.endsWith('.txt');
            let wb;
            if (isCsv) {
              const text = decodeCsvBytes(data);
              wb = XLSX.read(text, { type: 'string', cellDates: true, FS: text.includes(';') ? ';' : undefined, codepage: 65001 });
            } else {
              try {
                wb = XLSX.read(data, { type: 'array', cellDates: true, codepage: 65001 });
              } catch {
                wb = XLSX.read(data, { type: 'array', cellDates: true, codepage: 1254 });
              }
            }
            const sheet = wb.Sheets[wb.SheetNames[0]];
            const rows = XLSX.utils.sheet_to_json(sheet, { defval: '', raw: false });
            resolve(rows.map(row => {
              const out = {};
              for (const [k, v] of Object.entries(row)) {
                out[String(k).trim()] = typeof v === 'string' ? v.trim() : v;
              }
              return out;
            }));
          } catch (err) {
            reject(err);
          }
        };
        reader.onerror = () => reject(new Error('Dosya okunamadı'));
        reader.readAsArrayBuffer(file);
      });
    }

    function findCol(row, candidates) {
      const keys = Object.keys(row);
      for (const c of candidates) {
        const found = keys.find(k => normalizeHeader(k) === normalizeHeader(c) || normalizeHeader(k).includes(normalizeHeader(c)));
        if (found) return found;
      }
      return null;
    }

    function normalizePersonName(name) {
      let s = String(name || '');
      s = s.replace(/\b(öğretmen|ogretmen|Öğretmen|ÖĞRETMEN|bay|Bay|BAY|bayan|Bayan|BAYAN|sn\.?|Sn\.?|sayın|Sayın|SAYIN)\b/gi, '');
      s = s.replace(/[.,;]+/g, ' ').replace(/\s+/g, ' ').trim();
      return s;
    }
    function nameTokens(name) {
      return trFold(normalizePersonName(name)).split(' ').filter(Boolean);
    }
    function findTeacherByName(name) {
      const raw = normalizePersonName(name);
      if (!raw) return null;
      let hit = teachers.find(t => namesEqual(normalizePersonName(t.name), raw));
      if (hit) return hit;
      hit = teachers.find(t => nameIncludes(t.name, raw) || nameIncludes(raw, t.name));
      if (hit) return hit;
      const tokens = nameTokens(raw);
      if (tokens.length >= 2) {
        hit = teachers.find(t => {
          const tt = nameTokens(t.name);
          return tokens.every(tok => tt.some(x => x === tok || x.startsWith(tok) || tok.startsWith(x)));
        });
        if (hit) return hit;
      }
      if (tokens.length >= 2) {
        const first = tokens[0], last = tokens[tokens.length - 1];
        hit = teachers.find(t => {
          const tt = nameTokens(t.name);
          if (tt.length < 2) return false;
          return (tt[0] === first || tt[0].startsWith(first) || first.startsWith(tt[0]))
            && (tt[tt.length - 1] === last || tt[tt.length - 1].startsWith(last) || last.startsWith(tt[tt.length - 1]));
        });
        if (hit) return hit;
      }
      return null;
    }
    function ensureTeacherByName(name) {
      let t = findTeacherByName(name);
      if (t) return t;
      const clean = normalizePersonName(name);
      if (!clean) return null;
      t = { id: uid(), name: clean, branch: '' };
      teachers.push(t);
      return t;
    }

    async function importTeachers(ev) {
      const file = ev.target.files?.[0];
      if (!file) return;
      ev.target.value = '';
      try {
        const rows = await readSpreadsheet(file);
        if (!rows.length) return alert('Dosyada veri bulunamadı.');
        const nameCol = findCol(rows[0], ['ad soyad','ad','isim','öğretmen','ogretmen','name','teacher']);
        const branchCol = findCol(rows[0], ['branş','brans','branch','alan']);
        if (!nameCol) return alert('“Ad Soyad” sütunu bulunamadı. İlk satır başlık olmalı.');
        let added = 0, skipped = 0;
        for (const row of rows) {
          const name = String(row[nameCol] || '').trim();
          if (!name) continue;
          if (teachers.some(t => namesEqual(t.name, name))) { skipped++; continue; }
          teachers.push({ id: uid(), name, branch: branchCol ? String(row[branchCol] || '').trim() : '' });
          added++;
        }
        save('teachers', teachers);
        renderTeachers();
        renderDashboard();
        alert(`${added} öğretmen eklendi.${skipped ? ' ' + skipped + ' zaten vardı, atlandı.' : ''}`);
      } catch (e) {
        alert('İçe aktarma hatası: ' + e.message);
      }
    }

    async function downloadTeacherTemplate() {
      await ensureXLSX();

      const ws = XLSX.utils.aoa_to_sheet([
        ['Ad Soyad', 'Branş'],
        ['Ayşe Yılmaz', 'Matematik'],
        ['Mehmet Kaya', 'Türkçe']
      ]);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Öğretmenler');
      XLSX.writeFile(wb, 'ogretmen_sablonu.xlsx');
    }

    async function importLessons(ev) {
      const file = ev.target.files?.[0];
      if (!file) return;
      ev.target.value = '';
      try {
        const rows = await readSpreadsheet(file);
        if (!rows.length) return alert('Dosyada veri bulunamadı.');
        const dayCol = findCol(rows[0], ['gün','gun','day','gunu']);
        const periodCol = findCol(rows[0], ['saat','ders saati','period','saat no','ders no','ders saati no']);
        const teacherCol = findCol(rows[0], ['öğretmen','ogretmen','ad soyad','teacher','isim','adi soyadi','ad soyadı']);
        const classCol = findCol(rows[0], ['sınıf','sinif','class','sube','şube','sınıf / ders','sinif / ders']);
        const subjectCol = findCol(rows[0], ['ders','ders adı','ders adi','subject','branş','brans','alan']);
        if (!dayCol || !periodCol || !teacherCol || !classCol) {
          const cols = rows[0] ? Object.keys(rows[0]).join(', ') : '';
          return alert('Gerekli sütunlar bulunamadı. Beklenen: Gün, Saat, Öğretmen, Sınıf, Ders\nDosyadaki sütunlar: ' + cols);
        }
        const dayNorm = (d) => {
          let s = trFold(d);
          s = s.replace(/\bgunu\b/g, '').replace(/\./g, ' ').replace(/\s+/g, ' ').trim();
          const map = {
            pazartesi:'Pazartesi', pzt:'Pazartesi', paz:'Pazartesi',
            sali:'Salı', sal:'Salı',
            carsamba:'Çarşamba', car:'Çarşamba', crs:'Çarşamba',
            persembe:'Perşembe', per:'Perşembe', prs:'Perşembe',
            cuma:'Cuma', cum:'Cuma',
            monday:'Pazartesi', tuesday:'Salı', wednesday:'Çarşamba', thursday:'Perşembe', friday:'Cuma',
            '1':'Pazartesi', '2':'Salı', '3':'Çarşamba', '4':'Perşembe', '5':'Cuma'
          };
          if (map[s]) return map[s];
          for (const [k, v] of Object.entries(map)) {
            if (s.startsWith(k) || s.includes(k)) return v;
          }
          return DAYS.find(x => trFold(x) === s) || null;
        };
        let added = 0, skipped = 0, createdTeachers = 0;
        const badRows = [];

        for (let i = 0; i < rows.length; i++) {
          const row = rows[i];
          const day = dayNorm(row[dayCol]);
          let period = parseInt(String(row[periodCol] ?? '').replace(/[^\d]/g, ''), 10);
          const tName = normalizePersonName(row[teacherCol]);
          let className = String(row[classCol] || '').trim();
          if (!className && row[classCol] != null) className = String(row[classCol]).trim();
          let subject = subjectCol ? String(row[subjectCol] || '').trim() : '';

          if (!tName && !className && !row[dayCol] && !row[periodCol]) { skipped++; continue; }

          if (!day) {
            badRows.push(`Satır ${i + 2}: gün okunamadı ("${row[dayCol]}")`);
            skipped++;
            continue;
          }
          if (!period || period < 1 || period > 12) {
            badRows.push(`Satır ${i + 2}: saat okunamadı ("${row[periodCol]}")`);
            skipped++;
            continue;
          }
          if (!tName) {
            badRows.push(`Satır ${i + 2}: öğretmen boş`);
            skipped++;
            continue;
          }
          if (!className) {
            badRows.push(`Satır ${i + 2}: sınıf/ders boş (${tName})`);
            skipped++;
            continue;
          }

          let t = findTeacherByName(tName);
          if (!t) {
            t = ensureTeacherByName(tName);
            createdTeachers++;
          }
          if (!t) { skipped++; continue; }

          if (lessons.some(l => l.day === day && l.period === period && l.teacherId === t.id && trFold(l.className) === trFold(className) && trFold(l.subject || '') === trFold(subject))) {
            skipped++;
            continue;
          }
          lessons.push({ id: uid(), day, period, teacherId: t.id, className, subject });
          added++;
        }

        if (createdTeachers) save('teachers', teachers);
        save('lessons', lessons);
        renderSchedule();
        renderDashboard();
        if (document.getElementById('page-teachers') && !document.getElementById('page-teachers').classList.contains('hidden')) {
          renderTeachers();
        }

        let msg = `${added} ders eklendi.`;
        if (createdTeachers) msg += `\n${createdTeachers} yeni öğretmen otomatik eklendi (listede yoktu).`;
        if (skipped) msg += `\n${skipped} satır atlandı.`;
        if (badRows.length) {
          msg += '\n\nSorunlu satırlar (ilk 15):\n' + badRows.slice(0, 15).join('\n');
          if (badRows.length > 15) msg += `\n... +${badRows.length - 15} satır daha`;
        }
        alert(msg);
      } catch (e) {
        alert('İçe aktarma hatası: ' + e.message);
      }
    }

    async function downloadLessonTemplate() {
      await ensureXLSX();

      const ws = XLSX.utils.aoa_to_sheet([
        ['Gün', 'Saat', 'Öğretmen', 'Sınıf', 'Ders'],
        ['Pazartesi', '1', 'Ayşe Yılmaz', '8-A', 'Matematik'],
        ['Pazartesi', '2', 'Ayşe Yılmaz', '8-B', 'Matematik'],
        ['Salı', '1', 'Mehmet Kaya', '7-A', 'Türkçe'],
        ['Salı', '2', 'Fatma Demir', '6-A', 'Fen Bilimleri']
      ]);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Ders Programı');
      XLSX.writeFile(wb, 'ders_programi_sablonu.xlsx');
    }

    async function importDuty(ev) {
      const file = ev.target.files?.[0];
      if (!file) return;
      ev.target.value = '';
      if (!teachers.length) return alert('Önce öğretmenleri ekleyin veya içe aktarın.');
      try {
        const rows = await readSpreadsheet(file);
        if (!rows.length) return alert('Dosyada veri bulunamadı.');
        const dayCol = findCol(rows[0], ['gün','gun','day','tarih']);
        const teacherCol = findCol(rows[0], ['öğretmen','ogretmen','ad soyad','teacher','isim','nöbetçi']);
        if (!dayCol || !teacherCol) return alert('Sütunlar bulunamadı. Beklenen: Gün, Öğretmen');
        const dayNorm = (d) => {
          let s = trFold(d);
          s = s.replace(/\bgunu\b/g, '').replace(/\./g, ' ').replace(/\s+/g, ' ').trim();
          const map = {
            pazartesi:'Pazartesi', pzt:'Pazartesi', paz:'Pazartesi',
            sali:'Salı', sal:'Salı',
            carsamba:'Çarşamba', car:'Çarşamba', crs:'Çarşamba',
            persembe:'Perşembe', per:'Perşembe', prs:'Perşembe',
            cuma:'Cuma', cum:'Cuma',
            monday:'Pazartesi', tuesday:'Salı', wednesday:'Çarşamba', thursday:'Perşembe', friday:'Cuma',
            '1':'Pazartesi', '2':'Salı', '3':'Çarşamba', '4':'Perşembe', '5':'Cuma'
          };
          if (map[s]) return map[s];
          for (const [k, v] of Object.entries(map)) {
            if (s.startsWith(k) || s.includes(k)) return v;
          }
          return DAYS.find(x => trFold(x) === s) || null;
        };
        const byDay = {};
        let ok = 0, fail = 0;
        for (const row of rows) {
          const day = dayNorm(row[dayCol]);
          const t = findTeacherByName(row[teacherCol]);
          if (!day || !t) { fail++; continue; }
          if (!byDay[day]) byDay[day] = new Set();
          byDay[day].add(t.id);
          ok++;
        }
        for (const [d, set] of Object.entries(byDay)) {
          dutyByDay[d] = [...set];
        }
        save('dutyByDay', dutyByDay);
        renderDutyPage();
        renderDashboard();
        alert(`${ok} nöbetçi kaydı işlendi.${fail ? ' ' + fail + ' satır atlandı.' : ''}`);
      } catch (e) {
        alert('İçe aktarma hatası: ' + e.message);
      }
    }

    async function downloadDutyTemplate() {
      await ensureXLSX();

      const ws = XLSX.utils.aoa_to_sheet([
        ['Gün', 'Öğretmen'],
        ['Pazartesi', 'Ali Çelik'],
        ['Pazartesi', 'Zeynep Arslan'],
        ['Salı', 'Mustafa Şahin'],
        ['Salı', 'Elif Koç'],
        ['Çarşamba', 'Hasan Yıldız']
      ]);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Nöbetçiler');
      XLSX.writeFile(wb, 'nobetci_sablonu.xlsx');
    }

    // ========== SAMPLE DATA ==========
    function loadSampleData() {
      if (teachers.length && !confirm('Mevcut verilerin üzerine yazılacak. Devam?')) return;
      teachers = [
        { id: 't1', name: 'Ayşe Yılmaz', branch: 'Matematik' },
        { id: 't2', name: 'Mehmet Kaya', branch: 'Türkçe' },
        { id: 't3', name: 'Fatma Demir', branch: 'Fen Bilimleri' },
        { id: 't4', name: 'Ali Çelik', branch: 'Tarih' },
        { id: 't5', name: 'Zeynep Arslan', branch: 'İngilizce' },
        { id: 't6', name: 'Mustafa Şahin', branch: 'Beden Eğitimi' },
        { id: 't7', name: 'Elif Koç', branch: 'Din Kültürü' },
        { id: 't8', name: 'Hasan Yıldız', branch: 'Müzik' }
      ];
      lessons = [
        { id:'l1', day:'Pazartesi', period:1, teacherId:'t1', className:'8-A', subject:'Matematik' },
        { id:'l2', day:'Pazartesi', period:2, teacherId:'t1', className:'8-B', subject:'Matematik' },
        { id:'l3', day:'Pazartesi', period:3, teacherId:'t2', className:'7-A', subject:'Türkçe' },
        { id:'l4', day:'Pazartesi', period:1, teacherId:'t3', className:'6-C', subject:'Fen Bilimleri' },
        { id:'l5', day:'Pazartesi', period:4, teacherId:'t4', className:'8-A', subject:'Tarih' },
        { id:'l6', day:'Pazartesi', period:2, teacherId:'t5', className:'7-B', subject:'İngilizce' },
        { id:'l7', day:'Pazartesi', period:5, teacherId:'t6', className:'6-A', subject:'Beden Eğitimi' },
        { id:'l8', day:'Pazartesi', period:3, teacherId:'t7', className:'8-B', subject:'Din Kültürü' },
        { id:'l9', day:'Salı', period:1, teacherId:'t2', className:'6-A', subject:'Türkçe' },
        { id:'l10', day:'Salı', period:2, teacherId:'t3', className:'7-A', subject:'Fen Bilimleri' },
        { id:'l11', day:'Salı', period:3, teacherId:'t1', className:'8-A', subject:'Matematik' },
        { id:'l12', day:'Salı', period:4, teacherId:'t5', className:'6-B', subject:'İngilizce' },
        { id:'l13', day:'Salı', period:1, teacherId:'t4', className:'7-B', subject:'Tarih' },
        { id:'l14', day:'Salı', period:5, teacherId:'t8', className:'6-C', subject:'Müzik' }
      ];
      dutyByDay = {
        'Pazartesi': ['t4','t5','t6'],
        'Salı': ['t5','t7','t8'],
        'Çarşamba': ['t4','t6','t8'],
        'Perşembe': ['t5','t6','t7'],
        'Cuma': ['t4','t7','t8']
      };
      absentByDate = {};
      absentRanges = [];
      assignments = [];
      dutyCounts = {};
      save('teachers', teachers);
      save('lessons', lessons);
      save('dutyByDay', dutyByDay);
      save('absentByDate', absentByDate);
      save('absentRanges', absentRanges);
      save('assignments', assignments);
      save('dutyCounts', dutyCounts);
      alert('Örnek veri yüklendi. Haftalık nöbetçi listeleri de ayarlandı.');
      showPage('dashboard');
    }

    function esc(s) {
      return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
    }

    // Inline onclick için global erişim (bazı tarayıcı/önizleme ortamlarında gerekli)
    try {
      const __api = {
        loadSampleData, showPage, toggleSidebar, closeSidebar,
        openTeacherModal, closeTeacherModal, saveTeacher, editTeacher, deleteTeacher, clearAllTeachers,
        openLessonModal, closeLessonModal, saveLesson, editLesson, deleteLesson, clearAllLessons, clearFilteredTeacherLessons,
        selectDutyDay, saveCurrentDutyDay, saveAllDuty,
        onAssignDateChange, toggleAbsent, toggleAbsentLesson, setTeacherAbsentPeriods, setAllAbsentPeriods, renderAbsentPeriodsPanel, runAutoAssign, clearTodayAssignments, changeAssignment, removeAssignment,
        prepareAndPrint, downloadAssignPdf,
        addAbsentRange, removeAbsentRange,
        exportDutyCounts, importDutyCounts, clearAllDutyCounts, editDutyCount, editDutyCountPrompt,
        clearAllHistory, saveSchoolConfig, resetSchoolConfig,
        exportBackupJson, importBackupJson, pullFromCloud, pushToCloud,
        saveSyncConfigAndConnect, onSyncEnabledToggle, onSyncProviderChange,
        importTeachers, importLessons, importDuty,
        downloadTeacherTemplate, downloadLessonTemplate, downloadDutyTemplate,
        renderSchedule, renderTeachers, renderDutyPage, renderAssignPage, renderHistory, renderDashboard, renderReportsPage, onReportManualTeacherInput, addManualReportEntry, deleteReportRow, printReportDocument, downloadReportPdf, saveTutanakConfig, resetTutanakConfig
      };
      for (const [k, v] of Object.entries(__api)) {
        if (typeof v === 'function') window[k] = v;
      }
    } catch (e) {
      console.warn('API global bağlama uyarısı:', e);
    }

    // Init — sayfa her zaman hemen açılsın; bulut arka planda, zaman aşımıyla
    try {
      updateSyncStatusUI();
      showPage('dashboard');
      if (syncConfig.enabled && isCloudConfigured()) {
        startCloudPolling();
        Promise.resolve()
          .then(() => reconcileWithCloud({ showAlert: false, reason: 'init' }))
          .catch(err => {
            console.warn('Arka plan senkron hatası:', err);
            setSyncIndicator('error', 'Senkron Hatası');
            logSync('Açılış eşitlemesi başarısız: ' + (err && err.message ? err.message : err));
          });
      }
    } catch (e) {
      console.error('Başlatma hatası:', e);
      try { showPage('dashboard'); } catch (_) {}
    }

    // ========== REPORTS (TUTANAKTIR) ==========
    const DEFAULT_TUTANAK_CFG = {
      title: 'TUTANAKTIR',
      body: 'Okulumuz öğretmenlerinden raporlu, izinli olup okula gelemeyen öğretmenlerimizin yerine nöbetçi olup derse giren öğretmenlerimize 06.09.2018 tarih ve 869-E.15656956 sayılı Personel Genel Müdürlüğünün yazısı doğrultusunda aşağıda tabloya çıkarılan listede ek ders ödemesi yapılmıştır.',
      tanzim: 'İş bu tutanak tarafımızca tanzim altına alınmıştır.',
      col1: 'SIRA NO',
      col2: 'ÖĞRETMENİN ADI SOYADI',
      col3: 'BRANŞI',
      col4: 'TARİH',
      col5: 'EKLENEN EKDERS SAATİ',
      mudurYrd: '',
      mudur: ''
    };

    function getTutanakConfig() {
      const schoolCfg = getSchoolConfig();
      const stored = load('tutanakConfig', null) || {};
      return {
        ...DEFAULT_TUTANAK_CFG,
        kaymakamlik: schoolCfg.kaymakamlik || DEFAULT_SCHOOL.kaymakamlik,
        mudurluk: schoolCfg.mudurluk || DEFAULT_SCHOOL.mudurluk,
        mudurYrd: schoolCfg.imza || '',
        mudur: schoolCfg.mudur || '',
        ...stored
      };
    }

    function loadTutanakConfigToForm() {
      const tcfg = getTutanakConfig();
      const setVal = (id, v) => { const el = document.getElementById(id); if (el) el.value = v || ''; };
      setVal('tutanak-kaymakamlik', tcfg.kaymakamlik);
      setVal('tutanak-mudurluk', tcfg.mudurluk);
      setVal('tutanak-mudur-yrd', tcfg.mudurYrd);
      setVal('tutanak-mudur', tcfg.mudur);
    }

    function readTutanakConfigFromForm() {
      const getVal = (id, fallback) => {
        const el = document.getElementById(id);
        return el ? String(el.value || '').trim() : fallback;
      };
      const cur = getTutanakConfig();
      return {
        ...DEFAULT_TUTANAK_CFG,
        kaymakamlik: getVal('tutanak-kaymakamlik', cur.kaymakamlik),
        mudurluk: getVal('tutanak-mudurluk', cur.mudurluk),
        mudurYrd: getVal('tutanak-mudur-yrd', cur.mudurYrd),
        mudur: getVal('tutanak-mudur', cur.mudur)
      };
    }

    function saveTutanakConfig() {
      const tcfg = readTutanakConfigFromForm();
      save('tutanakConfig', tcfg);
      const schoolCfg = getSchoolConfig();
      schoolCfg.kaymakamlik = tcfg.kaymakamlik || schoolCfg.kaymakamlik;
      schoolCfg.mudurluk = tcfg.mudurluk || schoolCfg.mudurluk;
      schoolCfg.imza = tcfg.mudurYrd || schoolCfg.imza;
      schoolCfg.mudur = tcfg.mudur;
      save('schoolConfig', schoolCfg);
      renderReportsPage();
      alert('Kaymakamlık, okul adı ve imza bilgileri kaydedildi.');
    }

    function resetTutanakConfig() {
      if (!confirm('Tutanak kurum ve imza bilgileri varsayılana dönecek. Emin misiniz?')) return;
      const tcfg = {
        ...DEFAULT_TUTANAK_CFG,
        kaymakamlik: DEFAULT_SCHOOL.kaymakamlik,
        mudurluk: DEFAULT_SCHOOL.mudurluk,
        mudurYrd: DEFAULT_SCHOOL.imza,
        mudur: ''
      };
      save('tutanakConfig', tcfg);
      loadTutanakConfigToForm();
      renderReportsPage();
    }

    const REPORT_BRANCH_ALIASES = [
      ['fen', 'fen bilimleri', 'fen bilgisi'],
      ['mat', 'matematik'],
      ['turk', 'turkce', 'edebiyat'],
      ['sos', 'sosyal bilgiler', 'inkilap', 'tarih'],
      ['ing', 'ingilizce'],
      ['din', 'din kulturu', 'dkab'],
      ['beden', 'beden egitimi', 'spor'],
      ['muzik', 'muz'],
      ['gorsel', 'gorsel sanatlar', 'resim'],
      ['teknoloji', 'teknoloji ve tasarim', 'tasarim'],
      ['bilisim', 'bilisim teknolojileri', 'bt']
    ];

    function resolveLessonSubjectForAssignment(a) {
      if (a.subject && String(a.subject).trim()) return String(a.subject).trim();
      const match = lessons.find(l =>
        l.day === a.day &&
        Number(l.period) === Number(a.period) &&
        l.teacherId === a.absentId &&
        trFold(l.className || '') === trFold(a.className || '')
      );
      return match ? (match.subject || '') : '';
    }

    function isAssignmentBranchMatch(dutyTeacher, assignment) {
      if (!dutyTeacher || !dutyTeacher.branch) return false;
      const branch = trFold(dutyTeacher.branch);
      const subject = trFold(resolveLessonSubjectForAssignment(assignment));
      if (!branch || !subject) return false;
      return branch === subject;
    }

    function getFilteredReportData() {
      const fromEl = document.getElementById('report-from');
      const toEl = document.getElementById('report-to');
      const today = localDateStr();
      if (fromEl && !fromEl.value) {
        const dates = assignments.map(a => a.date).filter(Boolean).sort();
        fromEl.value = dates[0] || (today.slice(0, 8) + '01');
      }
      if (toEl && !toEl.value) toEl.value = today;

      const from = fromEl?.value || '';
      const to = toEl?.value || '';

      // Sadece kendi branşındaki boş derse girenler (özet tutanak)
      const items = assignments
        .filter(a => a.dutyId && a.date)
        .filter(a => (!from || a.date >= from) && (!to || a.date <= to))
        .map(a => {
          const dutyTeacher = teachers.find(t => t.id === a.dutyId);
          const absentTeacher = teachers.find(t => t.id === a.absentId);
          const subject = resolveLessonSubjectForAssignment(a);
          const branchMatch = isAssignmentBranchMatch(dutyTeacher, a);
          return {
            ...a,
            subject,
            dutyName: dutyTeacher?.name || '',
            dutyBranch: dutyTeacher?.branch || '',
            absentName: absentTeacher?.name || '',
            branchMatch
          };
        })
        .filter(row => row.branchMatch)
        .sort((a, b) => a.date.localeCompare(b.date) || a.period - b.period || trCompare(a.dutyName, b.dutyName));

      const grouped = new Map();
      items.forEach(it => {
        const key = `${it.date}|${it.dutyId}`;
        if (!grouped.has(key)) {
          grouped.set(key, {
            teacherName: it.dutyName,
            branch: it.dutyBranch || '—',
            date: it.date,
            dateLabel: formatTrDate(it.date),
            hours: 0
          });
        }
        grouped.get(key).hours += 1;
      });
      const excludedSet = new Set(excludedReportKeys || []);
      const autoRows = [...grouped.entries()]
        .filter(([key]) => !excludedSet.has(key))
        .map(([key, g]) => ({ ...g, rowKey: key, isManual: false }));

      const manualRows = (manualReportEntries || [])
        .filter(m => m && m.date && (!from || m.date >= from) && (!to || m.date <= to))
        .map(m => ({
          teacherName: m.teacherName || '',
          branch: m.branch || '—',
          date: m.date,
          dateLabel: formatTrDate(m.date),
          hours: Math.max(1, parseInt(m.hours, 10) || 1),
          manualId: m.id,
          rowKey: 'manual|' + m.id,
          isManual: true
        }));

      const rows = [...autoRows, ...manualRows]
        .sort((a, b) => a.date.localeCompare(b.date) || trCompare(a.teacherName, b.teacherName))
        .map((g, idx) => ({ ...g, no: idx + 1 }));

      const totalHours = rows.reduce((sum, r) => sum + r.hours, 0);
      return { items, rows, totalHours, from, to };
    }

    function renderReportsPage() {
      // İlk açılışta tutanak formunu doldur (kullanıcı yazarken üzerine yazma)
      const titleEl = document.getElementById('tutanak-kaymakamlik');
      if (titleEl && !titleEl.dataset.loaded) {
        loadTutanakConfigToForm();
        titleEl.dataset.loaded = '1';
      }

      const tcfg = readTutanakConfigFromForm();
      const { items, rows, totalHours } = getFilteredReportData();
      const el = (id) => document.getElementById(id);
      if (el('report-stat-rows')) el('report-stat-rows').textContent = rows.length;
      if (el('report-stat-hours')) el('report-stat-hours').textContent = totalHours;

      // Datalist'i öğretmenlerle doldur
      const dl = el('report-manual-teacher-list');
      if (dl) {
        dl.innerHTML = trSortByName(teachers, t => t.name)
          .map(t => `<option value="${esc(t.name)}"></option>`).join('');
      }
      const mDate = el('report-manual-date');
      if (mDate && !mDate.value) mDate.value = localDateStr();

      const thead = el('report-thead-row');
      if (thead) {
        thead.innerHTML = `<th class="px-5 py-3 font-medium w-20">${esc(tcfg.col1)}</th>
          <th class="px-5 py-3 font-medium">${esc(tcfg.col2)}</th>
          <th class="px-5 py-3 font-medium">${esc(tcfg.col3)}</th>
          <th class="px-5 py-3 font-medium">${esc(tcfg.col4)}</th>
          <th class="px-5 py-3 font-medium">${esc(tcfg.col5)}</th>
          <th class="px-5 py-3 font-medium w-24 no-print">İşlem</th>`;
      }

      const tbody = el('report-tbody');
      const empty = el('report-empty');
      if (!rows.length) {
        if (tbody) tbody.innerHTML = '';
        empty?.classList.remove('hidden');
        return;
      }
      empty?.classList.add('hidden');
      tbody.innerHTML = rows.map(r => `<tr class="border-t border-stone-100">
        <td class="px-5 py-3">${r.no}</td>
        <td class="px-5 py-3 font-medium">${esc(r.teacherName)}${r.isManual ? ' <span class="text-xs text-stone-400">(Manuel)</span>' : ''}</td>
        <td class="px-5 py-3 text-stone-500">${esc(r.branch)}</td>
        <td class="px-5 py-3">${esc(r.dateLabel)}</td>
        <td class="px-5 py-3 font-semibold">${r.hours}</td>
        <td class="px-5 py-3 no-print">
          <button type="button" onclick="deleteReportRow('${esc(r.rowKey)}', ${r.isManual ? 'true' : 'false'}, '${esc(r.manualId || '')}')" class="text-red-500 text-xs font-medium hover:underline">Sil</button>
        </td>
      </tr>`).join('');
    }

    function onReportManualTeacherInput() {
      const nameEl = document.getElementById('report-manual-teacher');
      const branchEl = document.getElementById('report-manual-branch');
      if (!nameEl || !branchEl) return;
      const t = teachers.find(x => namesEqual(x.name, nameEl.value.trim()));
      if (t && t.branch) branchEl.value = t.branch;
    }

    function addManualReportEntry() {
      const teacherName = (document.getElementById('report-manual-teacher')?.value || '').trim();
      const branch = (document.getElementById('report-manual-branch')?.value || '').trim();
      const date = document.getElementById('report-manual-date')?.value || '';
      const hours = parseInt(document.getElementById('report-manual-hours')?.value || '1', 10);
      if (!teacherName) return alert('Öğretmen adı soyadı girin.');
      if (!date) return alert('Tarih seçin.');
      if (!hours || hours < 1) return alert('Eklenen ekders saati en az 1 olmalı.');

      manualReportEntries.push({
        id: uid(),
        teacherName,
        branch: branch || '—',
        date,
        hours
      });
      save('manualReportEntries', manualReportEntries);
      document.getElementById('report-manual-teacher').value = '';
      document.getElementById('report-manual-branch').value = '';
      document.getElementById('report-manual-hours').value = '1';
      renderReportsPage();
    }

    function deleteReportRow(rowKey, isManual, manualId) {
      if (!confirm('Bu satırı rapor tablosundan silmek istediğinize emin misiniz?')) return;
      if (isManual) {
        manualReportEntries = (manualReportEntries || []).filter(m => m.id !== manualId);
        save('manualReportEntries', manualReportEntries);
      } else {
        if (!excludedReportKeys.includes(rowKey)) {
          excludedReportKeys.push(rowKey);
          save('excludedReportKeys', excludedReportKeys);
        }
      }
      renderReportsPage();
    }

    function printReportDocument() {
      const { rows, to } = getFilteredReportData();
      const cfg = getSchoolConfig();
      const tcfg = readTutanakConfigFromForm();
      const docDate = formatTrDate(to || localDateStr());
      const bodyRows = rows.map(r => `
        <tr>
          <td style="text-align:center">${r.no}</td>
          <td>${esc(r.teacherName)}</td>
          <td>${esc(r.branch)}</td>
          <td style="text-align:center">${esc(r.dateLabel)}</td>
          <td style="text-align:center">${r.hours}</td>
        </tr>`).join('');
      const win = window.open('', '_blank');
      if (!win) return alert('Yazdırma penceresi açılamadı.');
      win.document.write(`<!DOCTYPE html><html lang="tr"><head><meta charset="UTF-8"><title>${esc(tcfg.title)}</title>
        <style>
          body { font-family: "Times New Roman", Times, serif; margin: 28px 36px; color: #000; font-size: 11.5pt; }
          .header { text-align: center; font-weight: bold; margin-bottom: 18px; line-height: 1.35; }
          h1 { text-align: center; font-size: 13pt; margin: 0 0 20px; }
          p { text-align: justify; text-indent: 36px; line-height: 1.45; }
          .meta { display: flex; justify-content: space-between; margin: 26px 0 18px; padding: 0; }
          table { width: 100%; border-collapse: collapse; margin-top: 8px; }
          th, td { border: 1px solid #000; padding: 6px 8px; font-size: 10pt; }
          th { text-align: center; }
          .sigs { display: flex; justify-content: space-between; margin-top: 44px; padding: 0 42px; text-align: center; }
        </style></head><body>
          <div class="header">${esc(cfg.header1 || '')}<br>${esc(tcfg.kaymakamlik || cfg.kaymakamlik || '')}<br>${esc(tcfg.mudurluk || cfg.mudurluk || '')}</div>
          <h1>${esc(tcfg.title)}</h1>
          <p>${esc(tcfg.body)}</p>
          <div class="meta"><span style="padding-left: 36px;">${esc(tcfg.tanzim)}</span><span>${docDate}</span></div>
          <table>
            <thead><tr>
              <th style="width:9%">${esc(tcfg.col1)}</th>
              <th style="width:28%">${esc(tcfg.col2)}</th>
              <th style="width:24%">${esc(tcfg.col3)}</th>
              <th style="width:16%">${esc(tcfg.col4)}</th>
              <th style="width:23%">${esc(tcfg.col5)}</th>
            </tr></thead>
            <tbody>${bodyRows || '<tr><td colspan="5" style="text-align:center">Kayıt yok</td></tr>'}</tbody>
          </table>
          <div class="sigs">
            <div><div><strong>${esc(tcfg.mudurYrd || '')}</strong></div><div>${esc(cfg.unvan || 'Müdür Yardımcısı')}</div></div>
            <div><div><strong>${esc(tcfg.mudur || '')}</strong></div><div>Okul Müdürü</div></div>
          </div>
        </body></html>`);
      win.document.close();
      win.focus();
      setTimeout(() => { win.print(); win.close(); }, 200);
    }

    async function downloadReportPdf() {
      const btn = document.getElementById('btn-report-pdf');
      const prevLabel = btn ? btn.innerHTML : '';
      if (btn) {
        btn.disabled = true;
        btn.innerHTML = 'PDF hazırlanıyor…';
      }
      const restoreBtn = () => {
        if (btn) {
          btn.disabled = false;
          btn.innerHTML = prevLabel;
        }
      };

      try {
        let JsPDF = null;
        try {
          JsPDF = await ensureJsPDF();
        } catch (libErr) {
          restoreBtn();
          alert(libErr.message || 'PDF kütüphanesi yüklenemedi. İnternet bağlantınızı kontrol edip sayfayı yenileyin.');
          return;
        }
        if (!JsPDF) {
          restoreBtn();
          alert('PDF kütüphanesi yüklenemedi. İnternet bağlantınızı kontrol edip sayfayı yenileyin.');
          return;
        }

        const { rows, from, to } = getFilteredReportData();
        const cfg = getSchoolConfig();
        const tcfg = readTutanakConfigFromForm();
        const pdf = new JsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });

        // Türkçe karakter destekli fontu yükle (resmi yazı şablonu ile aynı yöntem)
        function arrayBufferToBase64(buffer) {
          const bytes = new Uint8Array(buffer);
          const chunk = 0x8000;
          let binary = '';
          for (let i = 0; i < bytes.length; i += chunk) {
            binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
          }
          return btoa(binary);
        }

        if (window.__pdfFontReady && window.__pdfFontRegular && window.__pdfFontBold) {
          pdf.addFileToVFS('Arial.ttf', window.__pdfFontRegular);
          pdf.addFileToVFS('Arial-Bold.ttf', window.__pdfFontBold);
          pdf.addFont('Arial.ttf', 'Arial', 'normal');
          pdf.addFont('Arial-Bold.ttf', 'Arial', 'bold');
        } else {
          const regularUrl = 'https://cdn.jsdelivr.net/gh/liberationfonts/liberation-fonts@2.1.5/liberation-sans/LiberationSans-Regular.ttf';
          const boldUrl = 'https://cdn.jsdelivr.net/gh/liberationfonts/liberation-fonts@2.1.5/liberation-sans/LiberationSans-Bold.ttf';
          const fallbackReg = 'https://cdn.jsdelivr.net/npm/dejavu-fonts-ttf@2.37.3/ttf/DejaVuSans.ttf';
          const fallbackBold = 'https://cdn.jsdelivr.net/npm/dejavu-fonts-ttf@2.37.3/ttf/DejaVuSans-Bold.ttf';
          async function fetchFont(url) {
            const res = await fetchWithTimeout(url, { mode: 'cors' }, 20000);
            if (!res.ok) throw new Error('Font indirilemedi: ' + url);
            return arrayBufferToBase64(await res.arrayBuffer());
          }
          let regularB64, boldB64;
          try {
            [regularB64, boldB64] = await Promise.all([fetchFont(regularUrl), fetchFont(boldUrl)]);
          } catch (e) {
            [regularB64, boldB64] = await Promise.all([fetchFont(fallbackReg), fetchFont(fallbackBold)]);
          }
          window.__pdfFontRegular = regularB64;
          window.__pdfFontBold = boldB64;
          window.__pdfFontReady = true;
          pdf.addFileToVFS('Arial.ttf', regularB64);
          pdf.addFileToVFS('Arial-Bold.ttf', boldB64);
          pdf.addFont('Arial.ttf', 'Arial', 'normal');
          pdf.addFont('Arial-Bold.ttf', 'Arial', 'bold');
        }

        function fitText(text, maxW) {
          let t = String(text == null ? '' : text);
          if (!t) return '';
          if (pdf.getTextWidth(t) <= maxW) return t;
          while (t.length > 1 && pdf.getTextWidth(t + '…') > maxW) {
            t = t.slice(0, -1);
          }
          return t + '…';
        }

        const pageW = pdf.internal.pageSize.getWidth();
        const pageH = pdf.internal.pageSize.getHeight();
        const margin = 12;
        const contentW = pageW - margin * 2;
        let y = margin + 4;

        // Kurum Başlığı
        pdf.setFont('Arial', 'bold');
        pdf.setFontSize(10.5);
        const headerLines = [cfg.header1, tcfg.kaymakamlik || cfg.kaymakamlik, tcfg.mudurluk || cfg.mudurluk].filter(Boolean);
        headerLines.forEach(line => {
          pdf.text(String(line), pageW / 2, y, { align: 'center' });
          y += 5;
        });
        y += 6;

        // Tutanak Başlığı
        pdf.setFont('Arial', 'bold');
        pdf.setFontSize(12);
        pdf.text(String(tcfg.title || 'TUTANAKTIR'), pageW / 2, y, { align: 'center' });
        y += 10;

        // İlk satırı girintili paragraf
        pdf.setFont('Arial', 'normal');
        pdf.setFontSize(10);
        const lineH = 4.6;
        const firstLineIndent = 12;
        function drawIndentedParagraph(text, startY) {
          const firstMax = contentW - firstLineIndent;
          let lo = 0, hi = text.length, best = 0;
          while (lo <= hi) {
            const mid = (lo + hi) >> 1;
            if (pdf.getTextWidth(text.slice(0, mid)) <= firstMax) { best = mid; lo = mid + 1; }
            else hi = mid - 1;
          }
          let breakAt = best;
          if (best < text.length) {
            const sp = text.lastIndexOf(' ', best);
            if (sp > best * 0.4) breakAt = sp;
          }
          const first = text.slice(0, breakAt).trimEnd();
          const rest = text.slice(breakAt).trimStart();
          pdf.text(first, margin + firstLineIndent, startY);
          let yy = startY + lineH + 0.5;
          if (rest) {
            pdf.splitTextToSize(rest, contentW).forEach(line => {
              pdf.text(line, margin, yy);
              yy += lineH + 0.5;
            });
          }
          return yy;
        }
        y = drawIndentedParagraph(String(tcfg.body || ''), y);
        y += 8;

        // Tanzim metni ve tarih
        const docDate = formatTrDate(to || localDateStr());
        pdf.setFont('Arial', 'normal');
        pdf.setFontSize(10);
        pdf.text(fitText(String(tcfg.tanzim || ''), contentW - firstLineIndent - 28), margin + firstLineIndent, y);
        pdf.text(docDate, pageW - margin, y, { align: 'right' });
        y += 10;

        // Tablo sütunları
        const colW = [
          contentW * 0.09,
          contentW * 0.29,
          contentW * 0.24,
          contentW * 0.16,
          contentW * 0.22
        ];
        const headers = [tcfg.col1, tcfg.col2, tcfg.col3, tcfg.col4, tcfg.col5];
        const headH = 10;
        const rowH = 6.8;

        function drawHeader(yy) {
          let x = margin;
          pdf.setDrawColor(0);
          pdf.setLineWidth(0.25);
          pdf.setFont('Arial', 'bold');
          pdf.setFontSize(7.5);
          for (let i = 0; i < headers.length; i++) {
            pdf.rect(x, yy, colW[i], headH);
            const lines = pdf.splitTextToSize(String(headers[i] || ''), colW[i] - 2);
            const startY = yy + headH / 2 - ((lines.length - 1) * 3.1) / 2;
            lines.forEach((ln, li) => {
              pdf.text(ln, x + colW[i] / 2, startY + li * 3.1, { align: 'center', baseline: 'middle' });
            });
            x += colW[i];
          }
          return yy + headH;
        }

        function drawDataRow(cells, yy) {
          let x = margin;
          pdf.setDrawColor(0);
          pdf.setLineWidth(0.25);
          pdf.setFont('Arial', 'normal');
          pdf.setFontSize(8.5);
          for (let i = 0; i < cells.length; i++) {
            pdf.rect(x, yy, colW[i], rowH);
            const label = fitText(cells[i], colW[i] - 2.4);
            pdf.text(label, x + colW[i] / 2, yy + rowH / 2, { align: 'center', baseline: 'middle' });
            x += colW[i];
          }
          return yy + rowH;
        }

        y = drawHeader(y);
        const totalRows = Math.max(rows.length, 12);
        for (let i = 0; i < totalRows; i++) {
          if (y + rowH > pageH - margin - 26) {
            pdf.addPage();
            y = margin;
            y = drawHeader(y);
          }
          const r = rows[i];
          y = drawDataRow(r ? [r.no, r.teacherName, r.branch, r.dateLabel, r.hours] : [i + 1, '', '', '', ''], y);
        }

        // İmza blokları
        if (y + 26 > pageH - margin) {
          pdf.addPage();
          y = margin + 10;
        } else {
          y += 16;
        }
        const leftSigX = margin + contentW * 0.25;
        const rightSigX = margin + contentW * 0.75;
        pdf.setFont('Arial', 'bold');
        pdf.setFontSize(10);
        pdf.text(String(tcfg.mudurYrd || ''), leftSigX, y, { align: 'center' });
        pdf.text(String(tcfg.mudur || ''), rightSigX, y, { align: 'center' });
        y += 5;
        pdf.setFont('Arial', 'normal');
        pdf.text(String(cfg.unvan || 'Müdür Yardımcısı'), leftSigX, y, { align: 'center' });
        pdf.text('Okul Müdürü', rightSigX, y, { align: 'center' });

        pdf.save(`tutanaktir_${from || 'baslangic'}_${to || localDateStr()}.pdf`);
      } catch (e) {
        console.error(e);
        alert('Tutanak PDF oluşturulurken hata: ' + (e && e.message ? e.message : e));
      } finally {
        restoreBtn();
      }
    }
