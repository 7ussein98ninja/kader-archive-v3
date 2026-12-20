import { initializeApp } from 'https://www.gstatic.com/firebasejs/10.14.1/firebase-app.js';
import {
  getAuth,
  onAuthStateChanged,
  signInWithEmailAndPassword,
  signOut
} from 'https://www.gstatic.com/firebasejs/10.14.1/firebase-auth.js';
import {
  getFirestore,
  collection,
  onSnapshot,
  addDoc,
  updateDoc,
  deleteDoc,
  doc,
  getDocs,
  query,
  orderBy,
  limit,
  serverTimestamp,
  writeBatch
} from 'https://www.gstatic.com/firebasejs/10.14.1/firebase-firestore.js';

// ===== إعدادات مشروع Firebase المستقل الخاص بالكادر =====
const firebaseConfig = {
  apiKey: 'AIzaSyAvh-R_828kVk43zPMF6Ve1paQ2caQyero',
  authDomain: 'kader-archive-v3.firebaseapp.com',
  projectId: 'kader-archive-v3',
  storageBucket: 'kader-archive-v3.firebasestorage.app',
  messagingSenderId: '443850041219',
  appId: '1:443850041219:web:7334915be507cf2b23f8b6'
};

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

// ===== تعريف الحقول الـ 14 المعتمدة =====
const STAFF_FIELDS = [
  { key: 'fullName', label: 'الاسم الرباعي واللقب', fullWidth: true },
  { key: 'employeeId', label: 'الرقم الوظيفي', ltr: true },
  { key: 'phone', label: 'رقم الهاتف', ltr: true },
  { key: 'jobTitle', label: 'العنوان الوظيفي' },
  { key: 'department', label: 'القسم / الشعبة' },
  { key: 'employmentStatus', label: 'الحالة الوظيفية' },
  { key: 'nationalId', label: 'رقم البطاقة الموحدة / الهوية', ltr: true },
  { key: 'hireDate', label: 'تاريخ التعيين' },
  { key: 'startDate', label: 'تاريخ المباشرة' },
  { key: 'birthDate', label: 'تاريخ التولد' },
  { key: 'education', label: 'التحصيل الدراسي / الشهادة' },
  { key: 'specialization', label: 'الاختصاص' },
  { key: 'fileNumber', label: 'رقم الإضبارة / الملف' },
  { key: 'notes', label: 'الملاحظات', fullWidth: true }
];

// مرادفات العناوين لتسهيل استيراد أي ملف Excel عربي أو إنجليزي
const EXCEL_ALIASES = {
  fullName: ['الاسم الرباعي واللقب', 'الاسم الرباعي', 'الاسم الثلاثي', 'الاسم الكامل', 'الاسم', 'fullName', 'name'],
  employeeId: ['الرقم الوظيفي', 'رقم وظيفي', 'الرقم', 'employeeId', 'employee_id', 'id'],
  phone: ['رقم الهاتف', 'الهاتف', 'الموبايل', 'رقم الموبايل', 'تلفون', 'phone', 'mobile'],
  jobTitle: ['العنوان الوظيفي', 'العنوان', 'الوظيفة', 'jobTitle', 'job_title'],
  department: ['القسم / الشعبة', 'القسم/الشعبة', 'القسم', 'الشعبة', 'department'],
  employmentStatus: ['الحالة الوظيفية', 'الحالة', 'employmentStatus', 'status'],
  nationalId: ['رقم البطاقة الموحدة / الهوية', 'رقم البطاقة الموحدة', 'البطاقة الموحدة', 'رقم الهوية', 'الهوية', 'الجنسية', 'nationalId'],
  hireDate: ['تاريخ التعيين', 'التعيين', 'hireDate'],
  startDate: ['تاريخ المباشرة', 'المباشرة', 'startDate'],
  birthDate: ['تاريخ التولد', 'التولد', 'تاريخ الميلاد', 'birthDate'],
  education: ['التحصيل الدراسي / الشهادة', 'التحصيل الدراسي', 'الشهادة', 'المؤهل العلمي', 'education'],
  specialization: ['الاختصاص', 'التخصص', 'specialization'],
  fileNumber: ['رقم الإضبارة / الملف', 'رقم الاضبارة', 'رقم الإضبارة', 'الاضبارة', 'رقم الملف', 'fileNumber'],
  notes: ['الملاحظات', 'ملاحظات', 'notes']
};

const STAFF_COLLECTION = 'staff';
const AUDIT_COLLECTION = 'auditLogs';
const THEME_KEY = 'kader_archive_theme';
const NETWORK_PING_URL = 'https://www.gstatic.com/generate_204';

// ===== حالة التطبيق =====
let staffList = [];
let currentResults = [];
let auditLogs = [];
let currentUser = null;
let currentSort = 'default';
let currentCardItem = null;
let unsubscribeStaff = null;
let deferredInstallPrompt = null;
let confirmResolver = null;
let isCheckingConnection = false;

// ===== عناصر الواجهة =====
const els = {
  offlineOverlay: document.getElementById('offlineOverlay'),
  retryConnectionBtn: document.getElementById('retryConnectionBtn'),
  adminBadge: document.getElementById('adminBadge'),
  totalCount: document.getElementById('totalCount'),
  menuBtn: document.getElementById('menuBtn'),
  dropdownMenu: document.getElementById('dropdownMenu'),
  adminEmailInfo: document.getElementById('adminEmailInfo'),
  themeToggleBtn: document.getElementById('themeToggleBtn'),
  themeIcon: document.getElementById('themeIcon'),
  themeText: document.getElementById('themeText'),
  installPwaBtn: document.getElementById('installPwaBtn'),
  openLoginBtn: document.getElementById('openLoginBtn'),
  adminMenuItems: document.getElementById('adminMenuItems'),
  menuAddStaffBtn: document.getElementById('menuAddStaffBtn'),
  menuAuditBtn: document.getElementById('menuAuditBtn'),
  menuExportExcelBtn: document.getElementById('menuExportExcelBtn'),
  menuImportExcelBtn: document.getElementById('menuImportExcelBtn'),
  menuExportJsonBtn: document.getElementById('menuExportJsonBtn'),
  menuImportJsonBtn: document.getElementById('menuImportJsonBtn'),
  logoutBtn: document.getElementById('logoutBtn'),
  adminToolbar: document.getElementById('adminToolbar'),
  addStaffBtn: document.getElementById('addStaffBtn'),
  openAuditBtn: document.getElementById('openAuditBtn'),
  exportExcelBtn: document.getElementById('exportExcelBtn'),
  importExcelBtn: document.getElementById('importExcelBtn'),
  exportJsonBtn: document.getElementById('exportJsonBtn'),
  importJsonBtn: document.getElementById('importJsonBtn'),
  excelFileInput: document.getElementById('excelFileInput'),
  jsonFileInput: document.getElementById('jsonFileInput'),
  searchInput: document.getElementById('searchInput'),
  clearSearchBtn: document.getElementById('clearSearchBtn'),
  toggleFilterBtn: document.getElementById('toggleFilterBtn'),
  syncStatus: document.getElementById('syncStatus'),
  filterPanel: document.getElementById('filterPanel'),
  filterDepartment: document.getElementById('filterDepartment'),
  filterStatus: document.getElementById('filterStatus'),
  resetFiltersBtn: document.getElementById('resetFiltersBtn'),
  initialState: document.getElementById('initialState'),
  emptyState: document.getElementById('emptyState'),
  resultsSection: document.getElementById('resultsSection'),
  resultsCount: document.getElementById('resultsCount'),
  printListBtn: document.getElementById('printListBtn'),
  staffTableBody: document.getElementById('staffTableBody'),
  loginModal: document.getElementById('loginModal'),
  loginForm: document.getElementById('loginForm'),
  loginEmail: document.getElementById('loginEmail'),
  loginPassword: document.getElementById('loginPassword'),
  loginError: document.getElementById('loginError'),
  loginSubmitBtn: document.getElementById('loginSubmitBtn'),
  staffModal: document.getElementById('staffModal'),
  staffModalTitle: document.getElementById('staffModalTitle'),
  staffForm: document.getElementById('staffForm'),
  editDocId: document.getElementById('editDocId'),
  saveStaffBtn: document.getElementById('saveStaffBtn'),
  cardModal: document.getElementById('cardModal'),
  cardContent: document.getElementById('cardContent'),
  printCardBtn: document.getElementById('printCardBtn'),
  auditModal: document.getElementById('auditModal'),
  auditSearchInput: document.getElementById('auditSearchInput'),
  auditList: document.getElementById('auditList'),
  confirmModal: document.getElementById('confirmModal'),
  confirmTitle: document.getElementById('confirmTitle'),
  confirmMessage: document.getElementById('confirmMessage'),
  confirmOkBtn: document.getElementById('confirmOkBtn'),
  confirmCancelBtn: document.getElementById('confirmCancelBtn'),
  toastContainer: document.getElementById('toastContainer'),
  printArea: document.getElementById('printArea')
};

const sortButtons = Array.from(document.querySelectorAll('.sort-btn'));

// ===== دوال التطبيع والبحث العربي الذكي =====
function normalizeDigits(value) {
  return String(value ?? '')
    .replace(/[٠-٩]/g, (d) => '٠١٢٣٤٥٦٧٨٩'.indexOf(d))
    .replace(/[۰-۹]/g, (d) => '۰۱۲۳۴۵۶۷۸۹'.indexOf(d));
}

function normalizeArabic(value) {
  return normalizeDigits(value)
    .toLowerCase()
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '') // إزالة التشكيل والتطويل
    .replace(/[أإآٱ]/g, 'ا')
    .replace(/ة/g, 'ه')
    .replace(/ى/g, 'ي')
    .replace(/ؤ/g, 'و')
    .replace(/ئ/g, 'ي')
    .replace(/\s+/g, ' ')
    .trim();
}

function normalizeCode(value) {
  return normalizeDigits(value)
    .toLowerCase()
    .replace(/[\s\-_()+/]/g, '')
    .trim();
}

function escapeHtml(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatDateTime(ts) {
  if (!ts) return '—';
  let dateObj = null;
  if (typeof ts.toDate === 'function') {
    dateObj = ts.toDate();
  } else if (ts instanceof Date) {
    dateObj = ts;
  } else if (typeof ts === 'string' || typeof ts === 'number') {
    dateObj = new Date(ts);
  }
  if (!dateObj || Number.isNaN(dateObj.getTime())) return '—';
  return dateObj.toLocaleString('ar-IQ', {
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    hour12: true
  });
}

function getTimestampMillis(ts) {
  if (!ts) return 0;
  if (typeof ts.toMillis === 'function') return ts.toMillis();
  if (typeof ts.toDate === 'function') return ts.toDate().getTime();
  return 0;
}

function buildStaffPayload(raw) {
  const clean = {};
  STAFF_FIELDS.forEach(({ key }) => {
    clean[key] = String(raw[key] ?? '').trim();
  });
  clean.fullNameNormalized = normalizeArabic(clean.fullName);
  clean.employeeIdNormalized = normalizeCode(clean.employeeId);
  clean.phoneNormalized = normalizeCode(clean.phone);
  return clean;
}

function hasAnyFieldValue(data) {
  return STAFF_FIELDS.some(({ key }) => String(data[key] ?? '').trim().length > 0);
}

// ===== التنبيهات السريعة ونوافذ التأكيد =====
function showToast(message, type = 'info') {
  const toast = document.createElement('div');
  toast.className = `toast ${type === 'success' ? 'toast-success' : type === 'error' ? 'toast-error' : ''}`;
  toast.textContent = message;
  els.toastContainer.appendChild(toast);
  setTimeout(() => {
    toast.remove();
  }, 3600);
}

function confirmAction(message, options = {}) {
  const {
    title = 'تأكيد العملية',
    okText = 'نعم، تأكيد',
    isDanger = false
  } = options;

  if (confirmResolver) {
    confirmResolver(false);
    confirmResolver = null;
  }

  els.confirmTitle.textContent = title;
  els.confirmMessage.textContent = message;
  els.confirmOkBtn.textContent = okText;
  els.confirmOkBtn.className = `btn btn-lg ${isDanger ? 'btn-danger' : 'btn-primary'}`;
  openModal('confirmModal');

  return new Promise((resolve) => {
    confirmResolver = resolve;
  });
}

function resolveConfirm(result) {
  closeModal('confirmModal');
  if (confirmResolver) {
    const fn = confirmResolver;
    confirmResolver = null;
    fn(result);
  }
}

function openModal(modalId) {
  const modal = document.getElementById(modalId);
  if (modal) modal.classList.remove('hidden');
}

function closeModal(modalId) {
  const modal = document.getElementById(modalId);
  if (modal) modal.classList.add('hidden');
}

// ===== الوضع الليلي =====
function applyTheme(theme) {
  const isDark = theme === 'dark';
  const metaTheme = document.querySelector('meta[name="theme-color"]');
  if (isDark) {
    document.documentElement.setAttribute('data-theme', 'dark');
    els.themeIcon.textContent = '☀️';
    els.themeText.textContent = 'الوضع النهاري';
    if (metaTheme) metaTheme.setAttribute('content', '#0b1120');
  } else {
    document.documentElement.removeAttribute('data-theme');
    els.themeIcon.textContent = '🌙';
    els.themeText.textContent = 'الوضع الليلي';
    if (metaTheme) metaTheme.setAttribute('content', '#0f4c81');
  }
  localStorage.setItem(THEME_KEY, isDark ? 'dark' : 'light');
}

function initTheme() {
  const saved = localStorage.getItem(THEME_KEY);
  applyTheme(saved === 'dark' ? 'dark' : 'light');
}

// ===== فحص الاتصال بالإنترنت =====
function showOfflineOverlay() {
  els.offlineOverlay.classList.remove('hidden');
  els.syncStatus.textContent = 'لا يوجد اتصال بالإنترنت';
}

function hideOfflineOverlay() {
  els.offlineOverlay.classList.add('hidden');
}

async function verifyInternetConnection({ silent = false } = {}) {
  if (isCheckingConnection) return navigator.onLine;
  if (!navigator.onLine) {
    showOfflineOverlay();
    return false;
  }

  isCheckingConnection = true;
  if (!silent) {
    els.retryConnectionBtn.disabled = true;
    els.retryConnectionBtn.textContent = 'جاري الفحص...';
  }

  let online = false;
  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), 5000);

  try {
    await fetch(`${NETWORK_PING_URL}?t=${Date.now()}`, {
      method: 'GET',
      mode: 'no-cors',
      cache: 'no-store',
      signal: controller.signal
    });
    online = true;
  } catch {
    online = false;
  } finally {
    clearTimeout(timeoutId);
    isCheckingConnection = false;
    if (!silent) {
      els.retryConnectionBtn.disabled = false;
      els.retryConnectionBtn.textContent = 'إعادة المحاولة';
    }
  }

  if (online) {
    hideOfflineOverlay();
    if (!unsubscribeStaff) startStaffListener();
    if (!silent) showToast('تم استعادة الاتصال بالإنترنت', 'success');
  } else {
    showOfflineOverlay();
    if (!silent) showToast('ما زال الاتصال غير متوفر، حاول مرة أخرى', 'error');
  }

  return online;
}

// ===== تسجيل التعديلات (Audit Logs) =====
async function writeAuditLog({ action, staffId = '', staffName = '', changes = [] }) {
  if (!currentUser) return;
  try {
    await addDoc(collection(db, AUDIT_COLLECTION), {
      action,
      staffId,
      staffName: staffName || '(بدون اسم)',
      adminEmail: currentUser.email || 'مدير غير معروف',
      timestamp: serverTimestamp(),
      changes
    });
  } catch (err) {
    console.error('Audit log error:', err);
  }
}

async function loadAuditLogs() {
  if (!currentUser) return;
  els.auditList.innerHTML = '<p style="text-align:center;color:var(--text-muted);">جاري تحميل السجل...</p>';
  try {
    const q = query(collection(db, AUDIT_COLLECTION), orderBy('timestamp', 'desc'), limit(200));
    const snap = await getDocs(q);
    auditLogs = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
    renderAuditLogs();
  } catch (err) {
    console.error('Load audit error:', err);
    els.auditList.innerHTML = '<div class="error-box">تعذر تحميل سجل التعديلات. تأكد من الاتصال وصلاحيات Firestore Rules.</div>';
  }
}

function getAuditBadgeClass(action) {
  if (action === 'إضافة') return 'audit-add';
  if (action === 'تعديل') return 'audit-edit';
  if (action === 'حذف') return 'audit-delete';
  return 'audit-import';
}

function renderAuditLogs() {
  const q = normalizeArabic(els.auditSearchInput.value);
  const filtered = auditLogs.filter((log) => {
    if (!q) return true;
    const changesText = (log.changes || [])
      .map((c) => `${c.label || ''} ${c.oldValue || ''} ${c.newValue || ''}`)
      .join(' ');
    const hay = normalizeArabic(`${log.action || ''} ${log.staffName || ''} ${log.adminEmail || ''} ${changesText}`);
    return hay.includes(q);
  });

  if (filtered.length === 0) {
    els.auditList.innerHTML = '<p style="text-align:center;color:var(--text-muted);padding:20px 0;">لا توجد سجلات مطابقة.</p>';
    return;
  }

  els.auditList.innerHTML = filtered
    .map((log) => {
      const badgeClass = getAuditBadgeClass(log.action);
      const changes = Array.isArray(log.changes) ? log.changes : [];
      let changesHtml = '';
      if (changes.length > 0) {
        const rows = changes
          .map(
            (c) => `
            <tr>
              <td><strong>${escapeHtml(c.label || c.field || '')}</strong></td>
              <td>${escapeHtml(c.oldValue || '—')}</td>
              <td>${escapeHtml(c.newValue || '—')}</td>
            </tr>`
          )
          .join('');
        changesHtml = `
          <table class="audit-changes-table">
            <thead>
              <tr>
                <th>الحقل</th>
                <th>القيمة السابقة</th>
                <th>القيمة الجديدة</th>
              </tr>
            </thead>
            <tbody>${rows}</tbody>
          </table>`;
      }

      return `
        <article class="audit-item">
          <div class="audit-top">
            <div>
              <span class="audit-badge ${badgeClass}">${escapeHtml(log.action || 'عملية')}</span>
              <strong style="margin-right:6px;">${escapeHtml(log.staffName || '(بدون اسم)')}</strong>
            </div>
            <span class="audit-meta">${escapeHtml(formatDateTime(log.timestamp))}</span>
          </div>
          <div class="audit-meta" style="direction:ltr;text-align:right;">بواسطة: ${escapeHtml(log.adminEmail || '—')}</div>
          ${changesHtml}
        </article>`;
    })
    .join('');
}

// ===== الاستماع اللحظي لبيانات الكادر من Firestore =====
function startStaffListener() {
  if (unsubscribeStaff) {
    unsubscribeStaff();
    unsubscribeStaff = null;
  }

  els.syncStatus.textContent = 'جاري الاتصال بقاعدة البيانات...';
  unsubscribeStaff = onSnapshot(
    collection(db, STAFF_COLLECTION),
    (snapshot) => {
      staffList = snapshot.docs.map((d) => {
        const raw = d.data() || {};
        return {
          id: d.id,
          ...raw,
          fullNameNormalized: raw.fullNameNormalized || normalizeArabic(raw.fullName || ''),
          employeeIdNormalized: raw.employeeIdNormalized || normalizeCode(raw.employeeId || ''),
          phoneNormalized: raw.phoneNormalized || normalizeCode(raw.phone || ''),
          departmentNormalized: normalizeArabic(raw.department || ''),
          statusNormalized: normalizeArabic(raw.employmentStatus || '')
        };
      });

      els.totalCount.textContent = staffList.length.toLocaleString('ar-IQ');
      els.syncStatus.textContent = 'متصل ومحدّث ✓';
      applySearchAndRender();
    },
    (error) => {
      console.error('Firestore listener error:', error);
      els.syncStatus.textContent = 'تعذر جلب البيانات، تحقق من الاتصال';
      if (!navigator.onLine) {
        showOfflineOverlay();
      } else {
        showToast('تعذر الاتصال بقاعدة البيانات، تأكد من إعداد Firestore Rules', 'error');
      }
    }
  );
}

// ===== البحث والفلترة والترتيب =====
function matchesQuery(item, rawQuery) {
  const qNorm = normalizeArabic(rawQuery);
  if (!qNorm) return true;

  // البحث محصور في: الاسم الرباعي واللقب + الرقم الوظيفي + رقم الهاتف
  const tokens = qNorm.split(' ').filter(Boolean);
  const matchesName = tokens.every((tok) => item.fullNameNormalized.includes(tok));
  if (matchesName) return true;

  const qCode = normalizeCode(rawQuery);
  if (qCode) {
    if (item.employeeIdNormalized.includes(qCode)) return true;
    if (item.phoneNormalized.includes(qCode)) return true;
  }
  return false;
}

function sortItems(items) {
  const copy = [...items];
  if (currentSort === 'name') {
    copy.sort((a, b) => (a.fullName || '').localeCompare(b.fullName || '', 'ar'));
  } else if (currentSort === 'employeeId') {
    copy.sort((a, b) => {
      const idA = (a.employeeId || '').trim();
      const idB = (b.employeeId || '').trim();
      if (!idA && !idB) return 0;
      if (!idA) return 1;
      if (!idB) return -1;
      return normalizeDigits(idA).localeCompare(normalizeDigits(idB), undefined, { numeric: true });
    });
  } else {
    copy.sort((a, b) => {
      const tDiff = getTimestampMillis(b.updatedAt || b.createdAt) - getTimestampMillis(a.updatedAt || a.createdAt);
      if (tDiff !== 0) return tDiff;
      return (a.fullName || '').localeCompare(b.fullName || '', 'ar');
    });
  }
  return copy;
}

function applySearchAndRender() {
  const qRaw = els.searchInput.value.trim();
  const depFilter = normalizeArabic(els.filterDepartment.value);
  const statusFilter = normalizeArabic(els.filterStatus.value);

  els.clearSearchBtn.classList.toggle('hidden', qRaw.length === 0);

  // الجدول لا يعرض كل البيانات تلقائياً عند الفتح، بل فقط عند البحث أو الفلترة
  const hasCriteria = qRaw.length > 0 || depFilter.length > 0 || statusFilter.length > 0;
  if (!hasCriteria) {
    currentResults = [];
    els.initialState.classList.remove('hidden');
    els.emptyState.classList.add('hidden');
    els.resultsSection.classList.add('hidden');
    els.staffTableBody.innerHTML = '';
    return;
  }

  let filtered = staffList.filter((item) => {
    if (!matchesQuery(item, qRaw)) return false;
    if (depFilter && !item.departmentNormalized.includes(depFilter)) return false;
    if (statusFilter && !item.statusNormalized.includes(statusFilter)) return false;
    return true;
  });

  filtered = sortItems(filtered);
  currentResults = filtered;

  els.initialState.classList.add('hidden');
  if (filtered.length === 0) {
    els.emptyState.classList.remove('hidden');
    els.resultsSection.classList.add('hidden');
    els.staffTableBody.innerHTML = '';
    return;
  }

  els.emptyState.classList.add('hidden');
  els.resultsSection.classList.remove('hidden');
  els.resultsCount.textContent = filtered.length.toLocaleString('ar-IQ');
  renderTableRows(filtered);
}

function renderTableRows(items) {
  const isAdmin = Boolean(currentUser);
  els.staffTableBody.innerHTML = items
    .map((item, idx) => {
      const adminButtons = isAdmin
        ? `
          <button type="button" class="btn btn-sm btn-primary" data-action="edit" data-id="${escapeHtml(item.id)}">تعديل</button>
          <button type="button" class="btn btn-sm btn-danger" data-action="delete" data-id="${escapeHtml(item.id)}">حذف</button>`
        : '';

      return `
        <tr>
          <td class="col-nowrap">${idx + 1}</td>
          <td class="col-name">${escapeHtml(item.fullName || '—')}</td>
          <td>
            <div class="row-actions">
              <button type="button" class="btn btn-sm btn-secondary" data-action="card" data-id="${escapeHtml(item.id)}">🪪 بطاقة</button>
              ${adminButtons}
            </div>
          </td>
          <td class="col-ltr">${escapeHtml(item.employeeId || '—')}</td>
          <td class="col-ltr">${escapeHtml(item.phone || '—')}</td>
          <td class="col-nowrap">${escapeHtml(item.jobTitle || '—')}</td>
          <td class="col-nowrap">${escapeHtml(item.department || '—')}</td>
          <td class="col-nowrap">${escapeHtml(item.employmentStatus || '—')}</td>
          <td class="col-ltr">${escapeHtml(item.nationalId || '—')}</td>
          <td class="col-nowrap">${escapeHtml(item.hireDate || '—')}</td>
          <td class="col-nowrap">${escapeHtml(item.startDate || '—')}</td>
          <td class="col-nowrap">${escapeHtml(item.birthDate || '—')}</td>
          <td class="col-nowrap">${escapeHtml(item.education || '—')}</td>
          <td class="col-nowrap">${escapeHtml(item.specialization || '—')}</td>
          <td class="col-nowrap">${escapeHtml(item.fileNumber || '—')}</td>
          <td class="col-notes">${escapeHtml(item.notes || '—')}</td>
        </tr>`;
    })
    .join('');
}

// ===== عرض بطاقة الكادر والطباعة =====
function openCardModal(item) {
  currentCardItem = item;
  const subParts = [item.jobTitle, item.department].filter(Boolean).join(' — ');
  const detailsHtml = STAFF_FIELDS.filter((f) => f.key !== 'fullName')
    .map(
      (f) => `
      <div class="card-detail-item ${f.fullWidth ? 'full-width' : ''}">
        <span class="card-detail-label">${escapeHtml(f.label)}</span>
        <div class="card-detail-value" ${f.ltr ? 'dir="ltr" style="text-align:right;"' : ''}>
          ${escapeHtml(item[f.key] || '—')}
        </div>
      </div>`
    )
    .join('');

  els.cardContent.innerHTML = `
    <div class="staff-card-header">
      <h3>${escapeHtml(item.fullName || '(بدون اسم)')}</h3>
      <p class="staff-card-sub">${escapeHtml(subParts || 'بيانات الكادر')}</p>
    </div>
    <div class="card-details-grid">${detailsHtml}</div>
  `;
  openModal('cardModal');
}

function printCard(item) {
  if (!item) return;
  const dateStr = new Date().toLocaleDateString('ar-IQ');
  const rows = STAFF_FIELDS.map(
    (f) => `
      <tr>
        <th>${escapeHtml(f.label)}</th>
        <td ${f.ltr ? 'dir="ltr" style="text-align:right;"' : ''}>${escapeHtml(item[f.key] || '—')}</td>
      </tr>`
  ).join('');

  els.printArea.innerHTML = `
    <div class="print-header">
      <h1>بطاقة بيانات كادر</h1>
      <p>أرشيف بيانات الكادر — تاريخ الطباعة: ${escapeHtml(dateStr)}</p>
    </div>
    <table class="print-card-grid">
      <tbody>${rows}</tbody>
    </table>
  `;
  window.print();
}

function printCurrentList() {
  if (currentResults.length === 0) {
    showToast('لا توجد نتائج للطباعة', 'error');
    return;
  }

  const dateStr = new Date().toLocaleDateString('ar-IQ');
  const filtersInfo = [];
  if (els.searchInput.value.trim()) filtersInfo.push(`بحث: ${els.searchInput.value.trim()}`);
  if (els.filterDepartment.value.trim()) filtersInfo.push(`القسم: ${els.filterDepartment.value.trim()}`);
  if (els.filterStatus.value.trim()) filtersInfo.push(`الحالة: ${els.filterStatus.value.trim()}`);

  const rows = currentResults
    .map(
      (item, idx) => `
      <tr>
        <td>${idx + 1}</td>
        <td>${escapeHtml(item.fullName || '—')}</td>
        <td dir="ltr" style="text-align:right;">${escapeHtml(item.employeeId || '—')}</td>
        <td dir="ltr" style="text-align:right;">${escapeHtml(item.phone || '—')}</td>
        <td>${escapeHtml(item.jobTitle || '—')}</td>
        <td>${escapeHtml(item.department || '—')}</td>
        <td>${escapeHtml(item.employmentStatus || '—')}</td>
        <td>${escapeHtml(item.hireDate || '—')}</td>
        <td>${escapeHtml(item.notes || '—')}</td>
      </tr>`
    )
    .join('');

  els.printArea.innerHTML = `
    <div class="print-header">
      <h1>كشف بيانات الكادر</h1>
      <p>عدد السجلات: ${currentResults.length} — تاريخ الطباعة: ${escapeHtml(dateStr)}</p>
      ${filtersInfo.length ? `<p>${escapeHtml(filtersInfo.join(' | '))}</p>` : ''}
    </div>
    <table class="print-table">
      <thead>
        <tr>
          <th>ت</th>
          <th>الاسم الرباعي واللقب</th>
          <th>الرقم الوظيفي</th>
          <th>رقم الهاتف</th>
          <th>العنوان الوظيفي</th>
          <th>القسم / الشعبة</th>
          <th>الحالة</th>
          <th>تاريخ التعيين</th>
          <th>الملاحظات</th>
        </tr>
      </thead>
      <tbody>${rows}</tbody>
    </table>
  `;
  window.print();
}

// ===== إدارة نافذة إضافة / تعديل كادر =====
function openAddStaffModal() {
  if (!currentUser) return;
  els.editDocId.value = '';
  els.staffModalTitle.textContent = '➕ إضافة كادر جديد';
  els.saveStaffBtn.textContent = '💾 حفظ البيانات';
  els.staffForm.reset();
  openModal('staffModal');
}

function openEditStaffModal(item) {
  if (!currentUser || !item) return;
  els.editDocId.value = item.id;
  els.staffModalTitle.textContent = '✏️ تعديل بيانات الكادر';
  els.saveStaffBtn.textContent = '💾 حفظ التعديلات';
  STAFF_FIELDS.forEach(({ key }) => {
    const input = document.getElementById(`field_${key}`);
    if (input) input.value = item[key] || '';
  });
  openModal('staffModal');
}

async function handleSaveStaff(event) {
  event.preventDefault();
  if (!currentUser) {
    showToast('يجب تسجيل دخول المدير أولاً', 'error');
    return;
  }

  const raw = {};
  STAFF_FIELDS.forEach(({ key }) => {
    const input = document.getElementById(`field_${key}`);
    raw[key] = input ? input.value : '';
  });

  const payload = buildStaffPayload(raw);
  if (!hasAnyFieldValue(payload)) {
    showToast('يرجى إدخال حقل واحد على الأقل قبل الحفظ', 'error');
    return;
  }

  const editId = els.editDocId.value.trim();
  const displayName = payload.fullName || payload.employeeId || payload.phone || 'هذا السجل';

  if (editId) {
    const existing = staffList.find((x) => x.id === editId);
    if (!existing) {
      showToast('السجل غير موجود أو تم حذفه', 'error');
      return;
    }

    const changes = [];
    STAFF_FIELDS.forEach(({ key, label }) => {
      const oldVal = String(existing[key] ?? '').trim();
      const newVal = String(payload[key] ?? '').trim();
      if (oldVal !== newVal) {
        changes.push({ field: key, label, oldValue: oldVal || 'فارغ', newValue: newVal || 'فارغ' });
      }
    });

    if (changes.length === 0) {
      showToast('لم تقم بتغيير أي حقل');
      return;
    }

    const ok = await confirmAction(
      `هل أنت متأكد من حفظ التعديلات (${changes.length} حقل) على سجل:\n${displayName}؟`,
      { title: 'تأكيد التعديل', okText: 'نعم، حفظ التعديلات' }
    );
    if (!ok) return;

    els.saveStaffBtn.disabled = true;
    try {
      await updateDoc(doc(db, STAFF_COLLECTION, editId), {
        ...payload,
        updatedAt: serverTimestamp(),
        updatedBy: currentUser.email || ''
      });
      await writeAuditLog({
        action: 'تعديل',
        staffId: editId,
        staffName: payload.fullName || existing.fullName || displayName,
        changes
      });
      closeModal('staffModal');
      showToast('تم حفظ التعديلات بنجاح ✓', 'success');
    } catch (err) {
      console.error('Update error:', err);
      showToast('فشل حفظ التعديلات، تحقق من الاتصال أو الصلاحيات', 'error');
    } finally {
      els.saveStaffBtn.disabled = false;
    }
  } else {
    const ok = await confirmAction(`هل تريد إضافة سجل جديد باسم:\n${displayName}؟`, {
      title: 'تأكيد الإضافة',
      okText: 'نعم، إضافة'
    });
    if (!ok) return;

    els.saveStaffBtn.disabled = true;
    try {
      const docRef = await addDoc(collection(db, STAFF_COLLECTION), {
        ...payload,
        createdAt: serverTimestamp(),
        createdBy: currentUser.email || '',
        updatedAt: serverTimestamp(),
        updatedBy: currentUser.email || ''
      });
      const addedFields = STAFF_FIELDS.filter((f) => payload[f.key]).map((f) => ({
        field: f.key,
        label: f.label,
        oldValue: '—',
        newValue: payload[f.key]
      }));
      await writeAuditLog({
        action: 'إضافة',
        staffId: docRef.id,
        staffName: displayName,
        changes: addedFields
      });
      closeModal('staffModal');
      showToast('تمت إضافة الكادر بنجاح ✓', 'success');
    } catch (err) {
      console.error('Add error:', err);
      showToast('فشل إضافة السجل، تحقق من الاتصال أو الصلاحيات', 'error');
    } finally {
      els.saveStaffBtn.disabled = false;
    }
  }
}

async function handleDeleteStaff(item) {
  if (!currentUser || !item) return;
  const displayName = item.fullName || item.employeeId || item.phone || 'هذا السجل';
  const ok = await confirmAction(
    `هل أنت متأكد من حذف السجل نهائياً:\n${displayName}؟\n\nملاحظة: سيبقى هذا الإجراء مسجلاً في سجل التعديلات.`,
    { title: 'تحذير: حذف سجل', okText: 'نعم، حذف نهائي', isDanger: true }
  );
  if (!ok) return;

  try {
    await deleteDoc(doc(db, STAFF_COLLECTION, item.id));
    const snapshotChanges = ['employeeId', 'phone', 'jobTitle', 'department', 'employmentStatus']
      .filter((key) => item[key])
      .map((key) => {
        const meta = STAFF_FIELDS.find((f) => f.key === key);
        return { field: key, label: meta ? meta.label : key, oldValue: item[key], newValue: 'تم الحذف' };
      });
    await writeAuditLog({
      action: 'حذف',
      staffId: item.id,
      staffName: displayName,
      changes: snapshotChanges
    });
    showToast('تم حذف السجل بنجاح', 'success');
  } catch (err) {
    console.error('Delete error:', err);
    showToast('فشل حذف السجل، تحقق من الاتصال', 'error');
  }
}

// ===== تصدير واستيراد Excel و JSON =====
function exportToExcel() {
  if (!currentUser) return;
  if (typeof window.XLSX === 'undefined') {
    showToast('مكتبة Excel غير محمّلة حالياً، تأكد من الاتصال بالإنترنت وأعد تحميل الصفحة', 'error');
    return;
  }
  if (staffList.length === 0) {
    showToast('لا توجد بيانات لتصديرها', 'error');
    return;
  }

  const rows = sortItems(staffList).map((item, idx) => {
    const row = { 'ت': idx + 1 };
    STAFF_FIELDS.forEach(({ key, label }) => {
      row[label] = item[key] || '';
    });
    return row;
  });

  const ws = window.XLSX.utils.json_to_sheet(rows);
  ws['!views'] = [{ rightToLeft: true }];
  ws['!cols'] = [{ wch: 6 }, ...STAFF_FIELDS.map((f) => ({ wch: f.key === 'fullName' || f.key === 'notes' ? 30 : 20 }))];

  const wb = window.XLSX.utils.book_new();
  window.XLSX.utils.book_append_sheet(wb, ws, 'بيانات الكادر');
  const today = new Date().toISOString().slice(0, 10);
  window.XLSX.writeFile(wb, `أرشيف_الكادر_${today}.xlsx`);
  showToast('تم تصدير ملف Excel بنجاح ✓', 'success');
}

function mapExcelRowToRaw(row) {
  const normalizedKeys = new Map();
  Object.keys(row).forEach((k) => {
    normalizedKeys.set(normalizeArabic(k), row[k]);
  });

  const raw = {};
  STAFF_FIELDS.forEach(({ key }) => {
    const aliases = EXCEL_ALIASES[key] || [key];
    let foundValue = '';
    for (const alias of aliases) {
      const nAlias = normalizeArabic(alias);
      if (normalizedKeys.has(nAlias)) {
        foundValue = normalizedKeys.get(nAlias);
        break;
      }
    }
    raw[key] = foundValue;
  });
  return raw;
}

async function importRecordsBatch(records, sourceLabel) {
  const validPayloads = records.map(buildStaffPayload).filter(hasAnyFieldValue);
  if (validPayloads.length === 0) {
    showToast('الملف لا يحتوي على صفوف بيانات صالحة للاستيراد', 'error');
    return;
  }

  const ok = await confirmAction(
    `تم العثور على (${validPayloads.length}) سجل صالح في ملف ${sourceLabel}.\nهل تريد إضافتها إلى أرشيف الكادر؟\n\n(لن يتم حذف السجلات الحالية)`,
    { title: 'تأكيد الاستيراد', okText: 'نعم، بدء الاستيراد' }
  );
  if (!ok) return;

  showToast(`جاري استيراد ${validPayloads.length} سجل...`);
  const chunkSize = 400;
  let importedCount = 0;

  try {
    for (let i = 0; i < validPayloads.length; i += chunkSize) {
      const chunk = validPayloads.slice(i, i + chunkSize);
      const batch = writeBatch(db);
      chunk.forEach((payload) => {
        const ref = doc(collection(db, STAFF_COLLECTION));
        batch.set(ref, {
          ...payload,
          createdAt: serverTimestamp(),
          createdBy: currentUser.email || '',
          updatedAt: serverTimestamp(),
          updatedBy: currentUser.email || ''
        });
      });
      await batch.commit();
      importedCount += chunk.length;
    }

    await writeAuditLog({
      action: 'استيراد',
      staffName: `استيراد ملف ${sourceLabel}`,
      changes: [{ label: 'عدد السجلات المستوردة', oldValue: '—', newValue: String(importedCount) }]
    });
    showToast(`تم استيراد ${importedCount} سجل بنجاح ✓`, 'success');
  } catch (err) {
    console.error('Batch import error:', err);
    showToast(`توقف الاستيراد بعد ${importedCount} سجل. تحقق من الاتصال وحاول مجدداً.`, 'error');
  }
}

async function handleExcelFileChange(event) {
  const file = event.target.files?.[0];
  event.target.value = '';
  if (!file || !currentUser) return;

  if (typeof window.XLSX === 'undefined') {
    showToast('مكتبة Excel غير محمّلة حالياً، تأكد من الإنترنت', 'error');
    return;
  }

  try {
    const buffer = await file.arrayBuffer();
    const wb = window.XLSX.read(buffer, { type: 'array' });
    const firstSheetName = wb.SheetNames[0];
    if (!firstSheetName) {
      showToast('ملف Excel فارغ', 'error');
      return;
    }
    const ws = wb.Sheets[firstSheetName];
    const rows = window.XLSX.utils.sheet_to_json(ws, { raw: false, defval: '' });
    const mapped = rows.map(mapExcelRowToRaw);
    await importRecordsBatch(mapped, 'Excel');
  } catch (err) {
    console.error('Excel read error:', err);
    showToast('تعذر قراءة ملف Excel، تأكد من سلامة الملف', 'error');
  }
}

function exportToJson() {
  if (!currentUser) return;
  if (staffList.length === 0) {
    showToast('لا توجد بيانات لإنشاء نسخة احتياطية', 'error');
    return;
  }

  const cleanData = sortItems(staffList).map((item) => {
    const obj = {};
    STAFF_FIELDS.forEach(({ key }) => {
      obj[key] = item[key] || '';
    });
    return obj;
  });

  const backup = {
    app: 'kader-archive',
    version: 1,
    exportedAt: new Date().toISOString(),
    count: cleanData.length,
    data: cleanData
  };

  const blob = new Blob([JSON.stringify(backup, null, 2)], { type: 'application/json;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const today = new Date().toISOString().slice(0, 10);
  a.href = url;
  a.download = `نسخة_احتياطية_الكادر_${today}.json`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
  showToast('تم حفظ النسخة الاحتياطية JSON بنجاح ✓', 'success');
}

async function handleJsonFileChange(event) {
  const file = event.target.files?.[0];
  event.target.value = '';
  if (!file || !currentUser) return;

  try {
    const text = await file.text();
    const parsed = JSON.parse(text);
    const records = Array.isArray(parsed) ? parsed : Array.isArray(parsed?.data) ? parsed.data : null;
    if (!records) {
      showToast('صيغة ملف JSON غير صحيحة', 'error');
      return;
    }
    await importRecordsBatch(records, 'JSON');
  } catch (err) {
    console.error('JSON read error:', err);
    showToast('تعذر قراءة ملف JSON، تأكد من أنه ملف نسخة احتياطية صالح', 'error');
  }
}

// ===== المصادقة وصلاحيات المدير =====
function updateAuthUI(user) {
  currentUser = user;
  const isAdmin = Boolean(user);

  els.adminBadge.classList.toggle('hidden', !isAdmin);
  els.adminToolbar.classList.toggle('hidden', !isAdmin);
  els.adminMenuItems.classList.toggle('hidden', !isAdmin);
  els.openLoginBtn.classList.toggle('hidden', isAdmin);
  els.adminEmailInfo.classList.toggle('hidden', !isAdmin);
  els.adminEmailInfo.textContent = isAdmin ? user.email || '' : '';

  applySearchAndRender();
}

function getAuthErrorMessage(code) {
  switch (code) {
    case 'auth/invalid-email':
      return 'البريد الإلكتروني غير صحيح.';
    case 'auth/invalid-credential':
    case 'auth/wrong-password':
    case 'auth/user-not-found':
      return 'البريد الإلكتروني أو كلمة المرور غير صحيحة.';
    case 'auth/too-many-requests':
      return 'محاولات دخول كثيرة، انتظر قليلاً ثم حاول مجدداً.';
    case 'auth/network-request-failed':
      return 'تعذر الاتصال بالإنترنت، تحقق من الشبكة.';
    default:
      return 'تعذر تسجيل الدخول، تحقق من البيانات والاتصال.';
  }
}

async function handleLoginSubmit(event) {
  event.preventDefault();
  const email = els.loginEmail.value.trim();
  const password = els.loginPassword.value;
  els.loginError.classList.add('hidden');
  els.loginSubmitBtn.disabled = true;
  els.loginSubmitBtn.textContent = 'جاري الدخول...';

  try {
    await signInWithEmailAndPassword(auth, email, password);
    els.loginForm.reset();
    closeModal('loginModal');
    showToast('أهلاً بك، تم تفعيل وضع المدير ✓', 'success');
  } catch (err) {
    console.error('Login error:', err);
    els.loginError.textContent = getAuthErrorMessage(err?.code);
    els.loginError.classList.remove('hidden');
  } finally {
    els.loginSubmitBtn.disabled = false;
    els.loginSubmitBtn.textContent = 'دخول';
  }
}

async function handleLogout() {
  const ok = await confirmAction('هل تريد تسجيل الخروج من وضع المدير؟', {
    title: 'تسجيل الخروج',
    okText: 'نعم، خروج'
  });
  if (!ok) return;
  await signOut(auth);
  showToast('تم تسجيل الخروج بنجاح');
}

// ===== القائمة المنسدلة =====
function toggleMenu(forceState) {
  const isOpen = forceState !== undefined ? forceState : els.dropdownMenu.classList.contains('hidden');
  els.dropdownMenu.classList.toggle('hidden', !isOpen);
  els.menuBtn.setAttribute('aria-expanded', String(isOpen));
}

// ===== ربط الأحداث =====
function bindEvents() {
  // القائمة المنسدلة
  els.menuBtn.addEventListener('click', (e) => {
    e.stopPropagation();
    toggleMenu();
  });

  document.addEventListener('click', (e) => {
    if (!els.dropdownMenu.contains(e.target) && !els.menuBtn.contains(e.target)) {
      toggleMenu(false);
    }
  });

  // الوضع الليلي
  els.themeToggleBtn.addEventListener('click', () => {
    const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
    applyTheme(isDark ? 'light' : 'dark');
    toggleMenu(false);
  });

  // تثبيت PWA
  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    deferredInstallPrompt = e;
    els.installPwaBtn.classList.remove('hidden');
  });

  els.installPwaBtn.addEventListener('click', async () => {
    toggleMenu(false);
    if (!deferredInstallPrompt) return;
    deferredInstallPrompt.prompt();
    await deferredInstallPrompt.userChoice;
    deferredInstallPrompt = null;
    els.installPwaBtn.classList.add('hidden');
  });

  // الدخول والخروج
  els.openLoginBtn.addEventListener('click', () => {
    toggleMenu(false);
    els.loginError.classList.add('hidden');
    openModal('loginModal');
  });
  els.loginForm.addEventListener('submit', handleLoginSubmit);
  els.logoutBtn.addEventListener('click', () => {
    toggleMenu(false);
    handleLogout();
  });

  // أدوات المدير (من الشريط ومن القائمة المنسدلة)
  const triggerAdd = () => {
    toggleMenu(false);
    openAddStaffModal();
  };
  const triggerAudit = () => {
    toggleMenu(false);
    els.auditSearchInput.value = '';
    openModal('auditModal');
    loadAuditLogs();
  };
  const triggerExportExcel = () => {
    toggleMenu(false);
    exportToExcel();
  };
  const triggerImportExcel = () => {
    toggleMenu(false);
    els.excelFileInput.click();
  };
  const triggerExportJson = () => {
    toggleMenu(false);
    exportToJson();
  };
  const triggerImportJson = () => {
    toggleMenu(false);
    els.jsonFileInput.click();
  };

  els.addStaffBtn.addEventListener('click', triggerAdd);
  els.menuAddStaffBtn.addEventListener('click', triggerAdd);
  els.openAuditBtn.addEventListener('click', triggerAudit);
  els.menuAuditBtn.addEventListener('click', triggerAudit);
  els.exportExcelBtn.addEventListener('click', triggerExportExcel);
  els.menuExportExcelBtn.addEventListener('click', triggerExportExcel);
  els.importExcelBtn.addEventListener('click', triggerImportExcel);
  els.menuImportExcelBtn.addEventListener('click', triggerImportExcel);
  els.exportJsonBtn.addEventListener('click', triggerExportJson);
  els.menuExportJsonBtn.addEventListener('click', triggerExportJson);
  els.importJsonBtn.addEventListener('click', triggerImportJson);
  els.menuImportJsonBtn.addEventListener('click', triggerImportJson);

  els.excelFileInput.addEventListener('change', handleExcelFileChange);
  els.jsonFileInput.addEventListener('change', handleJsonFileChange);

  // البحث والفلترة والترتيب
  els.searchInput.addEventListener('input', applySearchAndRender);
  els.filterDepartment.addEventListener('input', applySearchAndRender);
  els.filterStatus.addEventListener('input', applySearchAndRender);
  els.clearSearchBtn.addEventListener('click', () => {
    els.searchInput.value = '';
    els.searchInput.focus();
    applySearchAndRender();
  });

  els.toggleFilterBtn.addEventListener('click', () => {
    const isHidden = els.filterPanel.classList.contains('hidden');
    els.filterPanel.classList.toggle('hidden', !isHidden);
    els.toggleFilterBtn.setAttribute('aria-expanded', String(isHidden));
  });

  sortButtons.forEach((btn) => {
    btn.addEventListener('click', () => {
      currentSort = btn.dataset.sort || 'default';
      sortButtons.forEach((b) => b.classList.toggle('active', b === btn));
      applySearchAndRender();
    });
  });

  els.resetFiltersBtn.addEventListener('click', () => {
    els.searchInput.value = '';
    els.filterDepartment.value = '';
    els.filterStatus.value = '';
    currentSort = 'default';
    sortButtons.forEach((b) => b.classList.toggle('active', b.dataset.sort === 'default'));
    applySearchAndRender();
  });

  // أزرار الجدول (بطاقة / تعديل / حذف)
  els.staffTableBody.addEventListener('click', (e) => {
    const btn = e.target.closest('button[data-action]');
    if (!btn) return;
    const action = btn.dataset.action;
    const id = btn.dataset.id;
    const item = staffList.find((x) => x.id === id);
    if (!item) return;

    if (action === 'card') openCardModal(item);
    if (action === 'edit') openEditStaffModal(item);
    if (action === 'delete') handleDeleteStaff(item);
  });

  // الطباعة
  els.printCardBtn.addEventListener('click', () => printCard(currentCardItem));
  els.printListBtn.addEventListener('click', printCurrentList);

  // نموذج إضافة/تعديل الكادر
  els.staffForm.addEventListener('submit', handleSaveStaff);

  // بحث سجل التعديلات
  els.auditSearchInput.addEventListener('input', renderAuditLogs);

  // نافذة التأكيد
  els.confirmOkBtn.addEventListener('click', () => resolveConfirm(true));
  els.confirmCancelBtn.addEventListener('click', () => resolveConfirm(false));

  // إغلاق النوافذ
  document.querySelectorAll('[data-close-modal]').forEach((btn) => {
    btn.addEventListener('click', () => closeModal(btn.dataset.closeModal));
  });

  document.addEventListener('keydown', (e) => {
    if (e.key !== 'Escape') return;
    toggleMenu(false);
    if (!els.confirmModal.classList.contains('hidden')) {
      resolveConfirm(false);
      return;
    }
    ['cardModal', 'auditModal', 'loginModal', 'staffModal'].forEach(closeModal);
  });

  // إغلاق النوافذ البسيطة فقط عند الضغط خارجها (حماية نموذج الكادر من الإغلاق بالخطأ)
  ['cardModal', 'auditModal', 'loginModal'].forEach((id) => {
    const modal = document.getElementById(id);
    modal.addEventListener('click', (e) => {
      if (e.target === modal) closeModal(id);
    });
  });

  // مراقبة الإنترنت
  window.addEventListener('offline', showOfflineOverlay);
  window.addEventListener('online', () => verifyInternetConnection({ silent: true }));
  els.retryConnectionBtn.addEventListener('click', () => verifyInternetConnection({ silent: false }));
}

// ===== تسجيل Service Worker =====
function registerServiceWorker() {
  if (!('serviceWorker' in navigator)) return;
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('./sw.js').catch((err) => {
      console.warn('SW registration skipped:', err);
    });
  });
}

// ===== تشغيل التطبيق =====
initTheme();
bindEvents();
registerServiceWorker();
onAuthStateChanged(auth, updateAuthUI);

if (!navigator.onLine) {
  showOfflineOverlay();
} else {
  startStaffListener();
  verifyInternetConnection({ silent: true });
}
