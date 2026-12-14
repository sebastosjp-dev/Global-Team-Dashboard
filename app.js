/**
 * app.js — Main entry point. Orchestrates data loading, sidebar, tab routing, and rendering.
 * Delegates to: kpi.js, sidebar.js, views.js, services.js, charts.js, ui.js
 */
import { isCountryMatch, getReportYear, setReportYear, getReportYearOptions, getCalendarYear } from './utils.js';
import { buildSidebar } from './sidebar.js';
import { selectTrainingView } from './training.js';
import { renderTabMetrics } from './views.js';
import { DATA_SOURCES, AUTH } from './config.js';
import { selectWeeklyReportView, checkWeeklyReportBadge } from './weeklyReport.js';
import { recordLogin, renderRecentVisitors } from './loginLog.js';
import { initDraggablePopups } from './popup.js';

function sheetsExportUrl(sheetId) {
    return `https://docs.google.com/spreadsheets/d/${sheetId}/export?format=xlsx`;
}

/* ═══════════════════════════════════════════════════════════════
   Application State
   ═══════════════════════════════════════════════════════════════ */

/** @type {Object<string, Object[]>} */
let workbookData = {};

/** @type {string|null} */
let currentTab = null;

/* ═══════════════════════════════════════════════════════════════
   DOM Element References
   ═══════════════════════════════════════════════════════════════ */
const dropZone = document.getElementById('drop-zone');
const dashboardContainer = document.getElementById('dashboard-container');
const currentTabTitle = document.getElementById('current-tab-title');
const tableHead = document.getElementById('table-head');
const tableBody = document.getElementById('table-body');
const emptyState = document.getElementById('empty-state');
const dataTable = document.getElementById('data-table');
const searchInput = document.getElementById('search-input');

/* ═══════════════════════════════════════════════════════════════
   Last Updated Date
   ═══════════════════════════════════════════════════════════════ */

/** Update the sidebar "Last Updated" display. */
function updateLastUpdatedDate() {
    const now = new Date();
    const d = String(now.getDate()).padStart(2, '0');
    const m = String(now.getMonth() + 1).padStart(2, '0');
    const y = now.getFullYear();
    const dateEl = document.getElementById('last-updated-date');
    if (dateEl) dateEl.innerText = `${d}.${m}.${y}`;
}

/* ═══════════════════════════════════════════════════════════════
   File Handling & Data Loading
   ═══════════════════════════════════════════════════════════════ */

/**
 * Fetch Excel files from local server and process.
 */
async function loadLocalExcel() {
    try {
        const btn = document.getElementById('refresh-btn');
        if (btn) btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i>';

        const [resMain, resMrr] = await Promise.all([
            fetch(sheetsExportUrl(DATA_SOURCES.MAIN_SHEET_ID)),
            fetch(sheetsExportUrl(DATA_SOURCES.MRR_SHEET_ID)).catch(() => null)
        ]);

        if (!resMain.ok) throw new Error(`Failed to fetch main file. Server returned ${resMain.status}`);

        const arrayBufferMain = await resMain.arrayBuffer();
        const dataMain = new Uint8Array(arrayBufferMain);
        const workbookMain = XLSX.read(dataMain, { type: 'array' });

        if (resMrr && resMrr.ok) {
            const arrayBufferMrr = await resMrr.arrayBuffer();
            const dataMrr = new Uint8Array(arrayBufferMrr);
            const workbookMrr = XLSX.read(dataMrr, { type: 'array' });
            const targetSheetName = workbookMrr.SheetNames.find(name => name.includes('Global(Contract Date)'));
            if (targetSheetName) {
                const sheet = workbookMrr.Sheets[targetSheetName];
                const json = XLSX.utils.sheet_to_json(sheet, { defval: "", cellDates: true });
                window.globalMrrData = json;
                window.globalMrrSheet = sheet;
                workbookMain.SheetNames.push(targetSheetName);
                workbookMain.Sheets[targetSheetName] = sheet;
            }
        }

        processWorkbook(workbookMain);
        if (btn) btn.innerHTML = '<i class="fa-solid fa-arrows-rotate"></i>';
    } catch (error) {
        console.error('Error loading Excel:', error);
        alert('Could not load Excel files:\n' + (error.stack || error.message) + '\n\nPlease check that the Google Drive file IDs are correct and the files are publicly shared.');
        const btn = document.getElementById('refresh-btn');
        if (btn) btn.innerHTML = '<i class="fa-solid fa-arrows-rotate"></i>';
    }
}

/**
 * Parse all sheets into workbookData and initialize sidebar.
 * @param {Object} workbook - XLSX workbook object
 */
function processWorkbook(workbook) {
    workbookData = {};
    workbook.SheetNames.forEach(sheetName => {
        const worksheet = workbook.Sheets[sheetName];
        workbookData[sheetName] = XLSX.utils.sheet_to_json(worksheet, { defval: "", cellDates: true });
    });
    // Expose raw worksheets so views can re-parse non-tabular sheets (e.g. KPI)
    window.__rawSheets = workbook.Sheets;
    // Expose parsed rows so standalone views (e.g. KPI tab) can read other sheets
    window.__workbookData = workbookData;

    dropZone.classList.remove('active');
    dashboardContainer.classList.add('active');

    buildSidebar(workbook.SheetNames, {
        onSelectTab: rememberView(selectTab),
        onSelectTraining: rememberView(() => selectTrainingView(setCurrentTab, workbookData)),
        onSelectTcvArr: rememberView(() => {
            currentTab = 'TCV_ARR';
            currentTabTitle.innerText = 'TCV vs ARR';
            document.querySelectorAll('.nav-item').forEach(i => i.classList.remove('active'));
            const dataSection = document.querySelector('.data-section');
            if (dataSection) dataSection.classList.add('hidden');
            emptyState.classList.add('hidden');
            dataTable.classList.add('hidden');
            renderTabMetrics([], 'TCV_ARR', null, workbookData, searchInput);
        }),
        onSelectWeeklyReport: rememberView(() => selectWeeklyReportView(setCurrentTab, workbookData))
    });

    initReportYearSelect();

    checkWeeklyReportBadge();

    updateLastUpdatedDate();

    if (workbook.SheetNames.length > 0) {
        const firstTab = workbook.SheetNames.includes('ORDER SHEET') ? 'ORDER SHEET' : workbook.SheetNames[0];
        selectTab(firstTab);
    }
}

/* ═══════════════════════════════════════════════════════════════
   Report Year (sidebar selector)
   ═══════════════════════════════════════════════════════════════ */

/** Re-runs whatever the user last opened from the sidebar. */
let rerenderLastView = null;

/** Wrap a sidebar callback so the view can be re-rendered after a year change. */
function rememberView(fn) {
    return (...args) => {
        rerenderLastView = () => fn(...args);
        return fn(...args);
    };
}

/** Re-render the current view for the newly selected report year. */
function rerenderForReportYear() {
    if (currentTab && workbookData[currentTab]) {
        const activeSubSpan = document.querySelector('.nav-sublist .sub-item.active span');
        const country = activeSubSpan ? activeSubSpan.innerText : null;
        renderTableData(searchInput.value || '', country === 'All' ? null : country);
    } else if (rerenderLastView) {
        rerenderLastView();
    }
}

function syncReportYearSelect() {
    const sel = document.getElementById('report-year-select');
    if (!sel) return;
    const year = getReportYear();
    const cal = getCalendarYear();
    const years = [...new Set([...getReportYearOptions(), year])].sort((a, b) => a - b);
    sel.innerHTML = years.map(y =>
        `<option value="${y}" ${y === year ? 'selected' : ''}>${y}${y === cal ? ' (this year)' : y === cal + 1 ? ' (next year)' : ''}</option>`
    ).join('');
    sel.classList.toggle('is-other-year', year !== cal);
    const base = document.getElementById('report-year-base');
    if (base) base.textContent = `Compared with ${year - 1}`;
}

function initReportYearSelect() {
    const sel = document.getElementById('report-year-select');
    if (!sel) return;
    syncReportYearSelect();
    if (sel.dataset.bound) return;
    sel.dataset.bound = '1';
    sel.addEventListener('change', () => {
        setReportYear(sel.value);
        syncReportYearSelect();
        rerenderForReportYear();
    });
    // The KPI view has its own year picker: keep the sidebar in step with it.
    window.addEventListener('report-year-change', syncReportYearSelect);
}

/* ═══════════════════════════════════════════════════════════════
   State Setter (passed to sub-modules)
   ═══════════════════════════════════════════════════════════════ */

/**
 * Set the current tab state.
 * @param {string} tab
 */
function setCurrentTab(tab) {
    currentTab = tab;
}

/* ═══════════════════════════════════════════════════════════════
   Tab Selection & Rendering
   ═══════════════════════════════════════════════════════════════ */

/**
 * Select a tab and render its data view.
 * @param {string} tabName
 * @param {string|null} [subTabName=null]
 */
function selectTab(tabName, subTabName = null) {
    currentTab = tabName;
    currentTabTitle.innerText = subTabName ? `${tabName} — ${subTabName}` : tabName;
    document.querySelectorAll('.nav-item').forEach(i => i.classList.remove('active'));
    renderTableData("", subTabName);
}

/**
 * Render the data table and delegate metric panels.
 * @param {string} [searchTerm=""]
 * @param {string|null} [filterCountry=null]
 */
function renderTableData(searchTerm = "", filterCountry = null) {
    const data = workbookData[currentTab] || [];
    // Materials is rendered as a card/button library (views.js), never as a raw table.
    const isMaterials = String(currentTab).trim().toUpperCase() === 'MATERIALS';
    tableHead.innerHTML = '';
    tableBody.innerHTML = '';

    const dataSection = document.querySelector('.data-section');

    if (data.length === 0) {
        if (dataSection) dataSection.classList.add('hidden');
        if (currentTab !== 'KPI' && currentTab !== 'DEAL LOST') {
            emptyState.classList.remove('hidden');
            dataTable.classList.add('hidden');
            return;
        }
        // KPI / DEAL LOST: own sheet may be absent or empty (DEAL LOST is derived
        // from PIPELINE), but we still want to render the dashboard.
        emptyState.classList.add('hidden');
        dataTable.classList.add('hidden');
        renderTabMetrics([], currentTab, filterCountry, workbookData, searchInput);
        return;
    }

    const headers = Object.keys(data[0]).filter(k => !k.startsWith('__EMPTY'));
    const trHead = document.createElement('tr');
    headers.forEach(h => {
        const th = document.createElement('th');
        th.innerText = h;
        trHead.appendChild(th);
    });
    tableHead.appendChild(trHead);

    const filtered = data.filter(r =>
        isCountryMatch(r, filterCountry) &&
        (!searchTerm || Object.values(r).some(v => String(v).toLowerCase().includes(searchTerm.toLowerCase())))
    );

    if (filtered.length === 0) {
        if (dataSection) dataSection.classList.add('hidden');
        emptyState.classList.remove('hidden');
        dataTable.classList.add('hidden');
    } else {
        if (dataSection) {
            if (currentTab === 'PARTNER' || currentTab === 'POC' || currentTab === 'PROJECT' || currentTab === 'PROJECTS' || currentTab === 'DEAL LOST' || currentTab === 'TASK' || currentTab === 'KPI' || isMaterials) {
                dataSection.classList.add('hidden');
            } else {
                dataSection.classList.remove('hidden');
            }
        }
        emptyState.classList.add('hidden');
        if (currentTab === 'PARTNER' || currentTab === 'POC' || currentTab === 'PROJECT' || currentTab === 'PROJECTS' || currentTab === 'DEAL LOST' || currentTab === 'TASK' || currentTab === 'KPI' || isMaterials) {
            dataTable.classList.add('hidden');
        } else {
            dataTable.classList.remove('hidden');
            filtered.slice(0, 100).forEach(row => {
                const tr = document.createElement('tr');
                headers.forEach(h => {
                    const td = document.createElement('td');
                    td.innerText = row[h] || '';
                    tr.appendChild(td);
                });
                tableBody.appendChild(tr);
            });
        }
    }

    renderTabMetrics(filtered, currentTab, filterCountry, workbookData, searchInput);
}

/* ═══════════════════════════════════════════════════════════════
   Event Listeners
   ═══════════════════════════════════════════════════════════════ */

const AUTH_SESSION_KEY = 'auth_user';

/**
 * Decode the payload of a Google ID token (JWT). Signature is verified by Google's
 * GSI library delivering it; we only read the claims.
 * @param {string} token
 * @returns {Object|null}
 */
function decodeJwtPayload(token) {
    try {
        const b64 = token.split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
        const bytes = Uint8Array.from(atob(b64), c => c.charCodeAt(0));
        return JSON.parse(new TextDecoder().decode(bytes));
    } catch {
        return null;
    }
}

/**
 * True only for a verified, unexpired token issued to this app for an ALLOWED_DOMAIN account.
 * @param {Object|null} claims
 */
function isAllowedAccount(claims) {
    if (!claims) return false;
    const email = String(claims.email || '').toLowerCase();
    return claims.aud === AUTH.GOOGLE_CLIENT_ID
        && claims.email_verified === true
        && claims.hd === AUTH.ALLOWED_DOMAIN
        && email.endsWith('@' + AUTH.ALLOWED_DOMAIN)
        && claims.exp * 1000 > Date.now();
}

/** Show the signed-in user's initials in the header; click to sign out. */
function showSignedInUser(user) {
    const pic = document.querySelector('.profile-pic');
    if (!pic) return;
    const initials = String(user.name || user.email)
        .split(/[\s@.]+/).filter(Boolean).slice(0, 2)
        .map(s => s[0].toUpperCase()).join('');
    pic.innerText = initials;
    pic.title = `${user.email} (click to sign out)`;
    pic.classList.add('signed-in');
    pic.addEventListener('click', () => {
        if (!confirm(`Sign out ${user.email}?`)) return;
        sessionStorage.removeItem(AUTH_SESSION_KEY);
        if (window.google?.accounts?.id) google.accounts.id.disableAutoSelect();
        location.reload();
    });
}

function initAuth() {
    const overlay = document.getElementById('login-overlay');
    const error = document.getElementById('login-error');

    const enterDashboard = (user) => {
        overlay.classList.add('hidden');
        showSignedInUser(user);
        loadLocalExcel();
    };

    const showError = (msg) => {
        error.innerText = msg;
        error.style.display = 'block';
    };

    try {
        // Reuse this tab's session only while its ID token is still valid (~1h);
        // after that, GSI auto-select signs the user back in (and logs a new visit).
        const saved = JSON.parse(sessionStorage.getItem(AUTH_SESSION_KEY) || 'null');
        if (saved && String(saved.email).toLowerCase().endsWith('@' + AUTH.ALLOWED_DOMAIN)
            && isAllowedAccount(decodeJwtPayload(saved.idToken || ''))) {
            enterDashboard(saved);
            renderRecentVisitors(saved.idToken);
            return;
        }
    } catch { /* fall through to sign-in */ }

    const handleCredential = (response) => {
        const claims = decodeJwtPayload(response.credential);
        if (!isAllowedAccount(claims)) {
            if (window.google?.accounts?.id) google.accounts.id.disableAutoSelect();
            showError(`Access is limited to @${AUTH.ALLOWED_DOMAIN} accounts.` +
                (claims?.email ? ` (${claims.email} is not allowed)` : ''));
            return;
        }
        const user = { email: claims.email, name: claims.name || '', idToken: response.credential };
        sessionStorage.setItem(AUTH_SESSION_KEY, JSON.stringify(user));
        enterDashboard(user);
        recordLogin(response.credential).then(() => renderRecentVisitors(response.credential));
    };

    // The GSI script loads async; wait until it is ready.
    const startedAt = Date.now();
    const initGoogle = () => {
        if (!window.google?.accounts?.id) {
            if (Date.now() - startedAt > 10000) {
                showError('Could not load Google Sign-In. Check your network and refresh.');
                return;
            }
            setTimeout(initGoogle, 100);
            return;
        }
        google.accounts.id.initialize({
            client_id: AUTH.GOOGLE_CLIENT_ID,
            callback: handleCredential,
            hd: AUTH.ALLOWED_DOMAIN,
            auto_select: true,
        });
        google.accounts.id.renderButton(document.getElementById('google-signin-btn'), {
            theme: 'outline', size: 'large', text: 'signin_with', shape: 'rectangular', width: 280,
        });
        google.accounts.id.prompt();
    };
    initGoogle();
}

window.addEventListener('load', () => {
    initDraggablePopups();
    initAuth();
    const refreshBtn = document.getElementById('refresh-btn');
    if (refreshBtn) refreshBtn.addEventListener('click', loadLocalExcel);
});

searchInput.addEventListener('input', (e) => {
    if (currentTab) {
        const activeSubSpan = document.querySelector('.nav-sublist .sub-item.active span');
        const country = activeSubSpan ? activeSubSpan.innerText : null;
        renderTableData(e.target.value, country === 'All' ? null : country);
    }
});

/** Handle filter-country-change events dispatched from views.js */
window.addEventListener('filter-country-change', (e) => {
    renderTableData(e.detail.searchTerm || '', e.detail.country);
});