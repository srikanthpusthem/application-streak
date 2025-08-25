import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  BarChart,
  Bar,
  XAxis,
  YAxis,
  Tooltip,
  ResponsiveContainer,
  Legend,
  ReferenceLine,
} from "recharts";

/**
 * App & DM Streak Counter — Apple‑style ✨
 * ----------------------------------------------------
 * Additions in this version
 *  - Goals: set DAILY & WEEKLY targets for Apps & DMs
 *  - Celebrations: confetti + subtle trophy toast on hitting goals/milestones
 *  - Progress rings for Today + Weekly progress (clean, minimal)
 *  - Polished UI (glass, soft shadows, tighter spacing)
 *  - Manual Sync + Last Synced time + Connection Test (status dot)
 *
 * Google Sheets Setup (fast + no OAuth):
 *  1) Create a Google Sheet with header row: Date | Applications | DMs
 *  2) Extensions → Apps Script → paste the code below, deploy as Web app (Anyone with link)
 *  3) Put the Web App URL into SHEETS_ENDPOINT below
 *  4) Use “Save to Sheets” / “Sync from Sheets”
 *
 * Apps Script (copy/paste into Script Editor):
 *    const SHEET_NAME = 'Sheet1';
 *    
 *    function doGet() {
 *      try {
 *        const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
 *        const values = sheet.getDataRange().getValues();
 *        const rows = values.slice(1).map(r => ({ 
 *          date: r[0], 
 *          applications: Number(r[1]||0), 
 *          dms: Number(r[2]||0) 
 *        }));
 *        
 *        const output = ContentService.createTextOutput(JSON.stringify({ rows }))
 *          .setMimeType(ContentService.MimeType.JSON);
 *        
 *        // Add CORS headers
 *        return output;
 *      } catch (error) {
 *        return ContentService.createTextOutput(JSON.stringify({ error: error.toString() }))
 *          .setMimeType(ContentService.MimeType.JSON);
 *      }
 *    }
 *    
 *    function doPost(e) {
 *      try {
 *        const body = JSON.parse(e.postData.contents);
 *        const date = String(body.date).slice(0,10);
 *        const apps = Number(body.applications || 0);
 *        const dms  = Number(body.dms || 0);
 *        
 *        const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
 *        const values = sheet.getDataRange().getValues(); // includes header row
 *        
 *        function norm(v) {
 *          return (typeof v === 'string')
 *            ? v.slice(0,10)
 *            : Utilities.formatDate(new Date(v), Session.getScriptTimeZone(), 'yyyy-MM-dd');
 *        }
 *        
 *        let targetRow = -1; // 1-indexed in Sheets
 *        for (let i = 1; i < values.length; i++) { // start at 1 to skip header
 *          if (norm(values[i][0]) === date) { targetRow = i + 1; break; }
 *        }
 *        
 *        if (targetRow > 1) {
 *          sheet.getRange(targetRow, 1, 1, 3).setValues([[date, apps, dms]]); // overwrite
 *        } else {
 *          sheet.appendRow([date, apps, dms]); // first time for this date
 *        }
 *        
 *        return ContentService.createTextOutput(JSON.stringify({ ok: true, upserted: true }))
 *          .setMimeType(ContentService.MimeType.JSON);
 *      } catch (error) {
 *        return ContentService.createTextOutput(JSON.stringify({ error: error.toString() }))
 *          .setMimeType(ContentService.MimeType.JSON);
 *      }
 *    }
 */

/**
 * Tailwind v4 + PostCSS setup (important if you see plugin errors)
 * ----------------------------------------------------------------
 * If your dev server shows:
 *   "It looks like you're trying to use `tailwindcss` directly as a PostCSS plugin..."
 * you are on Tailwind v4. Fix by installing the new PostCSS plugin and updating config:
 *
 *   npm i -D @tailwindcss/postcss
 *
 * postcss.config.js →
 *   export default { plugins: { "@tailwindcss/postcss": {} } }
 *
 * src/index.css → replace v3 directives with v4 import:
 *   @import "tailwindcss";
 *
 * (You no longer need to list `autoprefixer` here — it's bundled.)
 */

// ==== Configure this if using Google Sheets (Apps Script Web App URL) ====
const SHEETS_ENDPOINT = "https://script.google.com/macros/s/AKfycbwat__pP_f4YH5aO5H0rdAo0ng_3mG_fvMoFpK_K0dH7wz1-TmSFcjlXupuE2wBJh2p/exec"; // e.g., "https://script.google.com/macros/s/.../exec"

// ==== Helpers ====
const fmtDate = (d) => {
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  const dd = String(d.getDate()).padStart(2, "0");
  return `${yyyy}-${mm}-${dd}`;
};

function formatLastSynced(ts) {
  try {
    const d = new Date(ts);
    if (isNaN(d)) return "—";
    return d.toLocaleString([], { hour: "numeric", minute: "2-digit" });
  } catch {
    return "—";
  }
}

function getLastNDates(n) {
  const dates = [];
  const today = new Date();
  for (let i = n - 1; i >= 0; i--) {
    const d = new Date(today);
    d.setDate(today.getDate() - i);
    dates.push(fmtDate(d));
  }
  return dates;
}

function startOfWeek(date) {
  // Monday-start week (ISO). Change to 0 for Sunday-start if you prefer.
  const d = new Date(date);
  const day = (d.getDay() + 6) % 7; // 0..6 (Mon..Sun)
  d.setDate(d.getDate() - day);
  d.setHours(0, 0, 0, 0);
  return d;
}

function datesThisWeek() {
  const start = startOfWeek(new Date());
  const out = [];
  for (let i = 0; i < 7; i++) {
    const d = new Date(start);
    d.setDate(start.getDate() + i);
    out.push(fmtDate(d));
  }
  return out;
}

function calcStreak(history, key) {
  let streak = 0;
  let day = new Date();
  while (true) {
    const ds = fmtDate(day);
    const rec = history[ds];
    const v = rec ? Number(rec[key] || 0) : 0;
    if (v > 0) {
      streak += 1;
      day.setDate(day.getDate() - 1);
    } else {
      break;
    }
  }
  return streak;
}

// Merge helper (pure) — used by sync + tested below
function mergeRows(history, rows) {
  const merged = { ...history };
  (rows || []).forEach((r) => {
    const ds = typeof r.date === "string" ? r.date.slice(0, 10) : fmtDate(new Date(r.date));
    merged[ds] = {
      applications: Number(r.applications || 0),
      dms: Number(r.dms || 0),
    };
  });
  return merged;
}

// ==== Storage ====
const LS_KEY = "app_dm_history_v1";
const GOALS_KEY = "app_dm_goals_v1";
const CELEB_KEY = "app_dm_celebrated_v1";
const LASTSYNC_KEY = "app_dm_last_synced_v1";

function loadLocal(key, fallback) {
  try {
    const raw = localStorage.getItem(key);
    return raw ? JSON.parse(raw) : fallback;
  } catch (e) {
    return fallback;
  }
}
function saveLocal(key, value) {
  localStorage.setItem(key, JSON.stringify(value));
}

// ==== DEV: quick self-tests (non-blocking, logs to console) ====
function runSelfTests() {
  try {
    const assert = (cond, name) => {
      if (!cond) console.error("TEST FAIL:", name);
      else console.debug("TEST PASS:", name);
    };

    // fmtDate
    assert(fmtDate(new Date(2025, 0, 2)) === "2025-01-02", "fmtDate formats YYYY-MM-DD");

    // datesThisWeek
    const week = datesThisWeek();
    assert(Array.isArray(week) && week.length === 7, "datesThisWeek returns 7 days");
    assert(week.includes(fmtDate(new Date())), "datesThisWeek contains today");

    // calcStreak for today and yesterday
    const today = fmtDate(new Date());
    const y = new Date();
    y.setDate(y.getDate() - 1);
    const yesterday = fmtDate(y);
    const hist = { [yesterday]: { applications: 1, dms: 0 }, [today]: { applications: 2, dms: 3 } };
    const s = calcStreak(hist, "applications");
    assert(s >= 1, "calcStreak counts today when > 0");

    // formatLastSynced
    const ts = new Date("2025-01-02T10:05:00Z").toISOString();
    const shown = formatLastSynced(ts);
    assert(typeof shown === "string" && shown.length > 0, "formatLastSynced returns printable time");

    // mergeRows
    const base = { "2025-01-01": { applications: 1, dms: 1 } };
    const rows = [
      { date: "2025-01-01", applications: 2, dms: 0 }, // overwrite
      { date: "2025-01-03", applications: 5, dms: 7 }, // new
    ];
    const merged = mergeRows(base, rows);
    assert(merged["2025-01-01"].applications === 2 && merged["2025-01-01"].dms === 0, "mergeRows overwrites existing");
    assert(merged["2025-01-03"].applications === 5 && merged["2025-01-03"].dms === 7, "mergeRows adds new date");

    // NEW tests
    // calcStreak returns 0 when no data
    assert(calcStreak({}, "applications") === 0, "calcStreak empty history -> 0");
    // mergeRows tolerates undefined rows
    const merged2 = mergeRows({ A: { applications: 0, dms: 0 } }, undefined);
    assert(merged2.A && merged2.A.applications === 0, "mergeRows handles undefined rows");
    // startOfWeek is Monday (ISO)
    const wed = new Date("2025-01-15T12:00:00"); // Wednesday
    const monday = startOfWeek(wed);
    assert(monday.getDay() === 1, "startOfWeek returns Monday");
  } catch (e) {
    // never block UI
  }
}

// ==== Celebration (confetti + toast) ====
async function fireConfetti(intensity = 0.6) {
  try {
    const confetti = (await import("canvas-confetti")).default;
    const count = Math.round(200 * intensity);
    confetti({ particleCount: count, spread: 70, startVelocity: 45, origin: { y: 0.6 } });
    setTimeout(() => confetti({ particleCount: count, spread: 90, startVelocity: 55, origin: { x: 0.1, y: 0.7 } }), 180);
    setTimeout(() => confetti({ particleCount: count, spread: 90, startVelocity: 55, origin: { x: 0.9, y: 0.7 } }), 320);
  } catch {}
}

function Toast({ title, detail, onClose }) {
  return (
    <div className="fixed top-4 left-1/2 -translate-x-1/2 z-50">
      <div className="flex items-center gap-3 rounded-2xl border border-black/5 bg-white/80 backdrop-blur px-4 py-3 shadow-lg">
        <span className="text-2xl">🏆</span>
        <div>
          <div className="text-sm font-semibold tracking-tight">{title}</div>
          {detail && <div className="text-xs text-gray-500">{detail}</div>}
        </div>
        <button className="ml-2 text-xs px-2 py-1 rounded-lg bg-gray-100 hover:bg-gray-200" onClick={onClose}>
          Close
        </button>
      </div>
    </div>
  );
}

function Ring({ size = 84, stroke = 8, value = 0, target = 1, label }) {
  const pct = Math.max(0, Math.min(1, target ? value / target : 0));
  const r = (size - stroke) / 2;
  const c = 2 * Math.PI * r;
  const dash = c * pct;
  return (
    <div className="flex flex-col items-center">
      <svg width={size} height={size} className="drop-shadow-sm">
        <circle cx={size / 2} cy={size / 2} r={r} stroke="#e5e7eb" strokeWidth={stroke} fill="none" />
        <circle
          cx={size / 2}
          cy={size / 2}
          r={r}
          stroke="#111827"
          strokeLinecap="round"
          strokeWidth={stroke}
          fill="none"
          strokeDasharray={`${dash} ${c - dash}`}
          transform={`rotate(-90 ${size / 2} ${size / 2})`}
        />
        <text x="50%" y="50%" dominantBaseline="middle" textAnchor="middle" className="text-sm font-semibold fill-gray-800">
          {Math.round(pct * 100)}%
        </text>
      </svg>
      <div className="mt-1 text-xs text-gray-500">{label}</div>
    </div>
  );
}

export default function App() {
  const [history, setHistory] = useState(() => loadLocal(LS_KEY, {})); // {date: {applications, dms}}
  const [date, setDate] = useState(fmtDate(new Date()));
  const [toast, setToast] = useState(null);
  const [lastSynced, setLastSynced] = useState(() => loadLocal(LASTSYNC_KEY, null));
  const [isSyncing, setIsSyncing] = useState(false);
  const [connStatus, setConnStatus] = useState('unknown'); // 'ok' | 'fail' | 'unknown'
  const [isPinging, setIsPinging] = useState(false);

  const [goals, setGoals] = useState(() =>
    loadLocal(GOALS_KEY, { dailyApps: 10, dailyDMs: 5, weeklyApps: 50, weeklyDMs: 25 })
  );

  const [celebrated, setCelebrated] = useState(() =>
    loadLocal(CELEB_KEY, { daily: {}, weekly: {}, milestones: {} })
  );

  const today = date;
  const todayData = history[today] || { applications: 0, dms: 0 };
  const [apps, setApps] = useState(todayData.applications);
  const [dms, setDms] = useState(todayData.dms);

  // Ensure state matches selected date
  useEffect(() => {
    const rec = history[date] || { applications: 0, dms: 0 };
    setApps(rec.applications);
    setDms(rec.dms);
  }, [date, history]);

  // Persist counts on change
  useEffect(() => {
    setHistory((prev) => {
      const next = { ...prev, [date]: { applications: apps, dms } };
      saveLocal(LS_KEY, next);
      return next;
    });
  }, [apps, dms]);

  // Persist goals/celebrations
  useEffect(() => saveLocal(GOALS_KEY, goals), [goals]);
  useEffect(() => saveLocal(CELEB_KEY, celebrated), [celebrated]);

  useEffect(() => { runSelfTests(); }, []);

  const appsStreak = useMemo(() => calcStreak(history, "applications"), [history]);
  const dmsStreak = useMemo(() => calcStreak(history, "dms"), [history]);

  const last30 = useMemo(() => {
    const days = getLastNDates(30);
    return days.map((ds) => ({
      date: ds.slice(5),
      applications: Number(history[ds]?.applications || 0),
      dms: Number(history[ds]?.dms || 0),
    }));
  }, [history]);

  const totalApps = useMemo(
    () => Object.values(history).reduce((a, r) => a + Number(r.applications || 0), 0),
    [history]
  );
  const totalDms = useMemo(
    () => Object.values(history).reduce((a, r) => a + Number(r.dms || 0), 0),
    [history]
  );

  // Weekly sums
  const weekDays = datesThisWeek();
  const weekApps = weekDays.reduce((a, ds) => a + Number(history[ds]?.applications || 0), 0);
  const weekDMs = weekDays.reduce((a, ds) => a + Number(history[ds]?.dms || 0), 0);

  // ==== Auto sync & auto save ====
  // Sync once on load
  useEffect(() => {
    if (SHEETS_ENDPOINT) { syncFromSheets(); }
  }, []);

  // Refresh every 15 minutes
  useEffect(() => {
    if (!SHEETS_ENDPOINT) return;
    const id = setInterval(() => syncFromSheets(), 15 * 60 * 1000);
    return () => clearInterval(id);
  }, []);

  // Auto-save to Sheets when today's numbers change (debounced)
  useEffect(() => {
    if (!SHEETS_ENDPOINT) return;
    const id = setTimeout(() => { saveToSheets(); }, 2000);
    return () => clearTimeout(id);
  }, [date, apps, dms]);

  // ==== Celebrate when hitting goals / milestones ====
  const prevAppsRef = useRef(apps);
  const prevDMsRef = useRef(dms);

  useEffect(() => {
    const dailyKey = today;
    // Daily Apps goal
    if (
      apps >= goals.dailyApps && goals.dailyApps > 0 && !celebrated.daily?.[`${dailyKey}-apps`]
    ) {
      fireConfetti(0.8);
      setToast({ title: "Daily Applications goal reached!", detail: `${apps}/${goals.dailyApps}` });
      setCelebrated((c) => ({ ...c, daily: { ...c.daily, [`${dailyKey}-apps`]: true } }));
    }
    // Daily DMs goal
    if (
      dms >= goals.dailyDMs && goals.dailyDMs > 0 && !celebrated.daily?.[`${dailyKey}-dms`]
    ) {
      fireConfetti(0.8);
      setToast({ title: "Daily DMs goal reached!", detail: `${dms}/${goals.dailyDMs}` });
      setCelebrated((c) => ({ ...c, daily: { ...c.daily, [`${dailyKey}-dms`]: true } }));
    }

    // Weekly goals
    const weekId = weekDays[0];
    if (weekApps >= goals.weeklyApps && goals.weeklyApps > 0 && !celebrated.weekly?.[`${weekId}-apps`]) {
      fireConfetti(1);
      setToast({ title: "Weekly Applications target smashed!", detail: `${weekApps}/${goals.weeklyApps}` });
      setCelebrated((c) => ({ ...c, weekly: { ...c.weekly, [`${weekId}-apps`]: true } }));
    }
    if (weekDMs >= goals.weeklyDMs && goals.weeklyDMs > 0 && !celebrated.weekly?.[`${weekId}-dms`]) {
      fireConfetti(1);
      setToast({ title: "Weekly DMs target smashed!", detail: `${weekDMs}/${goals.weeklyDMs}` });
      setCelebrated((c) => ({ ...c, weekly: { ...c.weekly, [`${weekId}-dms`]: true } }));
    }

    // Milestones on totals
    const appMilestones = [10, 25, 50, 100, 250, 500];
    const dmMilestones = [5, 20, 50, 100, 250];
    const crossed = (total, arr, prefix) => arr.find((m) => total >= m && !celebrated.milestones?.[`${prefix}-${m}`]);

    const appCross = crossed(totalApps, appMilestones, "apps");
    if (appCross) {
      fireConfetti(0.9);
      setToast({ title: `Milestone: ${appCross} total applications!` });
      setCelebrated((c) => ({ ...c, milestones: { ...c.milestones, [`apps-${appCross}`]: true } }));
    }

    const dmCross = crossed(totalDms, dmMilestones, "dms");
    if (dmCross) {
      fireConfetti(0.9);
      setToast({ title: `Milestone: ${dmCross} total DMs!` });
      setCelebrated((c) => ({ ...c, milestones: { ...c.milestones, [`dms-${dmCross}`]: true } }));
    }

    prevAppsRef.current = apps;
    prevDMsRef.current = dms;
  }, [apps, dms, goals, totalApps, totalDms, weekApps, weekDMs]);

  // ==== Sheets sync (Apps Script endpoint) ====
  async function saveToSheets() {
    if (!SHEETS_ENDPOINT) {
      alert("Set SHEETS_ENDPOINT in the source first.");
      return;
    }
    try {
      console.log('Saving to Sheets:', { date, applications: apps, dms });
      console.log('SHEETS_ENDPOINT:', SHEETS_ENDPOINT);
      
      // Try POST first
      console.log('Attempting POST request...');
      
      const res = await fetch(SHEETS_ENDPOINT, {
        method: "POST",
        headers: { 
          "Content-Type": "application/json",
          "Accept": "application/json"
        },
        body: JSON.stringify({ date, applications: apps, dms }),
        mode: 'cors',
      });
      
      const text = await res.text();
      console.log('POST Response status:', res.status);
      console.log('POST Response text:', text);
      
      let json = null;
      try { 
        json = JSON.parse(text); 
      } catch (parseError) {
        console.error('JSON parse error:', parseError);
      }

      if (res.ok && json && json.ok === true) {
        const ts = new Date().toISOString();
        setLastSynced(ts);
        saveLocal(LASTSYNC_KEY, ts);
        setConnStatus('ok');
        alert("Saved to Google Sheets ✅");
        return;
      }

      // If POST failed, try GET fallback
      console.log('POST failed, trying GET fallback...');
      throw new Error('POST failed, attempting GET fallback');
      
    } catch (e) {
      console.error("POST request failed:", e);
      
      // Fallback: Use GET request with parameters (CORS workaround)
      try {
        console.log('Trying GET fallback method...');
        const params = new URLSearchParams({
          method: 'POST',
          date,
          applications: apps.toString(),
          dms: dms.toString()
        });
        const getUrl = `${SHEETS_ENDPOINT}?${params.toString()}`;
        console.log('GET fallback URL:', getUrl);
        
        const fallbackRes = await fetch(getUrl);
        const fallbackText = await fallbackRes.text();
        console.log('GET fallback response:', fallbackText);
        
        let fallbackJson = null;
        try { 
          fallbackJson = JSON.parse(fallbackText); 
        } catch (parseError) {
          console.error('GET fallback JSON parse error:', parseError);
        }
        
        if (fallbackRes.ok && fallbackJson && fallbackJson.ok === true) {
          const ts = new Date().toISOString();
          setLastSynced(ts);
          saveLocal(LASTSYNC_KEY, ts);
          setConnStatus('ok');
          alert("Saved to Google Sheets ✅ (via GET fallback)");
          return;
        }
        
        throw new Error('Both POST and GET fallback failed');
        
      } catch (fallbackError) {
        console.error("GET fallback also failed:", fallbackError);
        setConnStatus('fail');
        alert(`Both save methods failed. Check console for details. Error: ${e?.message || 'Unknown error'}`);
      }
    }
  }

  async function syncFromSheets() {
    if (!SHEETS_ENDPOINT) {
      alert("Set SHEETS_ENDPOINT in the source first.");
      return;
    }
    try {
      setIsSyncing(true);
      console.log('Syncing from Sheets...');
      
      const res = await fetch(SHEETS_ENDPOINT);
      const text = await res.text();
      console.log('Sync response status:', res.status);
      console.log('Sync response text:', text);
      
      let json = null;
      try { 
        json = JSON.parse(text); 
      } catch (parseError) {
        console.error('JSON parse error during sync:', parseError);
      }
      
      if (json && Array.isArray(json.rows)) {
        console.log('Received rows:', json.rows);
        const merged = mergeRows(history, json.rows);
        setHistory(merged);
        saveLocal(LS_KEY, merged);
        const ts = new Date().toISOString();
        setLastSynced(ts);
        saveLocal(LASTSYNC_KEY, ts);
        setConnStatus('ok');
        alert("Synced from Google Sheets ✅");
      } else {
        console.warn('Unexpected Sheets response snippet:', text.slice(0, 200));
        setConnStatus('fail');
        if (json && json.error) {
          alert(`Apps Script error during sync: ${json.error}`);
        } else {
          alert("Unexpected response — check your Apps Script and console for details.");
        }
      }
    } catch (e) {
      console.error("Network error during sync:", e);
      setConnStatus('fail');
      alert(`Network error while syncing from Sheets: ${e?.message || 'Unknown error'}`);
    } finally {
      setIsSyncing(false);
    }
  }

  async function pingSheets() {
    if (!SHEETS_ENDPOINT) { alert('Set SHEETS_ENDPOINT in the source first.'); return; }
    setIsPinging(true);
    try {
      console.log('Testing GET request to:', SHEETS_ENDPOINT);
      const res = await fetch(SHEETS_ENDPOINT);
      const text = await res.text();
      console.log('GET Response status:', res.status);
      console.log('GET Response text:', text.slice(0, 500));
      
      let json = null;
      try { 
        json = JSON.parse(text); 
      } catch (parseError) {
        console.error('JSON parse error during ping:', parseError);
      }
      
      if (res.ok && json && Array.isArray(json.rows)) {
        setConnStatus('ok');
        alert(`Sheets connected ✅ (rows: ${json.rows.length})`);
        
        // Now test POST
        console.log('Testing POST request...');
        const testData = { date: '2025-08-25', applications: 999, dms: 888 };
        const postRes = await fetch(SHEETS_ENDPOINT, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(testData)
        });
        const postText = await postRes.text();
        console.log('POST Response status:', postRes.status);
        console.log('POST Response text:', postText.slice(0, 500));
        
        if (postRes.ok) {
          alert('✅ Both GET and POST work! Check your sheet for test data (999 apps, 888 DMs)');
        } else {
          alert(`❌ GET works but POST failed (${postRes.status}). Check console for details.`);
        }
      } else {
        console.warn('Ping response snippet:', text.slice(0, 200));
        setConnStatus('fail');
        alert(`Sheets ping failed — got ${res.status}. Check deployment access (Web app: Anyone).`);
      }
    } catch (e) {
      console.error('Network error during ping:', e);
      setConnStatus('fail');
      alert(`Network error while pinging Sheets: ${e?.message || 'Unknown error'}`);
    } finally {
      setIsPinging(false);
    }
  }

  // ==== UI bits ====
  function Counter({ label, value, setValue, hint }) {
    return (
      <div className="flex flex-col gap-2 rounded-2xl bg-white/70 backdrop-blur p-4 shadow-sm border border-black/5">
        <div className="flex items-baseline justify-between">
          <span className="text-sm text-gray-500 tracking-wide">{label}</span>
          {hint && <span className="text-xs text-gray-400">{hint}</span>}
        </div>
        <div className="flex items-center justify-between">
          <div className="text-5xl font-semibold tabular-nums">{value}</div>
          <div className="flex gap-2">
            <button
              className="px-3 py-2 rounded-xl bg-gray-100 hover:bg-gray-200 active:scale-[0.98] transition"
              onClick={() => setValue(Math.max(0, value - 1))}
            >
              −1
            </button>
            <button
              className="px-3 py-2 rounded-xl bg-gray-100 hover:bg-gray-200 active:scale-[0.98] transition"
              onClick={() => setValue(value + 1)}
            >
              +1
            </button>
            <button
              className="px-3 py-2 rounded-xl bg-gray-100 hover:bg-gray-200 active:scale-[0.98] transition"
              onClick={() => setValue(0)}
            >
              Reset
            </button>
          </div>
        </div>
      </div>
    );
  }

  function GoalsCard() {
    return (
      <div className="rounded-2xl bg-white/70 backdrop-blur p-4 shadow-sm border border-black/5">
        <div className="flex items-center justify-between mb-2">
          <h2 className="text-base font-medium">Goals</h2>
          <span className="text-xs text-gray-500">Daily & Weekly targets</span>
        </div>
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
          <div>
            <div className="text-xs font-medium text-gray-500 mb-1">Daily</div>
            <div className="grid grid-cols-2 gap-2">
              <label className="text-xs text-gray-500">Apps
                <input type="number" className="mt-1 w-full px-2 py-1 rounded-lg bg-gray-100 border border-black/5"
                  value={goals.dailyApps} min={0}
                  onChange={(e) => setGoals({ ...goals, dailyApps: Number(e.target.value) })} />
              </label>
              <label className="text-xs text-gray-500">DMs
                <input type="number" className="mt-1 w-full px-2 py-1 rounded-lg bg-gray-100 border border-black/5"
                  value={goals.dailyDMs} min={0}
                  onChange={(e) => setGoals({ ...goals, dailyDMs: Number(e.target.value) })} />
              </label>
            </div>
          </div>
          <div>
            <div className="text-xs font-medium text-gray-500 mb-1">Weekly</div>
            <div className="grid grid-cols-2 gap-2">
              <label className="text-xs text-gray-500">Apps
                <input type="number" className="mt-1 w-full px-2 py-1 rounded-lg bg-gray-100 border border-black/5"
                  value={goals.weeklyApps} min={0}
                  onChange={(e) => setGoals({ ...goals, weeklyApps: Number(e.target.value) })} />
              </label>
              <label className="text-xs text-gray-500">DMs
                <input type="number" className="mt-1 w-full px-2 py-1 rounded-lg bg-gray-100 border border-black/5"
                  value={goals.weeklyDMs} min={0}
                  onChange={(e) => setGoals({ ...goals, weeklyDMs: Number(e.target.value) })} />
              </label>
            </div>
          </div>
        </div>
        <div className="mt-3 grid grid-cols-2 gap-4">
          <Ring value={apps} target={goals.dailyApps} label="Today Apps" />
          <Ring value={dms} target={goals.dailyDMs} label="Today DMs" />
          <Ring value={weekApps} target={goals.weeklyApps} label="Week Apps" />
          <Ring value={weekDMs} target={goals.weeklyDMs} label="Week DMs" />
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-[radial-gradient(ellipse_at_top,_#f8fafc,_#ffffff)] text-gray-900">
      {toast && <Toast title={toast.title} detail={toast.detail} onClose={() => setToast(null)} />}

      {/* Top Nav */}
      <header className="sticky top-0 z-10 backdrop-blur bg-white/70 border-b border-black/5">
        <div className="mx-auto max-w-5xl px-4 py-3 flex items-center justify-between">
          <div className="flex items-center gap-2">
            <div className="h-6 w-6 rounded-xl bg-black/90" />
            <span className="font-medium tracking-tight">Focus — Applications & DMs</span>
          </div>
          <div className="flex items-center gap-3 text-sm">
            <input
              className="px-2 py-1 rounded-lg bg-gray-100 border border-black/5"
              type="date"
              value={date}
              onChange={(e) => setDate(e.target.value)}
            />
            <button
              className="px-3 py-1.5 rounded-lg bg-gray-900 text-white hover:bg-black"
              onClick={saveToSheets}
              title="Append today's row to Google Sheets"
            >
              Save to Sheets
            </button>
            <button
              className="px-3 py-1.5 rounded-lg bg-gray-100 hover:bg-gray-200 disabled:opacity-60"
              onClick={syncFromSheets}
              disabled={isSyncing}
              title="Pull all rows from Google Sheets"
            >
              {isSyncing ? 'Syncing…' : 'Sync now'}
            </button>
            <button
              className="px-2 py-1.5 rounded-lg bg-gray-100 hover:bg-gray-200 disabled:opacity-60"
              onClick={pingSheets}
              disabled={isPinging}
              title="Test connection to Google Sheets"
            >
              {isPinging ? 'Pinging…' : 'Test'}
            </button>
            <button
              className="px-2 py-1.5 rounded-lg bg-blue-100 hover:bg-blue-200 text-xs"
              onClick={() => {
                if (SHEETS_ENDPOINT) {
                  window.open(SHEETS_ENDPOINT, '_blank');
                } else {
                  alert('No SHEETS_ENDPOINT configured');
                }
              }}
              title="Open Google Apps Script URL in new tab"
            >
              Open URL
            </button>
            <span className="hidden sm:flex items-center gap-2 text-xs text-gray-500" title={lastSynced ? new Date(lastSynced).toString() : 'Not yet synced'}>
              <span className={`inline-block h-2 w-2 rounded-full ${connStatus==='ok'?'bg-green-500':connStatus==='fail'?'bg-red-500':'bg-gray-300'}`}></span>
              <span>Last synced: {lastSynced ? formatLastSynced(lastSynced) : '—'}</span>
            </span>
            <button
              className="px-2 py-1.5 rounded-lg bg-blue-100 hover:bg-blue-200 text-xs"
              onClick={() => {
                if (SHEETS_ENDPOINT) {
                  window.open(SHEETS_ENDPOINT, '_blank');
                } else {
                  alert('No SHEETS_ENDPOINT configured');
                }
              }}
              title="Open Google Apps Script URL in new tab"
            >
              Open URL
            </button>
          </div>
        </div>
      </header>

      {/* Hero / Today Summary */}
      <main className="mx-auto max-w-5xl px-4 py-8">
        <section className="grid grid-cols-1 md:grid-cols-3 gap-4">
          <div className="col-span-2 grid grid-cols-1 sm:grid-cols-2 gap-4">
            <Counter label="Applications (today)" value={apps} setValue={setApps} hint="Tap +1 as you apply" />
            <Counter label="Recruiter DMs (today)" value={dms} setValue={setDms} hint="Track outreach habit" />
          </div>

          {/* KPI Card */}
          <div className="rounded-2xl bg-white/70 backdrop-blur p-4 shadow-sm border border-black/5 flex flex-col gap-4">
            <div className="text-sm text-gray-500">Today</div>
            <div className="grid grid-cols-2 gap-4">
              <div>
                <div className="text-4xl font-semibold tabular-nums">{apps}</div>
                <div className="text-xs text-gray-500">Applications</div>
              </div>
              <div>
                <div className="text-4xl font-semibold tabular-nums">{dms}</div>
                <div className="text-xs text-gray-500">DMs</div>
              </div>
              <div>
                <div className="text-3xl font-semibold tabular-nums">{appsStreak}</div>
                <div className="text-xs text-gray-500">Apps Streak (days)</div>
              </div>
              <div>
                <div className="text-3xl font-semibold tabular-nums">{dmsStreak}</div>
                <div className="text-xs text-gray-500">DMs Streak (days)</div>
              </div>
            </div>
            <div className="mt-1 border-t border-black/5 pt-3 grid grid-cols-2 gap-4">
              <div>
                <div className="text-lg font-semibold tabular-nums">{totalApps}</div>
                <div className="text-xs text-gray-500">Total Applications</div>
              </div>
              <div>
                <div className="text-lg font-semibold tabular-nums">{totalDms}</div>
                <div className="text-xs text-gray-500">Total DMs</div>
              </div>
            </div>
          </div>
        </section>

        {/* Goals + Progress Rings */}
        <section className="mt-8">
          <GoalsCard />
        </section>

        {/* Graph */}
        <section className="mt-8 rounded-2xl bg-white/70 backdrop-blur p-4 shadow-sm border border-black/5">
          <div className="flex items-baseline justify-between mb-2">
            <h2 className="text-base font-medium">Last 30 Days — Activity</h2>
            <span className="text-xs text-gray-500">Bars show per‑day counts for Applications and DMs</span>
          </div>
          <div className="h-72">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={last30} margin={{ top: 10, right: 10, left: 0, bottom: 0 }}>
                <XAxis dataKey="date" tick={{ fontSize: 10 }} interval={2} />
                <YAxis allowDecimals={false} />
                <Tooltip formatter={(v) => [v, "Count"]} />
                <Legend />
                <ReferenceLine y={0} />
                <Bar dataKey="applications" fill="#111827" radius={[6, 6, 0, 0]} />
                <Bar dataKey="dms" fill="#6b7280" radius={[6, 6, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </section>

        {/* History / Backfill */}
        <section className="mt-8 grid grid-cols-1 lg:grid-cols-3 gap-4">
          <div className="lg:col-span-2 rounded-2xl bg-white/70 backdrop-blur p-4 shadow-sm border border-black/5">
            <div className="flex items-baseline justify-between mb-2">
              <h2 className="text-base font-medium">History</h2>
              <span className="text-xs text-gray-500">Scroll to review & edit</span>
            </div>
            <div className="max-h-72 overflow-auto rounded-xl border border-black/5">
              <table className="min-w-full text-sm">
                <thead className="bg-gray-50 sticky top-0">
                  <tr>
                    <th className="text-left p-2">Date</th>
                    <th className="text-right p-2">Applications</th>
                    <th className="text-right p-2">DMs</th>
                    <th className="p-2"></th>
                  </tr>
                </thead>
                <tbody>
                  {Object.keys(history)
                    .sort((a, b) => (a < b ? 1 : -1))
                    .map((ds) => (
                      <tr key={ds} className="odd:bg-white even:bg-gray-50/60">
                        <td className="p-2 font-medium">{ds}</td>
                        <td className="p-2 text-right tabular-nums">{history[ds].applications}</td>
                        <td className="p-2 text-right tabular-nums">{history[ds].dms}</td>
                        <td className="p-2 text-right">
                          <button
                            className="text-xs px-2 py-1 rounded-lg bg-gray-100 hover:bg-gray-200"
                            onClick={() => {
                              const a = prompt("Applications for " + ds, String(history[ds].applications));
                              const d = prompt("DMs for " + ds, String(history[ds].dms));
                              if (a === null || d === null) return;
                              const merged = {
                                ...history,
                                [ds]: { applications: Number(a) || 0, dms: Number(d) || 0 },
                              };
                              setHistory(merged);
                              saveLocal(LS_KEY, merged);
                            }}
                          >
                            Edit
                          </button>
                        </td>
                      </tr>
                    ))}
                </tbody>
              </table>
            </div>
          </div>

          {/* How‑to / Config */}
          <div className="rounded-2xl bg-white/70 backdrop-blur p-4 shadow-sm border border-black/5">
            <h2 className="text-base font-medium mb-2">Google Sheets (optional)</h2>
            <ol className="list-decimal list-inside text-sm text-gray-700 space-y-2">
              <li>Create a Sheet with headers: <code>Date | Applications | DMs</code>.</li>
              <li>Open <span className="font-medium">Extensions → Apps Script</span>, paste the script in the top comment.</li>
              <li>Deploy → <span className="font-medium">Web app</span> → Execute as you → Who has access: Anyone.</li>
              <li>Copy the Web app URL and set <code>SHEETS_ENDPOINT</code> at the top of this file.</li>
            </ol>
            <div className="mt-3 text-xs text-gray-500">
              Tip: If you want OAuth + direct Sheets API instead, replace <code>saveToSheets</code> & <code>syncFromSheets</code> with googleapis client logic.
            </div>
          </div>
        </section>

        {/* Footer */}
        <footer className="py-10 text-center text-xs text-gray-400">
          Built for focused job‑hunting. Smash goals, celebrate, repeat. 🏁
        </footer>
      </main>
    </div>
  );
}
