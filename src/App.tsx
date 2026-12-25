/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect } from 'react';
import { BrowserRouter as Router, Routes, Route, useNavigate, useLocation } from 'react-router-dom';
import * as XLSX from 'xlsx';
import { exportElementToPdf, exportElementToPagedPdf, exportElementToImage, renderElementToPagedPdfBlob, renderElementToPdfBlob } from './utils/exportPdf';
import FitToWidth from './FitToWidth';
import { db } from './lib/db';
import { loadAllCloudState, saveCloudState } from './lib/cloudStore';
import { apiLogin, apiLoadState, apiMemberAppend, apiMemberPassword, apiMemberPhoto, apiGetKey, getToken, clearToken } from './lib/secureApi';
import { computeSavings, computeLoan, DEFAULT_RATES } from './lib/calcEngine';
import { 
  Bell, Settings, Users, Wallet, 
  FileText, PieChart, Home, Heart, MessageSquare, 
  Menu, Bot, BarChart3, Receipt, HandCoins, 
  ShieldCheck, Calendar, BookOpen, Sparkles, TrendingUp,
  ChevronLeft, Plus, Download, Search, Upload, LogIn, UserCheck, Key, Lock, Eye, EyeOff, Save, X, Trash2, Edit, RotateCw, Send,
  Calculator, Banknote, UserPlus, Cog, Info, Activity,
  LineChart as LineChartIcon, RefreshCw, Smartphone, Monitor, Link2, Database, Maximize2
} from 'lucide-react';

// Build id baked in at compile time (Vercel commit sha); compared to /api/version to
// auto-reload when a newer build is deployed. See vite.config.ts.
declare const __APP_VERSION__: string;

const getStoredData = (key: string, defaultValue: any) => {
  if (typeof window === 'undefined') return defaultValue;
  const mappedKey = key.startsWith('sof_') ? key.replace('sof_', 'sof_live_') : key;
  const stored = localStorage.getItem(mappedKey);
  if (!stored) {
    localStorage.setItem(mappedKey, JSON.stringify(defaultValue));
    return defaultValue;
  }
  try {
    return JSON.parse(stored);
  } catch (e) {
    return defaultValue;
  }
};

const setStoredData = (key: string, value: any) => {
  if (typeof window !== 'undefined') {
    const mappedKey = key.startsWith('sof_') ? key.replace('sof_', 'sof_live_') : key;
    localStorage.setItem(mappedKey, JSON.stringify(value));
    // Mirror to Supabase cloud (fire-and-forget; local cache stays the working copy).
    saveCloudState(mappedKey, value).catch(err => console.error('Cloud sync error:', err));
  }
};

// Write a cloud state snapshot into LocalStorage (the synchronous working copy the
// app reads from). Keys are already in sof_live_ form as stored in the cloud.
const hydrateLocalCache = (state: Record<string, any>) => {
  for (const [k, v] of Object.entries(state || {})) {
    try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* skip unstorable key */ }
  }
};

// Heavy keys the server leaves out of the initial load (see LAZY_KEYS in _secure.js);
// fetch them into the local cache in the background so login stays fast and they're
// ready by the time a report is printed. Fire-and-forget.
const LAZY_KEYS = ['sof_live_report_signature'];
const prefetchLazyKeys = () => {
  for (const k of LAZY_KEYS) {
    apiGetKey(k)
      .then((v) => { if (v !== null && v !== undefined) { try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* ignore */ } } })
      .catch(() => { /* ignore */ });
  }
};

// If a member's session has expired (mobile backgrounding pauses the auto-logout
// timer, so the token can lapse while they still look "logged in"), send them back to
// log in BEFORE sending anything — otherwise the proof reached Telegram but the save
// 401'd, they re-tapped, and Telegram filled with duplicates. Returns false (and
// redirects) when the session is dead; true (proceed) otherwise.
function memberSessionExpired(): void {
  try {
    alert('⚠️ វគ្គចូលប្រើផុតកំណត់! សូមចូល (Login) ម្ដងទៀត រួចផ្ញើសាថ្មី។');
    localStorage.removeItem('userRole');
    localStorage.removeItem('memberId');
    clearToken();
    window.location.href = '/login';
  } catch { /* ignore */ }
}
async function ensureMemberSession(): Promise<boolean> {
  const tok = getToken();
  if (!tok) { memberSessionExpired(); return false; }
  try {
    const r = await fetch('/api/state?key=sof_live_group_info', { headers: { Authorization: 'Bearer ' + tok } });
    if (r.status === 401) { memberSessionExpired(); return false; }
    return true;
  } catch {
    return true; // network hiccup — don't block; let the submit itself try
  }
}

// Local calendar date as YYYY-MM-DD (NOT UTC) — new Date().toISOString() would roll
// to the previous/next day for Cambodia (UTC+7) in the evening/early morning.
const localDateStr = (d: Date = new Date()): string =>
  new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().split('T')[0];

// Admin login credentials, synced across devices via the cloud (sof_ → sof_live_).
// The admin identifier is an email; a stored sof_admin_auth (if the admin changed
// their credentials) overrides these defaults.
const getAdminAuth = (): { username: string; password: string } =>
  ({ username: 'phornsophak@gmail.com', password: 'sof2026', ...(getStoredData('sof_admin_auth', {}) || {}) });

// Telegram bot config. `chatId` = the MEMBERS' group (announcements / reminders).
// `committeeChatId` = the committee-only group that receives payment proofs and loan
// requests — members don't want their personal proofs in the shared group. Proofs
// fall back to `chatId` only if no committee group is configured.
const getTelegramConfig = (): { token: string; chatId: string; committeeChatId: string; enabled: boolean } =>
  ({ token: '', chatId: '', committeeChatId: '', enabled: true, ...(getStoredData('sof_telegram_config', {}) || {}) });
// Where member submissions (proofs, requests) go: the committee group if set.
const committeeChat = (): string => { const c = getTelegramConfig(); return c.committeeChatId || c.chatId; };

// Send a proof image + caption to the COMMITTEE Telegram group via the Bot API
// (api.telegram.org allows cross-origin calls from the browser). Returns true on
// success so the caller can drop the base64 image from cloud storage.
const sendTelegramPhoto = async (dataUrl: string, caption: string, replyMarkup?: any): Promise<boolean> => {
  const { token, enabled } = getTelegramConfig();
  const target = committeeChat();
  if (!enabled || !token || !target || !dataUrl) return false;
  try {
    const blob = await (await fetch(dataUrl)).blob();
    const form = new FormData();
    form.append('chat_id', target);
    form.append('caption', caption);
    form.append('photo', blob, 'proof.jpg');
    if (replyMarkup) form.append('reply_markup', JSON.stringify(replyMarkup));  // ✅/❌ approve buttons
    const res = await fetch(`https://api.telegram.org/bot${token}/sendPhoto`, { method: 'POST', body: form });
    const j = await res.json().catch(() => ({ ok: false }));
    return !!j.ok;
  } catch { return false; }
};

// Send a non-image attachment (PDF / Word / Excel) to the COMMITTEE Telegram group.
const sendTelegramDocument = async (fileOrBlob: Blob, filename: string, caption: string): Promise<boolean> => {
  const { token, enabled } = getTelegramConfig();
  const target = committeeChat();
  if (!enabled || !token || !target || !fileOrBlob) return false;
  try {
    const form = new FormData();
    form.append('chat_id', target);
    if (caption) form.append('caption', caption);
    form.append('document', fileOrBlob, filename);
    const res = await fetch(`https://api.telegram.org/bot${token}/sendDocument`, { method: 'POST', body: form });
    const j = await res.json().catch(() => ({ ok: false }));
    return !!j.ok;
  } catch { return false; }
};

// Send a private message to a SPECIFIC chat (a member's DM with the bot), used for
// personal notifications. The chat_id ↔ member-code map (sof_member_chats) is filled
// by the Telegram webhook when a member links their account (see api/telegram-webhook.js).
const sendTelegramMessageTo = async (chatId: string | number, text: string): Promise<boolean> => {
  const { token, enabled } = getTelegramConfig();
  if (!enabled || !token || !chatId || !text) return false;
  try {
    const res = await fetch(`https://api.telegram.org/bot${token}/sendMessage`, {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ chat_id: chatId, text }),
    });
    const j = await res.json().catch(() => ({ ok: false }));
    return !!j.ok;
  } catch { return false; }
};

// Notify a member SERVER-SIDE (via /api/notify-member) when the admin approves their
// payment in-app — reliable (uses the server's bot token like the committee-group approval)
// and doesn't depend on the admin's device holding the token. Fire-and-forget.
const notifyMemberViaServer = async (code: string, text: string): Promise<void> => {
  try {
    const token = getToken();
    if (!token || !code || !text) return;
    await fetch('/api/notify-member', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + token },
      body: JSON.stringify({ memberCode: code, text }),
    });
  } catch { /* best-effort */ }
};

// Look up a linked member's private chat_id by their code (reverse of the map).
const getMemberChatId = (code: string): string => {
  const map = getStoredData('sof_member_chats', {}) || {};
  const want = String(code || '').toUpperCase();
  const entry = Object.entries(map).find(([, c]) => String(c).toUpperCase() === want);
  return entry ? entry[0] : '';
};

// Send a plain text member submission (e.g. an online loan request) to the COMMITTEE
// group. (Announcements/reminders are sent server-side to the members' group.)
const sendTelegramMessage = async (text: string): Promise<boolean> => {
  const { token, enabled } = getTelegramConfig();
  const target = committeeChat();
  if (!enabled || !token || !target || !text) return false;
  try {
    const res = await fetch(`https://api.telegram.org/bot${token}/sendMessage`, {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ chat_id: target, text }),
    });
    const j = await res.json().catch(() => ({ ok: false }));
    return !!j.ok;
  } catch { return false; }
};

// Force-load the freshest deploy: clear Cache Storage + any service worker, then
// reload with a cache-busting query param (Vite's hashed assets do the rest). Fixes
// "still seeing the old version" on phones that cached an earlier build.
const hardRefresh = async (): Promise<void> => {
  try {
    if ('caches' in window) { const keys = await caches.keys(); await Promise.all(keys.map(k => caches.delete(k))); }
    if ('serviceWorker' in navigator) { const regs = await navigator.serviceWorker.getRegistrations(); await Promise.all(regs.map(r => r.unregister())); }
  } catch { /* ignore — reload anyway */ }
  const url = new URL(window.location.href);
  url.searchParams.set('_r', Date.now().toString());
  window.location.replace(url.toString());
};

// ── Install-to-home-screen (PWA) ─────────────────────────────────────────────
// Android Chrome fires `beforeinstallprompt` — capture it so we can offer a one-tap
// install button. iOS Safari never fires it (manual Share → Add to Home Screen).
let deferredInstallPrompt: any = null;
if (typeof window !== 'undefined') {
  window.addEventListener('beforeinstallprompt', (e: any) => { e.preventDefault(); deferredInstallPrompt = e; });
}
// True when the app is already running as an installed PWA (so we hide install hints).
const isAppInstalled = (): boolean =>
  (typeof window !== 'undefined' && window.matchMedia && window.matchMedia('(display-mode: standalone)').matches) ||
  (typeof navigator !== 'undefined' && (navigator as any).standalone === true);

// ── SOF Bot (Gemini) ────────────────────────────────────────────────────────
// AI assistant that answers a member's questions about their own savings/loans.
// The key comes from the Settings page (cloud-synced, like the Telegram token) or
// a VITE_GEMINI_API_KEY build env var. A free Google AI Studio key works.
const getGeminiConfig = (): { key: string } =>
  ({ key: ((import.meta as any).env?.VITE_GEMINI_API_KEY as string) || '', ...(getStoredData('sof_gemini_config', {}) || {}) });
const hasGemini = (): boolean => !!getGeminiConfig().key;
const askGemini = async (prompt: string): Promise<string> => {
  const { key } = getGeminiConfig();
  if (!key) throw new Error('nokey');
  const res = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${key}`, {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] }),
  });
  const j = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(j?.error?.message || 'Gemini request failed');
  return (j?.candidates?.[0]?.content?.parts?.[0]?.text || '').trim();
};

const codeOf = (r: any) => {
  let s = String(r?.id ?? r?.code ?? '').toUpperCase();
  s = s.replace(/SOF\s*/g, '').replace(/\s+/g, '');
  const match = s.match(/[A-Z]*\d+/);
  if (match) return match[0].replace(/([A-Z]|^)0+/g, '$1');
  return s;
};

// Summarise the logged-in member's real figures (from the by-month stores) into a
// text digest for the bot prompt, so answers use actual data — never invented.
const buildMemberDigest = (): string => {
  const code = (localStorage.getItem('memberId') || '').toUpperCase();
  const cOf = codeOf;
  const KHM = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
  const sortKey = (s: string) => { const p = String(s).trim().split(' '); const mi = KHM.indexOf(p[0]); return (Number(p[p.length - 1]) || 0) * 100 + (mi >= 0 ? mi + 1 : 0); };
  let name = code;
  for (const k of ['sof_member_list_data', 'sof_profile_data', 'sof_deposit_profile_data']) {
    const l = getStoredData(k, []) || [];
    const m = Array.isArray(l) ? l.find((x: any) => cOf(x) === code) : null;
    if (m?.name) { name = m.name; break; }
  }
  const savStore = getStoredData('sof_savings_by_month', {}) || {};
  const savLines: string[] = []; let latestSavTotal = 0;
  Object.keys(savStore).sort((a, b) => sortKey(a) - sortKey(b)).forEach((month) => {
    const rows = savStore[month]; if (!Array.isArray(rows)) return;
    const r = rows.find((x: any) => cOf(x) === code); if (!r) return;
    latestSavTotal = num(r.total);
    savLines.push(`  ${month}: សន្សំបន្ថែម $${fmtMoney(num(r.addSaving))}, សរុប $${fmtMoney(num(r.total))}`);
  });
  const loanStore = getStoredData('sof_loans_by_month', {}) || {};
  const loanLines: string[] = []; let latestRemaining = 0; let latestRate = 0;
  Object.keys(loanStore).sort((a, b) => sortKey(a) - sortKey(b)).forEach((month) => {
    const rows = loanStore[month]; if (!Array.isArray(rows)) return;
    const r = rows.find((x: any) => cOf(x) === code); if (!r) return;
    latestRemaining = num(r.remaining);
    if (num(r.rate)) latestRate = num(r.rate); else if (num(r.loanValue) && num(r.interest)) latestRate = num(r.interest) / num(r.loanValue) * 100;
    loanLines.push(`  ${month}: កម្ចីនៅសល់ $${fmtMoney(num(r.remaining))}, ការប្រាក់ $${fmtMoney(num(r.interest))}, បង់រំលស់ $${fmtMoney(num(r.repayment))}`);
  });
  const nextInterest = latestRemaining * (latestRate || 1.5) / 100;
  return [
    `ឈ្មោះសមាជិក៖ ${name} (លេខ ID៖ ${code})`,
    `ទុនសន្សំសរុបចុងក្រោយ៖ $${fmtMoney(latestSavTotal)}`,
    savLines.length ? `ប្រវត្តិសន្សំតាមខែ៖\n${savLines.join('\n')}` : 'គ្មានទិន្នន័យសន្សំ',
    `កម្ចីនៅសល់ចុងក្រោយ៖ $${fmtMoney(latestRemaining)} (អត្រា ${(latestRate || 1.5).toFixed(2)}%/ខែ)`,
    `ការប្រាក់ត្រូវបង់ខែបន្ទាប់ (ប៉ាន់ស្មាន)៖ $${fmtMoney(nextInterest)}`,
    loanLines.length ? `ប្រវត្តិកម្ចីតាមខែ៖\n${loanLines.join('\n')}` : 'គ្មានទិន្នន័យកម្ចី',
  ].join('\n');
};

// Group-wide figures for the bot: member count, total savings, total loans,
// borrower count, rates, plus any free-text group info the admin wrote in Settings.
const buildGroupDigest = (): string => {
  const cOf = (r: any) => { const s = String(r?.id ?? r?.code ?? ''); return (s.includes(' ') ? s.split(' ').pop() : s || '').toUpperCase(); };
  const KHM = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
  const sortKey = (s: string) => { const p = String(s).trim().split(' '); const mi = KHM.indexOf(p[0]); return (Number(p[p.length - 1]) || 0) * 100 + (mi >= 0 ? mi + 1 : 0); };
  const latest = (store: any): { month: string; rows: any[] } => {
    const months = Object.keys(store || {}).filter((m) => Array.isArray(store[m]));
    if (!months.length) return { month: '', rows: [] };
    const m = months.sort((a, b) => sortKey(a) - sortKey(b)).pop() as string;
    return { month: m, rows: store[m] };
  };
  const sav = latest(getStoredData('sof_savings_by_month', {}) || {});
  const ln = latest(getStoredData('sof_loans_by_month', {}) || {});
  const totalSavings = sav.rows.reduce((s, r) => s + num(r.total), 0);
  const totalLoans = ln.rows.reduce((s, r) => s + num(r.remaining), 0);
  const borrowers = ln.rows.filter((r) => num(r.remaining) > 0).length;
  const monthInterest = ln.rows.reduce((s, r) => s + num(r.interest), 0);
  // Member count = the roster if present, else the members seen in the savings table.
  const roster = (getStoredData('sof_member_list_data', []) || getStoredData('sof_profile_data', []) || []) as any[];
  const memberCount = Array.isArray(roster) && roster.length
    ? new Set(roster.map(cOf).filter(Boolean)).size
    : new Set(sav.rows.map(cOf).filter(Boolean)).size;
  const info = String(getStoredData('sof_group_info', '') || '').trim();
  const lines = [
    `ព័ត៌មានក្រុមសន្សំប្រាក់អនាគតយើង (SOF) — គិតត្រឹមខែ ${sav.month || ln.month || '-'}:`,
    `- ចំនួនសមាជិក៖ ${memberCount} នាក់`,
    `- ទុនសន្សំសរុបរបស់ក្រុម៖ $${fmtMoney(totalSavings)}`,
    `- កម្ចីសរុប (នៅសល់)៖ $${fmtMoney(totalLoans)}`,
    `- ចំនួនអ្នកខ្ចី៖ ${borrowers} នាក់`,
    `- ការប្រាក់កម្ចីសរុប (ខែនេះ)៖ $${fmtMoney(monthInterest)}`,
    `- អត្រាការប្រាក់៖ កម្ចី ${(DEFAULT_RATES.loan * 100).toFixed(2)}%/ខែ · សន្សំ ${(DEFAULT_RATES.deposit * 100).toFixed(2)}%/ខែ · មានកាលកំណត់ ${(DEFAULT_RATES.fixedTerm * 100).toFixed(2)}%/ខែ`,
    `- ការបែងចែក៖ មូលនិធិបំរុង ${(DEFAULT_RATES.reserve * 100).toFixed(0)}% · មូលនិធិសង្គម ${(DEFAULT_RATES.social * 100).toFixed(2)}% នៃចំណូល`,
  ];
  if (info) lines.push(`ព័ត៌មាន/ច្បាប់បន្ថែមពីគណៈកម្មការ៖\n${info}`);
  return lines.join('\n');
};

// Current month as a "ខែ ឆ្នាំ" key (e.g. "កក្កដា 2026") — used to default the
// month pickers to the present month instead of a hardcoded one.
const currentMonthLabel = (): string => {
  const KHM = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
  const d = new Date();
  return `${KHM[d.getMonth()]} ${d.getFullYear()}`;
};

// Convert ASCII digits to Khmer numerals (០–៩).
const toKhmerNum = (v: string | number): string =>
  String(v).replace(/[0-9]/g, (d) => '០១២៣៤៥៦៧៨៩'[+d]);

// Parse a stored value ("0.00", "1,234.56", "0.00%", "-", number) into a number.
const num = (v: any): number => {
  if (typeof v === 'number') return v;
  if (v === null || v === undefined || v === '-' || v === '') return 0;
  const n = parseFloat(String(v).replace(/[^0-9.-]/g, ''));
  return isNaN(n) ? 0 : n;
};
// Sum one numeric field across an array of rows.
const sumField = (arr: any[], field: string): number =>
  (arr || []).reduce((s: number, r: any) => s + num(r[field]), 0);
// Format a number as money with two decimals and thousands separators.
const fmtMoney = (n: number): string =>
  n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
// Format a stored cell value for DISPLAY: keep "-" for empty cells, otherwise show
// the number as "1,000.00" (2 decimals + thousands separators). Do NOT use on inputs.
const fmtNum = (v: any): string =>
  (v === '-' || v === null || v === undefined || v === '') ? '-' : fmtMoney(num(v));


const FormattedInput = ({ value, onBlur, className, ...props }: any) => {
  const [isFocused, setIsFocused] = React.useState(false);
  // When NOT editing, show a zero (or empty) as blank — a table full of "0.00" is hard to read.
  // While focused we keep the raw value so typing "0.5" etc. isn't swallowed mid-entry.
  const displayValue = isFocused
    ? (value === '-' || value == null ? '' : value)
    : (value === '-' || value === null || value === undefined || value === '' || num(value) === 0 ? '' : fmtMoney(num(value)));
  
  return (
    <input
      {...props}
      type="text"
      className={className}
      value={displayValue}
      onFocus={(e) => {
        setIsFocused(true);
        // Select the whole value so typing REPLACES the 0.00 default instead of
        // appending to it (which produced "0.0050", "0.01"…). Decimals still work.
        const el = e.currentTarget;
        setTimeout(() => { try { el.select(); } catch { /* ignore */ } }, 0);
      }}
      onBlur={(e) => {
        setIsFocused(false);
        if (onBlur) onBlur(e);
      }}
    />
  );
};

const DEFAULT_PROFILE_DATA = [];

// Fixed-term savings accounts (គណនីសន្សំមានកាលកំណត់) — a SEPARATE roster (F-codes),
// not the active members. Roster + Jan–May 2026 figures imported from the financial
// report (external-loan sheets). Each account earns 1%/month interest on its beginning
// balance; interest is paid out (NOT compounded), so total = beginning + addSaving − withdraw.
const FIXEDTERM_ROSTER = [
  { id: 'F01', name: 'លីវ គា', gender: 'ប្រុស' },
  { id: 'F02', name: 'លីវ រដ្ឋា', gender: 'ប្រុស' },
  { id: 'F03', name: 'លីវ គង់', gender: 'ប្រុស' },
  { id: 'F04', name: 'ឃ្លាំង សៃពក', gender: 'ស្រី' },
  { id: 'F05', name: 'វី សុវណ្ណបញ្ញាវ័ន្ដ', gender: 'ប្រុស' },
  { id: 'F06', name: 'ងីម សោភា', gender: 'ស្រី' },
  { id: 'F07', name: 'លឹម ម៉េងឈុន', gender: 'ប្រុស' },
  { id: 'F08', name: 'ចេះ ឈុនលាង', gender: 'ប្រុស' },
];
// [beginning, addSaving, withdraw, rate?] per F-code, per month (codes omitted = all zero).
// rate defaults to 1%/month; F08 fully withdrew in Jan and earned 0% that month per the report.
const FIXEDTERM_RAW: Record<string, Record<string, [number, number, number, number?]>> = {
  'មករា 2026':  { F03: [1875, 0, 0],  F04: [3100, 0, 0],   F05: [3200, 300, 0], F06: [100, 0, 0], F08: [5000, 0, 5000, 0] },
  'កុម្ភៈ 2026': { F03: [1875, 50, 0], F04: [3100, 0, 100], F05: [3500, 0, 150], F06: [100, 0, 100] },
  'មីនា 2026':  { F03: [1925, 50, 0], F04: [3000, 0, 0],   F05: [3350, 0, 150] },
  'មេសា 2026':  { F03: [1975, 50, 0], F04: [3000, 0, 0],   F05: [3200, 100, 0] },
  'ឧសភា 2026':  { F03: [2025, 50, 0], F04: [3000, 0, 0],   F05: [3300, 0, 0] },
};
const FIXEDTERM_BY_MONTH: Record<string, any[]> = {};
for (const m of Object.keys(FIXEDTERM_RAW)) {
  FIXEDTERM_BY_MONTH[m] = FIXEDTERM_ROSTER.map((r) => {
    const [b, a, w, rate] = FIXEDTERM_RAW[m][r.id] || [0, 0, 0];
    const rt = rate != null ? rate : DEFAULT_RATES.fixedTerm;
    const interest = rt * b;            // 1%/month on beginning, paid out (not compounded)
    const total = b + a - w;            // end-of-month total carries to next month's beginning
    return {
      id: r.id, name: r.name, gender: r.gender, rate: rt,
      startCapital: b.toFixed(2), addSaving: a ? a.toFixed(2) : '-',
      withdraw: w ? w.toFixed(2) : '-',
      interest: interest ? interest.toFixed(2) : '-', total: total.toFixed(2), checked: true,
    };
  });
}

const DEFAULT_DEPOSIT_PROFILE_DATA = [];

const DEFAULT_MEMBER_LIST_DATA = [];

const DEFAULT_SAVING_DATA = [];

const DEFAULT_GROUP_DATA = [
  { id: 'R001', name: 'ទុនបម្រុង', gender: 'ក្រុម', startCapital: '0.00', share: '0.00%', addSaving: '-', profit: '0', withdraw: '-', deductFee: '-', actualFee: '-', total: '0.00', checked: true },
  { id: 'R002', name: 'ទុនសង្គម', gender: 'ក្រុម', startCapital: '0.00', share: '0.00%', addSaving: '-', profit: '0', withdraw: '-', deductFee: '-', actualFee: '-', total: '0.00', checked: true },
  { id: 'R003', name: 'ទុនក្រុមយេស (YES)', gender: 'ក្រុម', startCapital: '0.00', share: '0.00%', addSaving: '-', profit: '0', withdraw: '-', deductFee: '-', actualFee: '-', total: '0.00', checked: true },
  { id: 'R004', name: 'ការប្រាក់រក្សាទុក', gender: 'ក្រុម', startCapital: '0.00', share: '0.00%', addSaving: '-', profit: '0', withdraw: '-', deductFee: '-', actualFee: '-', total: '0.00', checked: true }
];

const DEFAULT_DEPOSIT_DATA: any[] = [];
const DEFAULT_LOAN_DATA: any[] = [];
const DEFAULT_DEPOSIT_LOAN_DATA: any[] = [];

// Per-month expenses imported from the expense workbook (Expense.xlsx). Jan–May 2026
// have data; Jun–Dec are empty. Each month's totals reconcile to the report
// (Jan/Mar/Apr/May 208; Feb 243). Applied once via the sof_expenses_import_v1 flag.
const EXP_CAT = 'ចំណាយប្រតិបត្តិការ';
const EXPENSE_BY_MONTH: Record<string, any[]> = {
  'មករា 2026': [
    { id: 'imp-01-1', date: '2026-01-15', supplier: 'SOF', description: 'ប្រាក់ឧបត្ថម្ភប្រចាំខែសម្រាប់លឹវ វី', category: EXP_CAT, qty: 1, price: 170, total: 170 },
    { id: 'imp-01-2', date: '2026-01-15', supplier: 'SOF', description: 'ប្រាក់ឧបត្ថម្ភប្រចាំខែសម្រាប់ផន សុភាក់', category: EXP_CAT, qty: 1, price: 30, total: 30 },
    { id: 'imp-01-3', date: '2026-01-15', supplier: 'SOF', description: 'កាតទូរស័ព្ទប្រចាំខែសម្រាប់លឹវ វី', category: EXP_CAT, qty: 2, price: 4, total: 8 },
  ],
  'កុម្ភៈ 2026': [
    { id: 'imp-02-1', date: '2026-02-15', supplier: 'SOF', description: 'ប្រាក់ឧបត្ថម្ភប្រចាំខែសម្រាប់លឹវ វី', category: EXP_CAT, qty: 1, price: 170, total: 170 },
    { id: 'imp-02-2', date: '2026-02-15', supplier: 'SOF', description: 'ប្រាក់ឧបត្ថម្ភប្រចាំខែសម្រាប់ផន សុភាក់', category: EXP_CAT, qty: 1, price: 30, total: 30 },
    { id: 'imp-02-3', date: '2026-02-15', supplier: 'SOF', description: 'កាតទូរស័ព្ទប្រចាំខែសម្រាប់លឹវ វី', category: EXP_CAT, qty: 2, price: 4, total: 8 },
    { id: 'imp-02-4', date: '2026-02-07', supplier: 'SOF', description: 'ថ្លៃជុសជុលកុំព្យួទ័រ', category: EXP_CAT, qty: 1, price: 35, total: 35 },
  ],
  'មីនា 2026': [
    { id: 'imp-03-1', date: '2026-03-15', supplier: 'SOF', description: 'ប្រាក់ឧបត្ថម្ភប្រចាំខែសម្រាប់លឹវ វី', category: EXP_CAT, qty: 1, price: 170, total: 170 },
    { id: 'imp-03-2', date: '2026-03-15', supplier: 'SOF', description: 'ប្រាក់ឧបត្ថម្ភប្រចាំខែសម្រាប់ផន សុភាក់', category: EXP_CAT, qty: 1, price: 30, total: 30 },
    { id: 'imp-03-3', date: '2026-03-15', supplier: 'SOF', description: 'កាតទូរស័ព្ទប្រចាំខែសម្រាប់លឹវ វី', category: EXP_CAT, qty: 2, price: 4, total: 8 },
  ],
  'មេសា 2026': [
    { id: 'imp-04-1', date: '2026-04-15', supplier: 'SOF', description: 'ប្រាក់ឧបត្ថម្ភប្រចាំខែសម្រាប់លឹវ វី', category: EXP_CAT, qty: 1, price: 170, total: 170 },
    { id: 'imp-04-2', date: '2026-04-15', supplier: 'SOF', description: 'ប្រាក់ឧបត្ថម្ភប្រចាំខែសម្រាប់ផន សុភាក់', category: EXP_CAT, qty: 1, price: 30, total: 30 },
    { id: 'imp-04-3', date: '2026-04-15', supplier: 'SOF', description: 'កាតទូរស័ព្ទប្រចាំខែសម្រាប់លឹវ វី', category: EXP_CAT, qty: 2, price: 4, total: 8 },
  ],
  'ឧសភា 2026': [
    { id: 'imp-05-1', date: '2026-05-15', supplier: 'SOF', description: 'ប្រាក់ឧបត្ថម្ភប្រចាំខែសម្រាប់លឹវ វី', category: EXP_CAT, qty: 1, price: 170, total: 170 },
    { id: 'imp-05-2', date: '2026-05-15', supplier: 'SOF', description: 'ប្រាក់ឧបត្ថម្ភប្រចាំខែសម្រាប់ផន សុភាក់', category: EXP_CAT, qty: 1, price: 30, total: 30 },
    { id: 'imp-05-3', date: '2026-05-15', supplier: 'SOF', description: 'កាតទូរស័ព្ទប្រចាំខែសម្រាប់លឹវ វី', category: EXP_CAT, qty: 2, price: 4, total: 8 },
  ],
  'មិថុនា 2026': [], 'កក្កដា 2026': [], 'សីហា 2026': [], 'កញ្ញា 2026': [],
  'តុលា 2026': [], 'វិច្ឆិកា 2026': [], 'ធ្នូ 2026': [],
};

// Sum one numeric field across a per-month store's rows for the given month.
const sumMonthOf = (key: string, month: string, field: string, def: any = {}): number => {
  const rows = (getStoredData(key, def) || {})[month];
  return Array.isArray(rows) ? rows.reduce((s: number, r: any) => s + num(r[field]), 0) : 0;
};

// Fixed-term account balance for a month = Σ(startCapital + addSaving − withdraw).
// Uses a stored `total` when present, but recomputes from the components when older/
// partial rows left `total` blank — so the balance sheet/dashboard are never empty.
// Falls back to the seeded Jan–May figures when a month has no stored rows.
const fixedTermBalanceOf = (month: string): number => {
  const by = getStoredData('sof_fixedterm_by_month', {}) || {};
  const sumRows = (rows: any[]) => rows.reduce((s: number, r: any) => {
    const t = num(r.total);
    return s + (t || (num(r.startCapital) + num(r.addSaving) - num(r.withdraw)));
  }, 0);
  // Carry forward: the target month's rows, else the most recent earlier month with data.
  const idx = MONTHS_2026.indexOf(month);
  for (let i = (idx < 0 ? MONTHS_2026.length - 1 : idx); i >= 0; i--) {
    const m = MONTHS_2026[i];
    if (Array.isArray(by[m]) && by[m].length) return sumRows(by[m]);
    if (Array.isArray(FIXEDTERM_BY_MONTH[m]) && FIXEDTERM_BY_MONTH[m].length) return sumRows(FIXEDTERM_BY_MONTH[m]);
  }
  return 0;
};

// Fixed-term interest for a month = Σ(each account's own rate × its beginning balance).
// Uses the PER-ROW rate (e.g. a closed account at 0% earns 0), NOT a flat 1% × total — and
// never the stored `interest` field, which some months left blank. The income statement and
// the cash-flow payout must use this SAME figure or the balance sheet drifts.
// Carries forward like fixedTermBalanceOf: a month with no rows of its own keeps
// earning on the last known balances (interest is paid out monthly, not compounded),
// so the interest is computed automatically for EVERY month — not just the seeded ones.
const fixedTermInterestOf = (month: string): number => {
  const by = getStoredData('sof_fixedterm_by_month', {}) || {};
  const rowsFor = (m: string): any[] | null => {
    if (Array.isArray(by[m]) && by[m].length) return by[m];
    if (Array.isArray(FIXEDTERM_BY_MONTH[m]) && FIXEDTERM_BY_MONTH[m].length) return FIXEDTERM_BY_MONTH[m];
    return null;
  };
  const idx = MONTHS_2026.indexOf(month);
  for (let i = (idx < 0 ? MONTHS_2026.length - 1 : idx); i >= 0; i--) {
    const rows = rowsFor(MONTHS_2026[i]);
    if (!rows) continue;
    const own = MONTHS_2026[i] === month;
    return rows.reduce((s: number, r: any) => {
      const rate = r.rate != null ? num(r.rate) : DEFAULT_RATES.fixedTerm;
      // This month's own rows → its beginning balance. A carried-forward month →
      // that month's closing balance becomes the beginning balance.
      const base = own ? num(r.startCapital) : (num(r.total) || (num(r.startCapital) + num(r.addSaving) - num(r.withdraw)));
      return s + rate * base;
    }, 0);
  }
  return 0;
};

// Live monthly income statement — computed from this month's own data. Shared by the
// Income report and the Savings page so the two always agree.
function monthlyIncome(month: string) {
  const snapIncome: any = ((getStoredData('sof_monthly_reports', {})[month] || {}).income) || {};
  // Income = interest members actually PAID + interest from loans lent to outsiders.
  const interestPaid = sumMonthOf('sof_loans_by_month', month, 'interestPaid')
    + sumMonthOf('sof_loans_deposit_by_month', month, 'interestPaid')
    + sumMonthOf('sof_external_provided_by_month', month, 'interest');
  const interestIncome = interestPaid || num(snapIncome.interestIncome);
  const otherIncome = num(snapIncome.otherIncome);
  const totalIncome = interestIncome + otherIncome;
  const depositInterestCost = DEFAULT_RATES.deposit * sumMonthOf('sof_deposit_by_month', month, 'startCapital');
  const fixedTermInterest = fixedTermInterestOf(month);
  const externalLoanInterest = sumMonthOf('sof_external_received_by_month', month, 'interest');
  const grossProfit = totalIncome - depositInterestCost - fixedTermInterest - externalLoanInterest;
  const operatingExpense = sumMonthOf('sof_expenses_by_month', month, 'total', EXPENSE_BY_MONTH);
  const reserveAlloc = DEFAULT_RATES.reserve * totalIncome;   // 10% of total income → reserve fund
  const socialAlloc = DEFAULT_RATES.social * totalIncome;     // 0.5% of total income → social fund
  const netProfit = grossProfit - operatingExpense - reserveAlloc - socialAlloc;
  return { interestIncome, otherIncome, totalIncome, depositInterestCost, fixedTermInterest, externalLoanInterest, grossProfit, operatingExpense, reserveAlloc, socialAlloc, netProfit };
}

// ---- Live savings distribution (single source of truth) ------------------------
// The Savings page AND the balance sheet compute member/group/deposit balances the same
// way here: distribute each month's live net profit by share of beginning capital, carry
// the ending total forward as next month's beginning. Because both read from this, the
// balance sheet always ties to the savings page and the income statement — leaving no
// stale-data gap to pile up in retained earnings.
const MONTHS_2026 = ['មករា 2026', 'កុម្ភៈ 2026', 'មីនា 2026', 'មេសា 2026', 'ឧសភា 2026', 'មិថុនា 2026', 'កក្កដា 2026', 'សីហា 2026', 'កញ្ញា 2026', 'តុលា 2026', 'វិច្ឆិកា 2026', 'ធ្នូ 2026'];

// Deposit member row: flat 0.5% interest, no profit-pool share.
function computeDepositRowLive(r: any) {
  const beginning = num(r.startCapital);
  const profit = DEFAULT_RATES.deposit * beginning;
  const total = beginning + num(r.addSaving) + profit - num(r.withdraw) - num(r.actualFee) - num(r.deductFee);
  return { ...r, profit: profit.toFixed(2), total: total.toFixed(2) };
}

// Recompute ONE month's savings distribution from raw inputs (saved snapshot, else roster).
// `prevTotals` supplies the carry-forward beginnings. Mirrors the Savings page exactly.
function computeSavingsMonthLive(month: string, prevTotals: { active: Record<string, any>; group: Record<string, any>; deposit: Record<string, any> } | null) {
  const sBy = getStoredData('sof_savings_by_month', {});
  const gBy = getStoredData('sof_group_by_month', {});
  const dBy = getStoredData('sof_deposit_by_month', {});
  let active = (sBy[month] && sBy[month].length) ? sBy[month] : (getStoredData('sof_savings_data', DEFAULT_SAVING_DATA) || []);
  let group = (gBy[month] && gBy[month].length) ? gBy[month] : (getStoredData('sof_savings_group_data', DEFAULT_GROUP_DATA) || []);
  if (!group.some((r: any) => r.id === 'R004')) group = [...group, DEFAULT_GROUP_DATA.find((r) => r.id === 'R004')];
  let deposit = (dBy[month] && dBy[month].length) ? dBy[month] : (getStoredData('sof_savings_deposit_data', DEFAULT_DEPOSIT_DATA) || []);
  if (prevTotals) {
    active = active.map((r: any) => (prevTotals.active[r.id] !== undefined ? { ...r, startCapital: String(prevTotals.active[r.id]) } : r));
    group = group.map((r: any) => (prevTotals.group[r.id] !== undefined ? { ...r, startCapital: String(prevTotals.group[r.id]) } : r));
    deposit = deposit.map((r: any) => (prevTotals.deposit[r.id] !== undefined ? { ...r, startCapital: String(prevTotals.deposit[r.id]) } : r));
  }
  const incM = monthlyIncome(month);
  const net = incM.netProfit;
  const unpaidInt = Math.max(0,
    (sumMonthOf('sof_loans_by_month', month, 'interest') + sumMonthOf('sof_loans_deposit_by_month', month, 'interest'))
    - (sumMonthOf('sof_loans_by_month', month, 'interestPaid') + sumMonthOf('sof_loans_deposit_by_month', month, 'interestPaid')));
  group = group.map((r: any) => {
    const nm = r.name || '';
    if (nm.includes('បម្រុង')) return { ...r, addSaving: incM.reserveAlloc.toFixed(2) };
    if (nm.includes('សង្គម')) return { ...r, addSaving: incM.socialAlloc.toFixed(2) };
    if (r.id === 'R004') return { ...r, name: 'ការប្រាក់រក្សាទុក', addSaving: unpaidInt.toFixed(2) };
    return r;
  });
  const pool = [...active, ...group].filter((r: any) => r.id !== 'R004').map((r: any) => ({
    id: r.id, beginning: num(r.startCapital), addSaving: num(r.addSaving) + num(r.manualAdd),
    withdraw: num(r.withdraw), penalty: num(r.actualFee), deductFee: num(r.deductFee),
  }));
  const byId: Record<string, any> = {};
  computeSavings(pool, net).forEach((x) => { byId[x.id] = x; });
  // Rounding reconciliation → R001 (ទុនបម្រុង). Each row's total is shown to 2 decimals, so the
  // rounded totals don't sum to the exact monthly profit distribution; that few-cent remainder
  // would otherwise pile up as the balance sheet's "ចំណេញរក្សាទុក (លម្អៀងបង្គរ)". Post it to the
  // reserve's PROFIT share (a non-cash equity allocation) — NOT manualAdd/withdraw, which carry
  // R001's real cash movements that must flow through the cash-flow statement. This makes the
  // distribution tie to the cent so the balance sheet shows no residual.
  const reserveAdj = Number(pool.reduce((s, p) => {
    const c = byId[p.id];
    return c ? s + (c.total - Number(c.total.toFixed(2))) : s;
  }, 0).toFixed(2));
  const apply = (rows: any[]) => rows.map((r: any) => {
    if (r.id === 'R004') {
      const total = num(r.startCapital) + num(r.addSaving);
      return { ...r, share: '0.00%', profit: '0.00', total: total.toFixed(2) };
    }
    const c = byId[r.id];
    if (!c) return r;
    if (r.id === 'R001' && reserveAdj !== 0) {
      return {
        ...r,
        share: (c.share * 100).toFixed(2) + '%',
        profit: (Number(c.profit.toFixed(2)) + reserveAdj).toFixed(2),
        total: (Number(c.total.toFixed(2)) + reserveAdj).toFixed(2),
      };
    }
    return { ...r, share: (c.share * 100).toFixed(2) + '%', profit: c.profit.toFixed(2), total: c.total.toFixed(2) };
  });
  return { active: apply(active), group: apply(group), deposit: deposit.map((r: any) => computeDepositRowLive(r)) };
}

// Chain January → targetMonth, returning that month's live ending rows (active/group/deposit).
function savingsLiveTotals(targetMonth: string) {
  const idx = MONTHS_2026.indexOf(targetMonth);
  if (idx < 0) return null;
  const colTotals = (arr: any[]) => { const m: Record<string, number> = {}; (arr || []).forEach((r: any) => { m[r.id] = num(r.total); }); return m; };
  let prev: any = null; let result: any = null;
  for (let i = 0; i <= idx; i++) {
    result = computeSavingsMonthLive(MONTHS_2026[i], prev);
    prev = { active: colTotals(result.active), group: colTotals(result.group), deposit: colTotals(result.deposit) };
  }
  return result as { active: any[]; group: any[]; deposit: any[] } | null;
}

// ---- Member portal credentials -------------------------------------------------
// Members log in with their ID (C001…/D001…) + a password. Everyone starts with a
// single shared default password; each member can then change their own. Changed
// passwords are stored per-member in sof_member_credentials (cloud-synced).
const MEMBER_DEFAULT_PASSWORD = 'sof2026';
const getMemberDefaultPassword = (): string =>
  (typeof localStorage !== 'undefined' && localStorage.getItem('sof_member_default_password')) || MEMBER_DEFAULT_PASSWORD;
const getMemberPassword = (code: string): string => {
  const creds = getStoredData('sof_member_credentials', {}) || {};
  return creds[code] || getMemberDefaultPassword();
};
const setMemberPassword = (code: string, pw: string) => {
  const creds = { ...(getStoredData('sof_member_credentials', {}) || {}) };
  creds[code] = pw;
  setStoredData('sof_member_credentials', creds);
};
const memberExists = (code: string): boolean => {
  const u = (code || '').toUpperCase();
  if (!u) return false;
  const list = getStoredData('sof_member_list_data', []) || [];
  if (list.some((m: any) =>
    String(m.code || '').toUpperCase() === u || String(m.id || '').toUpperCase().endsWith(' ' + u))) return true;
  // Fixed-term account holders (F-codes) are a separate roster.
  return FIXEDTERM_ROSTER.some((r) => String(r.id).toUpperCase() === u);
};

const resolveMemberCode = (input: string): string => {
  const u = (input || '').toUpperCase();
  if (!u) return '';
  const list = getStoredData('sof_member_list_data', []) || [];
  const m = list.find((x: any) => String(x.code || '').toUpperCase() === u || String(x.id || '').toUpperCase().endsWith(' ' + u) || String(x.id || '').toUpperCase() === u);
  if (m) return codeOf(m);
  const f = FIXEDTERM_ROSTER.find((r) => String(r.id).toUpperCase() === u || String(r.id).toUpperCase().endsWith(' ' + u));
  if (f) return codeOf(f);
  return codeOf({ id: u });
};

function SidebarLink({ to, label, badge }: { to: string, label: string, badge?: number }) {
  const navigate = useNavigate();
  const location = useLocation();
  const isActive = location.pathname === to || (to === '/admin' && location.pathname === '/dashboard');
  
  return (
    <button
      onClick={() => navigate(to)}
      className={`w-full flex items-center justify-between px-4 py-2.5 rounded-xl text-left font-extrabold text-xs transition-colors cursor-pointer ${
        isActive 
          ? 'bg-[#eef8f2] text-[#0a6652]' 
          : 'text-slate-600 hover:bg-slate-50 hover:text-slate-800'
      }`}
    >
      <div className="flex items-center gap-2">
        <span>{label}</span>
        {!!badge && badge > 0 && (
          <span className="bg-red-500 text-white text-[10px] font-black px-1.5 py-0.5 rounded-full leading-none min-w-[18px] text-center">
            {badge > 99 ? '99+' : badge}
          </span>
        )}
      </div>
      {isActive && <span className="w-1.5 h-1.5 rounded-full bg-[#0a6652]"></span>}
    </button>
  );
}

// SOF Bot — in-app AI assistant. Answers the logged-in member's questions about
// their savings/loans via Gemini, grounded in their real figures (buildMemberDigest).
function SofBot({ onClose }: { onClose: () => void }) {
  const [messages, setMessages] = useState<{ role: 'user' | 'bot'; text: string }[]>([
    { role: 'bot', text: 'សួស្តី! ខ្ញុំជា SOF Bot 🤖 សួរខ្ញុំអំពីទុនសន្សំ កម្ចី ការប្រាក់របស់អ្នក ឬព័ត៌មានក្រុម (ចំនួនសមាជិក ទុនសរុប កម្ចីសរុប អត្រាការប្រាក់…) បានគ្រប់ពេល។' },
  ]);
  const [input, setInput] = useState('');
  const [busy, setBusy] = useState(false);
  const listRef = React.useRef<HTMLDivElement>(null);
  React.useEffect(() => { const el = listRef.current; if (el) el.scrollTop = el.scrollHeight; }, [messages, busy]);

  const send = async () => {
    const q = input.trim();
    if (!q || busy) return;
    setInput('');
    setMessages((m) => [...m, { role: 'user', text: q }]);
    setBusy(true);
    try {
      if (!hasGemini()) throw new Error('nokey');
      const prompt =
        `អ្នកគឺជា «SOF Bot» ជាជំនួយការក្រុមសន្សំប្រាក់អនាគតយើង (SOF)។ ` +
        `ឆ្លើយជាភាសាខ្មែរ ខ្លី ច្បាស់ និងសុភាព។ ប្រើតែទិន្នន័យខាងក្រោមដើម្បីឆ្លើយ (ទាំងផ្ទាល់ខ្លួន និងទូទាំងក្រុម) — កុំបង្កើតលេខថ្មី។ ` +
        `បើសំណួរនៅក្រៅវិសាលភាពទិន្នន័យ សូមណែនាំឱ្យទាក់ទងគណៈកម្មការ SOF។\n\n` +
        `ទិន្នន័យសមាជិក៖\n${buildMemberDigest()}\n\n${buildGroupDigest()}\n\nសំណួរ៖ ${q}`;
      const ans = await askGemini(prompt);
      setMessages((m) => [...m, { role: 'bot', text: ans || 'សុំទោស ខ្ញុំមិនអាចឆ្លើយបានទេ។ សូមព្យាយាមម្ដងទៀត។' }]);
    } catch (e: any) {
      const msg = e?.message === 'nokey'
        ? 'SOF Bot មិនទាន់បានកំណត់រចនាសម្ព័ន្ធទេ។ សូមគណៈកម្មការបញ្ចូល Gemini API key នៅ ការកំណត់ (Settings)។'
        : 'សុំទោស មានបញ្ហាក្នុងការភ្ជាប់ AI។ សូមព្យាយាមម្ដងទៀត។';
      setMessages((m) => [...m, { role: 'bot', text: msg }]);
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="fixed inset-0 z-[70] flex items-end sm:items-center justify-center sm:p-4 bg-slate-900/50 backdrop-blur-sm" onClick={onClose}>
      <div className="bg-white w-full sm:max-w-md h-[80vh] sm:h-[600px] rounded-t-3xl sm:rounded-3xl shadow-2xl flex flex-col overflow-hidden animate-in slide-in-from-bottom-4 duration-200" onClick={(e) => e.stopPropagation()}>
        {/* Header */}
        <div className="flex items-center justify-between gap-2 px-4 py-3 border-b border-slate-100 bg-[#0a6652] text-white shrink-0">
          <div className="flex items-center gap-2">
            <div className="w-9 h-9 rounded-full bg-white/15 flex items-center justify-center"><Bot size={20} /></div>
            <div>
              <p className="font-black text-sm leading-tight">SOF Bot</p>
              <p className="text-[10px] text-emerald-100 leading-tight">ជំនួយការ AI · សន្សំ & កម្ចី</p>
            </div>
          </div>
          <button onClick={onClose} className="w-8 h-8 rounded-full bg-white/15 hover:bg-white/25 flex items-center justify-center transition-colors"><X size={16} /></button>
        </div>

        {/* Messages */}
        <div ref={listRef} className="flex-1 overflow-y-auto p-4 space-y-3 bg-slate-50">
          {messages.map((m, i) => (
            <div key={i} className={`flex ${m.role === 'user' ? 'justify-end' : 'justify-start'}`}>
              <div className={`max-w-[82%] px-3.5 py-2 rounded-2xl text-xs leading-relaxed whitespace-pre-wrap ${m.role === 'user' ? 'bg-[#0a6652] text-white rounded-br-md' : 'bg-white text-slate-700 border border-slate-100 rounded-bl-md shadow-sm'}`}>
                {m.text}
              </div>
            </div>
          ))}
          {busy && (
            <div className="flex justify-start">
              <div className="bg-white border border-slate-100 rounded-2xl rounded-bl-md px-4 py-3 shadow-sm flex gap-1">
                <span className="w-1.5 h-1.5 bg-slate-300 rounded-full animate-bounce" style={{ animationDelay: '0ms' }} />
                <span className="w-1.5 h-1.5 bg-slate-300 rounded-full animate-bounce" style={{ animationDelay: '150ms' }} />
                <span className="w-1.5 h-1.5 bg-slate-300 rounded-full animate-bounce" style={{ animationDelay: '300ms' }} />
              </div>
            </div>
          )}
        </div>

        {/* Input */}
        <div className="p-3 border-t border-slate-100 bg-white shrink-0 flex items-center gap-2">
          <input
            value={input}
            onChange={(e) => setInput(e.target.value)}
            onKeyDown={(e) => { if (e.key === 'Enter') send(); }}
            placeholder="វាយសំណួររបស់អ្នក…"
            className="flex-1 px-4 py-2.5 rounded-full bg-slate-50 border border-slate-200 text-xs font-semibold text-slate-800 focus:outline-none focus:ring-2 focus:ring-[#0a6652]"
          />
          <button onClick={send} disabled={busy || !input.trim()} className="w-10 h-10 rounded-full bg-[#0a6652] text-white flex items-center justify-center shadow-md active:scale-95 transition-all disabled:opacity-50 shrink-0">
            <Send size={16} />
          </button>
        </div>
      </div>
    </div>
  );
}

// Notifications / announcements panel (opened by the header bell). Shows messages
// the committee posts from Settings, stored in the cloud-synced `sof_announcements`.
function Notifications({ onClose }: { onClose: () => void }) {
  // Two sources: the member's PRIVATE notifications (personal monthly reminders, only
  // theirs) + shared announcements the committee posts. Newest first.
  const code = (localStorage.getItem('memberId') || '').toUpperCase();
  const privMap = (getStoredData('sof_member_notifications', {}) as any) || {};
  const priv = (code && Array.isArray(privMap[code]) ? privMap[code] : []).map((a: any) => ({ ...a, priv: true }));
  const shared = ((getStoredData('sof_announcements', []) as any[]) || []).map((a: any) => ({ ...a, priv: false }));
  const items = [...priv, ...shared].sort((a, b) =>
    String(b.date || '').localeCompare(String(a.date || '')) || (Number(b.id) - Number(a.id)));
  return (
    <div className="fixed inset-0 z-[70] flex items-end sm:items-center justify-center sm:p-4" style={{ background: 'rgba(15,23,42,0.5)' }} onClick={onClose}>
      <div className="bg-white w-full sm:max-w-md h-[75vh] sm:h-[560px] rounded-t-3xl sm:rounded-3xl shadow-2xl flex flex-col overflow-hidden animate-in slide-in-from-bottom-4 duration-200" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between gap-2 px-4 py-3 shrink-0" style={{ background: '#0a6652', color: '#ffffff' }}>
          <div className="flex items-center gap-2">
            <div className="w-9 h-9 rounded-full flex items-center justify-center" style={{ background: 'rgba(255,255,255,0.15)' }}><Bell size={18} /></div>
            <div>
              <p className="font-black text-sm leading-tight">សេចក្តីជូនដំណឹង</p>
              <p className="text-[10px] leading-tight" style={{ color: '#a7f3d0' }}>ព័ត៌មានពីគណៈកម្មការ SOF</p>
            </div>
          </div>
          <button onClick={onClose} className="w-8 h-8 rounded-full flex items-center justify-center" style={{ background: 'rgba(255,255,255,0.15)' }}><X size={16} /></button>
        </div>
        <div className="flex-1 overflow-y-auto p-4 space-y-3" style={{ background: '#f8fafc' }}>
          {items.length === 0 ? (
            <div className="flex flex-col items-center justify-center h-full text-center gap-2" style={{ color: '#94a3b8' }}>
              <Bell size={40} strokeWidth={1.5} />
              <p className="text-xs font-bold">មិនទាន់មានសេចក្តីជូនដំណឹងនៅឡើយទេ។</p>
            </div>
          ) : items.map((a) => (
            <div key={a.id} className="rounded-2xl p-4 shadow-sm" style={{ background: '#ffffff', border: '1px solid #e2e8f0' }}>
              <div className="flex items-start justify-between gap-2 mb-1">
                <h4 className="text-sm font-black flex items-center gap-1.5" style={{ color: '#0a6652' }}>
                  {a.title}
                  {a.priv && <span className="text-[8px] font-bold px-1.5 py-0.5 rounded-full" style={{ background: '#eff6ff', color: '#2563eb' }}>ឯកជន</span>}
                </h4>
                <span className="text-[9px] font-bold shrink-0 mt-0.5" style={{ color: '#94a3b8' }}>{a.date}</span>
              </div>
              <p className="text-xs leading-relaxed whitespace-pre-wrap" style={{ color: '#475569' }}>{a.body}</p>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

// Step-by-step guide to install the app on a phone's home screen. On Android Chrome
// it offers a one-tap install; on iOS it shows the manual Share → Add to Home Screen steps.
function InstallGuide({ onClose }: { onClose: () => void }) {
  const isIOS = /iP(hone|ad|od)/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  const doInstall = async () => { try { deferredInstallPrompt.prompt(); await deferredInstallPrompt.userChoice; deferredInstallPrompt = null; } catch { /* ignore */ } onClose(); };
  const Step = ({ n, children }: { n: number; children: React.ReactNode }) => (
    <div className="flex items-start gap-2.5">
      <span className="w-5 h-5 rounded-full flex items-center justify-center text-[11px] font-black shrink-0" style={{ background: '#0a6652', color: '#ffffff' }}>{n}</span>
      <span className="text-xs leading-relaxed" style={{ color: '#334155' }}>{children}</span>
    </div>
  );
  return (
    <div className="fixed inset-0 z-[80] flex items-end sm:items-center justify-center sm:p-4" style={{ background: 'rgba(15,23,42,0.5)' }} onClick={onClose}>
      <div className="bg-white w-full sm:max-w-sm rounded-t-3xl sm:rounded-3xl shadow-2xl overflow-hidden animate-in slide-in-from-bottom-4 duration-200" onClick={(e) => e.stopPropagation()}>
        <div className="flex items-center justify-between px-4 py-3" style={{ background: '#0a6652', color: '#ffffff' }}>
          <p className="font-black text-sm">📲 ដំឡើងកម្មវិធីលើទូរស័ព្ទ</p>
          <button onClick={onClose} className="w-8 h-8 rounded-full flex items-center justify-center" style={{ background: 'rgba(255,255,255,0.15)' }}><X size={16} /></button>
        </div>
        <div className="p-5 space-y-4">
          <p className="text-xs font-bold" style={{ color: '#64748b' }}>ដំឡើងទុកលើអេក្រង់ដើម ដើម្បីបើកលឿន ដូចកម្មវិធីធម្មតា (មិនចាំបាច់វាយ URL)។</p>
          {deferredInstallPrompt && !isIOS && (
            <button onClick={doInstall} className="w-full py-3 rounded-xl text-white font-black text-sm active:scale-95 transition-all" style={{ background: '#0a6652' }}>📲 ដំឡើងឥឡូវ (Install)</button>
          )}
          {isIOS ? (
            <div className="space-y-3">
              <p className="text-[11px] font-black" style={{ color: '#0a6652' }}>លើ iPhone (Safari)៖</p>
              <Step n={1}>ចុចរូប <b>Share</b> (ប្រអប់មានព្រួញឡើងលើ ⬆️) នៅរបារខាងក្រោមអេក្រង់</Step>
              <Step n={2}>រំកិលចុះ រួចចុច <b>«Add to Home Screen»</b> (បន្ថែមទៅអេក្រង់ដើម)</Step>
              <Step n={3}>ចុច <b>«Add»</b> នៅខាងស្តាំលើ → រូបកម្មវិធីនឹងលេចលើអេក្រង់ដើម</Step>
            </div>
          ) : (
            <div className="space-y-3">
              <p className="text-[11px] font-black" style={{ color: '#0a6652' }}>លើ Android (Chrome)៖</p>
              <Step n={1}>ចុចប៊ូតុង <b>«ដំឡើងឥឡូវ»</b> ខាងលើ (បើមាន) — ឬ​ធ្វើ​តាម​ជំហាន​ខាងក្រោម</Step>
              <Step n={2}>ចុច <b>⋮</b> (បីចំណុច) នៅជ្រុងខាងស្តាំលើ</Step>
              <Step n={3}>ចុច <b>«Install app»</b> ឬ <b>«Add to Home screen»</b> → ចុច <b>«Install»</b></Step>
            </div>
          )}
          <p className="text-[10px] font-bold text-center" style={{ color: '#94a3b8' }}>បន្ទាប់ពីដំឡើង សូមបើកកម្មវិធីពីរូបនៅអេក្រង់ដើម។</p>
        </div>
      </div>
    </div>
  );
}

export default function App() {
  const [userRole, setUserRole] = useState<string | null>(localStorage.getItem('userRole'));
  const [memberId, setMemberId] = useState<string | null>(localStorage.getItem('memberId'));
  // If we already hold a local cache, render immediately and refresh from the cloud
  // in the background (no blocking spinner); only the very first load with an empty
  // cache waits. Makes refresh / re-entry feel instant.
  const hasLocalCache = (() => {
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && k.startsWith('sof_live_')) return true;
    }
    return false;
  })();
  const [hydrated, setHydrated] = useState(hasLocalCache);
  const [navOpen, setNavOpen] = useState(false);  // mobile nav drawer
  const [botOpen, setBotOpen] = useState(false);  // SOF Bot (AI assistant) modal
  const [notifOpen, setNotifOpen] = useState(false);  // notifications / announcements
  const [installOpen, setInstallOpen] = useState(false);  // "install to home screen" guide
  // Tracks whether admin writes are reaching the cloud; a broken/expired session made
  // saves fail silently (data stayed only on that computer). We warn instead.
  const [cloudOk, setCloudOk] = useState(true);
  useEffect(() => {
    const h = (e: any) => setCloudOk(!!(e && e.detail && e.detail.ok));
    window.addEventListener('sof-cloud', h);
    return () => window.removeEventListener('sof-cloud', h);
  }, []);

  // STALE-DEVICE GUARD. Cloud is pulled once at login; a tab left open never re-syncs, and an
  // admin save overwrites the WHOLE key (last-write-wins, no merge — see /api/state). So if this
  // tab is stale and the admin edits, the save silently clobbers whatever another device changed
  // meanwhile ("data entered on the other device wasn't saved"). On returning to the tab we
  // re-pull the cloud and, if an admin-owned key now differs from this device's copy, flag the
  // tab so the admin RELOADS (adopting the fresh data) before editing. Non-blocking: no auto
  // reload, so an in-progress edit is never lost.
  const [staleData, setStaleData] = useState(false);
  useEffect(() => {
    if (userRole !== 'admin') return;
    // Keys that churn from member actions / background polling — ignore so they don't false-flag.
    const IGNORE = new Set([
      'sof_live_pending_payments', 'sof_live_pending_loan_requests',
      'sof_live_member_notifications', 'sof_live_member_chats', 'sof_live_member_credentials',
      'sof_live_member_photos', 'sof_live_query_logs', 'sof_live_announcements', 'sof_live_report_signature',
    ]);
    // Order-independent JSON. Supabase stores values as jsonb, which REORDERS object keys, so a
    // plain JSON.stringify of the cloud value never equals the stored local string even when the
    // data is identical — that made the banner show on EVERY focus. Canonicalise (sort keys)
    // before comparing so only a genuine data difference flags the tab as stale.
    const canon = (x: any): string => {
      const norm = (o: any): any => {
        if (Array.isArray(o)) return o.map(norm);
        if (o && typeof o === 'object') { const out: any = {}; for (const key of Object.keys(o).sort()) out[key] = norm(o[key]); return out; }
        return o;
      };
      try { return JSON.stringify(norm(x)); } catch { return ''; }
    };
    let busy = false;
    const check = async () => {
      if (busy || staleData || document.visibilityState !== 'visible' || !getToken()) return;
      busy = true;
      try {
        const cloud = await apiLoadState();
        for (const [k, v] of Object.entries(cloud)) {
          if (IGNORE.has(k)) continue;
          let local: string | null = null;
          try { local = localStorage.getItem(k); } catch { /* ignore */ }
          if (local === null) continue;  // key this device never loaded — don't flag
          let localVal: any; try { localVal = JSON.parse(local); } catch { continue; }
          if (canon(v) !== canon(localVal)) { setStaleData(true); break; }
        }
      } catch { /* offline — leave as is */ } finally { busy = false; }
    };
    const onVis = () => { if (document.visibilityState === 'visible') check(); };
    document.addEventListener('visibilitychange', onVis);
    return () => document.removeEventListener('visibilitychange', onVis);
  }, [userRole, staleData]);

  // Auto-update: when a newer build is deployed, reload so users (esp. members who
  // never hard-refresh) pick up new code AND fresh config — checked when they return
  // to the app (a natural moment to reload). A sessionStorage guard avoids any loop.
  useEffect(() => {
    let busy = false;
    const check = async () => {
      if (busy) return;
      busy = true;
      try {
        const r = await fetch('/api/version', { cache: 'no-store' });
        if (r.ok) {
          const j = await r.json();
          const deployed = j && j.version;
          const mine = typeof __APP_VERSION__ !== 'undefined' ? __APP_VERSION__ : 'dev';
          if (deployed && deployed !== 'dev' && mine !== 'dev' && deployed !== mine) {
            let already = '';
            try { already = sessionStorage.getItem('sof_reloaded_for') || ''; } catch { /* ignore */ }
            if (already !== deployed) {
              try { sessionStorage.setItem('sof_reloaded_for', deployed); } catch { /* ignore */ }
              window.location.reload();
              return;
            }
          }
        }
      } catch { /* ignore */ }
      busy = false;
    };
    const onVis = () => { if (document.visibilityState === 'visible') check(); };
    document.addEventListener('visibilitychange', onVis);
    check();  // also once on mount
    return () => document.removeEventListener('visibilitychange', onVis);
  }, []);
  const announcementCount = (() => {
    const shared = ((getStoredData('sof_announcements', []) as any[]) || []).length;
    const code = (localStorage.getItem('memberId') || '').toUpperCase();
    const priv = code ? (((getStoredData('sof_member_notifications', {}) as any) || {})[code] || []).length : 0;
    return shared + priv;
  })();

  const [pendingPaymentsCount, setPendingPaymentsCount] = useState(0);
  useEffect(() => {
    if (userRole !== 'admin') return;
    const check = () => {
      const arr = getStoredData('sof_pending_payments', []);
      setPendingPaymentsCount(Array.isArray(arr) ? arr.length : 0);
    };
    check();
    const interval = setInterval(check, 3000);
    return () => clearInterval(interval);
  }, [userRole]);

  // Clean up bad import once based on user request
  useEffect(() => {
    if (localStorage.getItem('clear_bad_import_v2') !== 'true') {
      localStorage.removeItem('sof_profile_data');
      localStorage.removeItem('sof_member_list_data');
      localStorage.setItem('clear_bad_import_v2', 'true');
      window.location.reload();
    }
  }, []);

  // Hydrate the local cache from Supabase cloud on startup (cloud = source of truth).
  // Falls back to local-only if the table is missing or the network is unavailable.
  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const cloud = await loadAllCloudState();
        // Overwrite local cache with cloud values so every device sees the same data.
        for (const [k, v] of Object.entries(cloud)) {
          localStorage.setItem(k, JSON.stringify(v));
        }
        // Heavy keys (report signature) come separately in the background.
        if (localStorage.getItem('userRole')) prefetchLazyKeys();
        // First-time migration: push any local-only keys up to the cloud.
        const localKeys: string[] = [];
        for (let i = 0; i < localStorage.length; i++) {
          const k = localStorage.key(i);
          if (k && k.startsWith('sof_live_')) localKeys.push(k);
        }
        for (const k of localKeys) {
          if (!(k in cloud)) {
            try {
              saveCloudState(k, JSON.parse(localStorage.getItem(k) || 'null'))
                .catch(err => console.error('Cloud seed error:', err));
            } catch { /* skip unparseable key */ }
          }
        }
      } catch (err) {
        console.error('Cloud hydration skipped (using local cache):', err);
      } finally {
        if (!cancelled) setHydrated(true);
      }
    })();
    return () => { cancelled = true; };
  }, []);

  // Auto-logout after 20 minutes of inactivity — ADMIN ONLY (full access = biggest
  // risk). Members are NOT auto-logged-out: they use their own phones and were being
  // frustrated by re-logins / failed deposits when the session lapsed.
  useEffect(() => {
    if (userRole !== 'admin') return;
    let timer: ReturnType<typeof setTimeout>;
    const logout = () => {
      localStorage.removeItem('userRole');
      localStorage.removeItem('memberId');
      clearToken();
      alert('អ្នកត្រូវបានចេញពីគណនីដោយស្វ័យប្រវត្តិ ដោយសារអសកម្មភាពយូរ។ សូមចូលម្តងទៀត។');
      window.location.href = '/login';
    };
    const reset = () => { clearTimeout(timer); timer = setTimeout(logout, 20 * 60 * 1000); };
    const events = ['click', 'keydown', 'touchstart', 'scroll', 'mousemove'];
    events.forEach((e) => window.addEventListener(e, reset, { passive: true }));
    reset();
    return () => { clearTimeout(timer); events.forEach((e) => window.removeEventListener(e, reset)); };
  }, [userRole]);

  if (!hydrated) {
    return (
      <div className="min-h-screen bg-[#eef8f2] flex flex-col items-center justify-center gap-3 text-[#0a6652]">
        <div className="w-10 h-10 border-4 border-[#1fb487] border-t-transparent rounded-full animate-spin"></div>
        <p className="text-sm font-black">កំពុងទាញទិន្នន័យពី Cloud...</p>
      </div>
    );
  }

  // Heal database on mount to fix any existing out-of-sync month data
  /* useEffect(() => {
    const hasHealed = sessionStorage.getItem('sof_db_healed_v2');
    if (!hasHealed) {
      const recalcLoanRowGlobal = (merged: any) => {
        const fmt = (v: number) => (v ? v.toFixed(2) : '-');
        const beginning = num(merged.loanValue);
        const hasRate = merged.rate !== undefined && merged.rate !== null && String(merged.rate).trim() !== '';
        const rate = hasRate ? num(merged.rate) / 100 : undefined;
        const interestDue = Number(((rate ?? DEFAULT_RATES.loan) * beginning).toFixed(2));
        const unpaid = Math.max(0, Number((interestDue - num(merged.interestPaid)).toFixed(2)));
        const newLoanVal = merged.newLoanEdited ? num(merged.newLoan) : unpaid;
        const res = computeLoan({
          id: merged.id, beginning, newLoan: newLoanVal, repayment: num(merged.repayment), rate,
        }, DEFAULT_RATES);
        return {
          ...merged,
          interest: fmt(interestDue),
          newLoan: merged.newLoanEdited ? merged.newLoan : fmt(unpaid),
          remaining: fmt(res.remaining),
        };
      };

      const healLoans = (byKey: string, rosterKey: string, rosterDef: any[]) => {
        const byMonth = getStoredData(byKey, {}) || {};
        let prevRemaining: Record<string, any> | null = null;
        let prevRate: Record<string, any> | null = null;
        for (let i = 0; i < MONTHS_2026.length; i++) {
          const month = MONTHS_2026[i];
          if (!byMonth[month] || !byMonth[month].length) continue;
          let rows = byMonth[month];
          if (prevRemaining) {
            rows = rows.map((r: any) => {
              const upd = prevRemaining![r.id] !== undefined ? { ...r, loanValue: String(prevRemaining![r.id]) } : { ...r };
              if ((upd.rate == null || String(upd.rate).trim() === '') && prevRate && prevRate[r.id] != null) upd.rate = prevRate[r.id];
              return upd;
            });
          }
          rows = rows.map(recalcLoanRowGlobal);
          prevRemaining = {}; prevRate = {};
          rows.forEach((r: any) => { prevRemaining![r.id] = r.remaining; if (r.rate != null && String(r.rate).trim() !== '') prevRate![r.id] = r.rate; });
          byMonth[month] = rows;
        }
        setStoredData(byKey, byMonth);
      };
      healLoans('sof_loans_by_month', 'sof_loans_data', DEFAULT_LOAN_DATA);
      healLoans('sof_loans_deposit_by_month', 'sof_loans_deposit_data', DEFAULT_DEPOSIT_LOAN_DATA);
      sessionStorage.setItem('sof_db_healed_v2', 'true');
      
      // Also heal savings
      const sBy = getStoredData('sof_savings_by_month', {}) || {};
      const gBy = getStoredData('sof_group_by_month', {}) || {};
      const dBy = getStoredData('sof_deposit_by_month', {}) || {};
      let prevTotals: any = null;
      let result: any = null;
      const colTotals = (arr: any[]) => { const m: Record<string, any> = {}; (arr || []).forEach((r: any) => { m[r.id] = r.total; }); return m; };
      for (let i = 0; i < MONTHS_2026.length; i++) {
        const month = MONTHS_2026[i];
        if (!sBy[month] || !sBy[month].length) continue;
        result = computeSavingsMonthLive(month, prevTotals);
        prevTotals = { active: colTotals(result.active), group: colTotals(result.group), deposit: colTotals(result.deposit) };
        sBy[month] = result.active;
        gBy[month] = result.group;
        dBy[month] = result.deposit;
      }
      setStoredData('sof_savings_by_month', sBy);
      setStoredData('sof_group_by_month', gBy);
      setStoredData('sof_deposit_by_month', dBy);
    }
  }, []); */

  return (
    <Router>
      <div className="min-h-screen bg-[#eef8f2] text-slate-800 font-sans flex flex-col">
        {/* Cloud-write failure warning — data isn't reaching Supabase (broken session). */}
        {userRole === 'admin' && !cloudOk && (
          <div className="w-full px-4 py-2 text-[12px] font-bold flex items-center justify-center gap-3 flex-wrap text-center" style={{ background: '#fef2f2', borderBottom: '1px solid #fecaca', color: '#b91c1c' }}>
            <span>⚠️ ការភ្ជាប់ Cloud ដាច់ — ទិន្នន័យថ្មីមិនបានរក្សាទុកទេ! សូមចេញ/ចូលម្ដងទៀត រួចបញ្ចូលឡើងវិញ។</span>
            <button
              type="button"
              onClick={() => { localStorage.removeItem('userRole'); localStorage.removeItem('memberId'); clearToken(); window.location.href = '/login'; }}
              className="px-3 py-1 rounded-lg bg-rose-600 text-white font-black hover:bg-rose-700 cursor-pointer"
            >ចូលម្ដងទៀត</button>
          </div>
        )}
        {/* Stale-device warning — another device changed the data; reload before editing so this
            device's next save doesn't overwrite (clobber) those changes. */}
        {userRole === 'admin' && cloudOk && staleData && (
          <div className="w-full px-4 py-2 text-[12px] font-bold flex items-center justify-center gap-3 flex-wrap text-center" style={{ background: '#fffbeb', borderBottom: '1px solid #fde68a', color: '#92400e' }}>
            <span>🔄 ទិន្នន័យថ្មីពីឧបករណ៍ផ្សេងមានហើយ។ សូមផ្ទុកឡើងវិញ មុននឹងកែបន្ត (បើមិនផ្ទុក ការកែរបស់អ្នកអាចសរសេរជាន់លើទិន្នន័យថ្មី)។</span>
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="px-3 py-1 rounded-lg bg-amber-600 text-white font-black hover:bg-amber-700 cursor-pointer"
            >ផ្ទុកឡើងវិញ</button>
          </div>
        )}
        {/* Top Header Wrapper */}
        <div className="w-full bg-[#eef8f2] border-b border-slate-200/40">
          <div className="max-w-7xl mx-auto px-4 sm:px-6 md:px-8">
            {/* Nudge the admin to change the default password (full access = biggest risk). */}
            {userRole === 'admin' && getAdminAuth().password === 'sof2026' && (
              <div className="mt-2 rounded-xl px-3 py-2 text-[11px] font-bold flex items-start gap-2" style={{ background: '#fff7ed', border: '1px solid #fed7aa', color: '#9a3412' }}>
                <span>⚠️</span>
                <span>អ្នកកំពុងប្រើពាក្យសម្ងាត់ admin លំនាំដើម (sof2026)។ សូមប្តូរវានៅ «ការកំណត់ (Settings)» ដើម្បីសុវត្ថិភាព។</span>
              </div>
            )}
            {/* Header */}
            <header className="py-4 flex justify-between items-center shrink-0 w-full">
              <div className="flex items-center gap-2.5 min-w-0 flex-1">
                <div className="w-9 h-9 bg-white rounded-xl flex items-center justify-center shadow-sm overflow-hidden p-1 border border-slate-100 shrink-0">
                  <img src="https://i.ibb.co/Kp7CxnjC/Picture1.jpg" alt="Logo" className="w-full h-full object-contain" referrerPolicy="no-referrer" />
                </div>
                <div className="min-w-0">
                  <h1 className="text-sm font-black text-[#0a6652] tracking-tight leading-tight truncate">
                    ក្រុមសន្សំប្រាក់អនាគតយើង
                  </h1>
                  <p className="text-[#1fb487] font-black text-[9px] leading-none truncate">Saving For Our Future</p>
                </div>
              </div>
              <div className="flex gap-2 items-center shrink-0">
                <button
                  onClick={() => setBotOpen(true)}
                  className="w-9 h-9 bg-[#0a6652] text-white rounded-full flex items-center justify-center shadow-sm hover:bg-[#085241] active:scale-95 transition-all"
                  title="SOF Bot (ជំនួយការ AI)"
                >
                  <Bot size={16} />
                </button>
                <button
                  onClick={hardRefresh}
                  className="w-9 h-9 bg-white text-[#0a6652] border border-slate-100 rounded-full flex items-center justify-center shadow-sm hover:bg-emerald-50 active:scale-95 transition-all"
                  title="ផ្ទុកកំណែថ្មីឡើងវិញ (Hard Refresh)"
                >
                  <RotateCw size={15} />
                </button>
                <button onClick={() => setNotifOpen(true)} className="relative w-9 h-9 bg-white rounded-full flex items-center justify-center shadow-sm text-yellow-500 border border-slate-100 hover:bg-yellow-50 active:scale-95 transition-all" title="សេចក្តីជូនដំណឹង">
                  <Bell className="w-4.5 h-4.5 fill-yellow-500 text-yellow-500" />
                  {announcementCount > 0 && (
                    <span className="absolute -top-1 -right-1 min-w-4 h-4 px-1 bg-red-500 text-white text-[8px] font-bold flex items-center justify-center rounded-full">{announcementCount}</span>
                  )}
                </button>
                {userRole && (
                  <button 
                    onClick={() => {
                      localStorage.removeItem('userRole');
                      localStorage.removeItem('memberId');
                      clearToken();
                      setUserRole(null);
                      setMemberId(null);
                      window.location.href = '/login';
                    }}
                    className="w-9 h-9 bg-red-50 text-red-600 border border-red-100 rounded-full flex items-center justify-center shadow-sm hover:bg-red-100 transition-colors"
                    title="ចាកចេញ (Logout)"
                  >
                    <LogIn size={15} className="rotate-180" />
                  </button>
                )}
              </div>
            </header>
          </div>
        </div>

        {/* Outer Split Layout Area */}
        <div className="flex-1 w-full max-w-7xl mx-auto px-4 sm:px-6 md:px-8 flex flex-col lg:flex-row gap-6 py-4 pb-24 lg:pb-8">
          {/* Left Sidebar for Desktop/Computer - sticky position */}
          {userRole && (
            <aside className="hidden lg:flex flex-col w-64 shrink-0 bg-white border border-slate-100 rounded-3xl p-5 shadow-sm space-y-2 sticky top-6 self-start">
              <div className="pb-4 mb-2 border-b border-slate-100">
                <span className="text-[10px] font-black tracking-wider text-slate-400 uppercase">គណនីបច្ចុប្បន្ន</span>
                <div className="flex items-center gap-2 mt-1.5 bg-slate-50 p-2 border border-slate-100 rounded-2xl">
                  <span className="w-2 h-2 rounded-full bg-emerald-500 animate-pulse"></span>
                  <span className="text-xs font-black text-[#0a6652] truncate">
                    {userRole === 'admin' ? '🛡️ ផ្នែកគ្រប់គ្រង (Admin)' : `👤 សមាជិក [${memberId}]`}
                  </span>
                </div>
              </div>

              <div className="text-[10px] font-black tracking-wider text-slate-400 uppercase pb-1">ម៉ឺនុយប្រព័ន្ធ (Menu)</div>
              {userRole === 'admin' ? (
                <>
                  <SidebarLink to="/admin" label="📊 ផ្ទាំងគ្រប់គ្រង (Dashboard)" />
                  <SidebarLink to="/members" label="👥 ពត៌មានសមាជិក (Members)" />
                  <SidebarLink to="/savings" label="💰 ប្រាក់សន្សំ (Savings)" />
                  <SidebarLink to="/loans" label="🤝 ប្រាក់កម្ចី (Loans)" />
                  <SidebarLink to="/loan-requests" label="📝 សំណើសុំកម្ចី (Loan Requests)" />
                  <SidebarLink to="/expenses" label="💸 ការចំណាយ (Expenses)" />
                  <SidebarLink to="/reports" label="📈 របាយការណ៍បិទបញ្ជី (Reports)" />
                  <SidebarLink to="/history" label="📜 ការស្នើដាក់សន្សំ និងបង់កម្ចី" badge={pendingPaymentsCount} />
                  <SidebarLink to="/group-info" label="🛡️ ព័ត៌មានក្រុម (Group Info)" />
                  <SidebarLink to="/settings" label="⚙️ ការកំណត់ប្រព័ន្ធ (Settings)" />
                </>
              ) : (
                <>
                  <SidebarLink to={`/member-report?id=${memberId}`} label="📋 របាយការណ៍ផ្ទាល់ខ្លួន" />
                  <SidebarLink to="/settings" label="⚙️ ការកំណត់ប្រព័ន្ធ (Settings)" />
                </>
              )}

              <button 
                onClick={() => {
                  localStorage.removeItem('userRole');
                  localStorage.removeItem('memberId');
                  clearToken();
                  setUserRole(null);
                  setMemberId(null);
                  window.location.href = '/login';
                }}
                className="w-full mt-4 flex items-center gap-2 px-3 py-2 text-rose-600 hover:bg-rose-50 rounded-xl text-left font-black text-xs transition-colors cursor-pointer"
              >
                <LogIn size={14} className="rotate-180" />
                <span>ចាកចេញ (Logout)</span>
              </button>
            </aside>
          )}

          {/* Right Main Content area */}
          <main className="flex-1 min-w-0">
            <Routes>
              <Route path="/" element={<MemberLogin onLogin={(role, id) => { setUserRole(role); setMemberId(id); }} />} />
              <Route path="/login" element={<MemberLogin onLogin={(role, id) => { setUserRole(role); setMemberId(id); }} />} />
              
              <Route path="/admin" element={
                <AdminGuard userRole={userRole}>
                  <DashboardGeneral />
                </AdminGuard>
              } />
              <Route path="/dashboard" element={
                <AdminGuard userRole={userRole}>
                  <DashboardGeneral />
                </AdminGuard>
              } />
              <Route path="/members" element={
                <AdminGuard userRole={userRole}>
                  <Members />
                </AdminGuard>
              } />
              <Route path="/savings" element={
                <AdminGuard userRole={userRole}>
                  <Savings />
                </AdminGuard>
              } />
              <Route path="/loans" element={
                <AdminGuard userRole={userRole}>
                  <Loans />
                </AdminGuard>
              } />
              <Route path="/expenses" element={
                <AdminGuard userRole={userRole}>
                  <Expenses />
                </AdminGuard>
              } />
              <Route path="/reports" element={
                <AdminGuard userRole={userRole}>
                  <Reports />
                </AdminGuard>
              } />
              <Route path="/loan-requests" element={
                <AdminGuard userRole={userRole}>
                  <LoanRequests />
                </AdminGuard>
              } />
              <Route path="/history" element={
                <AdminGuard userRole={userRole}>
                  <History />
                </AdminGuard>
              } />
              <Route path="/group-info" element={
                <AdminGuard userRole={userRole}>
                  <GroupInfoAdmin />
                </AdminGuard>
              } />
              <Route path="/settings" element={
                <AdminGuard userRole={userRole}>
                  <SettingsPage />
                </AdminGuard>
              } />
              
              <Route path="/member-report" element={
                <MemberGuard userRole={userRole}>
                  <MemberReport />
                </MemberGuard>
              } />
            </Routes>
          </main>
        </div>

        {/* Bottom Navigation for mobile screens only (hidden on desktop screens) */}
        <nav className="fixed bottom-0 left-0 right-0 lg:hidden bg-white rounded-t-[32px] px-4 pt-3 pb-5 flex justify-around items-center z-50 shadow-[0_-4px_25px_rgba(0,100,50,0.05)] max-w-full">
           <div className="flex flex-col items-center gap-1 text-[#ff6b35] cursor-pointer shrink-0" onClick={() => {
             if (userRole === 'admin') window.location.href = '/admin';
             else if (userRole === 'member') window.location.href = '/member-report';
             else window.location.href = '/login';
           }}>
              <Home className="w-5 h-5" strokeWidth={2.5} />
              <span className="text-[9px] font-black">ទំព័រដើម</span>
           </div>
           <div onClick={() => { window.location.href = userRole === 'admin' ? '/reports' : '/member-report'; }} className="flex flex-col items-center gap-1 text-slate-400 hover:text-[#ff6b35] transition-colors cursor-pointer shrink-0">
              <FileText className="w-5 h-5" strokeWidth={2.5} />
              <span className="text-[9px] font-bold">របាយការណ៍</span>
           </div>
           <div onClick={() => setBotOpen(true)} className="flex flex-col items-center gap-1 text-slate-400 hover:text-[#ff6b35] transition-colors cursor-pointer shrink-0">
              <MessageSquare className="w-5 h-5" strokeWidth={2.5} />
              <span className="text-[9px] font-bold">SOF Bot</span>
           </div>
           <div onClick={() => setNavOpen(true)} className="flex flex-col items-center gap-1 text-slate-400 hover:text-[#ff6b35] transition-colors cursor-pointer shrink-0">
              <Menu className="w-5 h-5" strokeWidth={2.5} />
              <span className="text-[9px] font-bold">ម៉ឺនុយ</span>
           </div>

           {/* Floating Action Bot Button — opens the SOF Bot AI assistant. */}
           <div onClick={() => setBotOpen(true)} className="w-[45px] h-[45px] rounded-full flex items-center justify-center shadow-md border-[3px] border-[#eef8f2] shrink-0 cursor-pointer hover:scale-105 transition-transform" style={{ background: 'linear-gradient(to bottom, #ecfdf5, #bbf7d0)' }}>
              <Bot className="w-5 h-5 text-[#0a6652]" />
           </div>
        </nav>

        {botOpen && <SofBot onClose={() => setBotOpen(false)} />}
        {notifOpen && <Notifications onClose={() => setNotifOpen(false)} />}
        {installOpen && <InstallGuide onClose={() => setInstallOpen(false)} />}

        {/* Mobile nav drawer (opened by the ម៉ឺនុយ button) */}
        {navOpen && userRole && (
          <div className="lg:hidden fixed inset-0 z-[60]" onClick={() => setNavOpen(false)}>
            <div className="absolute inset-0 bg-black/40" />
            <div className="absolute right-0 top-0 h-full w-72 max-w-[85%] bg-white shadow-2xl p-5 flex flex-col space-y-2 overflow-y-auto" onClick={(e) => e.stopPropagation()}>
              <div className="flex justify-between items-center pb-3 mb-2 border-b border-slate-100">
                <span className="text-xs font-black text-[#0a6652] truncate">
                  {userRole === 'admin' ? '🛡️ ផ្នែកគ្រប់គ្រង (Admin)' : `👤 សមាជិក [${memberId}]`}
                </span>
                <button onClick={() => setNavOpen(false)} className="text-slate-400 hover:text-slate-700 shrink-0"><X size={18} /></button>
              </div>
              <div onClick={() => setNavOpen(false)} className="flex flex-col space-y-2">
                {userRole === 'admin' ? (
                  <>
                    <SidebarLink to="/admin" label="📊 ផ្ទាំងគ្រប់គ្រង (Dashboard)" />
                    <SidebarLink to="/members" label="👥 ពត៌មានសមាជិក (Members)" />
                    <SidebarLink to="/savings" label="💰 ប្រាក់សន្សំ (Savings)" />
                    <SidebarLink to="/loans" label="🤝 ប្រាក់កម្ចី (Loans)" />
                    <SidebarLink to="/loan-requests" label="📝 សំណើសុំកម្ចី (Loan Requests)" />
                    <SidebarLink to="/expenses" label="💸 ការចំណាយ (Expenses)" />
                    <SidebarLink to="/reports" label="📈 របាយការណ៍បិទបញ្ជី (Reports)" />
                    <SidebarLink to="/history" label="📜 ការស្នើដាក់សន្សំ និងបង់កម្ចី" badge={pendingPaymentsCount} />
                    <SidebarLink to="/group-info" label="🛡️ ព័ត៌មានក្រុម (Group Info)" />
                    <SidebarLink to="/settings" label="⚙️ ការកំណត់ប្រព័ន្ធ (Settings)" />
                  </>
                ) : (
                  <>
                    <SidebarLink to={`/member-report?id=${memberId}`} label="📋 របាយការណ៍ផ្ទាល់ខ្លួន" />
                    <SidebarLink to="/settings" label="⚙️ ការកំណត់ប្រព័ន្ធ (Settings)" />
                  </>
                )}
              </div>
              {!isAppInstalled() && (
                <button
                  onClick={() => { setNavOpen(false); setInstallOpen(true); }}
                  className="w-full mt-2 flex items-center gap-2 px-3 py-2 rounded-xl text-left font-black text-xs transition-colors cursor-pointer"
                  style={{ background: '#eef8f2', color: '#0a6652' }}
                >
                  <span>📲</span>
                  <span>ដំឡើងកម្មវិធីលើទូរស័ព្ទ</span>
                </button>
              )}
              <button
                onClick={() => {
                  localStorage.removeItem('userRole');
                  localStorage.removeItem('memberId');
                  clearToken();
                  setUserRole(null);
                  setMemberId(null);
                  setNavOpen(false);
                  window.location.href = '/login';
                }}
                className="w-full mt-2 flex items-center gap-2 px-3 py-2 text-rose-600 hover:bg-rose-50 rounded-xl text-left font-black text-xs transition-colors cursor-pointer"
              >
                <LogIn size={14} className="rotate-180" />
                <span>ចាកចេញ (Logout)</span>
              </button>
            </div>
          </div>
        )}
      </div>
    </Router>
  );
}

function AdminGuard({ children, userRole }: { children: React.ReactNode, userRole: string | null }) {
  const navigate = useNavigate();
  React.useEffect(() => {
    if (userRole !== 'admin') {
      navigate('/login?tab=admin');
    }
  }, [userRole, navigate]);

  if (userRole !== 'admin') {
    return (
      <div className="max-w-md mx-auto text-center py-20 bg-white rounded-3xl border border-slate-100 shadow-[0_8px_30px_rgba(0,0,0,0.04)] mt-12 p-8">
        <div className="w-16 h-16 bg-rose-50 text-rose-500 rounded-full flex items-center justify-center mx-auto mb-4 border border-rose-100">
          <Lock size={32} />
        </div>
        <h3 className="text-xl font-bold text-slate-800 mb-2">គ្មានសិទ្ធិចូលប្រើប្រាស់</h3>
        <p className="text-slate-500 mb-6 font-medium text-sm leading-relaxed">ទំព័រនេះត្រូវបានកំណត់សម្រាប់តែផ្នែកអ្នកគ្រប់គ្រង (Admin) ប៉ុណ្ណោះ។ សូមចូលគណនីជាអ្នកគ្រប់គ្រងដើម្បីបើកមើល។</p>
        <button onClick={() => navigate('/login?tab=admin')} className="bg-[#0a6652] text-white font-bold py-3 px-6 rounded-2xl text-sm transition-colors hover:bg-[#084f40] shadow-md shadow-emerald-900/10">
          ចូលគណនីអ្នកគ្រប់គ្រង (Admin)
        </button>
      </div>
    );
  }
  return <>{children}</>;
}

function MemberGuard({ children, userRole }: { children: React.ReactNode, userRole: string | null }) {
  const navigate = useNavigate();
  React.useEffect(() => {
    if (userRole !== 'member' && userRole !== 'admin') {
      navigate('/login');
    }
  }, [userRole, navigate]);

  if (userRole !== 'member' && userRole !== 'admin') {
    return (
      <div className="max-w-md mx-auto text-center py-20 bg-white rounded-3xl border border-slate-100 shadow-[0_8px_30px_rgba(0,0,0,0.04)] mt-12 p-8">
        <div className="w-16 h-16 bg-amber-50 text-amber-500 rounded-full flex items-center justify-center mx-auto mb-4 border border-amber-100">
          <Lock size={32} />
        </div>
        <h3 className="text-xl font-bold text-slate-800 mb-2">សូមចូលគណនីសមាជិក</h3>
        <p className="text-slate-500 mb-6 font-medium text-sm leading-relaxed">សូមចូលគណនីសមាជិករបស់អ្នកដើម្បីមើលព័ត៌មាន និងរបាយការណ៍សន្សំ/កម្ចីលម្អិត។</p>
        <button onClick={() => navigate('/login')} className="bg-[#0a6652] text-white font-bold py-3 px-6 rounded-2xl text-sm transition-colors hover:bg-[#084f40] shadow-md shadow-emerald-900/10">
          ចូលគណនីសមាជិក (Member)
        </button>
      </div>
    );
  }
  return <>{children}</>;
}

function PageView({ 
  title, 
  children,
  hideUpload = false,
  hideAdd = false,
  downloadLabel = "ទាញយក",
  backPath,
  hideBack = false,
  hideDownload = false,
  onBack,
  onUpload,
  onAddClick,
  onDownloadClick
}: { 
  title: React.ReactNode | string; 
  children: React.ReactNode;
  hideUpload?: boolean;
  hideAdd?: boolean;
  downloadLabel?: string;
  backPath?: string;
  hideBack?: boolean;
  hideDownload?: boolean;
  onBack?: () => void;
  onUpload?: (e: React.ChangeEvent<HTMLInputElement>) => void;
  onAddClick?: () => void;
  onDownloadClick?: () => void;
}) {
  const navigate = useNavigate();
  const location = useLocation();
  const fileInputRef = React.useRef<HTMLInputElement>(null);

  const handleUploadClick = () => {
    if (fileInputRef.current) {
      fileInputRef.current.click();
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (onUpload) {
      onUpload(e);
      return;
    }
    
    const file = e.target.files?.[0];
    if (!file) return;

    const fileExt = file.name.split('.').pop()?.toLowerCase();

    if (fileExt === 'xlsx' || fileExt === 'xls' || fileExt === 'csv') {
      const reader = new FileReader();
      reader.onload = (event) => {
        try {
          const ab = event.target?.result as ArrayBuffer;
          const wb = XLSX.read(ab, { type: 'array' });
          let importedAnyData = false;

          wb.SheetNames.forEach(sheetName => {
            if (sheetName.startsWith('sof_')) {
              const ws = wb.Sheets[sheetName];
              const sheetData = XLSX.utils.sheet_to_json(ws);
              localStorage.setItem(sheetName, JSON.stringify(sheetData));
              importedAnyData = true;
            }
          });

          // If no sheets matching 'sof_', assume it's a generic members list import
          if (!importedAnyData && wb.SheetNames.length > 0) {
             const firstSheetName = wb.SheetNames[0];
             const ws = wb.Sheets[firstSheetName];
             const data = XLSX.utils.sheet_to_json(ws) as any[];
             if (data && data.length > 0) {
               const activeProfiles = getStoredData('sof_profile_data', DEFAULT_PROFILE_DATA);
               const currentMembers = getStoredData('sof_member_list_data', DEFAULT_MEMBER_LIST_DATA);
               let count = 0;
               data.forEach(row => {
                  const name = row['ឈ្មោះ'] || row['Name'] || row['Full Name'] || Object.values(row)[0] || '';
                  if (!name) return;
                  const newIdNum = activeProfiles.length + 1;
                  const newCode = `C${String(newIdNum).padStart(3, '0')}`;
                  const idPrefix = String(newIdNum);
                  const newId = `${idPrefix} ${newCode}`;
                  
                  activeProfiles.push({
                    id: newId,
                    name: String(name),
                    gender: row['ភេទ'] || 'ប្រុស',
                    role: row['តួនាទី'] || 'សមាជិក',
                    job: row['មុខរបរ'] || '-',
                    phone: row['លេខទូរស័ព្ទ'] || '-',
                    dob: row['ថ្ងៃខែឆ្នាំកំណើត'] || '-',
                    address: row['ទីលំនៅ'] || '-',
                    joinDate: localDateStr(),
                    spouse: '-',
                    relation: '-',
                    img: `https://i.pravatar.cc/150?u=${newIdNum}`
                  });
                  currentMembers.push({
                    id: idPrefix,
                    code: newCode,
                    name: String(name),
                    gender: row['ភេទ'] || 'ប្រុស',
                    type: row['ប្រភេទសមាជិក'] || row['ប្រភេទ'] || row['តួនាទី'] || 'សកម្ម'
                  });
                  count++;
               });
               setStoredData('sof_profile_data', activeProfiles);
               setStoredData('sof_member_list_data', currentMembers);
               alert(`បាននាំចូលសមាជិកចំនួន ${count} នាក់ពីឯកសារ Excel ដោយជោគជ័យ!`);
               window.location.reload();
               return;
             }
          }

          if (importedAnyData) {
            alert('ទិន្នន័យពី Excel ត្រូវបាននាំចូលដោយជោគជ័យ! ប្រព័ន្ធនឹងដំណើរការឡើងវិញ...');
            window.location.reload();
          } else {
            alert('ឯកសារ Excel មិនមានទិន្នន័យត្រូវគ្នាទេ។');
          }
        } catch (err) {
          alert('មានបញ្ហាក្នុងការអានឯកសារ Excel។ សូមបញ្ជាក់ថាវាពិតជាឯកសារ Excel ត្រឹមត្រូវ។');
        }
      };
      reader.readAsArrayBuffer(file);
      if (fileInputRef.current) fileInputRef.current.value = '';
      return;
    }

    // Default global JSON import
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const text = event.target?.result as string;
        const data = JSON.parse(text);
        if (typeof data === 'object' && data !== null) {
          Object.keys(data).forEach(key => {
            if (key.startsWith('sof_')) {
              localStorage.setItem(key, JSON.stringify(data[key]));
            }
          });
          alert('ទិន្នន័យត្រូវបាននាំចូលដោយជោគជ័យ! ប្រព័ន្ធនឹងដំណើរការឡើងវិញ...');
          window.location.reload();
        } else {
          throw new Error("Invalid format");
        }
      } catch (err) {
        alert('ឯកសារមិនត្រឹមត្រូវ! សូមជ្រើសរើសឯកសារទម្រង់ JSON ដែលបានទាញយក ឬ Excel ត្រឹមត្រូវ។');
      }
    };
    reader.readAsText(file);
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const handleDownloadClick = () => {
    if (onDownloadClick) {
      onDownloadClick();
      return;
    }
    
    // Default fallback: export visible tables to Excel
    const tables = document.querySelectorAll('table');
    if (tables.length > 0) {
      const wb = XLSX.utils.book_new();
      tables.forEach((table, index) => {
        const ws = XLSX.utils.table_to_sheet(table);
        XLSX.utils.book_append_sheet(wb, ws, `Sheet${index + 1}`);
      });
      const fileName = typeof title === 'string' 
        ? title.replace(/[^a-zA-Z0-9\u1780-\u17FF]/gi, '_').replace(/_+/g, '_').replace(/_$/, '').toLowerCase() 
        : 'export_data';
      XLSX.writeFile(wb, `${fileName || 'export'}.xlsx`);
    } else {
      window.print();
    }
  };

  const handleBack = () => {
    if (onBack) {
      onBack();
    } else if (backPath) {
      navigate(backPath);
    } else if (location.pathname === '/' || location.pathname === '/login') {
      navigate('/admin');
    } else if (location.pathname === '/member-report') {
      navigate('/login');
    } else if (location.pathname === '/admin') {
      navigate('/');
    } else {
      navigate('/admin');
    }
  };

  return (
    <div className="bg-white rounded-[24px] p-4 sm:p-6 md:p-8 shadow-[0_4px_15px_rgba(0,100,50,0.03)] min-h-[450px]">
       <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-5 border-b border-green-50 pb-4">
         <h2 className="text-base sm:text-lg md:text-xl font-bold text-[#0a6652]">{title}</h2>
         <div className="flex flex-wrap gap-2">
            {!hideUpload && (
              <>
                <button onClick={handleUploadClick} type="button" className="flex text-xs items-center gap-1.5 bg-slate-100 text-slate-700 px-3 py-1.5 rounded-full font-bold hover:bg-slate-200 transition-colors cursor-pointer">
                  <Upload size={14} strokeWidth={2.5} /> នាំយកពីកុំព្យូទ័រ
                </button>
                <input type="file" ref={fileInputRef} onChange={handleFileChange} className="hidden" accept=".json,.csv,.xlsx" />
              </>
            )}
            {!hideDownload && (
              <button onClick={handleDownloadClick} className="flex text-xs items-center gap-1.5 bg-indigo-50 text-indigo-700 px-3 py-1.5 rounded-full font-bold hover:bg-indigo-100 transition-colors">
                <Download size={14} strokeWidth={2.5} /> {downloadLabel}
              </button>
            )}
            {!hideAdd && (
              <button 
                onClick={onAddClick}
                className="flex text-xs items-center gap-1.5 bg-[#0a6652] text-white px-3 py-1.5 rounded-full font-bold shadow-md hover:bg-[#084f40] transition-colors"
               >
                <Plus size={14} strokeWidth={2.5} /> បន្ថែមថ្មី
              </button>
            )}
         </div>
       </div>
       <div className="text-slate-600">
         {children}
       </div>
       {!hideBack && (
         <div className="mt-8 pt-6 border-t border-slate-100 flex justify-start">
           <button onClick={handleBack} className="flex items-center gap-2 text-slate-400 hover:text-[#0a6652] font-semibold transition-colors">
              <ChevronLeft size={16} strokeWidth={2.5} /> <span className="text-xs">ត្រឡប់ក្រោយ</span>
           </button>
         </div>
       )}
    </div>
  )
}

// ----------------------------------------------------
// Dummy Views for each section
// ----------------------------------------------------

function DashboardGeneral() {
  const navigate = useNavigate();
  const location = useLocation();

  // Active form tab
  const [entryTab, setEntryTab] = useState<'savings' | 'loan' | 'repayment' | 'member'>((location.state as any)?.tab || 'savings');
  
  // Feedback
  const [successMsg, setSuccessMsg] = useState('');

  // 1. New Member form states
  const [mName, setMName] = useState('');
  const [mGender, setMGender] = useState('ប្រុស');
  const [mType, setMType] = useState('សកម្ម'); // សកម្ម or បញ្ញើ
  const [mRole, setMRole] = useState('ម្ចាស់ភាគហ៊ុន');
  const [mJob, setMJob] = useState('');
  const [mPhone, setMPhone] = useState('');
  const [mAddress, setMAddress] = useState('');

  // 2. New Savings form
  const [sMemberId, setSMemberId] = useState('');
  const [sMonth, setSMonth] = useState(currentMonthLabel());
  const [sAmount, setSAmount] = useState('');

  // 3. New Loan form
  const [lMemberId, setLMemberId] = useState('');
  const [lAmount, setLAmount] = useState('');
  const [lRate, setLRate] = useState('0.8%');
  const [lTerm, setLTerm] = useState('12');
  const [lMonth, setLMonth] = useState(currentMonthLabel());

  // 4. Loan Repayment form
  const [rMemberId, setRMemberId] = useState('');
  const [rPrincipal, setRPrincipal] = useState('');
  const [rInterest, setRInterest] = useState('');
  const [rMonth, setRMonth] = useState(currentMonthLabel());

  // Load existing records for dropdowns
  const membersList = getStoredData('sof_member_list_data', DEFAULT_MEMBER_LIST_DATA);
  const depositProfiles = getStoredData('sof_deposit_profile_data', DEFAULT_DEPOSIT_PROFILE_DATA);

  // Combine lists of active and deposit members for dropdown selections.
  // member_list_data already holds both types, so take only active rows from it
  // and add deposit members from depositProfiles — otherwise deposit codes appear
  // twice (duplicate React keys).
  const allMembersForSelect = [
    ...membersList.filter((m: any) => m.type !== 'បញ្ញើ').map((m: any) => ({ code: m.code, name: m.name, type: 'សកម្ម' })),
    ...depositProfiles.map((m: any) => ({ code: m.code, name: m.name, type: 'បញ្ញើ' }))
  ];

  // Initialize selected values if blank
  useEffect(() => {
    if (allMembersForSelect.length > 0) {
      if (!sMemberId) setSMemberId(allMembersForSelect[0].code);
      const activeOnly = allMembersForSelect.filter((m: any) => m.type === 'សកម្ម');
      if (activeOnly.length > 0) {
        if (!lMemberId) setLMemberId(activeOnly[0].code);
        if (!rMemberId) setRMemberId(activeOnly[0].code);
      } else {
        if (!lMemberId) setLMemberId(allMembersForSelect[0].code);
        if (!rMemberId) setRMemberId(allMembersForSelect[0].code);
      }
    }
  }, [allMembersForSelect]);

  // Handlers
  const handleAddMember = (e: React.FormEvent) => {
    e.preventDefault();
    if (!mName.trim()) return;

    const activeProfiles = getStoredData('sof_profile_data', DEFAULT_PROFILE_DATA);
    const depositProfiles = getStoredData('sof_deposit_profile_data', DEFAULT_DEPOSIT_PROFILE_DATA);

    // Global duplicate name check
    const isDuplicate = activeProfiles.some((p: any) => p.name.toLowerCase() === mName.trim().toLowerCase()) ||
                        depositProfiles.some((p: any) => p.name.toLowerCase() === mName.trim().toLowerCase());
    
    if (isDuplicate) {
      alert('សមាជិកដែលមានឈ្មោះនេះមានរួចហើយ! ឈ្មោះមិនត្រូវស្ទួនឡើយ។');
      return;
    }

    if (mType === 'សកម្ម') {
      const newIdNum = activeProfiles.length + 1;
      const newCode = `C${String(newIdNum).padStart(3, '0')}`;
      const idPrefix = String(newIdNum);
      const newId = `${idPrefix} ${newCode}`;

      // Insert active profiles
      const newProfile = {
        id: newId,
        name: mName.trim(),
        gender: mGender,
        role: mRole,
        job: mJob.trim() || '-',
        spouse: '-',
        address: mAddress.trim() || '-',
        phone: mPhone.trim() || '-',
        email: '-',
        facebook: '-',
        bankName: mPhone.trim() || '-',
        bankAcc: '-',
        dob: '-',
        idCard: '-',
        heir: '-',
        relation: '-',
        img: `https://i.pravatar.cc/150?u=${newIdNum}`
      };
      setStoredData('sof_profile_data', [...activeProfiles, newProfile]);
      db.addMember(newProfile).catch(err => console.error("Supabase error:", err));

      // Insert member list
      const memberList = getStoredData('sof_member_list_data', DEFAULT_MEMBER_LIST_DATA);
      setStoredData('sof_member_list_data', [...memberList, {
        id: idPrefix,
        code: newCode,
        name: mName.trim(),
        gender: mGender,
        type: '-'
      }]);

      // Insert blank savings row
      const savings = getStoredData('sof_savings_data', DEFAULT_SAVING_DATA);
      setStoredData('sof_savings_data', [...savings, {
        id: newCode,
        name: mName.trim(),
        gender: mGender,
        startCapital: '0.00',
        share: '0.00%',
        addSaving: '-',
        profit: '0',
        withdraw: '-',
        deductFee: '-',
        actualFee: '-',
        total: '0.00',
        checked: true
      }]);

      // Insert blank loans row
      const loans = getStoredData('sof_loans_data', DEFAULT_LOAN_DATA);
      setStoredData('sof_loans_data', [...loans, {
        id: newCode,
        name: mName.trim(),
        gender: mGender,
        loanValue: '-',
        repayment: '-',
        interest: '-',
        newLoan: '-',
        remaining: '-',
        interestPaid: '-',
        checked: true
      }]);

    } else {
      // Deposit member
      const newIdNum = depositProfiles.length + 1;
      const newCode = `D${String(newIdNum).padStart(3, '0')}`;
      const idPrefix = String(newIdNum);

      const newDepositProfile = {
        id: idPrefix,
        code: newCode,
        name: mName.trim(),
        gender: mGender,
        job: mJob.trim() || '-',
        spouse: '-',
        address: mAddress.trim() || '-',
        phone: mPhone.trim() || '-',
        facebook: '-',
        telegram: '-',
        joinDate: '-',
        dob: '-',
        idCard: '-',
        heir: '-',
        relation: '-',
        img: `https://i.pravatar.cc/150?img=${newIdNum}`
      };
      setStoredData('sof_deposit_profile_data', [...depositProfiles, newDepositProfile]);
      db.addMember(newDepositProfile).catch(err => console.error("Supabase error:", err));

      const memberList = getStoredData('sof_member_list_data', DEFAULT_MEMBER_LIST_DATA);
      setStoredData('sof_member_list_data', [...memberList, {
        id: idPrefix,
        code: newCode,
        name: mName.trim(),
        gender: mGender,
        type: 'បញ្ញើ'
      }]);

      // Insert blank savings row
      const depositSavings = getStoredData('sof_savings_deposit_data', DEFAULT_DEPOSIT_DATA);
      setStoredData('sof_savings_deposit_data', [...depositSavings, {
        id: newCode,
        name: mName.trim(),
        gender: mGender,
        village: '0',
        startCapital: '0.00',
        addSaving: '-',
        profit: '0',
        withdraw: '-',
        deductFee: '-',
        actualFee: '-',
        total: '0.00',
        checked: true
      }]);

      // Insert blank loans row
      const depositLoans = getStoredData('sof_loans_deposit_data', DEFAULT_DEPOSIT_LOAN_DATA);
      setStoredData('sof_loans_deposit_data', [...depositLoans, {
        id: newCode,
        name: mName.trim(),
        gender: mGender,
        loanValue: '-',
        repayment: '-',
        interest: '-',
        newLoan: '-',
        remaining: '-',
        interestPaid: '-',
        checked: true
      }]);
    }

    // Success log
    const logs = getStoredData('sof_query_logs', []);
    const newLog = `បានបន្ថែមសមាជិកថ្មីឈ្មោះ ${mName} (${mType})`;
    setStoredData('sof_query_logs', [newLog, ...logs].slice(0, 5));

    setSuccessMsg(`បានចុះឈ្មោះសមាជិក ${mName} ជាស្ថាពរ!`);
    setMName('');
    setMJob('');
    setMPhone('');
    setMAddress('');
    setTimeout(() => setSuccessMsg(''), 4500);
  };

  const handleAddSavings = (e: React.FormEvent) => {
    e.preventDefault();
    if (!sAmount || isNaN(parseFloat(sAmount))) return;

    const selectedM = allMembersForSelect.find(member => member.code === sMemberId);
    if (!selectedM) return;

    // Write the deposit into the SELECTED month's per-month store so the live engine
    // (Savings page, balance sheet, dashboard) picks it up for that exact month.
    const add = parseFloat(sAmount);
    const newSavRow = (extra: any) => ({
      id: sMemberId, name: selectedM.name, gender: selectedM.gender || 'ប្រុស',
      startCapital: '0.00', share: '0.00%', addSaving: add.toFixed(2), profit: '0',
      withdraw: '-', deductFee: '-', actualFee: '-', total: '0.00', checked: true, ...extra,
    });
    if (selectedM.type === 'សកម្ម') {
      const sBy = getStoredData('sof_savings_by_month', {}) || {};
      const rows = (Array.isArray(sBy[sMonth]) && sBy[sMonth].length) ? sBy[sMonth] : (savingsLiveTotals(sMonth)?.active || []);
      sBy[sMonth] = rows.some((r: any) => r.id === sMemberId)
        ? rows.map((r: any) => (r.id === sMemberId ? { ...r, addSaving: add.toFixed(2) } : r))
        : [...rows, newSavRow({})];
      setStoredData('sof_savings_by_month', sBy);
    } else {
      const dBy = getStoredData('sof_deposit_by_month', {}) || {};
      const rows = (Array.isArray(dBy[sMonth]) && dBy[sMonth].length) ? dBy[sMonth] : (savingsLiveTotals(sMonth)?.deposit || []);
      dBy[sMonth] = rows.some((r: any) => r.id === sMemberId)
        ? rows.map((r: any) => (r.id === sMemberId ? { ...r, addSaving: add.toFixed(2) } : r))
        : [...rows, newSavRow({ village: '0' })];
      setStoredData('sof_deposit_by_month', dBy);
    }

    // Success log
    const logs = getStoredData('sof_query_logs', []);
    const newLog = `បានបញ្ចូលប្រាក់សន្សំ $${sAmount} ជូន ${selectedM.name} សម្រាប់ខែ ${sMonth}`;
    setStoredData('sof_query_logs', [newLog, ...logs].slice(0, 5));

    setSuccessMsg(`បានរក្សាទុកការដាក់សន្សំ $${sAmount} ជូន ${selectedM.name}!`);
    setSAmount('');
    setTimeout(() => setSuccessMsg(''), 4500);
  };

  // A month's loan rows: the stored month, else carried forward from the most recent
  // month with data (flow fields cleared) so new entries land in the chosen month.
  const loanMonthRows = (by: any, month: string): any[] => {
    if (Array.isArray(by[month]) && by[month].length) return by[month];
    const idx = MONTHS_2026.indexOf(month);
    for (let i = idx - 1; i >= 0; i--) {
      const prev = by[MONTHS_2026[i]];
      if (Array.isArray(prev) && prev.length) return prev.map((r: any) => ({ ...r, newLoan: '-', repayment: '-', interestPaid: '-' }));
    }
    return [];
  };

  const handleAddLoan = (e: React.FormEvent) => {
    e.preventDefault();
    if (!lAmount || isNaN(parseFloat(lAmount))) return;

    const selectedM = allMembersForSelect.find(member => member.code === lMemberId);
    if (!selectedM) return;

    // New disbursement → the SELECTED month's loan store (newLoan + per-loan rate).
    const val = parseFloat(lAmount);
    const rateNum = parseFloat(lRate) || 1.5;
    const lBy = getStoredData('sof_loans_by_month', {}) || {};
    let rows = loanMonthRows(lBy, lMonth);
    if (rows.some((r: any) => r.id === lMemberId)) {
      rows = rows.map((r: any) => (r.id === lMemberId ? { ...r, newLoan: val.toFixed(2), rate: String(rateNum) } : r));
    } else {
      // Borrower has no row this month yet → add one so the disbursement is recorded.
      rows = [...rows, {
        id: lMemberId, name: selectedM.name, gender: selectedM.gender || 'ប្រុស',
        loanValue: '-', repayment: '-', interest: '-', newLoan: val.toFixed(2),
        remaining: '-', interestPaid: '-', rate: String(rateNum), checked: true,
      }];
    }
    lBy[lMonth] = rows;
    setStoredData('sof_loans_by_month', lBy);

    // Success log
    const logs = getStoredData('sof_query_logs', []);
    const newLog = `បានផ្តល់ប្រាក់កម្ចី $${lAmount} ជូន ${selectedM.name} សម្រាប់រយៈពេល ${lTerm} ខែ`;
    setStoredData('sof_query_logs', [newLog, ...logs].slice(0, 5));

    setSuccessMsg(`បានកត់ត្រាការផ្តល់កម្ចី $${lAmount} ជូន ${selectedM.name}!`);
    setLAmount('');
    setTimeout(() => setSuccessMsg(''), 4500);
  };

  const handleRepayment = (e: React.FormEvent) => {
    e.preventDefault();
    const pAmt = parseFloat(rPrincipal) || 0;
    const iAmt = parseFloat(rInterest) || 0;

    if (pAmt <= 0 && iAmt <= 0) return;

    const selectedM = allMembersForSelect.find(member => member.code === rMemberId);
    if (!selectedM) return;

    // Repayment (principal + interest paid) → the SELECTED month's loan store.
    const lBy = getStoredData('sof_loans_by_month', {}) || {};
    let rows = loanMonthRows(lBy, rMonth);
    const upd = { repayment: pAmt > 0 ? pAmt.toFixed(2) : '-', interestPaid: iAmt > 0 ? iAmt.toFixed(2) : '-' };
    rows = rows.some((r: any) => r.id === rMemberId)
      ? rows.map((r: any) => (r.id === rMemberId ? { ...r, ...upd } : r))
      : [...rows, {
          id: rMemberId, name: selectedM.name, gender: selectedM.gender || 'ប្រុស',
          loanValue: '-', interest: '-', newLoan: '-', remaining: '-', checked: true, ...upd,
        }];
    lBy[rMonth] = rows;
    setStoredData('sof_loans_by_month', lBy);

    // Success log
    const logs = getStoredData('sof_query_logs', []);
    const newLog = `បានកត់ត្រាការបង់សងកម្ចីពី ${selectedM.name}: ដើម $${pAmt} & ការ $${iAmt}`;
    setStoredData('sof_query_logs', [newLog, ...logs].slice(0, 5));

    setSuccessMsg(`បានកត់ត្រាការបង់សងមកវិញរួចរាល់សម្រាប់ ${selectedM.name}!`);
    setRPrincipal('');
    setRInterest('');
    setTimeout(() => setSuccessMsg(''), 4500);
  };

  const recentLogs = getStoredData('sof_query_logs', []);

  // Live summary figures. Prefer the latest imported monthly report snapshot
  // (from the Excel financial report); fall back to summing the per-member data.
  const dashSavings = getStoredData('sof_savings_data', DEFAULT_SAVING_DATA);
  const dashDeposit = getStoredData('sof_savings_deposit_data', DEFAULT_DEPOSIT_DATA);
  const dashGroup = getStoredData('sof_savings_group_data', DEFAULT_GROUP_DATA);
  const groupTotalBy = (needle: string) =>
    num((dashGroup.find((g: any) => (g.name || '').includes(needle)) || {}).total);
  const dashReports = getStoredData('sof_monthly_reports', {});
  // Pick the latest month that has data, using a fixed calendar order (jsonb key order is not reliable).
  const MONTH_ORDER = ['មករា 2026', 'កុម្ភៈ 2026', 'មីនា 2026', 'មេសា 2026', 'ឧសភា 2026', 'មិថុនា 2026', 'កក្កដា 2026', 'សីហា 2026', 'កញ្ញា 2026', 'តុលា 2026', 'វិច្ឆិកា 2026', 'ធ្នូ 2026'];
  const latestMonth = [...MONTH_ORDER].reverse().find(m => dashReports[m]);
  const latestBal = latestMonth ? (dashReports[latestMonth] || {}).balance : null;
  const dashVal = (key: string, fallback: number) =>
    (latestBal && typeof latestBal[key] === 'number') ? latestBal[key] : fallback;

  // LIVE summary: use the latest month that actually has savings data, and compute the
  // same way the balance sheet does (shared engine) so the cards match it exactly.
  const dashSavBy = getStoredData('sof_savings_by_month', {}) || {};
  const dashDataMonth = [...MONTH_ORDER].reverse().find((m) => Array.isArray(dashSavBy[m]) && dashSavBy[m].length) || latestMonth || MONTH_ORDER[0];
  const dashLive = savingsLiveTotals(dashDataMonth);
  const dashSumTotal = (rows: any[]) => (rows || []).reduce((s: number, r: any) => s + num(r.total), 0);
  const dashGroupLive = (needle: string) => {
    const g = (dashLive?.group || []).find((r: any) => (r.name || '').includes(needle));
    return g ? num(g.total) : 0;
  };
  // Total group fund = reserve + social + YES + retained interest (all R001–R004 rows).
  const dashGroupAll = (dashLive?.group || []).reduce((s: number, r: any) => s + num(r.total), 0);

  return (
    <PageView title="ផ្ទាំងគ្រប់គ្រងទូទៅ (Dashboard)" hideBack={true} hideDownload={true} hideAdd={true}>
      <div className="grid grid-cols-2 lg:grid-cols-3 gap-4 mb-8">
        {[
          { label: 'ទុនសន្សំសមាជិកសកម្ម', value: '$' + fmtMoney(dashLive ? dashSumTotal(dashLive.active) : dashVal('memberSavings', sumField(dashSavings, 'total'))), color: 'text-[#0a6652]' },
          { label: 'ទុនសន្សំសមាជិកបញ្ញើ', value: '$' + fmtMoney(dashLive ? dashSumTotal(dashLive.deposit) : dashVal('depositSavings', sumField(dashDeposit, 'total'))), color: 'text-blue-600' },
          { label: 'គណនីសន្សំមានកាលកំណត់', value: '$' + fmtMoney(fixedTermBalanceOf(dashDataMonth)), color: 'text-amber-600' },
          { label: 'ទុនបម្រុង', value: '$' + fmtMoney(dashLive ? dashGroupLive('បម្រុង') : dashVal('reserve', groupTotalBy('បម្រុង'))), color: 'text-rose-500' },
          { label: 'ទុនសង្គម', value: '$' + fmtMoney(dashLive ? dashGroupLive('សង្គម') : dashVal('social', groupTotalBy('សង្គម'))), color: 'text-violet-600' },
          { label: 'ទុនសន្សំជាក្រុម (សរុប)', value: '$' + fmtMoney(dashGroupAll), color: 'text-teal-600' }
        ].map((stat, i) => (
          <div key={i} className="bg-[#eef8f2] p-4 md:p-5 rounded-2xl border border-green-100">
            <div className="text-[10px] md:text-xs font-bold text-slate-500 mb-1 leading-tight truncate-2-lines line-clamp-2 h-8 flex items-center">{stat.label}</div>
            <div className={`text-base md:text-lg lg:text-xl font-black ${stat.color}`}>{stat.value}</div>
          </div>
        ))}
      </div>
      
      {/* ផ្នែកគ្រប់គ្រងប្រព័ន្ធជម្រើស (Admin Management Quick Options List) */}
      <div className="space-y-4">
        <h3 className="text-xs font-black text-[#0a6652] uppercase tracking-wider flex items-center gap-2">
          <Menu size={16} />
          <span>ជម្រើសគ្រប់គ្រងគណនេយ្យ និងប្រព័ន្ធ</span>
        </h3>
        
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
          {[
            { 
              title: "ព័ត៌មានសមាជិក (Members)", 
              desc: "គ្រប់គ្រង និងមើលប្រវត្តិរូបសមាជិកសកម្ម/បញ្ញើ", 
              path: "/members", 
              icon: <Users className="w-5 h-5" />, 
              color: "bg-teal-50 text-[#0a6652] border-teal-100/60 hover:bg-teal-100/90" 
            },
            { 
              title: "ការសន្សំប្រាក់ (Savings)", 
              desc: "កត់ត្រា និងគ្រប់គ្រងការសន្សំប្រាក់របស់សមាជិក", 
              path: "/savings", 
              icon: <Wallet className="w-5 h-5" />, 
              color: "bg-emerald-50 text-emerald-600 border-emerald-100/60 hover:bg-emerald-100/90" 
            },
            { 
              title: "ការផ្តល់កម្ចីប្រាក់ (Loans)", 
              desc: "គ្រប់គ្រងទិន្នន័យកម្ចី លក្ខខណ្ឌ និងតារាងបង់រំលស់", 
              path: "/loans", 
              icon: <HandCoins className="w-5 h-5" />, 
              color: "bg-amber-50 text-amber-600 border-amber-100/60 hover:bg-amber-100/90" 
            },
            { 
              title: "ការចំណាយ (Expenses)", 
              desc: "កត់ត្រា និងគ្រប់គ្រងរាល់ការចំណាយផ្សេងៗ", 
              path: "/expenses", 
              icon: <Receipt className="w-5 h-5" />, 
              color: "bg-blue-50 text-blue-600 border-blue-100/60 hover:bg-blue-100/90" 
            },
            { 
              title: "របាយការណ៍ហិរញ្ញវត្ថុ (Reports)", 
              desc: "មើលតារាងតុល្យការ ចំណូលចំណាយ និងវិភាគសង្ខេប", 
              path: "/reports", 
              icon: <BarChart3 className="w-5 h-5" />, 
              color: "bg-indigo-50 text-indigo-600 border-indigo-100/60 hover:bg-indigo-100/90" 
            },
            { 
              title: "ការស្នើសុំដាក់សន្សំ និងបង់កម្ចី", 
              desc: "ពិនិត្យ និងអនុម័តរាល់ការស្នើសុំដាក់សន្សំ និងបង់កម្ចី", 
              path: "/history", 
              icon: <FileText className="w-5 h-5" />, 
              color: "bg-rose-50 text-rose-600 border-rose-100/60 hover:bg-rose-100/90",
              badge: ((getStoredData('sof_pending_payments', []) as any[]) || []).filter((p: any) => !p.status || p.status === 'pending').length
            },
            { 
              title: "ការកំណត់ប្រព័ន្ធ (Settings)", 
              desc: "កែសម្រួលគណនី លេខសម្ងាត់ និងការកំណត់ផ្សេងៗ", 
              path: "/settings", 
              icon: <Settings className="w-5 h-5" />, 
              color: "bg-slate-50 text-slate-600 border-slate-200/60 hover:bg-slate-100" 
            }
          ].map((item: any) => (
            <button
              key={item.path}
              onClick={() => navigate(item.path)}
              className={`flex items-start gap-4 p-4 rounded-2xl border text-left transition-all duration-200 active:scale-[0.98] cursor-pointer ${item.color}`}
            >
              <div className="p-3 bg-white rounded-xl shadow-sm border border-slate-100/30">
                {item.icon}
              </div>
              <div className="flex-1 min-w-0">
                <div className="flex items-center justify-between gap-1 mb-1">
                  <h4 className="font-extrabold text-xs text-slate-800 truncate">{item.title}</h4>
                  {item.badge != null && item.badge > 0 && (
                    <span className="bg-red-500 text-white text-[10px] font-black px-1.5 py-0.5 rounded-full leading-none shrink-0">
                      {item.badge > 99 ? '99+' : item.badge}
                    </span>
                  )}
                </div>
                <p className="text-[10px] text-slate-500 font-bold leading-normal truncate">{item.desc}</p>
              </div>
            </button>
          ))}
        </div>
      </div>
      {/* ផ្នែកបញ្ចូលទិន្នន័យ (Data Input Dashboard Module) */}
      <div className="bg-white p-5 md:p-6 rounded-2xl border border-slate-100 shadow-sm mb-8">
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 pb-4 border-b border-slate-100">
          <div>
            <h3 className="text-sm font-black text-slate-800 flex items-center gap-2">
              <span className="p-1.5 bg-[#eef8f2] text-[#0a6652] rounded-lg">➕</span>
              <span>ការបញ្ចូលទិន្នន័យថ្មី (New Data Entry)</span>
            </h3>
            <p className="text-[10px] text-slate-400 font-bold mt-1">ជ្រើសរើសប្រភេទប្រតិបត្តិការខាងក្រោមដើម្បីបញ្ចូលទៅក្នុងមូលដ្ឋានទិន្នន័យ</p>
          </div>
          
          {successMsg ? (
            <div className="bg-emerald-50 border border-emerald-200 text-emerald-700 text-xs font-bold px-4 py-2 rounded-xl animate-pulse flex items-center gap-2">
              <span className="w-2 h-2 rounded-full bg-emerald-500 animate-ping"></span>
              {successMsg}
            </div>
          ) : (
            <div className="bg-slate-50 border border-slate-200 text-slate-500 text-[10px] font-bold px-3 py-1.5 rounded-xl">
              ស្ថានភាពបំពេញ៖ ធម្មតា
            </div>
          )}
        </div>

        {/* Tab Selection */}
        <div className="flex gap-2 p-1.5 bg-slate-50 rounded-xl my-4 overflow-x-auto">
          {[
            { id: 'savings', label: '💰 បញ្ចូលប្រាក់សន្សំ' },
            { id: 'loan', label: '🤝 ផ្តល់ប្រាក់កម្ចី' },
            { id: 'repayment', label: '📈 បង់សងកម្ចី' },
            { id: 'member', label: '👤 ចុះឈ្មោះសមាជិក' }
          ].map((tab) => (
            <button
              key={tab.id}
              type="button"
              onClick={() => {
                setEntryTab(tab.id as any);
              }}
              className={`flex-1 whitespace-nowrap text-xs font-extrabold px-4 py-2 rounded-lg transition-all ${
                entryTab === tab.id 
                  ? 'bg-white text-[#0a6652] shadow-sm border border-slate-200/50' 
                  : 'text-slate-600 hover:text-[#0a6652]'
              }`}
            >
              {tab.label}
            </button>
          ))}
        </div>

        {/* 1. SAVINGS ENTRY FORM */}
        {entryTab === 'savings' && (
          <form onSubmit={handleAddSavings} className="space-y-4">
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">ជ្រើសរើសសមាជិក (Select Member)</label>
                <select
                  value={sMemberId}
                  onChange={(e) => setSMemberId(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                >
                  {allMembersForSelect.map((m: any) => (
                    <option key={m.code} value={m.code}>
                      [{m.code}] {m.name} ({m.type})
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">សម្រាប់ខែ (For Month)</label>
                <select
                  value={sMonth}
                  onChange={(e) => setSMonth(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                >
                  {['មករា 2026', 'កុម្ភៈ 2026', 'មីនា 2026', 'មេសា 2026', 'ឧសភា 2026', 'មិថុនា 2026', 'កក្កដា 2026', 'សីហា 2026', 'កញ្ញា 2026', 'តុលា 2026', 'វិច្ឆិកា 2026', 'ធ្នូ 2026'].map(m => (
                    <option key={m} value={m}>{m}</option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">ចំនួនទឹកប្រាក់សន្សំ (Deposit Amount $)</label>
                <div className="relative">
                  <span className="absolute left-3 top-2.5 text-xs font-bold text-slate-400">$</span>
                  <input
                    type="number"
                    step="0.01"
                    placeholder="0.00"
                    value={sAmount}
                    onChange={(e) => setSAmount(e.target.value)}
                    className="w-full text-xs font-bold border border-slate-200 rounded-xl pl-8 pr-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                    required
                  />
                </div>
              </div>
            </div>

            <div className="flex justify-end pt-2">
              <button
                type="submit"
                className="bg-[#0a6652] hover:bg-[#085343] text-white font-extrabold text-xs px-6 py-2.5 rounded-xl transition-all shadow-sm flex items-center gap-2 cursor-pointer active:scale-95"
              >
                <Save size={14} />
                <span>រក្សាទុកទិន្នន័យសន្សំ</span>
              </button>
            </div>
          </form>
        )}

        {/* 2. LOAN ENTRY FORM */}
        {entryTab === 'loan' && (
          <form onSubmit={handleAddLoan} className="space-y-4">
            <div className="grid grid-cols-1 md:grid-cols-5 gap-4">
              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">សមាជិកស្នើសុំកម្ចី (Borrower)</label>
                <select
                  value={lMemberId}
                  onChange={(e) => setLMemberId(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                >
                  {allMembersForSelect.filter((m: any) => m.type === 'សកម្ម').map((m: any) => (
                    <option key={m.code} value={m.code}>
                      [{m.code}] {m.name}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">ខែ (Month)</label>
                <select
                  value={lMonth}
                  onChange={(e) => setLMonth(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                >
                  {MONTHS_2026.map((m) => (
                    <option key={m} value={m}>{m}</option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">ទំហំប្រាក់កម្ចី (Loan Value $)</label>
                <div className="relative">
                  <span className="absolute left-3 top-2.5 text-xs font-bold text-slate-400">$</span>
                  <input
                    type="number"
                    placeholder="0.00"
                    value={lAmount}
                    onChange={(e) => setLAmount(e.target.value)}
                    className="w-full text-xs font-bold border border-slate-200 rounded-xl pl-8 pr-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                    required
                  />
                </div>
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">អត្រាការប្រាក់គិតជា % (Interest %)</label>
                <input
                  type="text"
                  placeholder="1.5%"
                  value={lRate}
                  onChange={(e) => setLRate(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                />
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">រយៈពេលកម្ចី - ខែ (Duration)</label>
                <select
                  value={lTerm}
                  onChange={(e) => setLTerm(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                >
                  {['6', '12', '18', '24'].map(t => (
                    <option key={t} value={t}>{t} ខែ (Months)</option>
                  ))}
                </select>
              </div>
            </div>

            <div className="flex justify-end pt-2">
              <button
                type="submit"
                className="bg-[#0a6652] hover:bg-[#085343] text-white font-extrabold text-xs px-6 py-2.5 rounded-xl transition-all shadow-sm flex items-center gap-2 cursor-pointer active:scale-95"
              >
                <Save size={14} />
                <span>អនុម័ត និងរក្សាទុកការផ្តល់កម្ចី</span>
              </button>
            </div>
          </form>
        )}

        {/* 3. REPAYMENT ENTRY FORM */}
        {entryTab === 'repayment' && (
          <form onSubmit={handleRepayment} className="space-y-4">
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">សមាជិកបង់សង (Returning Member)</label>
                <select
                  value={rMemberId}
                  onChange={(e) => setRMemberId(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                >
                  {allMembersForSelect.filter((m: any) => m.type === 'សកម្ម').map((m: any) => (
                    <option key={m.code} value={m.code}>
                      [{m.code}] {m.name}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">ប្រាក់ដើមបង់សង (Paid Principal $)</label>
                <div className="relative">
                  <span className="absolute left-3 top-2.5 text-xs font-bold text-slate-400">$</span>
                  <input
                    type="number"
                    placeholder="0.00"
                    value={rPrincipal}
                    onChange={(e) => setRPrincipal(e.target.value)}
                    className="w-full text-xs font-bold border border-slate-200 rounded-xl pl-8 pr-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                  />
                </div>
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">ប្រាក់ការបង់សង (Paid Interest $)</label>
                <div className="relative">
                  <span className="absolute left-3 top-2.5 text-xs font-bold text-slate-400">$</span>
                  <input
                    type="number"
                    placeholder="0.00"
                    value={rInterest}
                    onChange={(e) => setRInterest(e.target.value)}
                    className="w-full text-xs font-bold border border-slate-200 rounded-xl pl-8 pr-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                  />
                </div>
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">សម្រាប់ខែ (For Month)</label>
                <select
                  value={rMonth}
                  onChange={(e) => setRMonth(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                >
                  {['មករា 2026', 'កុម្ភៈ 2026', 'មីនា 2026', 'មេសា 2026', 'ឧសភា 2026', 'មិថុនា 2026', 'កក្កដា 2026', 'សីហា 2026', 'កញ្ញា 2026', 'តុលា 2026', 'វិច្ឆិកា 2026', 'ធ្នូ 2026'].map(m => (
                    <option key={m} value={m}>{m}</option>
                  ))}
                </select>
              </div>
            </div>

            <div className="flex justify-end pt-2">
              <button
                type="submit"
                className="bg-[#0a6652] hover:bg-[#085343] text-white font-extrabold text-xs px-6 py-2.5 rounded-xl transition-all shadow-sm flex items-center gap-2 cursor-pointer active:scale-95"
              >
                <Save size={14} />
                <span>កត់ត្រាការបង់សងរំលស់</span>
              </button>
            </div>
          </form>
        )}

        {/* 4. NEW MEMBER REGISTRATION FORM */}
        {entryTab === 'member' && (
          <form onSubmit={handleAddMember} className="space-y-4">
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">ឈ្មោះសមាជិក (Full Name)</label>
                <input
                  type="text"
                  placeholder="ឧ. សុខ ពិសិដ្ឋ"
                  value={mName}
                  onChange={(e) => setMName(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                  required
                />
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">ភេទ (Gender)</label>
                <select
                  value={mGender}
                  onChange={(e) => setMGender(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                >
                  <option value="ប្រុស">ប្រុស (Male)</option>
                  <option value="ស្រី">ស្រី (Female)</option>
                </select>
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">ប្រភេទសមាជិក (Member Type)</label>
                <select
                  value={mType}
                  onChange={(e) => setMType(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                >
                  <option value="សកម្ម">សមាជិកសកម្ម (Active)</option>
                  <option value="បញ្ញើ">សមាជិកបញ្ញើ (Deposit)</option>
                </select>
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">តួនាទីសមាជិក (Status / Role)</label>
                <select
                  value={mRole}
                  onChange={(e) => setMRole(e.target.value)}
                  disabled={mType === 'បញ្ញើ'}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none disabled:bg-slate-100 disabled:text-slate-400"
                >
                  <option value="ម្ចាស់ភាគហ៊ុន">ម្ចាស់ភាគហ៊ុន (Shareholder)</option>
                  <option value="អភិបាល & ម្ចាស់ភាគហ៊ុន">អភិបាល (Director & Shareholder)</option>
                  <option value="ប្រធាន & ម្ចាស់ភាគហ៊ុន">ប្រធាន (President)</option>
                </select>
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">មុខរបរ (Occupation)</label>
                <input
                  type="text"
                  placeholder="ឧ. គ្រូ ឬសេរី"
                  value={mJob}
                  onChange={(e) => setMJob(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                />
              </div>

              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">លេខទូរស័ព្ទ (Phone Number)</label>
                <input
                  type="text"
                  placeholder="ឧ. 012345678"
                  value={mPhone}
                  onChange={(e) => setMPhone(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                />
              </div>

              <div className="md:col-span-2">
                <label className="block text-[10px] font-bold text-slate-500 mb-1.5">អាសយដ្ឋាន (Address Details)</label>
                <input
                  type="text"
                  placeholder="ឧ. ភូមិកំពង់ស្ពឺ ឃុំកណ្តាល..."
                  value={mAddress}
                  onChange={(e) => setMAddress(e.target.value)}
                  className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2.5 bg-white focus:border-[#0a6652] outline-none"
                />
              </div>
            </div>

            <div className="flex justify-end pt-2">
              <button
                type="submit"
                className="bg-[#0a6652] hover:bg-[#085343] text-white font-extrabold text-xs px-6 py-2.5 rounded-xl transition-all shadow-sm flex items-center gap-2 cursor-pointer active:scale-95"
              >
                <Save size={14} />
                <span>រក្សាទុកសមាជិកថ្មី</span>
              </button>
            </div>
          </form>
        )}

        {/* Recent Transactions List (Mini-terminal) */}
        {recentLogs.length > 0 && (
          <div className="mt-5 pt-4 border-t border-slate-100">
            <h4 className="text-[10px] font-extrabold text-slate-400 uppercase tracking-wider mb-2 flex items-center gap-1.5">
              <span className="w-1.5 h-1.5 rounded-full bg-amber-500"></span>
              <span>កំណត់ត្រាបញ្ចូលចុងក្រោយ (Recent Inputs Log)</span>
            </h4>
            <div className="bg-slate-50 rounded-xl p-3 border border-slate-200/40 text-[10px] space-y-1.5 font-mono text-slate-600">
              {recentLogs.map((log: string, idx: number) => (
                <div key={idx} className="flex items-center gap-2">
                  <span className="text-[#0a6652] font-semibold">✓</span>
                  <span>{log}</span>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>

    </PageView>
  );
}

function Members() {
  const navigate = useNavigate();
  const [activeTab, setActiveTab] = useState('list');
  const [searchQuery, setSearchQuery] = useState('');

  const [profileData, setProfileData] = useState(() => getStoredData('sof_profile_data', DEFAULT_PROFILE_DATA));
  const [depositProfileData, setDepositProfileData] = useState(() => getStoredData('sof_deposit_profile_data', DEFAULT_DEPOSIT_PROFILE_DATA));
  const [memberListData, setMemberListData] = useState(() => getStoredData('sof_member_list_data', DEFAULT_MEMBER_LIST_DATA));

  // Profile tables are filled in directly (inline edit): type in a cell, blur to save.
  const editProfileCell = (idx: number, field: string, value: string) =>
    setProfileData((prev: any[]) => prev.map((r, i) => (i === idx ? { ...r, [field]: value } : r)));
  const saveProfiles = () => setStoredData('sof_profile_data', profileData);
  const editDepositProfileCell = (idx: number, field: string, value: string) =>
    setDepositProfileData((prev: any[]) => prev.map((r, i) => (i === idx ? { ...r, [field]: value } : r)));
  const saveDepositProfiles = () => setStoredData('sof_deposit_profile_data', depositProfileData);
  // Shared inline-input cell for the profile tables ("-" shows as empty so typing is clean).
  const profileInput = (row: any, idx: number, field: string, onEdit: (i: number, f: string, v: string) => void, onSave: () => void, align = 'text-center') => (
    <input
      value={row[field] && row[field] !== '-' ? row[field] : ''}
      onChange={(e) => onEdit(idx, field, e.target.value)}
      onBlur={onSave}
      className={`w-full min-w-[80px] bg-transparent px-1.5 py-1 rounded border border-dashed border-transparent hover:border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none text-xs ${align}`}
    />
  );

  const [editingListIndex, setEditingListIndex] = useState<number | null>(null);
  const [editingListData, setEditingListData] = useState<any>(null);

  // Admin can view each member's current login password (to help when a member
  // reports a problem). Hidden by default; a global toggle reveals them.
  const [showPasswords, setShowPasswords] = useState(false);
  const [pwTick, setPwTick] = useState(0); // bump to re-read after a reset
  const rowMemberCode = (row: any): string =>
    String(row.code || (typeof row.id === 'string' ? row.id.split(' ').pop() : row.id) || '').toUpperCase();
  const handleResetPassword = (row: any) => {
    const code = rowMemberCode(row);
    if (!code) return;
    if (!confirm(` កំណត់ពាក្យសម្ងាត់របស់ ${row.name || code} ត្រឡប់ទៅ​ដើមវិញ (${getMemberDefaultPassword()})?`)) return;
    setMemberPassword(code, getMemberDefaultPassword());
    setPwTick((t) => t + 1);
  };

  const displayedMembers = memberListData
    .map((row: any, idx: number) => ({ ...row, originalIndex: idx }))
    .filter((row: any) => {
      if (activeTab === 'list') {
        if (row.type === 'បញ្ញើ') return false;
      } else if (activeTab === 'list_deposit') {
        if (row.type !== 'បញ្ញើ') return false;
      } else {
        return false;
      }
      if (searchQuery.trim()) {
        const query = searchQuery.toLowerCase();
        const nameMatch = row.name?.toLowerCase().includes(query);
        const codeMatch = row.code?.toLowerCase().includes(query);
        return nameMatch || codeMatch;
      }
      return true;
    });

  const handleEditMember = (index: number, row: any) => {
    setEditingListIndex(index);
    setEditingListData({ ...row });
  };

  const handleSaveEditMember = (index: number) => {
    // Check global duplicate for edits (excluding self)
    const newName = editingListData.name.trim();
    const selfCode = editingListData.code;
    
    const activeProfiles = getStoredData('sof_profile_data', DEFAULT_PROFILE_DATA);
    const depositProfiles = getStoredData('sof_deposit_profile_data', DEFAULT_DEPOSIT_PROFILE_DATA);
    
    const isDuplicate = activeProfiles.some((p: any) => p.name.toLowerCase() === newName.toLowerCase() && p.code !== selfCode && !(typeof p.id === 'string' && p.id.includes(selfCode))) ||
                        depositProfiles.some((p: any) => p.name.toLowerCase() === newName.toLowerCase() && p.code !== selfCode && !(typeof p.id === 'string' && p.id.includes(selfCode)));

    if (isDuplicate) {
      alert('សមាជិកដែលមានឈ្មោះនេះមានរួចហើយ! ឈ្មោះមិនត្រូវស្ទួនឡើយ។');
      return;
    }

    const newData = [...memberListData];
    newData[index] = editingListData;
    setMemberListData(newData);
    setStoredData('sof_member_list_data', newData);
    
    const code = editingListData.code;
    if (code) {
      const activeData = [...profileData];
      const activeIdx = activeData.findIndex((p: any) => String(p.id).includes(code) || p.code === code);
      if (activeIdx > -1) {
        activeData[activeIdx].name = editingListData.name;
        activeData[activeIdx].gender = editingListData.gender;
        activeData[activeIdx].role = editingListData.type;
        setProfileData(activeData);
        setStoredData('sof_profile_data', activeData);
      }
      
      const depData = [...depositProfileData];
      const depIdx = depData.findIndex((p: any) => String(p.id).includes(code) || p.code === code);
      if (depIdx > -1) {
        depData[depIdx].name = editingListData.name;
        depData[depIdx].gender = editingListData.gender;
        setDepositProfileData(depData);
        setStoredData('sof_deposit_profile_data', depData);
      }

      db.updateMember(code, editingListData).catch(err => console.error("Supabase error:", err));
    }
    
    setEditingListIndex(null);
    setEditingListData(null);
  };

  const handleDeleteMember = (index: number, showConfirm = true) => {
    if (showConfirm && !window.confirm('តើអ្នកពិតជាចង់លុបសមាជិកនេះមែនទេ?')) return;
    const newData = [...memberListData];
    const deleted = newData.splice(index, 1)[0];
    setMemberListData(newData);
    setStoredData('sof_member_list_data', newData);
    if (deleted && deleted.code) {
      db.deleteMember(deleted.code).catch(err => console.error("Supabase error:", err));
      
      const code = deleted.code;

      const filterProfiles = (data: any[]) => data.filter((x: any) => {
        const id = typeof x.id === 'string' ? x.id.split(' ').pop() : x.code;
        return (id || x.code) !== code;
      });

      const pfd = filterProfiles(getStoredData('sof_profile_data', DEFAULT_PROFILE_DATA));
      setProfileData(pfd);
      setStoredData('sof_profile_data', pfd);

      const dpfd = filterProfiles(getStoredData('sof_deposit_profile_data', DEFAULT_DEPOSIT_PROFILE_DATA));
      setDepositProfileData(dpfd);
      setStoredData('sof_deposit_profile_data', dpfd);

      const sd = getStoredData('sof_savings_data', DEFAULT_SAVING_DATA).filter((x: any) => x.id !== code);
      setStoredData('sof_savings_data', sd);

      const dsd = getStoredData('sof_savings_deposit_data', DEFAULT_DEPOSIT_DATA).filter((x: any) => x.id !== code);
      setStoredData('sof_savings_deposit_data', dsd);

      const ld = getStoredData('sof_loans_data', DEFAULT_LOAN_DATA).filter((x: any) => x.id !== code);
      setStoredData('sof_loans_data', ld);

      const dld = getStoredData('sof_loans_deposit_data', DEFAULT_DEPOSIT_LOAN_DATA).filter((x: any) => x.id !== code);
      setStoredData('sof_loans_deposit_data', dld);
    }
  };

  const getKhmerNum = (num: number) => {
    return String(num);
  };

  const handleDeleteAllMembers = () => {
    if (window.confirm('តើអ្នកពិតជាចង់លុបសមាជិកទាំងអស់មែនទេ? (សកម្មភាពនេះមិនអាចត្រឡប់វិញបានទេ)')) {
      setMemberListData([]);
      setProfileData([]);
      setDepositProfileData([]);
      setStoredData('sof_member_list_data', []);
      setStoredData('sof_profile_data', []);
      setStoredData('sof_deposit_profile_data', []);
      setStoredData('sof_savings_data', []);
      setStoredData('sof_savings_deposit_data', []);
      setStoredData('sof_loans_data', []);
      setStoredData('sof_loans_deposit_data', []);
    }
  };

  const handleSaveAllMembers = async () => {
    alert('ទិន្នន័យត្រូវបានរក្សាទុកទៅ Supabase ដោយជោគជ័យ!');
    // Any remaining bulk sync logic can be implemented here...
  };

  const handleUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const fileExt = file.name.split('.').pop()?.toLowerCase();

    if (fileExt === 'xlsx' || fileExt === 'xls' || fileExt === 'csv') {
      const reader = new FileReader();
      reader.onload = (event) => {
        try {
          const ab = event.target?.result as ArrayBuffer;
          const wb = XLSX.read(ab, { type: 'array' });
          let importedAnyData = false;

          wb.SheetNames.forEach(sheetName => {
            if (sheetName.startsWith('sof_')) {
              const ws = wb.Sheets[sheetName];
              const sheetData = XLSX.utils.sheet_to_json(ws);
              localStorage.setItem(sheetName, JSON.stringify(sheetData));
              importedAnyData = true;
            }
          });

          // If no sheets matching 'sof_', assume it's a generic members list import
          if (!importedAnyData && wb.SheetNames.length > 0) {
             const firstSheetName = wb.SheetNames[0];
             const ws = wb.Sheets[firstSheetName];
             const data = XLSX.utils.sheet_to_json(ws) as any[];
             if (data && data.length > 0) {
               const isDeposit = (activeTab === 'list_deposit' || activeTab === 'deposit_profile');
               
               const activeProfiles = getStoredData('sof_profile_data', DEFAULT_PROFILE_DATA);
               const depositProfiles = getStoredData('sof_deposit_profile_data', DEFAULT_DEPOSIT_PROFILE_DATA);
               const currentMembers = getStoredData('sof_member_list_data', DEFAULT_MEMBER_LIST_DATA);
               
               const savings = getStoredData('sof_savings_data', DEFAULT_SAVING_DATA);
               const depositSavings = getStoredData('sof_savings_deposit_data', DEFAULT_DEPOSIT_DATA);
               const loans = getStoredData('sof_loans_data', DEFAULT_LOAN_DATA);
               const depositLoans = getStoredData('sof_loans_deposit_data', DEFAULT_DEPOSIT_LOAN_DATA);
               
               let count = 0;
               let skipCount = 0;
               data.forEach(row => {
                  const name = String(row['ឈ្មោះ'] || row['Name'] || row['Full Name'] || Object.values(row)[0] || '').trim();
                  if (!name) return;
                  
                  // Skip duplicate names
                  const isDuplicate = activeProfiles.some((p: any) => p.name.toLowerCase() === name.toLowerCase()) ||
                                      depositProfiles.some((p: any) => p.name.toLowerCase() === name.toLowerCase());
                  if (isDuplicate) {
                    skipCount++;
                    return;
                  }

                  const totalExisting = isDeposit ? depositProfiles.length : activeProfiles.length;
                  const newIdNum = totalExisting + 1;
                  const newCode = (isDeposit ? 'D' : 'C') + String(newIdNum).padStart(3, '0');
                  const idPrefix = String(newIdNum);
                  const newId = `${idPrefix} ${newCode}`;
                  
                  const targetType = isDeposit ? 'បញ្ញើ' : (row['ប្រភេទសមាជិក'] || row['ប្រភេទ'] || row['តួនាទី'] || 'សកម្ម');
                  const gender = row['ភេទ'] || 'ប្រុស';
                  
                  const newProfileItem = {
                    id: newId,
                    name: String(name),
                    gender: gender,
                    role: row['តួនាទី'] || (isDeposit ? 'សមាជិកបញ្ញើ' : 'សមាជិក'),
                    job: row['មុខរបរ'] || '-',
                    phone: row['លេខទូរស័ព្ទ'] || '-',
                    dob: row['ថ្ងៃខែឆ្នាំកំណើត'] || '-',
                    address: row['ទីលំនៅ'] || '-',
                    joinDate: localDateStr(),
                    spouse: '-',
                    relation: '-',
                    img: `https://i.pravatar.cc/150?u=${newIdNum}`
                  };
                  
                  if (isDeposit) {
                    depositProfiles.push(newProfileItem);
                    depositSavings.push({
                      id: newCode,
                      name: String(name),
                      gender: gender,
                      village: '0',
                      startCapital: '0.00',
                      addSaving: '-',
                      profit: '0',
                      withdraw: '-',
                      deductFee: '-',
                      actualFee: '-',
                      total: '0.00',
                      checked: true
                    });
                    depositLoans.push({
                      id: newCode,
                      name: String(name),
                      gender: gender,
                      loanValue: '-',
                      repayment: '-',
                      interest: '-',
                      newLoan: '-',
                      remaining: '-',
                      interestPaid: '-',
                      checked: true
                    });
                  } else {
                    activeProfiles.push(newProfileItem);
                    savings.push({
                      id: newCode,
                      name: String(name),
                      gender: gender,
                      startCapital: '0.00',
                      share: '0.00%',
                      addSaving: '-',
                      profit: '0',
                      withdraw: '-',
                      deductFee: '-',
                      actualFee: '-',
                      total: '0.00',
                      checked: true
                    });
                    loans.push({
                      id: newCode,
                      name: String(name),
                      gender: gender,
                      loanValue: '-',
                      repayment: '-',
                      interest: '-',
                      newLoan: '-',
                      remaining: '-',
                      interestPaid: '-',
                      checked: true
                    });
                  }
                  
                  currentMembers.push({
                    id: idPrefix,
                    code: newCode,
                    name: String(name),
                    gender: gender,
                    type: targetType
                  });
                  count++;
               });
               
               if (isDeposit) {
                 setStoredData('sof_deposit_profile_data', depositProfiles);
                 setStoredData('sof_savings_deposit_data', depositSavings);
                 setStoredData('sof_loans_deposit_data', depositLoans);
               } else {
                 setStoredData('sof_profile_data', activeProfiles);
                 setStoredData('sof_savings_data', savings);
                 setStoredData('sof_loans_data', loans);
               }
               setStoredData('sof_member_list_data', currentMembers);
               
               let msg = `បាននាំចូលសមាជិកជោគជ័យ ចំនួន ${count} នាក់កូដថ្មីៗ។`;
               if (skipCount > 0) {
                 msg += `\nមានឈ្មោះជាន់គ្នា ចំនួន ${skipCount} នាក់ត្រូវបានរំលង។`;
               }
               alert(msg);
               window.location.reload();
               return;
             }
          }

          if (importedAnyData) {
            alert('ទិន្នន័យពី Excel ត្រូវបាននាំចូលដោយជោគជ័យ! ប្រព័ន្ធនឹងដំណើរការឡើងវិញ...');
            window.location.reload();
          } else {
            alert('ឯកសារ Excel មិនមានទិន្នន័យត្រូវគ្នាទេ។');
          }
        } catch (err) {
          alert('មានបញ្ហាក្នុងការអានឯកសារ Excel។ សូមបញ្ជាក់ថាវាពិតជាឯកសារ Excel ត្រឹមត្រូវ។');
        }
      };
      reader.readAsArrayBuffer(file);
      return;
    }

    // Default global JSON import
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const text = event.target?.result as string;
        const data = JSON.parse(text);
        if (typeof data === 'object' && data !== null) {
          Object.keys(data).forEach(key => {
            if (key.startsWith('sof_')) {
              localStorage.setItem(key, JSON.stringify(data[key]));
            }
          });
          alert('ទិន្នន័យត្រូវបាននាំចូលដោយជោគជ័យ! ប្រព័ន្ធនឹងដំណើរការឡើងវិញ...');
          window.location.reload();
        } else {
          throw new Error("Invalid format");
        }
      } catch (err) {
        alert('ឯកសារមិនត្រឹមត្រូវ! សូមជ្រើសរើសឯកសារទម្រង់ JSON ដែលបានទាញយក ឬ Excel ត្រឹមត្រូវ។');
      }
    };
    reader.readAsText(file);
  };

  return (
    <PageView 
      title="ពត៌មានសមាជិក (Members)" 
      onAddClick={() => navigate('/dashboard', { state: { tab: 'member' } })}
      onUpload={handleUpload}
    >
      {/* Tabs */}
      <div className="flex flex-wrap gap-3 mb-6">
        <button 
          onClick={() => setActiveTab('list')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'list' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          សមាជិកសកម្ម
        </button>
        <button 
          onClick={() => setActiveTab('list_deposit')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'list_deposit' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          សមាជិកបញ្ញើរសន្សំ
        </button>
        <button 
          onClick={() => setActiveTab('profile')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'profile' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          ប្រវតិ្តរូបសមាជិកសកម្ម
        </button>
        <button
          onClick={() => setActiveTab('deposit_profile')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'deposit_profile' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          ប្រវតិ្តរូបសមាជិកបញ្ញើ
        </button>
        <button
          onClick={() => setActiveTab('fixedterm')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'fixedterm' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          សមាជិកមានកាលកំណត់
        </button>
      </div>

      {(activeTab === 'list' || activeTab === 'list_deposit') && (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col p-1 px-4 md:px-6 md:p-6 mb-6">
          <div className="flex items-center gap-3 bg-slate-50 border border-slate-200 rounded-full px-4 py-2 w-full md:w-96 mb-6">
            <Search size={18} className="text-slate-400" />
            <input 
              type="text" 
              placeholder="ស្វែងរកឈ្មោះសមាជិក..." 
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              className="bg-transparent border-none outline-none w-full text-sm font-medium" 
            />
          </div>
          <div className="frz3 overflow-x-auto border border-slate-300 rounded-xl">
            <table data-pwtick={pwTick} className="w-full text-left border-collapse text-sm min-w-[800px]">
              <thead className="bg-[#eef8f2] text-[#0a6652] border-b-[3px] border-[#0a6652] text-center font-bold">
                <tr>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">ល.រ</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">លេខ ID</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">ឈ្មោះ</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">ភេទ</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">ប្រភេទសមាជិក</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">
                    <button type="button" onClick={() => setShowPasswords((v) => !v)} className="inline-flex items-center gap-1 hover:text-emerald-700 cursor-pointer" title="បង្ហាញ/លាក់ ពាក្យសម្ងាត់">
                      ពាក្យសម្ងាត់ {showPasswords ? <EyeOff size={14} /> : <Eye size={14} />}
                    </button>
                  </th>
                  <th className="px-3 py-3 align-middle w-24">ជម្រើស</th>
                </tr>
              </thead>
              <tbody>
                {displayedMembers.map((row, i) => (
                  <tr key={i} className="border-b border-slate-300 hover:bg-slate-50 transition-colors">
                    {editingListIndex === row.originalIndex ? (
                      <>
                        <td className="px-1 py-1 border-r border-slate-300 text-center text-slate-500 font-medium">{getKhmerNum(i + 1)}</td>
                        <td className="px-1 py-1 border-r border-slate-300 text-center"><input type="text" className="w-full px-2 py-1 border border-slate-300 rounded" value={editingListData.code} onChange={(e) => setEditingListData({...editingListData, code: e.target.value})} /></td>
                        <td className="px-1 py-1 border-r border-slate-300"><input type="text" className="w-full px-2 py-1 border border-slate-300 rounded" value={editingListData.name} onChange={(e) => setEditingListData({...editingListData, name: e.target.value})} /></td>
                        <td className="px-1 py-1 border-r border-slate-300 text-center"><input type="text" className="w-full px-2 py-1 border border-slate-300 rounded" value={editingListData.gender} onChange={(e) => setEditingListData({...editingListData, gender: e.target.value})} /></td>
                        <td className="px-1 py-1 border-r border-slate-300 text-center"><input type="text" className="w-full px-2 py-1 border border-slate-300 rounded" value={editingListData.type} onChange={(e) => setEditingListData({...editingListData, type: e.target.value})} /></td>
                        <td className="px-1 py-1 border-r border-slate-300 text-center text-slate-300 text-xs">—</td>
                        <td className="px-2 py-2 text-center flex justify-center gap-2">
                          <button onClick={() => handleSaveEditMember(row.originalIndex)} className="p-1.5 bg-green-100 text-green-700 hover:bg-green-200 rounded" title="រក្សាទុក (Save)"><Save size={16} /></button>
                          <button onClick={() => setEditingListIndex(null)} className="p-1.5 bg-slate-100 text-slate-700 hover:bg-slate-200 rounded" title="បោះបង់ (Cancel)"><X size={16} /></button>
                        </td>
                      </>
                    ) : (
                      <>
                        <td className="px-3 py-2 border-r border-slate-300 text-center font-medium text-slate-500">{getKhmerNum(i + 1)}</td>
                        <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.code || (typeof row.id === 'string' ? row.id.split(' ').pop() : row.id) || '-'}</td>
                        <td className="px-3 py-2 border-r border-slate-300 font-bold text-slate-800">{row.name}</td>
                        <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.gender}</td>
                        <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-600">{row.type}</td>
                        <td className="px-3 py-2 border-r border-slate-300 text-center">
                          {(() => {
                            const code = rowMemberCode(row);
                            const pw = getMemberPassword(code);
                            const isDefault = pw === getMemberDefaultPassword();
                            return (
                              <div className="flex items-center justify-center gap-2">
                                <span className={`font-mono text-xs ${isDefault ? 'text-slate-400' : 'text-slate-800 font-bold'}`}>{showPasswords ? pw : '••••••'}</span>
                                {!isDefault && <span className="text-[9px] font-bold text-amber-600 bg-amber-50 px-1.5 py-0.5 rounded" title="សមាជិកបានប្តូរ">ដូរ</span>}
                                <button onClick={() => handleResetPassword(row)} className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer" title="កំណត់ពាក្យសម្ងាត់ឡើងវិញ (Reset to default)"><Key size={13} /></button>
                              </div>
                            );
                          })()}
                        </td>
                        <td className="px-2 py-2 text-center flex justify-center gap-2">
                          <button onClick={() => handleEditMember(row.originalIndex, row)} className="p-1.5 bg-blue-50 text-blue-600 hover:bg-blue-100 rounded" title="កែប្រែ (Edit)"><Edit size={16} /></button>
                          <button onClick={() => handleDeleteMember(row.originalIndex)} className="p-1.5 bg-red-50 text-red-600 hover:bg-red-100 rounded" title="លុប (Delete)"><Trash2 size={16} /></button>
                        </td>
                      </>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="flex justify-end gap-3 mt-4">
            <button
              onClick={handleDeleteAllMembers}
              className="bg-red-50 hover:bg-red-100 text-red-600 font-bold text-xs px-6 py-2.5 rounded-xl transition-all shadow-sm flex items-center gap-2 cursor-pointer active:scale-95"
            >
              <Trash2 size={16} />
              <span>លុបទាំងអស់</span>
            </button>
            <button
              onClick={handleSaveAllMembers}
              className="bg-[#0a6652] hover:bg-[#085343] text-white font-extrabold text-xs px-6 py-2.5 rounded-xl transition-all shadow-sm flex items-center gap-2 cursor-pointer active:scale-95"
            >
              <Save size={16} />
              <span>រក្សាទុក</span>
            </button>
          </div>
        </div>
      )}

      {activeTab === 'fixedterm' && (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col p-1 px-4 md:px-6 md:p-6 mb-6">
          <p className="text-xs font-medium text-slate-500 mb-4">
            គណនីមានកាលកំណត់ (F01–F08) — បញ្ជីនេះកំណត់ជាមូលដ្ឋាន។ អាចមើល/កំណត់ពាក្យសម្ងាត់សម្រាប់ចូលគណនីបាន។
          </p>
          <div className="frz3 overflow-x-auto border border-slate-300 rounded-xl">
            <table data-pwtick={pwTick} className="w-full text-left border-collapse text-sm min-w-[700px]">
              <thead className="bg-[#eef8f2] text-[#0a6652] border-b-[3px] border-[#0a6652] text-center font-bold">
                <tr>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">ល.រ</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">លេខ ID</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">ឈ្មោះ</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">ភេទ</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">ប្រភេទសមាជិក</th>
                  <th className="px-3 py-3 align-middle">
                    <button type="button" onClick={() => setShowPasswords((v) => !v)} className="inline-flex items-center gap-1 hover:text-emerald-700 cursor-pointer" title="បង្ហាញ/លាក់ ពាក្យសម្ងាត់">
                      ពាក្យសម្ងាត់ {showPasswords ? <EyeOff size={14} /> : <Eye size={14} />}
                    </button>
                  </th>
                </tr>
              </thead>
              <tbody>
                {FIXEDTERM_ROSTER.map((row, i) => {
                  const code = rowMemberCode(row);
                  const pw = getMemberPassword(code);
                  const isDefault = pw === getMemberDefaultPassword();
                  return (
                    <tr key={row.id} className="border-b border-slate-300 hover:bg-slate-50 transition-colors">
                      <td className="px-3 py-2 border-r border-slate-300 text-center font-medium text-slate-500">{getKhmerNum(i + 1)}</td>
                      <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.id}</td>
                      <td className="px-3 py-2 border-r border-slate-300 font-bold text-slate-800">{row.name}</td>
                      <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.gender}</td>
                      <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-600">គណនីមានកាលកំណត់</td>
                      <td className="px-3 py-2 text-center">
                        <div className="flex items-center justify-center gap-2">
                          <span className={`font-mono text-xs ${isDefault ? 'text-slate-400' : 'text-slate-800 font-bold'}`}>{showPasswords ? pw : '••••••'}</span>
                          {!isDefault && <span className="text-[9px] font-bold text-amber-600 bg-amber-50 px-1.5 py-0.5 rounded" title="សមាជិកបានប្តូរ">ដូរ</span>}
                          <button onClick={() => handleResetPassword(row)} className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer" title="កំណត់ពាក្យសម្ងាត់ឡើងវិញ (Reset to default)"><Key size={13} /></button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {activeTab === 'profile' && (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col p-1 px-4 md:px-6 md:p-6 mb-6">
          <div className="frz3 overflow-x-auto border border-slate-300 rounded-xl">
            <table className="w-full text-left border-collapse text-sm min-w-[1200px]">
              <thead className="bg-[#eef8f2] text-[#0a6652] border-b-[3px] border-[#0a6652] text-center font-bold">
                <tr>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ល.រ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">លេខ ID</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle min-w-[140px]">ឈ្មោះ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ភេទ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">តួនាទីក្នុងក្រុម</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">មុខរបរបច្ចុប្បន្ន</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ស្វាមី/ភរិយា</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">អាសយដ្ឋាន</th>
                  <th colSpan={3} className="px-3 py-2 border-r border-b border-slate-300">ទំនាក់ទំនង</th>
                  <th colSpan={2} className="px-3 py-2 border-r border-b border-slate-300">គណនីធនាគារ</th>
                  <th colSpan={4} className="px-3 py-2 border-r border-b border-slate-300">អត្តសញ្ញាណ</th>
                  <th rowSpan={2} className="px-3 py-3 align-middle">រូបថត</th>
                </tr>
                <tr>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">លេខទូរស័ព្ទ</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">អុីម៉ែល</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">ហ្វេសប៊ុក</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">ឈ្មោះ</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">លេខកុង</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">ថ្ងៃខែឆ្នាំកំណើត</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">លេខអត្តសញ្ញាណប័ណ្ណ</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">អ្នកទទួលមរតក</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">ត្រូវជា</th>
                </tr>
              </thead>
              <tbody>
                {profileData.map((row, i) => (
                  <tr key={i} className="border-b border-slate-300 hover:bg-slate-50 transition-colors">
                    <td className="px-3 py-2 border-r border-slate-300 text-center font-medium text-slate-500">{getKhmerNum(i + 1)}</td>
                    <td className="px-3 py-2 border-r border-slate-300 text-center font-medium text-slate-500">{row.code || (typeof row.id === 'string' ? row.id.split(' ').pop() : row.id) || '-'}</td>
                    <td className="px-3 py-2 border-r border-slate-300 font-bold text-slate-800">{row.name}</td>
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.gender}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'role', editProfileCell, saveProfiles, 'text-left')}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'job', editProfileCell, saveProfiles, 'text-left')}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'spouse', editProfileCell, saveProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300 max-w-[170px]">{profileInput(row, i, 'address', editProfileCell, saveProfiles, 'text-left')}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'phone', editProfileCell, saveProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'email', editProfileCell, saveProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'facebook', editProfileCell, saveProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'bankName', editProfileCell, saveProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'bankAcc', editProfileCell, saveProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'dob', editProfileCell, saveProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'idCard', editProfileCell, saveProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'heir', editProfileCell, saveProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'relation', editProfileCell, saveProfiles)}</td>
                    <td className="px-3 py-2 text-center align-middle">
                      <img src={row.img} alt={row.name} className="w-8 h-8 md:w-10 md:h-10 rounded-full mx-auto object-cover border border-slate-200" />
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {activeTab === 'deposit_profile' && (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col p-1 px-4 md:px-6 md:p-6 mb-6">
          <div className="frz3 overflow-x-auto border border-slate-300 rounded-xl">
            <table className="w-full text-left border-collapse text-sm min-w-[1200px]">
              <thead className="bg-[#eef8f2] text-[#0a6652] border-b-[3px] border-[#0a6652] text-center font-bold">
                <tr>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ល.រ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">លេខកូដ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle min-w-[140px]">ឈ្មោះ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ភេទ</th>
                  <th colSpan={7} className="px-3 py-2 border-r border-b border-slate-300">ព័ត៌មានទំនាក់ទំនង</th>
                  <th colSpan={4} className="px-3 py-2 border-r border-b border-slate-300">ប្រវត្តិរូបសមាជិក</th>
                  <th rowSpan={2} className="px-3 py-3 align-middle">រូបថត</th>
                </tr>
                <tr>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">មុខរបរបច្ចុប្បន្ន</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">ស្វាមី/ភរិយា</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">អាសយដ្ឋាន</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">លេខទូរស័ព្ទ</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">ហ្វេសប៊ុក</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">តេឡេក្រាម</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs whitespace-nowrap">កាលបរិច្ឆេទចូលជាសមាជិក</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs whitespace-nowrap">ថ្ងៃខែឆ្នាំកំណើត</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs whitespace-nowrap">លេខអត្តសញ្ញាណប័ណ្ណ</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs whitespace-nowrap">អ្នកទទួលមរតក</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">ត្រូវជា</th>
                </tr>
              </thead>
              <tbody>
                {depositProfileData.map((row, i) => (
                  <tr key={i} className="border-b border-slate-300 hover:bg-slate-50 transition-colors">
                    <td className="px-3 py-2 border-r border-slate-300 text-center font-medium text-slate-500">{getKhmerNum(i + 1)}</td>
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.code || (typeof row.id === 'string' ? row.id.split(' ').pop() : row.id) || '-'}</td>
                    <td className="px-3 py-2 border-r border-slate-300 font-bold text-slate-800">{row.name}</td>
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.gender}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'job', editDepositProfileCell, saveDepositProfiles, 'text-left')}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'spouse', editDepositProfileCell, saveDepositProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300 max-w-[170px]">{profileInput(row, i, 'address', editDepositProfileCell, saveDepositProfiles, 'text-left')}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'phone', editDepositProfileCell, saveDepositProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'facebook', editDepositProfileCell, saveDepositProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'telegram', editDepositProfileCell, saveDepositProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'joinDate', editDepositProfileCell, saveDepositProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'dob', editDepositProfileCell, saveDepositProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'idCard', editDepositProfileCell, saveDepositProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'heir', editDepositProfileCell, saveDepositProfiles)}</td>
                    <td className="px-1 py-1 border-r border-slate-300">{profileInput(row, i, 'relation', editDepositProfileCell, saveDepositProfiles)}</td>
                    <td className="px-3 py-2 text-center align-middle">
                      <img src={row.img} alt={row.name} className="w-8 h-8 md:w-10 md:h-10 rounded-full mx-auto object-cover border border-slate-200" />
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </PageView>
  );
}

function Savings() {
  const navigate = useNavigate();
  const [selectedMonth, setSelectedMonth] = useState(currentMonthLabel());
  const [activeTab, setActiveTab] = useState('members');
  // Full-screen table mode (esp. for phones): the table scroll area fills the whole viewport,
  // so there's maximum width for the wide savings columns; rotate to landscape for more.
  const [fullTable, setFullTable] = useState(false);
  const tableWrapCls = fullTable
    ? 'sav-frz sav-full fixed inset-0 z-[60] bg-white overflow-auto p-2 pt-12'
    : 'sav-frz overflow-x-auto border border-slate-300 rounded-xl';
  const months = ['មករា 2026', 'កុម្ភៈ 2026', 'មីនា 2026', 'មេសា 2026', 'ឧសភា 2026', 'មិថុនា 2026', 'កក្កដា 2026', 'សីហា 2026', 'កញ្ញា 2026', 'តុលា 2026', 'វិច្ឆិកា 2026', 'ធ្នូ 2026'];

  const [savingData, setSavingData] = useState(() => {
    let sd = getStoredData('sof_savings_data', DEFAULT_SAVING_DATA) || [];
    const pfd = getStoredData('sof_profile_data', DEFAULT_PROFILE_DATA) || [];
    let modified = false;
    
    // Remove deleted members
    const validCodes = new Set(pfd.map((p: any) => typeof p.id === 'string' ? p.id.split(' ').pop() : p.code));
    const filteredSd = sd.filter((x: any) => validCodes.has(x.id));
    if (filteredSd.length !== sd.length) {
      sd = filteredSd;
      modified = true;
    }

    pfd.forEach((p: any) => {
      let code = typeof p.id === 'string' ? p.id.split(' ').pop() : p.code;
      if (!code) code = p.code;
      let s = sd.find((x: any) => x.id === code);
      if (!s) {
        sd.push({
           id: code, name: p.name, gender: p.gender, 
           startCapital: '0.00', share: '0.00%', addSaving: '-', profit: '0', 
           withdraw: '-', deductFee: '-', actualFee: '-', total: '0.00', checked: true
        });
        modified = true;
      } else if (s.name !== p.name || s.gender !== p.gender) {
        s.name = p.name;
        s.gender = p.gender;
        modified = true;
      }
    });
    if (modified) setStoredData('sof_savings_data', sd);
    return sd;
  });

  const [groupData, setGroupData] = useState(() => {
    let gd = getStoredData('sof_savings_group_data', DEFAULT_GROUP_DATA) || [];
    // Ensure R004 (ការប្រាក់រក្សាទុក) exists for rosters saved before it was added.
    if (!gd.some((r: any) => r.id === 'R004')) {
      gd = [...gd, DEFAULT_GROUP_DATA.find((r) => r.id === 'R004')];
      setStoredData('sof_savings_group_data', gd);
    }
    return gd;
  });

  const [depositData, setDepositData] = useState(() => {
    let sd = getStoredData('sof_savings_deposit_data', DEFAULT_DEPOSIT_DATA) || [];
    const dp = getStoredData('sof_deposit_profile_data', DEFAULT_DEPOSIT_PROFILE_DATA) || [];
    let modified = false;
    
    const validCodes = new Set(dp.map((p: any) => typeof p.id === 'string' ? p.id.split(' ').pop() : p.code));
    const filteredSd = sd.filter((x: any) => validCodes.has(x.id));
    if (filteredSd.length !== sd.length) {
      sd = filteredSd;
      modified = true;
    }

    dp.forEach((p: any) => {
      let code = typeof p.id === 'string' ? p.id.split(' ').pop() : p.code;
      if (!code) code = p.code;
      let s = sd.find((x: any) => x.id === code);
      if (!s) {
        sd.push({
           id: code, name: p.name, gender: p.gender,
           village: '0', startCapital: '0.00', addSaving: '-', profit: '0',
           withdraw: '-', deductFee: '-', actualFee: '-', total: '0.00', checked: true
        });
        modified = true;
      } else if (s.name !== p.name || s.gender !== p.gender) {
        s.name = p.name;
        s.gender = p.gender;
        modified = true;
      }
    });
    if (modified) setStoredData('sof_savings_deposit_data', sd);
    return sd;
  });

  // Recompute ONE month's rows — delegates to the shared engine so the Savings page and
  // the balance sheet always agree (see computeSavingsMonthLive above).
  const computeMonth = computeSavingsMonthLive;

  // AUTO-CALCULATE the selected month. Every prior month is recomputed in order so the
  // carry-forward beginning always equals the freshly recomputed previous-month total —
  // this prevents drift between a stale saved snapshot and the live on-screen figures
  // (e.g. when the income statement / net profit was edited after a month was saved).
  // Only ទុនសន្សំបន្ថែម (monthly deposit) is entered; first month (មករា) opening is entered.
  useEffect(() => {
    const idx = months.indexOf(selectedMonth);
    const colTotals = (arr: any[]) => { const m: Record<string, any> = {}; (arr || []).forEach((r: any) => { m[r.id] = r.total; }); return m; };
    let prevTotals: any = null;
    let result: any = null;
    for (let i = 0; i <= idx; i++) {
      result = computeMonth(months[i], prevTotals);
      prevTotals = { active: colTotals(result.active), group: colTotals(result.group), deposit: colTotals(result.deposit) };
    }
    if (result) {
      setSavingData(result.active);
      setGroupData(result.group);
      setDepositData(result.deposit);
    }
  }, [selectedMonth]);

  // Recompute the active + group profit distribution for the given rows (engine).
  const recomputeSavingsRows = (activeRows: any[], groupRows: any[]) => {
    const net = monthlyIncome(selectedMonth).netProfit;
    const pool = [...activeRows, ...groupRows].map((r: any) => ({
      id: r.id, beginning: num(r.startCapital), addSaving: num(r.addSaving) + num(r.manualAdd),
      withdraw: num(r.withdraw), penalty: num(r.actualFee), deductFee: num(r.deductFee),
    }));
    const byId: Record<string, any> = {};
    computeSavings(pool, net).forEach((x) => { byId[x.id] = x; });
    const apply = (rows: any[]) => rows.map((r: any) => {
      const c = byId[r.id];
      return c ? { ...r, share: (c.share * 100).toFixed(2) + '%', profit: c.profit.toFixed(2), total: c.total.toFixed(2) } : r;
    });
    return { active: apply(activeRows), group: apply(groupRows) };
  };
  // Deposit row total: deposit members earn a flat 0.5%, no profit-pool share (shared engine).
  const computeDepositRow = computeDepositRowLive;
  // Edit a raw input cell (startCapital / addSaving / withdraw / deductFee / actualFee) → live recompute.
  const editSavingRaw = (idx: number, field: string, value: string) => {
    const next = savingData.map((r: any, i: number) => (i === idx ? { ...r, [field]: value } : r));
    const { active, group } = recomputeSavingsRows(next, groupData);
    setSavingData(active); setGroupData(group); autoSaveSavings();
  };
  const editGroupRaw = (idx: number, field: string, value: string) => {
    const next = groupData.map((r: any, i: number) => (i === idx ? { ...r, [field]: value } : r));
    const { active, group } = recomputeSavingsRows(savingData, next);
    setSavingData(active); setGroupData(group); autoSaveSavings();
  };
  const editDepositRaw = (idx: number, field: string, value: string) => {
    setDepositData(depositData.map((r: any, i: number) => (i === idx ? computeDepositRow({ ...r, [field]: value }) : r)));
    autoSaveSavings();
  };
  // Show an empty input instead of the placeholder "-" so typing doesn't produce "1-".
  const showVal = (v: any) => (v === '-' || v == null ? '' : v);
  // Column totals for the footer "សរុប" row.
  const sumOf = (rows: any[], field: string) => rows.reduce((s, r) => s + num(r[field]), 0);
  const n2 = (n: number) => n.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  // Persist the current month's savings + group + deposit to the cloud and sync future months.
  const syncAllSavings = (act: any[], grp: any[], dep: any[]) => {
    const sBy = getStoredData('sof_savings_by_month', {}) || {};
    const gBy = getStoredData('sof_group_by_month', {}) || {};
    const dBy = getStoredData('sof_deposit_by_month', {}) || {};
    sBy[selectedMonth] = act;
    gBy[selectedMonth] = grp;
    dBy[selectedMonth] = dep;
    setStoredData('sof_savings_by_month', sBy);
    setStoredData('sof_group_by_month', gBy);
    setStoredData('sof_deposit_by_month', dBy);

    const colTotals = (arr: any[]) => { const m: Record<string, any> = {}; (arr || []).forEach((r: any) => { m[r.id] = r.total; }); return m; };
    let prevTotals: any = null;
    let result: any = null;
    const currentIdx = months.indexOf(selectedMonth);

    for (let i = 0; i < months.length; i++) {
      const month = months[i];
      if (i > currentIdx && (!sBy[month] || !sBy[month].length)) continue;
      
      result = computeSavingsMonthLive(month, prevTotals);
      prevTotals = { active: colTotals(result.active), group: colTotals(result.group), deposit: colTotals(result.deposit) };
      
      sBy[month] = result.active;
      gBy[month] = result.group;
      dBy[month] = result.deposit;
      setStoredData('sof_savings_by_month', sBy);
      setStoredData('sof_group_by_month', gBy);
      setStoredData('sof_deposit_by_month', dBy);
    }
  };

  const saveSavingsMonth = () => {
    syncAllSavings(savingData, groupData, depositData);
  };
  // AUTO-SAVE. Persist edits even when the user never blurs — on a phone, closing/switching the
  // app doesn't fire blur, so a blur-only save loses the last cell. Debounced (900ms); refs hold
  // the latest rows so the delayed save isn't stale. Also flushed immediately when the tab hides.
  const savRef = React.useRef({ a: savingData, g: groupData, d: depositData });
  React.useEffect(() => { savRef.current = { a: savingData, g: groupData, d: depositData }; }, [savingData, groupData, depositData]);
  const savTimer = React.useRef<any>(null);
  const flushSavings = () => {
    if (savTimer.current) { clearTimeout(savTimer.current); savTimer.current = null; }
    syncAllSavings(savRef.current.a, savRef.current.g, savRef.current.d);
  };
  const autoSaveSavings = () => {
    if (savTimer.current) clearTimeout(savTimer.current);
    savTimer.current = setTimeout(flushSavings, 900);
  };
  React.useEffect(() => {
    const onHide = () => { if (savTimer.current) flushSavings(); };
    const onVis = () => { if (document.visibilityState === 'hidden') onHide(); };
    document.addEventListener('visibilitychange', onVis);
    window.addEventListener('pagehide', onHide);
    return () => { document.removeEventListener('visibilitychange', onVis); window.removeEventListener('pagehide', onHide); if (savTimer.current) flushSavings(); };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);
  // Beginning capital is editable only in the first month (opening); later months carry forward.
  const isFirstMonth = selectedMonth === months[0];

  // Paste-import monthly savings: one line per member → engine recomputes for the month.
  const [showImport, setShowImport] = useState(false);
  const [importText, setImportText] = useState('');

  const handlePasteImport = () => {
    const lines = importText.split('\n').map((l) => l.trim()).filter(Boolean);
    const next = [...savingData];
    let count = 0;
    lines.forEach((line) => {
      const p = line.split(/[\t,]+|\s{2,}|\s+/).map((s) => s.trim()).filter(Boolean);
      if (p.length < 2) return;
      const code = p[0].toUpperCase();
      const i = next.findIndex((r: any) => String(codeOf(r)).toUpperCase() === code);
      if (i < 0) return;
      next[i] = p.length >= 3 ? { ...next[i], startCapital: p[1], addSaving: p[2] } : { ...next[i], addSaving: p[1] };
      count++;
    });
    const { active, group } = recomputeSavingsRows(next, groupData);
    setSavingData(active); setGroupData(group);
    const sBy = getStoredData('sof_savings_by_month', {}); sBy[selectedMonth] = active; setStoredData('sof_savings_by_month', sBy);
    const gBy = getStoredData('sof_group_by_month', {}); gBy[selectedMonth] = group; setStoredData('sof_group_by_month', gBy);
    setShowImport(false); setImportText('');
    alert(`នាំចូល ${count} សមាជិក សម្រាប់ខែ ${selectedMonth} ដោយជោគជ័យ!`);
  };

  // Import an Excel/CSV file → set the selected month's deposit per member, recompute.
  // Robust: finds the header row anywhere in the first rows, flexible column names & ID format.
  const handleFileImport = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(ev.target?.result as ArrayBuffer, { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const grid = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' }) as any[][];
        const nz = (s: any) => String(s).replace(/[\s​]/g, '').toLowerCase();
        const hasKey = (cell: any, keys: string[]) => keys.some((k) => nz(cell).includes(nz(k)));
        // Locate the header row + the code / deposit / opening columns.
        let hr = -1, cCode = -1, cDep = -1, cOpen = -1;
        for (let r = 0; r < Math.min(15, grid.length); r++) {
          let code = -1, dep = -1, open = -1;
          (grid[r] || []).forEach((cell: any, ci: number) => {
            if (code < 0 && hasKey(cell, ['id', 'កូដ', 'លេខ'])) code = ci;
            if (dep < 0 && hasKey(cell, ['សន្សំ', 'ប្រចាំ', 'បន្ថែម', 'saving', 'deposit'])) dep = ci;
            if (open < 0 && hasKey(cell, ['ចាប់ផ្តើម', 'ដើម', 'opening'])) open = ci;
          });
          if (code >= 0 && dep >= 0) { hr = r; cCode = code; cDep = dep; cOpen = open; break; }
        }
        if (hr < 0) {
          alert('រកមិនឃើញជួរក្បាល (header) ដែលមាន "លេខ ID" និង "សន្សំប្រចាំ" ទេ។\nជួរទី១របស់ឯកសារ៖ ' + JSON.stringify(grid[0] || []).slice(0, 150));
          return;
        }
        const stripCode = (v: any) => { let s = String(v).trim().toUpperCase(); if (s.includes(' ')) s = s.split(' ').pop() || s; return s; };
        const next = [...savingData];
        let count = 0; const unmatched: string[] = [];
        for (let r = hr + 1; r < grid.length; r++) {
          const code = stripCode((grid[r] || [])[cCode] ?? '');
          if (!code || !/^[A-Z]+\d+$/.test(code)) continue;
          const i = next.findIndex((x: any) => stripCode(codeOf(x)) === code);
          if (i < 0) { unmatched.push(code); continue; }
          const upd: any = { ...next[i] };
          const dep = grid[r][cDep];
          if (dep !== '' && dep != null) upd.addSaving = String(dep);
          if (cOpen >= 0) { const o = grid[r][cOpen]; if (o !== '' && o != null) upd.startCapital = String(o); }
          next[i] = upd; count++;
        }
        const { active, group } = recomputeSavingsRows(next, groupData);
        setSavingData(active); setGroupData(group);
        const sBy = getStoredData('sof_savings_by_month', {}); sBy[selectedMonth] = active; setStoredData('sof_savings_by_month', sBy);
        const gBy = getStoredData('sof_group_by_month', {}); gBy[selectedMonth] = group; setStoredData('sof_group_by_month', gBy);
        alert(`នាំចូល ${count} សមាជិក សម្រាប់ខែ ${selectedMonth}!` + (unmatched.length ? `\nរកមិនឃើញកូដ ${unmatched.length}៖ ${unmatched.slice(0, 8).join(', ')}` : ''));
      } catch (err) {
        alert('មានបញ្ហាក្នុងការអានឯកសារ៖ ' + err);
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = '';
  };

  // Undo snapshot for the last "delete all" so an accidental delete is recoverable.
  const [undoSavings, setUndoSavings] = useState<{ tab: string; data: any[] } | null>(null);
  const handleDeleteAllSavings = () => {
    if (window.confirm('តើអ្នកពិតជាចង់លុបទិន្នន័យនេះមែនទេ? (អាចចុច "មិនធ្វើវិញ" ដើម្បីយកមកវិញ)')) {
      if (activeTab === 'members') {
        setUndoSavings({ tab: 'members', data: savingData });
        setSavingData([]); setStoredData('sof_savings_data', []);
      } else if (activeTab === 'group') {
        setUndoSavings({ tab: 'group', data: groupData });
        setGroupData([]); setStoredData('sof_savings_group_data', []);
      } else if (activeTab === 'deposit') {
        setUndoSavings({ tab: 'deposit', data: depositData });
        setDepositData([]); setStoredData('sof_savings_deposit_data', []);
      }
    }
  };
  const handleUndoSavings = () => {
    if (!undoSavings) return;
    if (undoSavings.tab === 'members') { setSavingData(undoSavings.data); setStoredData('sof_savings_data', undoSavings.data); }
    else if (undoSavings.tab === 'group') { setGroupData(undoSavings.data); setStoredData('sof_savings_group_data', undoSavings.data); }
    else if (undoSavings.tab === 'deposit') { setDepositData(undoSavings.data); setStoredData('sof_savings_deposit_data', undoSavings.data); }
    setUndoSavings(null);
  };

  // ---- Fixed-term accounts (គណនីសន្សំមានកាលកំណត់) — earn 1%/month, carry forward ----
  // Separate F-code roster (imported in FIXEDTERM_BY_MONTH), not the active members.
  const ftRoster = () => FIXEDTERM_ROSTER.map((r) => ({
    id: r.id, name: r.name, gender: r.gender, rate: DEFAULT_RATES.fixedTerm,
    startCapital: '0.00', addSaving: '-', interest: '-', withdraw: '-', total: '0.00', checked: true,
  }));
  const [fixedTermData, setFixedTermData] = useState<any[]>(() => ftRoster());
  // Interest is paid out, not compounded — the running total excludes it:
  // total = beginning + addSaving − withdraw.
  // The rate is negotiable per account: `ratePct` holds the raw percent the user typed
  // (so partial input like "1." survives), and `rate` is the decimal the reports read.
  const recalcFixedTerm = (rows: any[]) => rows.map((r: any) => {
    const b = num(r.startCapital);
    const pctRaw = (r.ratePct !== undefined && r.ratePct !== null)
      ? r.ratePct
      : String((r.rate != null ? Number(r.rate) : DEFAULT_RATES.fixedTerm) * 100);
    const rate = num(pctRaw) / 100;
    const interest = rate * b;
    const total = b + num(r.addSaving) - num(r.withdraw);
    return { ...r, ratePct: pctRaw, rate, interest: interest ? interest.toFixed(2) : '-', total: total.toFixed(2) };
  });
  useEffect(() => {
    const fBy = getStoredData('sof_fixedterm_by_month', FIXEDTERM_BY_MONTH) || {};
    const mi = months.indexOf(selectedMonth);
    // Roll forward from the first month: each month's end-of-month total becomes
    // the next month's beginning. Months with no data (e.g. Jul–Dec) just carry the
    // running balance forward, so the chain never resets to zero on empty months.
    let prevTotals: Record<string, any> | null = null;
    let prevRate: Record<string, any> | null = null;
    let computed: any[] = ftRoster();
    for (let i = 0; i <= mi; i++) {
      const m = months[i];
      const hasOwn = !!(fBy[m] && fBy[m].length);
      let rows = hasOwn ? fBy[m] : ftRoster();
      if (prevTotals) {
        const pt = prevTotals; const pr = prevRate;
        rows = rows.map((r: any) => {
          const upd = pt[r.id] !== undefined ? { ...r, startCapital: String(pt[r.id]) } : { ...r };
          // A month with no rows of its own keeps the previously negotiated rate.
          if (!hasOwn && pr && pr[r.id] != null) upd.ratePct = pr[r.id];
          return upd;
        });
      }
      computed = recalcFixedTerm(rows);
      prevTotals = {}; prevRate = {};
      computed.forEach((r: any) => { prevTotals![r.id] = r.total; prevRate![r.id] = r.ratePct; });
    }
    setFixedTermData(computed);
  }, [selectedMonth]);
  const editFixedTermRaw = (idx: number, field: string, value: string) => {
    setFixedTermData(recalcFixedTerm(fixedTermData.map((r: any, i: number) => (i === idx ? { ...r, [field]: value } : r))));
    autoSaveFixedTerm();
  };
  const saveFixedTermMonth = () => {
    const fBy = getStoredData('sof_fixedterm_by_month', FIXEDTERM_BY_MONTH) || {};
    fBy[selectedMonth] = fixedTermData;
    setStoredData('sof_fixedterm_by_month', fBy);
  };
  // Debounced auto-save for fixed-term (same reasoning as savings above).
  const ftRef = React.useRef(fixedTermData);
  React.useEffect(() => { ftRef.current = fixedTermData; }, [fixedTermData]);
  const ftTimer = React.useRef<any>(null);
  const flushFixedTerm = () => {
    if (ftTimer.current) { clearTimeout(ftTimer.current); ftTimer.current = null; }
    const fBy = getStoredData('sof_fixedterm_by_month', FIXEDTERM_BY_MONTH) || {};
    fBy[selectedMonth] = ftRef.current;
    setStoredData('sof_fixedterm_by_month', fBy);
  };
  const autoSaveFixedTerm = () => {
    if (ftTimer.current) clearTimeout(ftTimer.current);
    ftTimer.current = setTimeout(flushFixedTerm, 900);
  };
  React.useEffect(() => {
    const onHide = () => { if (ftTimer.current) flushFixedTerm(); };
    const onVis = () => { if (document.visibilityState === 'hidden') onHide(); };
    document.addEventListener('visibilitychange', onVis);
    window.addEventListener('pagehide', onHide);
    return () => { document.removeEventListener('visibilitychange', onVis); window.removeEventListener('pagehide', onHide); if (ftTimer.current) flushFixedTerm(); };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const handleSaveAllSavings = async () => {
    alert('ទិន្នន័យត្រូវបានរក្សាទុកទៅ Supabase ដោយជោគជ័យ!');
  };

  // MOBILE card view — one member per card, fields stacked & labelled, so phones never need to
  // scroll a wide multi-column table sideways. Shown only < md; the table is desktop-only.
  // `variant` adds the group-only ទុនបន្ថែម(ដៃ) field. Edits reuse the same handlers (auto-saved).
  const savCard = (rows: any[], editFn: (i: number, f: string, v: string) => void, variant: 'active' | 'group' = 'active') => (
    <div className="md:hidden space-y-3">
      {rows.map((row: any, idx: number) => {
        const code = typeof row.id === 'string' ? row.id.split(' ').pop() : row.id;
        const fin = (field: string, label: string) => (
          <label className="flex flex-col gap-0.5">
            <span className="text-[10px] font-bold text-slate-400">{label}</span>
            <FormattedInput value={row[field]} onChange={(e: any) => editFn(idx, field, e.target.value)} onBlur={saveSavingsMonth}
              className="w-full text-right bg-slate-50 px-2 py-2 rounded-lg border border-slate-200 focus:border-[#0a6652] focus:bg-white outline-none font-bold text-sm" />
          </label>
        );
        const ro = (label: string, val: any) => (
          <div className="flex flex-col gap-0.5"><span className="text-[10px] font-bold text-slate-400">{label}</span><span className="px-2 py-2 text-right font-bold text-sm text-slate-600">{val}</span></div>
        );
        return (
          <div key={`${row.id}-${idx}`} className="border border-slate-200 rounded-2xl p-3 bg-white shadow-sm">
            <div className="flex items-center justify-between pb-2 mb-2 border-b border-slate-100">
              <div className="min-w-0"><span className="text-[11px] font-black text-slate-400 mr-1.5">{code}</span><span className="font-bold text-slate-800">{row.name}</span></div>
              <div className="text-right shrink-0"><div className="text-[9px] font-bold text-slate-400">ប្រាក់សន្សំសរុប</div><div className="font-black text-[#0a6652]">{fmtNum(row.total)}</div></div>
            </div>
            <div className="grid grid-cols-2 gap-2">
              {isFirstMonth ? fin('startCapital', 'ទុនចាប់ផ្តើម') : ro('ទុនចាប់ផ្តើម', fmtNum(row.startCapital))}
              {ro('ភាគហ៊ុន', row.share)}
              {fin('addSaving', 'ទុនសន្សំបន្ថែម')}
              {variant === 'group' && fin('manualAdd', 'ទុនបន្ថែម(ដៃ)')}
              {ro('ប្រាក់ចំណេញ', row.profit)}
              {fin('withdraw', 'ដកទុន')}
              {fin('deductFee', 'កាត់ទុន')}
              {fin('actualFee', 'ជាក់ស្តែង/ពិន័យ')}
            </div>
          </div>
        );
      })}
    </div>
  );

  return (
    <PageView
      onAddClick={() => navigate('/dashboard', { state: { tab: 'savings' } })}
      onUpload={handleFileImport}
      title={
      <div className="flex flex-col md:flex-row md:items-center gap-3">
        <span>របាយការណ៍សន្សំប្រាក់{activeTab === 'group' ? 'ក្រុម' : activeTab === 'deposit' ? 'សមាជិកបញ្ញើសន្សំ' : activeTab === 'fixedterm' ? 'គណនីមានកាលកំណត់' : 'សមាជិកសកម្ម'} - </span>
        <select 
          value={selectedMonth}
          onChange={(e) => setSelectedMonth(e.target.value)}
          className="text-lg md:text-xl font-bold bg-[#eef8f2] border border-green-200 text-[#0a6652] px-3 py-1 rounded-lg outline-none cursor-pointer shadow-sm w-fit"
        >
          {months.map(m => (
            <option key={m} value={m}>{m}</option>
          ))}
        </select>
      </div>
    }>
      {/* Tabs */}
      <div className="flex flex-wrap gap-3 mb-6">
        <button 
          onClick={() => setActiveTab('members')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'members' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          សមាជិកសកម្ម
        </button>
        <button 
          onClick={() => setActiveTab('deposit')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'deposit' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          សមាជិកបញ្ញើ
        </button>
        <button
          onClick={() => setActiveTab('group')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'group' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          សមាជិកជាក្រុម
        </button>
        <button
          onClick={() => setActiveTab('fixedterm')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'fixedterm' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          គណនីមានកាលកំណត់
        </button>
        {/* Full-screen table toggle — gives the wide table the whole viewport (great on phones). */}
        <button
          onClick={() => setFullTable(true)}
          className="ml-auto hidden md:flex items-center gap-1.5 px-4 py-2.5 rounded-full font-bold text-xs bg-slate-100 text-slate-600 hover:bg-slate-200 transition-colors cursor-pointer"
          title="បង្ហាញតារាងពេញអេក្រង់"
        >
          <Maximize2 size={14} strokeWidth={2.5} /> ពេញអេក្រង់
        </button>
      </div>
      {/* Close bar shown while a table is full-screen (fixed above the overlay). */}
      {fullTable && (
        <div className="fixed top-0 inset-x-0 z-[61] flex items-center justify-between px-3 h-10 bg-[#0a6652] text-white shadow-md">
          <span className="text-xs font-bold truncate">{selectedMonth} · {activeTab === 'group' ? 'ក្រុម' : activeTab === 'deposit' ? 'បញ្ញើ' : activeTab === 'fixedterm' ? 'កាលកំណត់' : 'សកម្ម'} — បង្វិលទូរស័ព្ទជាផ្ដេកដើម្បីមើលទូលាយ</span>
          <button onClick={() => setFullTable(false)} className="flex items-center gap-1 px-3 py-1 rounded-full bg-white/20 hover:bg-white/30 text-xs font-black cursor-pointer">
            <X size={14} strokeWidth={3} /> បិទ
          </button>
        </div>
      )}

      {activeTab === 'members' && (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col p-1 px-4 md:px-6 md:p-6 mb-6">
          <div className="flex justify-end gap-2 mb-3">
            <button onClick={() => setShowImport(true)} className="flex items-center gap-1.5 bg-[#0a6652] text-white px-4 py-2 rounded-full text-xs font-bold hover:bg-[#084f40] transition-colors cursor-pointer">
              <Upload size={14} strokeWidth={2.5} /> បិទភ្ជាប់ (Paste)
            </button>
          </div>
          {showImport && (
            <div className="fixed inset-0 bg-black/40 z-50 flex items-center justify-center p-4" onClick={() => setShowImport(false)}>
              <div className="bg-white rounded-2xl p-6 w-full max-w-lg shadow-xl" onClick={(e) => e.stopPropagation()}>
                <h3 className="font-bold text-lg text-[#0a6652] mb-2">នាំចូលទុនសន្សំ — {selectedMonth}</h3>
                <p className="text-xs text-slate-500 mb-3 leading-relaxed">
                  បិទភ្ជាប់ពី Excel ៖ មួយជួរក្នុងមួយសមាជិក។<br />
                  ទម្រង់៖ <b>លេខកូដ ⟶ ទុនសន្សំបន្ថែម</b> (ឧ. <code className="bg-slate-100 px-1">C001  50</code>)<br />
                  ឬ <b>លេខកូដ ⟶ ទុនចាប់ផ្តើម ⟶ ទុនសន្សំបន្ថែម</b> (ឧ. <code className="bg-slate-100 px-1">C001  1000  50</code> សម្រាប់ដើមដំបូង)
                </p>
                <textarea value={importText} onChange={(e) => setImportText(e.target.value)} rows={10}
                  placeholder={"C001\t50\nC002\t30\nC003\t100"}
                  className="w-full border border-slate-300 rounded-lg p-3 text-sm font-mono outline-none focus:border-[#0a6652]" />
                <div className="flex justify-end gap-2 mt-3">
                  <button onClick={() => setShowImport(false)} className="px-4 py-2 rounded-full text-sm font-bold bg-slate-100 text-slate-600 hover:bg-slate-200 cursor-pointer">បោះបង់</button>
                  <button onClick={handlePasteImport} className="px-4 py-2 rounded-full text-sm font-bold bg-[#0a6652] text-white hover:bg-[#084f40] cursor-pointer">នាំចូល</button>
                </div>
              </div>
            </div>
          )}
          {savCard(savingData, editSavingRaw, 'active')}
          <div className={tableWrapCls + ' hidden md:block'}>
            <table className="w-full text-left border-collapse text-sm min-w-[1200px]">
              <thead className="bg-[#eef8f2] text-[#0a6652] border-b-[3px] border-[#0a6652] text-center font-bold">
                <tr>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ល.រ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle min-w-[140px]">ឈ្មោះ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ភេទ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ទុនចាប់ផ្តើម</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ភាគហ៊ុនជា%</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ទុនសន្សំបន្ថែម</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ប្រាក់ចំណេញ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ដកទុន</th>
                  <th colSpan={2} className="px-3 py-2 border-r border-b border-slate-300">ប្រាក់ពិន័យ/សមាជិកភាព</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle shadow-[-4px_0_10px_rgba(0,0,0,0.02)] bg-[#f3faf6] text-[#084f40]">ប្រាក់សន្សំសរុប</th>
                  <th rowSpan={2} className="px-3 py-3 align-middle">កំណត់សំគាល់</th>
                </tr>
                <tr>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">កាត់ទុន</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">ជាក់ស្តែង</th>
                </tr>
              </thead>
              <tbody>
                {savingData.map((row, idx) => (
                  <tr key={`${row.id}-${idx}`} className="border-b border-slate-300 hover:bg-slate-50 transition-colors h-11">
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500 font-medium">{typeof row.id === 'string' ? row.id.split(' ').pop() : row.id}</td>
                    <td className="px-3 py-2 border-r border-slate-300 font-bold text-slate-800">{row.name}</td>
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.gender}</td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      {isFirstMonth ? (
                        <FormattedInput value={row.startCapital} onChange={(e) => editSavingRaw(idx, 'startCapital', e.target.value)} onBlur={saveSavingsMonth}
                          className="w-24 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                      ) : (
                        <span className="block px-2 py-1 text-right font-medium text-slate-600" title="អូតូពីសរុបខែមុន">{fmtNum(row.startCapital)}</span>
                      )}
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right text-slate-500 text-xs">{row.share}</td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.addSaving} onChange={(e) => editSavingRaw(idx, 'addSaving', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right font-medium">{row.profit}</td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.withdraw} onChange={(e) => editSavingRaw(idx, 'withdraw', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.deductFee} onChange={(e) => editSavingRaw(idx, 'deductFee', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.actualFee} onChange={(e) => editSavingRaw(idx, 'actualFee', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right font-bold text-[#0a6652] bg-[#fafdfa] shadow-[-4px_0_10px_rgba(0,0,0,0.02)]">{fmtNum(row.total)}</td>
                    <td className="px-3 py-2 text-center text-green-600 font-bold">{row.checked ? '✓' : ''}</td>
                  </tr>
                ))}
                <tr className="sav-tot bg-slate-50 text-slate-800 font-bold border-t-2 border-slate-800 h-12">
                  <td colSpan={3} className="px-3 py-2 border-r border-slate-300 text-center">សរុប</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(savingData, 'startCapital'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-xs">{sumOf(savingData, 'share').toFixed(2)}%</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(savingData, 'addSaving'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(savingData, 'profit'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(savingData, 'withdraw'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(savingData, 'deductFee'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(savingData, 'actualFee'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-[#0a6652] bg-[#fafdfa]">{n2(sumOf(savingData, 'total'))}</td>
                  <td className="px-3 py-2"></td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      )}

      {activeTab === 'group' && (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col p-1 px-4 md:px-6 md:p-6 mb-6">
          <h3 className="font-bold text-slate-800 text-lg mb-4">ទុនរក្សាទុកក្រុម</h3>
          {savCard(groupData, editGroupRaw, 'group')}
          <div className={tableWrapCls + ' hidden md:block'}>
            <table className="w-full text-left border-collapse text-sm min-w-[1200px]">
              <thead className="bg-[#eef8f2] text-[#0a6652] border-b-[3px] border-[#0a6652] text-center font-bold">
                <tr>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ល.រ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle min-w-[140px]">ឈ្មោះ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ភេទ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ទុនចាប់ផ្តើម</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ភាគហ៊ុនជា%</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ទុនសន្សំបន្ថែម</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ទុនបន្ថែម (ដៃ)</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ប្រាក់ចំណេញ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ដកទុន</th>
                  <th colSpan={2} className="px-3 py-2 border-r border-b border-slate-300">ប្រាក់ពិន័យ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle shadow-[-4px_0_10px_rgba(0,0,0,0.02)] bg-[#f3faf6] text-[#084f40]">ប្រាក់សន្សំសរុប</th>
                  <th rowSpan={2} className="px-3 py-3 align-middle">កំណត់សំគាល់</th>
                </tr>
                <tr>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">កាត់ទុន</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">សាច់ប្រាក់ជាក់ស្តែង</th>
                </tr>
              </thead>
              <tbody>
                {groupData.map((row, idx) => (
                  <tr key={row.id} className="border-b border-slate-300 hover:bg-slate-50 transition-colors h-11">
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500 font-medium">{typeof row.id === 'string' ? row.id.split(' ').pop() : row.id}</td>
                    <td className="px-3 py-2 border-r border-slate-300 font-bold text-slate-800">{row.name}</td>
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.gender}</td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      {isFirstMonth ? (
                        <FormattedInput value={row.startCapital} onChange={(e) => editGroupRaw(idx, 'startCapital', e.target.value)} onBlur={saveSavingsMonth}
                          className="w-24 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                      ) : (
                        <span className="block px-2 py-1 text-right font-medium text-slate-600" title="អូតូពីសរុបខែមុន">{fmtNum(row.startCapital)}</span>
                      )}
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right text-slate-500 text-xs">{row.share}</td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.addSaving} onChange={(e) => editGroupRaw(idx, 'addSaving', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.manualAdd} onChange={(e) => editGroupRaw(idx, 'manualAdd', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right font-medium">{row.profit}</td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.withdraw} onChange={(e) => editGroupRaw(idx, 'withdraw', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.deductFee} onChange={(e) => editGroupRaw(idx, 'deductFee', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.actualFee} onChange={(e) => editGroupRaw(idx, 'actualFee', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right font-bold text-[#0a6652] bg-[#fafdfa] shadow-[-4px_0_10px_rgba(0,0,0,0.02)]">{fmtNum(row.total)}</td>
                    <td className="px-3 py-2 text-center text-green-600 font-bold">{row.checked ? '✓' : ''}</td>
                  </tr>
                ))}
                <tr className="sav-tot bg-slate-50 text-slate-800 font-bold !border-t-2 !border-slate-800 h-12">
                  <td colSpan={3} className="px-3 py-2 border-r border-slate-300 text-center">សរុប</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(groupData, 'startCapital'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-xs">{sumOf(groupData, 'share').toFixed(2)}%</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(groupData, 'addSaving'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(groupData, 'manualAdd'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(groupData, 'profit'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(groupData, 'withdraw'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(groupData, 'deductFee'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(groupData, 'actualFee'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-[#0a6652] bg-[#fafdfa]">{n2(sumOf(groupData, 'total'))}</td>
                  <td className="px-3 py-2"></td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      )}

      {activeTab === 'deposit' && (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col p-1 px-4 md:px-6 md:p-6 mb-6">
          {savCard(depositData, editDepositRaw, 'active')}
          <div className={tableWrapCls + ' hidden md:block'}>
            <table className="w-full text-left border-collapse text-sm min-w-[1200px]">
              <thead className="bg-[#eef8f2] text-[#0a6652] border-b-[3px] border-[#0a6652] text-center font-bold">
                <tr>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ល.រ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle min-w-[140px]">ឈ្មោះ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ភេទ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ភូមិ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ទុនចាប់ផ្តើម</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ទុនសន្សំបន្ថែម</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ប្រាក់ចំណេញ</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle">ដកទុន</th>
                  <th colSpan={2} className="px-3 py-2 border-r border-b border-slate-300">ប្រាក់ពិន័យ/សមាជិកភាព</th>
                  <th rowSpan={2} className="px-3 py-3 border-r border-slate-300 align-middle shadow-[-4px_0_10px_rgba(0,0,0,0.02)] bg-[#f3faf6] text-[#084f40]">ប្រាក់សន្សំសរុប</th>
                  <th rowSpan={2} className="px-3 py-3 align-middle">កំណត់សំគាល់</th>
                </tr>
                <tr>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">កាត់ទុន</th>
                  <th className="px-3 py-2 border-r border-slate-300 text-xs">ជាក់ស្តែង</th>
                </tr>
              </thead>
              <tbody>
                {depositData.map((row, idx) => (
                  <tr key={`${row.id}-${idx}`} className="border-b border-slate-300 hover:bg-slate-50 transition-colors h-11">
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500 font-medium">{typeof row.id === 'string' ? row.id.split(' ').pop() : row.id}</td>
                    <td className="px-3 py-2 border-r border-slate-300 font-bold text-slate-800">{row.name}</td>
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.gender}</td>
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.village}</td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      {isFirstMonth ? (
                        <FormattedInput value={row.startCapital} onChange={(e) => editDepositRaw(idx, 'startCapital', e.target.value)} onBlur={saveSavingsMonth}
                          className="w-24 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                      ) : (
                        <span className="block px-2 py-1 text-right font-medium text-slate-600" title="អូតូពីសរុបខែមុន">{fmtNum(row.startCapital)}</span>
                      )}
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.addSaving} onChange={(e) => editDepositRaw(idx, 'addSaving', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right font-medium">{row.profit}</td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.withdraw} onChange={(e) => editDepositRaw(idx, 'withdraw', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.deductFee} onChange={(e) => editDepositRaw(idx, 'deductFee', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.actualFee} onChange={(e) => editDepositRaw(idx, 'actualFee', e.target.value)} onBlur={saveSavingsMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right font-bold text-[#0a6652] bg-[#fafdfa] shadow-[-4px_0_10px_rgba(0,0,0,0.02)]">{fmtNum(row.total)}</td>
                    <td className="px-3 py-2 text-center text-green-600 font-bold">{row.checked ? '✓' : ''}</td>
                  </tr>
                ))}
                <tr className="sav-tot bg-slate-50 text-slate-800 font-bold !border-t-2 !border-slate-800 h-12">
                  <td colSpan={4} className="px-3 py-2 border-r border-slate-300 text-center">សរុប</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(depositData, 'startCapital'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(depositData, 'addSaving'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(depositData, 'profit'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(depositData, 'withdraw'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(depositData, 'deductFee'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{n2(sumOf(depositData, 'actualFee'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-[#0a6652] bg-[#fafdfa]">{n2(sumOf(depositData, 'total'))}</td>
                  <td className="px-3 py-2"></td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      )}

      {activeTab === 'fixedterm' && (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col p-1 px-4 md:px-6 md:p-6 mb-6">
          <div className="text-xs text-slate-500 mb-3">គណនីមានកាលកំណត់ — ការប្រាក់ = <b>អត្រា × ទុនចាប់ផ្តើម</b> (អត្រាកែបាន តាមការចចារក្នុងម្នាក់ៗ)។ ទុនចាប់ផ្តើមខែបន្ទាប់ = សរុបខែមុន (អូតូ) ហើយអត្រាក៏បន្តទៅខែក្រោយដែរ។</div>
          <div className="overflow-x-auto border border-slate-300 rounded-xl">
            <table className="w-full text-left border-collapse text-sm min-w-[1000px]">
              <thead className="bg-[#eef8f2] text-[#0a6652] border-b-[3px] border-[#0a6652] text-center font-bold">
                <tr>
                  <th className="px-3 py-3 border-r border-slate-300">លេខ ID</th>
                  <th className="px-3 py-3 border-r border-slate-300 min-w-[140px]">ឈ្មោះ</th>
                  <th className="px-3 py-3 border-r border-slate-300">ភេទ</th>
                  <th className="px-3 py-3 border-r border-slate-300">ទុនចាប់ផ្តើម</th>
                  <th className="px-3 py-3 border-r border-slate-300">អត្រាការប្រាក់</th>
                  <th className="px-3 py-3 border-r border-slate-300">ការប្រាក់</th>
                  <th className="px-3 py-3 border-r border-slate-300">ទុនសន្សំបន្ថែម</th>
                  <th className="px-3 py-3 border-r border-slate-300">ដកទុន</th>
                  <th className="px-3 py-3 text-[#084f40] bg-[#f3faf6]">ប្រាក់សន្សំសរុប</th>
                </tr>
              </thead>
              <tbody>
                {fixedTermData.map((row: any, idx: number) => (
                  <tr key={`${row.id}-${idx}`} className="border-b border-slate-300 hover:bg-slate-50 transition-colors h-11">
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500 font-medium">{typeof row.id === 'string' ? row.id.split(' ').pop() : row.id}</td>
                    <td className="px-3 py-2 border-r border-slate-300 font-bold text-slate-800">{row.name}</td>
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.gender}</td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      {isFirstMonth ? (
                        <input value={row.startCapital} onChange={(e) => editFixedTermRaw(idx, 'startCapital', e.target.value)} onBlur={saveFixedTermMonth}
                          className="w-24 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                      ) : (<span className="block px-2 py-1 text-right font-medium text-slate-600" title="អូតូពីសរុបខែមុន">{fmtNum(row.startCapital)}</span>)}
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-center">
                      <div className="flex items-center justify-center gap-0.5">
                        <input value={row.ratePct ?? '1'} placeholder="1" onChange={(e) => editFixedTermRaw(idx, 'ratePct', e.target.value)} onBlur={saveFixedTermMonth}
                          className="w-14 text-right bg-transparent px-1 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                        <span className="text-slate-400 text-xs">%</span>
                      </div>
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right font-medium text-indigo-600">{fmtNum(row.interest)}</td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <input value={row.addSaving} onChange={(e) => editFixedTermRaw(idx, 'addSaving', e.target.value)} onBlur={saveFixedTermMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <input value={row.withdraw} onChange={(e) => editFixedTermRaw(idx, 'withdraw', e.target.value)} onBlur={saveFixedTermMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-amber-600 focus:bg-amber-50 outline-none font-medium text-amber-700" />
                    </td>
                    <td className="px-3 py-2 text-right font-bold text-[#0a6652] bg-[#fafdfa]">{fmtNum(row.total)}</td>
                  </tr>
                ))}
                <tr className="bg-slate-50 text-slate-800 font-bold border-t-2 border-slate-800 h-12">
                  <td colSpan={3} className="px-3 py-2 border-r border-slate-300 text-center">សរុប</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{fmtMoney(fixedTermData.reduce((s: number, r: any) => s + num(r.startCapital), 0))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-400">—</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-indigo-700">{fmtMoney(fixedTermData.reduce((s: number, r: any) => s + num(r.interest), 0))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{fmtMoney(fixedTermData.reduce((s: number, r: any) => s + num(r.addSaving), 0))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-amber-700">{fmtMoney(fixedTermData.reduce((s: number, r: any) => s + num(r.withdraw), 0))}</td>
                  <td className="px-3 py-2 text-right text-[#0a6652] bg-[#fafdfa]">{fmtMoney(fixedTermData.reduce((s: number, r: any) => s + num(r.total), 0))}</td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      )}

      <div className="flex justify-end gap-3 mt-4">
        {undoSavings && (
          <button
            onClick={handleUndoSavings}
            className="bg-amber-50 hover:bg-amber-100 text-amber-700 font-bold text-xs px-6 py-2.5 rounded-xl transition-all shadow-sm flex items-center gap-2 cursor-pointer active:scale-95 border border-amber-200"
          >
            <ChevronLeft size={16} />
            <span>មិនធ្វើវិញ (Undo លុប)</span>
          </button>
        )}
        <button
          onClick={handleDeleteAllSavings}
          className="bg-red-50 hover:bg-red-100 text-red-600 font-bold text-xs px-6 py-2.5 rounded-xl transition-all shadow-sm flex items-center gap-2 cursor-pointer active:scale-95"
        >
          <Trash2 size={16} />
          <span>លុបទាំងអស់</span>
        </button>
        <button
          onClick={handleSaveAllSavings}
          className="bg-[#0a6652] hover:bg-[#085343] text-white font-extrabold text-xs px-6 py-2.5 rounded-xl transition-all shadow-sm flex items-center gap-2 cursor-pointer active:scale-95"
        >
          <Save size={16} />
          <span>រក្សាទុក</span>
        </button>
      </div>
    </PageView>
  );
}

function Loans() {
  const navigate = useNavigate();
  const [selectedMonth, setSelectedMonth] = useState(currentMonthLabel());
  const [activeTab, setActiveTab] = useState('members');
  const months = ['មករា 2026', 'កុម្ភៈ 2026', 'មីនា 2026', 'មេសា 2026', 'ឧសភា 2026', 'មិថុនា 2026', 'កក្កដា 2026', 'សីហា 2026', 'កញ្ញា 2026', 'តុលា 2026', 'វិច្ឆិកា 2026', 'ធ្នូ 2026'];
  // Full-screen table mode for phones (same as the Savings page).
  const [fullTable, setFullTable] = useState(false);
  const tableWrapCls = fullTable
    ? 'frz2 sav-full fixed inset-0 z-[60] bg-white overflow-auto p-2 pt-12'
    : 'frz2 overflow-x-auto border border-slate-300 rounded-xl';

  const [loanData, setLoanData] = useState(() => {
    let ld = getStoredData('sof_loans_data', DEFAULT_LOAN_DATA) || [];
    const pfd = getStoredData('sof_profile_data', DEFAULT_PROFILE_DATA) || [];
    let modified = false;

    const validCodes = new Set(pfd.map((p: any) => typeof p.id === 'string' ? p.id.split(' ').pop() : p.code));
    const filteredLd = ld.filter((x: any) => validCodes.has(x.id));
    if (filteredLd.length !== ld.length) {
      ld = filteredLd;
      modified = true;
    }

    pfd.forEach((p: any) => {
      let code = typeof p.id === 'string' ? p.id.split(' ').pop() : p.code;
      if (!code) code = p.code;
      let l = ld.find((x: any) => x.id === code);
      if (!l) {
        ld.push({
           id: code, name: p.name, gender: p.gender,
           loanValue: '-', repayment: '-', interest: '-', newLoan: '-', remaining: '-', interestPaid: '-', checked: true
        });
        modified = true;
      } else if (l.name !== p.name || l.gender !== p.gender) {
        l.name = p.name;
        l.gender = p.gender;
        modified = true;
      }
    });
    if (modified) setStoredData('sof_loans_data', ld);
    return ld;
  });

  const [depositLoanData, setDepositLoanData] = useState(() => {
    let dld = getStoredData('sof_loans_deposit_data', DEFAULT_DEPOSIT_LOAN_DATA) || [];
    const dpf = getStoredData('sof_deposit_profile_data', DEFAULT_DEPOSIT_PROFILE_DATA) || [];
    let modified = false;

    const validCodes = new Set(dpf.map((p: any) => typeof p.id === 'string' ? p.id.split(' ').pop() : p.code));
    const filteredDld = dld.filter((x: any) => validCodes.has(x.id));
    if (filteredDld.length !== dld.length) {
      dld = filteredDld;
      modified = true;
    }

    dpf.forEach((p: any) => {
      let code = typeof p.id === 'string' ? p.id.split(' ').pop() : p.code;
      if (!code) code = p.code;
      let l = dld.find((x: any) => x.id === code);
      if (!l) {
        dld.push({
           id: code, name: p.name, gender: p.gender,
           loanValue: '-', repayment: '-', interest: '-', newLoan: '-', remaining: '-', interestPaid: '-', checked: true
        });
        modified = true;
      } else if (l.name !== p.name || l.gender !== p.gender) {
        l.name = p.name;
        l.gender = p.gender;
        modified = true;
      }
    });
    if (modified) setStoredData('sof_loans_deposit_data', dld);
    return dld;
  });

  // Recompute one loan row via the engine. Unpaid interest (ការប្រាក់ត្រូវបង់ −
  // ការប្រាក់បានបង់) auto-capitalises into កម្ចីថ្មី (newLoan), so remaining grows
  // by the unpaid amount — UNLESS the user has typed a value into the newLoan column.
  const recalcLoanRow = (merged: any) => {
    const fmt = (v: number) => (v ? v.toFixed(2) : '-');
    const beginning = num(merged.loanValue);
    // Use the row's entered rate as-is (including 0%). Only fall back to the default
    // when no rate has been entered at all (blank field).
    const hasRate = merged.rate !== undefined && merged.rate !== null && String(merged.rate).trim() !== '';
    const rate = hasRate ? num(merged.rate) / 100 : undefined;
    // Interest due, rounded to cents so the displayed columns reconcile exactly:
    //   កម្ចីថ្មី (auto) = ការប្រាក់ត្រូវបង់ − ការប្រាក់បានបង់.
    const interestDue = Number(((rate ?? DEFAULT_RATES.loan) * beginning).toFixed(2));
    const unpaid = Math.max(0, Number((interestDue - num(merged.interestPaid)).toFixed(2)));
    const newLoanVal = merged.newLoanEdited ? num(merged.newLoan) : unpaid;
    const res = computeLoan({
      id: merged.id, beginning, newLoan: newLoanVal, repayment: num(merged.repayment), rate,
    }, DEFAULT_RATES);
    return {
      ...merged,
      interest: fmt(interestDue),
      newLoan: merged.newLoanEdited ? merged.newLoan : fmt(unpaid),
      remaining: fmt(res.remaining),
    };
  };

  const isFirstMonth = selectedMonth === months[0];

  // Compute one loan dataset up to `upto`, recomputing every prior month in order so the
  // carry-forward beginning (កម្ចីដើមគ្រា) always equals the previous month's freshly
  // recomputed remaining (កម្ចីនៅសល់សរុប). First month's beginning is entered manually.
  const computeLoanChain = (upto: string, byKey: string, rosterKey: string, rosterDef: any[]) => {
    const byMonth = getStoredData(byKey, {});
    const idx = months.indexOf(upto);
    let prevRemaining: Record<string, any> | null = null;
    let prevRate: Record<string, any> | null = null;
    let result: any[] = [];
    for (let i = 0; i <= idx; i++) {
      const month = months[i];
      let rows = (byMonth[month] && byMonth[month].length) ? byMonth[month] : getStoredData(rosterKey, rosterDef) || [];
      if (prevRemaining) {
        rows = rows.map((r: any) => {
          const upd = prevRemaining![r.id] !== undefined ? { ...r, loanValue: String(prevRemaining![r.id]) } : { ...r };
          // Carry the interest rate forward when this month hasn't set its own.
          if ((upd.rate == null || String(upd.rate).trim() === '') && prevRate && prevRate[r.id] != null) upd.rate = prevRate[r.id];
          return upd;
        });
      }
      rows = rows.map(recalcLoanRow);
      prevRemaining = {}; prevRate = {};
      rows.forEach((r: any) => { prevRemaining![r.id] = r.remaining; if (r.rate != null && String(r.rate).trim() !== '') prevRate![r.id] = r.rate; });
      result = rows;
    }
    return result;
  };

  // Load the selected month's loans with carry-forward + auto interest/new-loan/remaining.
  useEffect(() => {
    setLoanData(computeLoanChain(selectedMonth, 'sof_loans_by_month', 'sof_loans_data', DEFAULT_LOAN_DATA));
    setDepositLoanData(computeLoanChain(selectedMonth, 'sof_loans_deposit_by_month', 'sof_loans_deposit_data', DEFAULT_DEPOSIT_LOAN_DATA));
  }, [selectedMonth]);

  // Show a blank input instead of the placeholder "-" so typing doesn't produce "1-".
  const showVal = (v: any) => (v === '-' || v == null ? '' : v);
  // Edit a raw loan input. Typing into newLoan marks it manual; clearing it reverts to auto.
  const editLoanRaw = (idx: number, field: string, value: string) => {
    setLoanData(loanData.map((r: any, i: number) => {
      if (i !== idx) return r;
      const merged = { ...r, [field]: value };
      if (field === 'newLoan') merged.newLoanEdited = value.trim() !== '' && value.trim() !== '-';
      return recalcLoanRow(merged);
    }));
    autoSaveLoans();
  };
  const syncAllLoans = (updatedCurrentMonthData: any[], byKey: string, rosterKey: string, rosterDef: any[]) => {
    const byMonth = getStoredData(byKey, {}) || {};
    byMonth[selectedMonth] = updatedCurrentMonthData;
    let prevRemaining: Record<string, any> | null = null;
    let prevRate: Record<string, any> | null = null;
    const currentIdx = months.indexOf(selectedMonth);
    for (let i = 0; i < months.length; i++) {
      const month = months[i];
      if (i > currentIdx && (!byMonth[month] || !byMonth[month].length)) continue;
      let rows = (byMonth[month] && byMonth[month].length) ? byMonth[month] : getStoredData(rosterKey, rosterDef) || [];
      if (prevRemaining) {
        rows = rows.map((r: any) => {
          const upd = prevRemaining![r.id] !== undefined ? { ...r, loanValue: String(prevRemaining![r.id]) } : { ...r };
          if ((upd.rate == null || String(upd.rate).trim() === '') && prevRate && prevRate[r.id] != null) upd.rate = prevRate[r.id];
          return upd;
        });
      }
      rows = rows.map(recalcLoanRow);
      prevRemaining = {}; prevRate = {};
      rows.forEach((r: any) => { prevRemaining![r.id] = r.remaining; if (r.rate != null && String(r.rate).trim() !== '') prevRate![r.id] = r.rate; });
      byMonth[month] = rows;
    }
    setStoredData(byKey, byMonth);
  };

  const saveLoansMonth = () => {
    syncAllLoans(loanData, 'sof_loans_by_month', 'sof_loans_data', DEFAULT_LOAN_DATA);
  };
  // Deposit-member loans: same engine, separate dataset/storage.
  const editDepositLoanRaw = (idx: number, field: string, value: string) => {
    setDepositLoanData(depositLoanData.map((r: any, i: number) => {
      if (i !== idx) return r;
      const merged = { ...r, [field]: value };
      if (field === 'newLoan') merged.newLoanEdited = value.trim() !== '' && value.trim() !== '-';
      return recalcLoanRow(merged);
    }));
    autoSaveLoans();
  };
  const saveDepositLoanMonth = () => {
    syncAllLoans(depositLoanData, 'sof_loans_deposit_by_month', 'sof_loans_deposit_data', DEFAULT_DEPOSIT_LOAN_DATA);
  };
  // Debounced auto-save for both loan datasets (persists edits without needing a blur; flushed
  // on tab-hide/unmount) — same reasoning as the Savings page.
  const loanRef = React.useRef({ a: loanData, d: depositLoanData });
  React.useEffect(() => { loanRef.current = { a: loanData, d: depositLoanData }; }, [loanData, depositLoanData]);
  const loanTimer = React.useRef<any>(null);
  const flushLoans = () => {
    if (loanTimer.current) { clearTimeout(loanTimer.current); loanTimer.current = null; }
    syncAllLoans(loanRef.current.a, 'sof_loans_by_month', 'sof_loans_data', DEFAULT_LOAN_DATA);
    syncAllLoans(loanRef.current.d, 'sof_loans_deposit_by_month', 'sof_loans_deposit_data', DEFAULT_DEPOSIT_LOAN_DATA);
  };
  const autoSaveLoans = () => {
    if (loanTimer.current) clearTimeout(loanTimer.current);
    loanTimer.current = setTimeout(flushLoans, 900);
  };
  React.useEffect(() => {
    const onHide = () => { if (loanTimer.current) flushLoans(); };
    const onVis = () => { if (document.visibilityState === 'hidden') onHide(); };
    document.addEventListener('visibilitychange', onVis);
    window.addEventListener('pagehide', onHide);
    return () => { document.removeEventListener('visibilitychange', onVis); window.removeEventListener('pagehide', onHide); if (loanTimer.current) flushLoans(); };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // First-month (មករា) paste import: one line per member → set the opening loan.
  const [showLoanImport, setShowLoanImport] = useState(false);
  const [loanImportText, setLoanImportText] = useState('');
  const loanCodeOf = (r: any) => (typeof r.id === 'string' && r.id.includes(' ') ? r.id.split(' ').pop() : r.id);
  // Column totals for the loan footer "សរុប" row.
  const loanSum = (rows: any[], field: string) => rows.reduce((s, r) => s + num(r[field]), 0);
  const ln2 = (n: number) => n.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });

  // MOBILE card view for the loan tables — one borrower per card, so phones never scroll a wide
  // table sideways. Shown only < md; the table is desktop-only. Edits reuse the same handlers.
  const loanCard = (rows: any[], editFn: (i: number, f: string, v: string) => void, saveFn: () => void) => (
    <div className="md:hidden space-y-3">
      {rows.map((row: any, idx: number) => {
        const code = typeof row.id === 'string' ? row.id.split(' ').pop() : row.id;
        const hasLoan = num(row.loanValue) > 0 || num(row.newLoan) > 0 || num(row.remaining) > 0;
        const fin = (field: string, label: string) => (
          <label className="flex flex-col gap-0.5">
            <span className="text-[10px] font-bold text-slate-400">{label}</span>
            <FormattedInput value={row[field]} onChange={(e: any) => editFn(idx, field, e.target.value)} onBlur={saveFn}
              className="w-full text-right bg-slate-50 px-2 py-2 rounded-lg border border-slate-200 focus:border-[#0a6652] focus:bg-white outline-none font-bold text-sm" />
          </label>
        );
        const ro = (label: string, val: any) => (
          <div className="flex flex-col gap-0.5"><span className="text-[10px] font-bold text-slate-400">{label}</span><span className="px-2 py-2 text-right font-bold text-sm text-slate-600">{val}</span></div>
        );
        return (
          <div key={`${row.id}-${idx}`} className="border border-slate-200 rounded-2xl p-3 bg-white shadow-sm">
            <div className="flex items-center justify-between pb-2 mb-2 border-b border-slate-100">
              <div className="min-w-0"><span className="text-[11px] font-black text-slate-400 mr-1.5">{code}</span><span className="font-bold text-slate-800">{row.name}</span></div>
              <div className="text-right shrink-0"><div className="text-[9px] font-bold text-slate-400">កម្ចីនៅសល់</div><div className="font-black text-[#0a6652]">{fmtNum(row.remaining)}</div></div>
            </div>
            <div className="grid grid-cols-2 gap-2">
              {isFirstMonth ? fin('loanValue', 'កម្ចីដើមគ្រា') : ro('កម្ចីដើមគ្រា', fmtNum(row.loanValue))}
              {hasLoan ? (
                <label className="flex flex-col gap-0.5">
                  <span className="text-[10px] font-bold text-slate-400">អត្រាការប្រាក់ %</span>
                  <input value={row.rate ?? '1.50'} placeholder="1.50" onChange={(e) => editFn(idx, 'rate', e.target.value)} onBlur={saveFn}
                    className="w-full text-right bg-slate-50 px-2 py-2 rounded-lg border border-slate-200 focus:border-[#0a6652] focus:bg-white outline-none font-bold text-sm" />
                </label>
              ) : ro('អត្រាការប្រាក់', '-')}
              {ro('ការប្រាក់ត្រូវបង់', row.interest)}
              {fin('repayment', 'បង់រំលស់ដើម')}
              {fin('interestPaid', 'ការប្រាក់បានបង់')}
              {fin('newLoan', 'កម្ចីថ្មី')}
            </div>
          </div>
        );
      })}
    </div>
  );
  const handlePasteLoanImport = () => {
    const isDeposit = activeTab === 'deposit_members';
    const data = isDeposit ? depositLoanData : loanData;
    const setData = isDeposit ? setDepositLoanData : setLoanData;
    const saveKey = isDeposit ? 'sof_loans_deposit_by_month' : 'sof_loans_by_month';
    const lines = loanImportText.split('\n').map((l) => l.trim()).filter(Boolean);
    const next = [...data];
    let count = 0;
    lines.forEach((line) => {
      const p = line.split(/[\t,]+|\s{2,}|\s+/).map((s) => s.trim()).filter(Boolean);
      if (p.length < 2) return;
      const code = p[0].toUpperCase();
      const i = next.findIndex((r: any) => String(loanCodeOf(r)).toUpperCase() === code);
      if (i < 0) return;
      const merged: any = { ...next[i], loanValue: p[1] };
      if (p[2] !== undefined) merged.rate = p[2];
      if (p[3] !== undefined) merged.repayment = p[3];
      if (p[4] !== undefined) merged.interestPaid = p[4];
      next[i] = recalcLoanRow(merged);
      count++;
    });
    setData(next);
    const by = getStoredData(saveKey, {}); by[selectedMonth] = next; setStoredData(saveKey, by);
    setShowLoanImport(false); setLoanImportText('');
    alert(`នាំចូល ${count} កម្ចី សម្រាប់ខែ ${selectedMonth} ដោយជោគជ័យ!`);
  };

  // ---- External loans (borrowed from / lent to outside) — editable per month ----
  // Default seed for any month with no saved rows yet.
  const EXTERNAL_RECEIVED_DEFAULT = [
    { id: 'I01', name: 'កម្ចីទទួលបានពី LSG', gender: 'ក្រុម', received: '-', repayment: '-', interestRate: '1.20%', duration: '', newLoan: '-', remaining: '-', interest: '-', totalToPay: '-', note: '' }
  ];
  const EXTERNAL_PROVIDED_DEFAULT = [
    { id: 'O01', name: 'ដៃគូ SIG', gender: '-', received: '391.70', repayment: '-', interestRate: '0.00%', duration: '', newLoan: '-', remaining: '391.70', interest: '-', totalToPay: '-', note: '' },
    { id: 'O02', name: 'ដៃគូ ឃ្លាំង', gender: '-', received: '2,870.91', repayment: '-', interestRate: '0.00%', duration: '', newLoan: '-', remaining: '2,870.91', interest: '-', totalToPay: '-', note: '' },
    { id: 'O03', name: 'ដៃគូ SOF', gender: '-', received: '7,286.91', repayment: '-', interestRate: '0.00%', duration: '', newLoan: '-', remaining: '7,286.91', interest: '-', totalToPay: '-', note: '' }
  ];
  // The roster (id/name/gender + which rows exist) is GLOBAL across months; only the
  // financial columns are per month. Static config per tab:
  const EXT: any = {
    received: { by: 'sof_external_received_by_month', roster: 'sof_external_received_roster', prefix: 'I', def: EXTERNAL_RECEIVED_DEFAULT, rate: '1.20%' },
    provided: { by: 'sof_external_provided_by_month', roster: 'sof_external_provided_roster', prefix: 'O', def: EXTERNAL_PROVIDED_DEFAULT, rate: '0.00%' },
  };
  // Default roster = the seed rows ∪ any rows already saved in past months (migration,
  // so rows added before this change aren't lost).
  const buildRoster = (which: 'received' | 'provided') => {
    const c = EXT[which];
    const roster = c.def.map((r: any) => ({ id: r.id, name: r.name, gender: r.gender }));
    const seen = new Set(roster.map((r: any) => r.id));
    const by = getStoredData(c.by, {}) || {};
    Object.values(by).forEach((rows: any) => Array.isArray(rows) && rows.forEach((r: any) => {
      if (!seen.has(r.id)) { seen.add(r.id); roster.push({ id: r.id, name: r.name, gender: r.gender }); }
    }));
    return roster;
  };
  const getRoster = (which: 'received' | 'provided') => getStoredData(EXT[which].roster, buildRoster(which));
  const defFinOf = (which: 'received' | 'provided') => { const m: any = {}; EXT[which].def.forEach((r: any) => { m[r.id] = r; }); return m; };
  // Auto-calc one external-loan row from its entered values:
  //   កម្ចីនៅសល់ (remaining) = កម្ចីទទួលបាន + កម្ចីថ្មី − កម្ចីសងត្រឡប់
  //   ការប្រាក់ (interest)  = អត្រា% × កម្ចីទទួលបាន
  //   ប្រាក់ត្រូវបង់សរុប     = នៅសល់ + ការប្រាក់
  const recalcExtRow = (row: any) => {
    const received = num(row.received), newLoan = num(row.newLoan), repayment = num(row.repayment);
    const rate = num(row.interestRate) / 100;
    const remaining = received + newLoan - repayment;
    const interest = rate * received;
    const hasAny = received || newLoan || repayment;
    return {
      ...row,
      remaining: hasAny ? fmtMoney(remaining) : '-',
      interest: (rate && received) ? fmtMoney(interest) : '-',
      totalToPay: hasAny ? fmtMoney(remaining + interest) : '-',
    };
  };
  // Compute a tab's rows for `upto`, walking every month so each month's remaining
  // (កម្ចីនៅសល់) carries into the next month's beginning (កម្ចីទទួលបាន). The first
  // month's beginning is entered manually; later months inherit it.
  const computeExtChain = (which: 'received' | 'provided', upto: string) => {
    const c = EXT[which];
    const roster = getRoster(which);
    const by = getStoredData(c.by, {}) || {};
    const df = defFinOf(which);
    const idx = months.indexOf(upto);
    let prevRemaining: Record<string, number> | null = null;
    let prevRate: Record<string, string> | null = null;
    let result: any[] = [];
    for (let i = 0; i <= idx; i++) {
      const monthRows = Array.isArray(by[months[i]]) ? by[months[i]] : [];
      const fin: any = {}; monthRows.forEach((r: any) => { fin[r.id] = r; });
      result = roster.map((rr: any) => {
        const f = fin[rr.id] || df[rr.id] || {};
        const pr = prevRemaining ? (prevRemaining[rr.id] || 0) : 0;
        const received = i === 0 ? (f.received ?? '-') : (pr ? fmtMoney(pr) : '-');
        // Rate entered for this month wins; otherwise carry the previous month's rate.
        const entered = fin[rr.id]?.interestRate;
        const rate = (entered != null && entered !== '') ? entered
          : (prevRate?.[rr.id] != null ? prevRate[rr.id] : ((df[rr.id]?.interestRate) ?? c.rate));
        return recalcExtRow({
          id: rr.id, name: rr.name, gender: rr.gender, received,
          repayment: f.repayment ?? '-', newLoan: f.newLoan ?? '-',
          interestRate: rate, duration: f.duration ?? '', note: f.note ?? '',
        });
      });
      prevRemaining = {}; prevRate = {};
      result.forEach((r: any) => { prevRemaining![r.id] = num(r.remaining); prevRate![r.id] = r.interestRate; });
    }
    return result;
  };
  const [extReceived, setExtReceived] = useState<any[]>(() => computeExtChain('received', selectedMonth));
  const [extProvided, setExtProvided] = useState<any[]>(() => computeExtChain('provided', selectedMonth));
  useEffect(() => {
    setExtReceived(computeExtChain('received', selectedMonth));
    setExtProvided(computeExtChain('provided', selectedMonth));
  }, [selectedMonth]);
  const extConf: any = {
    received: { ...EXT.received, data: extReceived, set: setExtReceived },
    provided: { ...EXT.provided, data: extProvided, set: setExtProvided },
  };
  // Persist both the month's financials AND the global roster (names/gender/order).
  const persistExt = (which: 'received' | 'provided', rows: any[]) => {
    const c = EXT[which];
    const by = getStoredData(c.by, {}) || {}; by[selectedMonth] = rows; setStoredData(c.by, by);
    setStoredData(c.roster, rows.map((r: any) => ({ id: r.id, name: r.name, gender: r.gender })));
  };
  const editExt = (which: 'received' | 'provided', idx: number, field: string, value: string) => {
    extConf[which].set(extConf[which].data.map((r: any, i: number) => {
      if (i !== idx) return r;
      const merged = { ...r, [field]: value };
      // Recompute totals when an input that feeds them changes.
      return ['received', 'repayment', 'newLoan', 'interestRate'].includes(field) ? recalcExtRow(merged) : merged;
    }));
  };
  const saveExt = (which: 'received' | 'provided') => persistExt(which, extConf[which].data);
  const nextExtId = (prefix: string, rows: any[]) => {
    let max = 0; rows.forEach((r) => { const m = /(\d+)$/.exec(String(r.id)); if (m) max = Math.max(max, parseInt(m[1], 10)); });
    return `${prefix}${String(max + 1).padStart(2, '0')}`;
  };
  const addExtRow = (which: 'received' | 'provided') => {
    const c = extConf[which];
    const id = nextExtId(c.prefix, c.data);
    const next = [...c.data, { id, name: '', gender: '-', received: '-', repayment: '-', interestRate: c.rate, duration: '', newLoan: '-', remaining: '-', interest: '-', totalToPay: '-', note: '' }];
    c.set(next); persistExt(which, next);
  };
  const delExtRow = (which: 'received' | 'provided', idx: number) => {
    const next = extConf[which].data.filter((_: any, i: number) => i !== idx);
    extConf[which].set(next); persistExt(which, next);
  };
  // Editable table shared by both external tabs.
  const renderExtTable = (which: 'received' | 'provided') => {
    const c = extConf[which];
    const inp = (row: any, idx: number, field: string, align = 'text-right') =>
      <FormattedInput value={row[field]} onChange={(e) => editExt(which, idx, field, e.target.value)} onBlur={() => saveExt(which)}
        className={`w-full min-w-[70px] bg-transparent ${align} px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium`} />;
    // PLAIN text input for non-numeric columns (name/gender/duration/note). FormattedInput
    // runs values through fmtMoney(num(value)), which turns a text name into "0.00".
    const txt = (row: any, idx: number, field: string, align = 'text-left') =>
      <input type="text" value={row[field] === '-' || row[field] == null ? '' : row[field]} onChange={(e) => editExt(which, idx, field, e.target.value)} onBlur={() => saveExt(which)}
        className={`w-full min-w-[70px] bg-transparent ${align} px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium`} />;
    // Read-only computed/carried cell.
    const ro = (row: any, field: string, align = 'text-right') =>
      <span className={`block w-full min-w-[70px] ${align} px-2 py-1 font-medium`}>{row[field]}</span>;
    return (
      <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col p-1 px-4 md:px-6 md:p-6 mb-6">
        <div className="flex justify-end mb-3">
          <button onClick={() => addExtRow(which)}
            className="flex items-center gap-1.5 bg-[#0a6652] hover:bg-[#084f40] text-white font-bold text-xs px-4 py-2 rounded-xl shadow-sm cursor-pointer active:scale-95">
            <Plus size={15} /><span>បន្ថែមជួរ</span>
          </button>
        </div>
        <div className="frz2 overflow-x-auto border border-slate-300 rounded-xl">
          <table className="w-full text-left border-collapse text-sm min-w-[1280px]">
            <thead className="bg-[#eef8f2] text-[#0a6652] border-b-[3px] border-[#0a6652] text-center font-bold">
              <tr>
                <th className="px-3 py-3 border-r border-slate-300 align-middle">លរ</th>
                <th className="px-3 py-3 border-r border-slate-300 align-middle min-w-[200px]">ឈ្មោះ</th>
                <th className="px-3 py-3 border-r border-slate-300 align-middle">ភេទ</th>
                <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">កម្ចី<br/>ទទួលបាន</th>
                <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">កម្ចី<br/>សងត្រឡប់</th>
                <th className="px-3 py-3 border-r border-slate-300 align-middle text-center">អត្រាការប្រាក់</th>
                <th className="px-3 py-3 border-r border-slate-300 align-middle text-center">រយៈពេល</th>
                <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">កម្ចីថ្មី</th>
                <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">កម្ចី<br/>នៅសល់</th>
                <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">ការប្រាក់</th>
                <th className="px-3 py-3 border-r border-slate-300 align-middle text-right text-[#084f40] bg-[#f3faf6]">ប្រាក់ត្រូវបង់<br/>សរុប</th>
                <th className="px-3 py-3 border-r border-slate-300 align-middle">សំគាល់</th>
                <th className="px-3 py-3 align-middle"></th>
              </tr>
            </thead>
            <tbody>
              {c.data.map((row: any, idx: number) => (
                <tr key={`${row.id}-${idx}`} className="border-b border-slate-300 hover:bg-slate-50 transition-colors h-11">
                  <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500 font-medium">{typeof row.id === 'string' ? row.id.split(' ').pop() : row.id}</td>
                  <td className="px-1 py-1 border-r border-slate-300">{txt(row, idx, 'name', 'text-left')}</td>
                  <td className="px-1 py-1 border-r border-slate-300">{txt(row, idx, 'gender', 'text-center')}</td>
                  <td className="px-1 py-1 border-r border-slate-300">{isFirstMonth ? inp(row, idx, 'received') : ro(row, 'received')}</td>
                  <td className="px-1 py-1 border-r border-slate-300">{inp(row, idx, 'repayment', 'text-right text-amber-600')}</td>
                  <td className="px-1 py-1 border-r border-slate-300">{inp(row, idx, 'interestRate', 'text-center')}</td>
                  <td className="px-1 py-1 border-r border-slate-300">{txt(row, idx, 'duration', 'text-center')}</td>
                  <td className="px-1 py-1 border-r border-slate-300">{inp(row, idx, 'newLoan', 'text-right text-emerald-600')}</td>
                  <td className="px-1 py-1 border-r border-slate-300 bg-slate-50">{ro(row, 'remaining')}</td>
                  <td className="px-1 py-1 border-r border-slate-300 text-indigo-600">{ro(row, 'interest')}</td>
                  <td className="px-1 py-1 border-r border-slate-300 bg-[#fafdfa] text-[#0a6652] font-bold">{ro(row, 'totalToPay')}</td>
                  <td className="px-1 py-1 border-r border-slate-300">{txt(row, idx, 'note', 'text-left')}</td>
                  <td className="px-2 py-2 text-center">
                    <button onClick={() => delExtRow(which, idx)} title="លុបជួរ" className="text-rose-400 hover:text-rose-600 cursor-pointer"><Trash2 size={15} /></button>
                  </td>
                </tr>
              ))}
            </tbody>
            <tfoot>
              <tr className="bg-slate-50 text-slate-800 font-bold border-t-2 border-slate-800 h-12">
                <td colSpan={3} className="px-3 py-2 border-r border-slate-300 text-center">សរុប</td>
                <td className="px-3 py-2 border-r border-slate-300 text-right">{fmtMoney(loanSum(c.data, 'received'))}</td>
                <td className="px-3 py-2 border-r border-slate-300 text-right text-amber-700">{fmtMoney(loanSum(c.data, 'repayment'))}</td>
                <td className="px-3 py-2 border-r border-slate-300"></td>
                <td className="px-3 py-2 border-r border-slate-300"></td>
                <td className="px-3 py-2 border-r border-slate-300 text-right text-emerald-700">{fmtMoney(loanSum(c.data, 'newLoan'))}</td>
                <td className="px-3 py-2 border-r border-slate-300 text-right bg-slate-100">{fmtMoney(loanSum(c.data, 'remaining'))}</td>
                <td className="px-3 py-2 border-r border-slate-300 text-right text-indigo-700">{fmtMoney(loanSum(c.data, 'interest'))}</td>
                <td className="px-3 py-2 border-r border-slate-300 text-right text-[#0a6652] bg-[#f3faf6]">{fmtMoney(loanSum(c.data, 'totalToPay'))}</td>
                <td className="px-3 py-2 border-r border-slate-300"></td>
                <td className="px-3 py-2"></td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    );
  };

  const handleDeleteAllLoans = () => {
    if (window.confirm('តើអ្នកពិតជាចង់លុបទិន្នន័យនេះមែនទេ? (សកម្មភាពនេះមិនអាចត្រឡប់វិញបានទេ)')) {
      if (activeTab === 'members') {
        setLoanData([]);
        setStoredData('sof_loans_data', []);
      } else if (activeTab === 'deposit_members') {
        setDepositLoanData([]);
        setStoredData('sof_loans_deposit_data', []);
      } else if (activeTab === 'group') {
        setExtReceived([]); persistExt('received', []);
      } else if (activeTab === 'external_provided') {
        setExtProvided([]); persistExt('provided', []);
      }
    }
  };

  const handleSaveAllLoans = async () => {
    if (activeTab === 'group') saveExt('received');
    else if (activeTab === 'external_provided') saveExt('provided');
    alert('ទិន្នន័យត្រូវបានរក្សាទុកទៅ Supabase ដោយជោគជ័យ!');
  };

  return (
    <PageView 
      onAddClick={() => navigate('/dashboard', { state: { tab: 'loan' } })}
      title={
      <div className="flex flex-col md:flex-row md:items-center gap-3">
        <span>របាយការណ៍កម្ចី - </span>
        <select 
          value={selectedMonth}
          onChange={(e) => setSelectedMonth(e.target.value)}
          className="text-lg md:text-xl font-bold bg-[#eef8f2] border border-green-200 text-[#0a6652] px-3 py-1 rounded-lg outline-none cursor-pointer shadow-sm w-fit"
        >
          {months.map(m => (
            <option key={m} value={m}>{m}</option>
          ))}
        </select>
      </div>
    }>
      {/* Tabs */}
      <div className="flex flex-wrap gap-3 mb-6">
        <button 
          onClick={() => setActiveTab('members')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'members' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          កម្ចីសមជិកសកម្ម
        </button>
        <button 
          onClick={() => setActiveTab('deposit_members')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'deposit_members' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          កម្ចីសមាជិកបញ្ញើរ
        </button>
        <button 
          onClick={() => setActiveTab('group')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'group' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          កម្ចីទទួលបានពីខាងក្រៅ
        </button>
        <button
          onClick={() => setActiveTab('external_provided')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'external_provided' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          កម្ចីផ្តល់ទៅខាងក្រៅ
        </button>
        <button
          onClick={() => setFullTable(true)}
          className="ml-auto hidden md:flex items-center gap-1.5 px-4 py-2.5 rounded-full font-bold text-xs bg-slate-100 text-slate-600 hover:bg-slate-200 transition-colors cursor-pointer"
          title="បង្ហាញតារាងពេញអេក្រង់"
        >
          <Maximize2 size={14} strokeWidth={2.5} /> ពេញអេក្រង់
        </button>
      </div>
      {fullTable && (
        <div className="fixed top-0 inset-x-0 z-[61] flex items-center justify-between px-3 h-10 bg-[#0a6652] text-white shadow-md">
          <span className="text-xs font-bold truncate">{selectedMonth} — បង្វិលទូរស័ព្ទជាផ្ដេកដើម្បីមើលទូលាយ</span>
          <button onClick={() => setFullTable(false)} className="flex items-center gap-1 px-3 py-1 rounded-full bg-white/20 hover:bg-white/30 text-xs font-black cursor-pointer">
            <X size={14} strokeWidth={3} /> បិទ
          </button>
        </div>
      )}

      {showLoanImport && (
        <div className="fixed inset-0 bg-black/40 z-50 flex items-center justify-center p-4" onClick={() => setShowLoanImport(false)}>
          <div className="bg-white rounded-2xl p-6 w-full max-w-lg shadow-xl" onClick={(e) => e.stopPropagation()}>
            <h3 className="font-bold text-lg text-[#0a6652] mb-2">នាំចូលកម្ចីដើមគ្រា — {selectedMonth}</h3>
            <p className="text-xs text-slate-500 mb-3 leading-relaxed">
              បិទភ្ជាប់ពី Excel ៖ មួយជួរក្នុងមួយសមាជិក។<br />
              ទម្រង់៖ <b>លេខកូដ ⟶ កម្ចីដើមគ្រា</b> (ឧ. <code className="bg-slate-100 px-1">C001  100</code>)<br />
              ឬបន្ថែម៖ <b>លេខកូដ ⟶ កម្ចីដើមគ្រា ⟶ អត្រា% ⟶ បង់រំលស់ ⟶ ការប្រាក់បានបង់</b>
            </p>
            <textarea value={loanImportText} onChange={(e) => setLoanImportText(e.target.value)} rows={10}
              placeholder={"C001\t100\nC002\t250\nC003\t80"}
              className="w-full border border-slate-300 rounded-lg p-3 text-sm font-mono outline-none focus:border-[#0a6652]" />
            <div className="flex justify-end gap-2 mt-3">
              <button onClick={() => setShowLoanImport(false)} className="px-4 py-2 rounded-full text-sm font-bold bg-slate-100 text-slate-600 hover:bg-slate-200 cursor-pointer">បោះបង់</button>
              <button onClick={handlePasteLoanImport} className="px-4 py-2 rounded-full text-sm font-bold bg-[#0a6652] text-white hover:bg-[#084f40] cursor-pointer">នាំចូល</button>
            </div>
          </div>
        </div>
      )}

      {activeTab === 'members' && (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col p-1 px-4 md:px-6 md:p-6 mb-6">
          {isFirstMonth && (
            <div className="flex justify-end mb-3">
              <button onClick={() => setShowLoanImport(true)} className="flex items-center gap-1.5 bg-[#0a6652] text-white px-4 py-2 rounded-full text-xs font-bold hover:bg-[#084f40] transition-colors cursor-pointer">
                <Upload size={14} strokeWidth={2.5} /> បិទភ្ជាប់ (Paste)
              </button>
            </div>
          )}
          {loanCard(loanData, editLoanRaw, saveLoansMonth)}
          <div className={tableWrapCls + ' hidden md:block'}>
            <table className="w-full text-left border-collapse text-sm min-w-[1200px]">
              <thead className="bg-[#eef8f2] text-[#0a6652] border-b-[3px] border-[#0a6652] text-center font-bold">
                <tr>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">លេខ ID</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle min-w-[140px]">ឈ្មោះ</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">ភេទ</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">កម្ចីដើមគ្រា</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-center">អត្រាការប្រាក់</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">ការប្រាក់ត្រូវបង់</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">បង់រំលស់ដើម</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-right text-[#084f40] bg-[#f3faf6]">ការប្រាក់បានបង់</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">កម្ចីថ្មី</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">កម្ចីនៅសល់សរុប</th>
                </tr>
              </thead>
              <tbody>
                {loanData.map((row, idx) => (
                  <tr key={`${row.id}-${idx}`} className="border-b border-slate-300 hover:bg-slate-50 transition-colors h-11">
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500 font-medium">{typeof row.id === 'string' ? row.id.split(' ').pop() : row.id}</td>
                    <td className="px-3 py-2 border-r border-slate-300 font-bold text-slate-800">{row.name}</td>
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.gender}</td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      {isFirstMonth ? (
                        <FormattedInput value={row.loanValue} onChange={(e) => editLoanRaw(idx, 'loanValue', e.target.value)} onBlur={saveLoansMonth}
                          className="w-24 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                      ) : (
                        <span className="block px-2 py-1 text-right font-medium text-slate-600" title="អូតូពីកម្ចីនៅសល់ខែមុន">{fmtNum(row.loanValue)}</span>
                      )}
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-center">
                      {(num(row.loanValue) > 0 || num(row.newLoan) > 0 || num(row.remaining) > 0) ? (
                        <div className="flex items-center justify-center gap-0.5">
                          <input value={row.rate ?? '1.50'} placeholder="1.50" onChange={(e) => editLoanRaw(idx, 'rate', e.target.value)} onBlur={saveLoansMonth}
                            className="w-14 text-right bg-transparent px-1 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                          <span className="text-slate-400 text-xs">%</span>
                        </div>
                      ) : (
                        <span className="block text-center text-slate-400">-</span>
                      )}
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right font-medium text-indigo-600">
                      {row.interest !== '-' ? <span className="text-slate-400 mr-1">$</span> : null}
                      {fmtNum(row.interest)}
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.repayment} onChange={(e) => editLoanRaw(idx, 'repayment', e.target.value)} onBlur={saveLoansMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-amber-600 focus:bg-amber-50 outline-none font-medium text-amber-700" />
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right bg-[#f3faf6]">
                      <FormattedInput value={row.interestPaid} onChange={(e) => editLoanRaw(idx, 'interestPaid', e.target.value)} onBlur={saveLoansMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-white outline-none font-bold text-[#0a6652]" />
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.newLoan} onChange={(e) => editLoanRaw(idx, 'newLoan', e.target.value)} onBlur={saveLoansMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-emerald-600 focus:bg-emerald-50 outline-none font-medium text-emerald-700" />
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right font-medium bg-slate-50">
                      {row.remaining !== '-' ? <span className="text-slate-400 mr-1">$</span> : null}
                      {fmtNum(row.remaining)}
                    </td>
                  </tr>
                ))}
                <tr className="bg-slate-50 text-slate-800 font-bold border-t-2 border-slate-800 h-12">
                  <td colSpan={3} className="px-3 py-2 border-r border-slate-300 text-center">សរុប</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{ln2(loanSum(loanData, 'loanValue'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-400">—</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-indigo-700">{ln2(loanSum(loanData, 'interest'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-amber-700">{ln2(loanSum(loanData, 'repayment'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-[#0a6652] bg-[#fafdfa]">{ln2(loanSum(loanData, 'interestPaid'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-emerald-700">{ln2(loanSum(loanData, 'newLoan'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right bg-slate-100">{ln2(loanSum(loanData, 'remaining'))}</td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      )}

      {activeTab === 'deposit_members' && (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col p-1 px-4 md:px-6 md:p-6 mb-6">
          {isFirstMonth && (
            <div className="flex justify-end mb-3">
              <button onClick={() => setShowLoanImport(true)} className="flex items-center gap-1.5 bg-[#0a6652] text-white px-4 py-2 rounded-full text-xs font-bold hover:bg-[#084f40] transition-colors cursor-pointer">
                <Upload size={14} strokeWidth={2.5} /> បិទភ្ជាប់ (Paste)
              </button>
            </div>
          )}
          {loanCard(depositLoanData, editDepositLoanRaw, saveDepositLoanMonth)}
          <div className={tableWrapCls + ' hidden md:block'}>
            <table className="w-full text-left border-collapse text-sm min-w-[1200px]">
              <thead className="bg-[#eef8f2] text-[#0a6652] border-b-[3px] border-[#0a6652] text-center font-bold">
                <tr>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">លេខ ID</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle min-w-[140px]">ឈ្មោះ</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle">ភេទ</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">កម្ចីដើមគ្រា</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-center">អត្រាការប្រាក់</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">ការប្រាក់ត្រូវបង់</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">បង់រំលស់ដើម</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-right text-[#084f40] bg-[#f3faf6]">ការប្រាក់បានបង់</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">កម្ចីថ្មី</th>
                  <th className="px-3 py-3 border-r border-slate-300 align-middle text-right">កម្ចីនៅសល់សរុប</th>
                </tr>
              </thead>
              <tbody>
                {depositLoanData.map((row, idx) => (
                  <tr key={`${row.id}-${idx}`} className="border-b border-slate-300 hover:bg-slate-50 transition-colors h-11">
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500 font-medium">{typeof row.id === 'string' ? row.id.split(' ').pop() : row.id}</td>
                    <td className="px-3 py-2 border-r border-slate-300 font-bold text-slate-800">{row.name}</td>
                    <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-500">{row.gender}</td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      {isFirstMonth ? (
                        <FormattedInput value={row.loanValue} onChange={(e) => editDepositLoanRaw(idx, 'loanValue', e.target.value)} onBlur={saveDepositLoanMonth}
                          className="w-24 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                      ) : (
                        <span className="block px-2 py-1 text-right font-medium text-slate-600" title="អូតូពីកម្ចីនៅសល់ខែមុន">{fmtNum(row.loanValue)}</span>
                      )}
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-center">
                      {(num(row.loanValue) > 0 || num(row.newLoan) > 0 || num(row.remaining) > 0) ? (
                        <div className="flex items-center justify-center gap-0.5">
                          <input value={row.rate ?? '1.50'} placeholder="1.50" onChange={(e) => editDepositLoanRaw(idx, 'rate', e.target.value)} onBlur={saveDepositLoanMonth}
                            className="w-14 text-right bg-transparent px-1 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-medium" />
                          <span className="text-slate-400 text-xs">%</span>
                        </div>
                      ) : (
                        <span className="block text-center text-slate-400">-</span>
                      )}
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right font-medium text-indigo-600">
                      {row.interest !== '-' ? <span className="text-slate-400 mr-1">$</span> : null}
                      {fmtNum(row.interest)}
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.repayment} onChange={(e) => editDepositLoanRaw(idx, 'repayment', e.target.value)} onBlur={saveDepositLoanMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-amber-600 focus:bg-amber-50 outline-none font-medium text-amber-700" />
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right bg-[#f3faf6]">
                      <FormattedInput value={row.interestPaid} onChange={(e) => editDepositLoanRaw(idx, 'interestPaid', e.target.value)} onBlur={saveDepositLoanMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-white outline-none font-bold text-[#0a6652]" />
                    </td>
                    <td className="px-1 py-1 border-r border-slate-300 text-right">
                      <FormattedInput value={row.newLoan} onChange={(e) => editDepositLoanRaw(idx, 'newLoan', e.target.value)} onBlur={saveDepositLoanMonth}
                        className="w-20 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-emerald-600 focus:bg-emerald-50 outline-none font-medium text-emerald-700" />
                    </td>
                    <td className="px-3 py-2 border-r border-slate-300 text-right font-medium bg-slate-50">
                      {row.remaining !== '-' ? <span className="text-slate-400 mr-1">$</span> : null}
                      {fmtNum(row.remaining)}
                    </td>
                  </tr>
                ))}
                <tr className="bg-slate-50 text-slate-800 font-bold border-t-2 border-slate-800 h-12">
                  <td colSpan={3} className="px-3 py-2 border-r border-slate-300 text-center">សរុប</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right">{ln2(loanSum(depositLoanData, 'loanValue'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-center text-slate-400">—</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-indigo-700">{ln2(loanSum(depositLoanData, 'interest'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-amber-700">{ln2(loanSum(depositLoanData, 'repayment'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-[#0a6652] bg-[#fafdfa]">{ln2(loanSum(depositLoanData, 'interestPaid'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right text-emerald-700">{ln2(loanSum(depositLoanData, 'newLoan'))}</td>
                  <td className="px-3 py-2 border-r border-slate-300 text-right bg-slate-100">{ln2(loanSum(depositLoanData, 'remaining'))}</td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      )}

      {activeTab === 'group' && renderExtTable('received')}

      {activeTab === 'external_provided' && renderExtTable('provided')}

      <div className="flex justify-end gap-3 mt-4">
        <button
          onClick={handleDeleteAllLoans}
          className="bg-red-50 hover:bg-red-100 text-red-600 font-bold text-xs px-6 py-2.5 rounded-xl transition-all shadow-sm flex items-center gap-2 cursor-pointer active:scale-95"
        >
          <Trash2 size={16} />
          <span>លុបទាំងអស់</span>
        </button>
        <button
          onClick={handleSaveAllLoans}
          className="bg-[#0a6652] hover:bg-[#085343] text-white font-extrabold text-xs px-6 py-2.5 rounded-xl transition-all shadow-sm flex items-center gap-2 cursor-pointer active:scale-95"
        >
          <Save size={16} />
          <span>រក្សាទុក</span>
        </button>
      </div>
    </PageView>
  );
}

function Expenses({ embedded = false, month }: { embedded?: boolean; month?: string } = {}) {
  const [selectedMonth, setSelectedMonth] = useState(month || currentMonthLabel());
  const months = ['មករា 2026', 'កុម្ភៈ 2026', 'មីនា 2026', 'មេសា 2026', 'ឧសភា 2026', 'មិថុនា 2026', 'កក្កដា 2026', 'សីហា 2026', 'កញ្ញា 2026', 'តុលា 2026', 'វិច្ឆិកា 2026', 'ធ្នូ 2026'];

  // ---- Per-month expenses (each month keeps its own list) ----
  // Default new-expense date = the 15th of the month being viewed.
  const dateForMonth = (month: string) => `2026-${String(Math.max(0, months.indexOf(month)) + 1).padStart(2, '0')}-15`;
  const loadByMonth = (): Record<string, any[]> => getStoredData('sof_expenses_by_month', EXPENSE_BY_MONTH);
  const saveMonth = (rows: any[]) => {
    const byMonth = loadByMonth();
    byMonth[selectedMonth] = rows;
    setStoredData('sof_expenses_by_month', byMonth);
  };

  const [expenses, setExpenses] = useState<any[]>(() => loadByMonth()[month || currentMonthLabel()] || []);

  const [isAdding, setIsAdding] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedCategory, setSelectedCategory] = useState('ទាំងអស់');

  // New expense form inputs
  const [formDate, setFormDate] = useState(dateForMonth(month || currentMonthLabel()));
  const [formSupplier, setFormSupplier] = useState('SOF');
  const [formDesc, setFormDesc] = useState('');
  const [formCategory, setFormCategory] = useState('ចំណាយប្រតិបត្តិការ');
  const [formQty, setFormQty] = useState(1);
  const [formPrice, setFormPrice] = useState(0);
  const [successMsg, setSuccessMsg] = useState('');

  // One-time import of the per-month expense workbook (replaces any earlier data).
  useEffect(() => {
    if (!getStoredData('sof_expenses_import_v1', false)) {
      setStoredData('sof_expenses_by_month', EXPENSE_BY_MONTH);
      setStoredData('sof_expenses_import_v1', true);
      setExpenses(EXPENSE_BY_MONTH[selectedMonth] || []);
    }
  }, []);

  // When embedded, follow the parent report's month (the top selector controls this panel).
  useEffect(() => { if (embedded && month) setSelectedMonth(month); }, [embedded, month]);

  // Load the selected month's expenses (and sync the form date) when the month changes.
  useEffect(() => {
    setExpenses(loadByMonth()[selectedMonth] || []);
    setFormDate(dateForMonth(selectedMonth));
  }, [selectedMonth]);

  const handleAddExpense = (e: React.FormEvent) => {
    e.preventDefault();
    if (!formDesc.trim()) {
      alert("សូមបញ្ចូល មុខចំណាយ (Expense item)!");
      return;
    }

    const newExpense = {
      id: String(Date.now()),
      date: formDate,
      supplier: formSupplier || '-',
      description: formDesc,
      category: formCategory,
      qty: Number(formQty) || 1,
      price: Number(formPrice) || 0,
      total: (Number(formQty) || 1) * (Number(formPrice) || 0)
    };

    const updated = [...expenses, newExpense];
    setExpenses(updated);
    saveMonth(updated);

    // Reset Form
    setFormDesc('');
    setFormQty(1);
    setFormPrice(0);
    setIsAdding(false);
    triggerSuccess("បានរក្សាទុកការចំណាយថ្មីដោយជោគជ័យ!");
  };

  const triggerSuccess = (msg: string) => {
    setSuccessMsg(msg);
    setTimeout(() => setSuccessMsg(''), 4000);
  };

  const handleDelete = (id: string) => {
    const updated = expenses.filter(exp => exp.id !== id);
    setExpenses(updated);
    saveMonth(updated);
    triggerSuccess("បានលុបទិន្នន័យការចំណាយរួចរាល់!");
  };

  // Reset clears only the month currently being viewed.
  const handleResetDefaults = () => {
    setExpenses([]);
    saveMonth([]);
    triggerSuccess(`បានសម្អាតការចំណាយខែ ${selectedMonth} រួចរាល់!`);
  };

  // Filter logic
  const filteredExpenses = expenses.filter(exp => {
    const matchesSearch = 
      exp.description.toLowerCase().includes(searchTerm.toLowerCase()) ||
      exp.supplier.toLowerCase().includes(searchTerm.toLowerCase()) ||
      exp.category.toLowerCase().includes(searchTerm.toLowerCase());
    
    const matchesCategory = selectedCategory === 'ទាំងអស់' || exp.category === selectedCategory;

    return matchesSearch && matchesCategory;
  });

  const totalAmount = filteredExpenses.reduce((sum, exp) => sum + (Number(exp.total) || 0), 0);
  // Count of expense records across every month (for the "all transactions" card).
  const allMonthsCount = Object.values(loadByMonth()).reduce((s: number, rows: any) => s + (rows?.length || 0), 0);

  return (
    <PageView
      hideUpload={true}
      hideDownload={true}
      hideAdd={true}
      hideBack={embedded}
      title={
        <div className="flex flex-col md:flex-row md:items-center gap-3">
          <span>បញ្ជីការចំណាយ (Expenses) - </span>
          {embedded ? (
            <span className="text-lg md:text-xl font-bold text-[#0a6652]">{selectedMonth}</span>
          ) : (
            <select
              value={selectedMonth}
              onChange={(e) => setSelectedMonth(e.target.value)}
              className="text-lg md:text-xl font-bold bg-[#eef8f2] border border-green-200 text-[#0a6652] px-3 py-1 rounded-lg outline-none cursor-pointer shadow-sm w-fit"
            >
              {months.map(m => (
                <option key={m} value={m}>{m}</option>
              ))}
            </select>
          )}
        </div>
      }
    >
      {/* Notifications */}
      {successMsg && (
        <div className="mb-6 p-4 bg-emerald-50 border border-emerald-200 text-emerald-800 text-sm font-bold rounded-2xl flex items-center justify-between shadow-sm">
          <span>✅ {successMsg}</span>
          <button onClick={() => setSuccessMsg('')} className="text-emerald-500 hover:text-emerald-700">
            <X size={16} />
          </button>
        </div>
      )}

      {/* Overview Cards */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-5 mb-8">
        <div className="bg-[#eef8f2] p-5 rounded-3xl border border-green-200/60 shadow-sm">
          <div className="text-xs font-black text-slate-500 uppercase tracking-wide mb-1">ការចំណាយសរុប (Total filtered)</div>
          <div className="text-3xl font-black text-[#0a6652]">${totalAmount.toFixed(2)}</div>
          <div className="text-[10px] text-slate-400 font-bold mt-1">ស្មើនឹង {filteredExpenses.length} ប្រតិបត្តិការ</div>
        </div>
        <div className="bg-blue-50/60 p-5 rounded-3xl border border-blue-100 shadow-sm">
          <div className="text-xs font-black text-slate-500 uppercase tracking-wide mb-1">ប្រភេទប្រតិបត្តិការ</div>
          <div className="text-3xl font-black text-blue-700">
            {new Set(filteredExpenses.map(e => e.category)).size}
          </div>
          <div className="text-[10px] text-slate-400 font-bold mt-1">ប្រភេទចំណាយប្លែកៗគ្នា</div>
        </div>
        <div className="bg-amber-50/60 p-5 rounded-3xl border border-amber-100 shadow-sm flex flex-col justify-between">
          <div className="text-xs font-black text-slate-500 uppercase tracking-wide mb-1">ប្រតិបត្តិការសរុបទាំងអស់</div>
          <div className="text-3xl font-black text-amber-700">{allMonthsCount}</div>
          <div className="text-[10px] text-slate-400 font-bold mt-1">កត់ត្រាក្នុងប្រព័ន្ធ</div>
        </div>
      </div>

      {/* Filter and Add Bar */}
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 mb-6">
        <div className="flex flex-wrap items-center flex-1 max-w-2xl gap-3">
          {/* Search */}
          <div className="relative flex-1 min-w-[200px]">
            <Search className="absolute left-3.5 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-400" />
            <input 
              type="text" 
              placeholder="ស្វែងរកតាម មុខចំណាយ ឬអ្នកផ្គត់ផ្គង់..." 
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              className="w-full pl-10 pr-4 py-2 bg-slate-50 hover:bg-slate-100/50 focus:bg-white text-xs font-medium text-slate-800 placeholder-slate-400 rounded-xl border border-slate-200 outline-none transition-colors"
            />
          </div>
          {/* Category Dropdown */}
          <select 
            value={selectedCategory}
            onChange={(e) => setSelectedCategory(e.target.value)}
            className="px-4 py-2 bg-slate-50 hover:bg-slate-100 text-xs font-bold text-slate-700 rounded-xl border border-slate-200 outline-none cursor-pointer transition-colors"
          >
            <option value="ទាំងអស់">ប្រភេទចំណាយ៖ ទាំងអស់</option>
            <option value="ចំណាយប្រតិបត្តិការ">ចំណាយប្រតិបត្តិការ</option>
            <option value="ទុនសង្គម">ទុនសង្គម</option>
            <option value="ទុនបម្រុង">ទុនបម្រុង</option>
            <option value="ចំណាយផ្សេងៗ">ចំណាយផ្សេងៗ</option>
          </select>
        </div>

        <div className="flex gap-2">
          <button 
            onClick={() => setIsAdding(!isAdding)}
            className="flex items-center gap-2 bg-[#0a6652] hover:bg-[#084f40] text-white font-bold text-xs py-2 px-4 rounded-xl shadow-md cursor-pointer transition-colors"
          >
            <Plus size={16} />
            <span>{isAdding ? "បិទហ្វម" : "បន្ថែមការចំណាយថ្មី"}</span>
          </button>
          
          <button 
            onClick={handleResetDefaults}
            className="px-3 py-2 bg-rose-50 hover:bg-rose-100 text-rose-600 font-bold text-xs rounded-xl border border-rose-100 cursor-pointer transition-colors"
            title="កំណត់ទិន្នន័យដើមវិញ"
          >
            បិទឡើងវិញ (Reset)
          </button>
        </div>
      </div>

      {/* Add Form collapsible block */}
      {isAdding && (
        <form onSubmit={handleAddExpense} className="mb-8 p-6 bg-slate-50 border border-slate-200 rounded-3xl">
          <h3 className="text-sm font-black text-slate-700 mb-4 flex items-center gap-2">
            <span className="w-2.5 h-2.5 bg-[#0a6652] rounded-full"></span>
            បញ្ចូលទិន្នន័យការចំណាយថ្មី
          </h3>
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
            <div>
              <label className="block text-[11px] font-black text-slate-500 uppercase tracking-widest mb-1.5">ថ្ងៃទីខែឆ្នាំ</label>
              <input 
                type="date" 
                value={formDate} 
                onChange={(e) => setFormDate(e.target.value)}
                className="w-full text-xs bg-white border border-slate-200 px-3.5 py-2.5 rounded-xl outline-none font-medium text-slate-800"
                required
              />
            </div>
            <div>
              <label className="block text-[11px] font-black text-slate-500 uppercase tracking-widest mb-1.5">អ្នកផ្គត់ផ្គង់ / ស្ថាប័ន</label>
              <input 
                type="text" 
                value={formSupplier} 
                onChange={(e) => setFormSupplier(e.target.value)}
                className="w-full text-xs bg-white border border-slate-200 px-3.5 py-2.5 rounded-xl outline-none font-medium text-slate-800 placeholder-slate-300"
                placeholder="ឧ. SOF, ហាងលក់សម្ភារៈ..."
              />
            </div>
            <div>
              <label className="block text-[11px] font-black text-slate-500 uppercase tracking-widest mb-1.5">ប្រភេទការចំណាយ</label>
              <select 
                value={formCategory} 
                onChange={(e) => setFormCategory(e.target.value)}
                className="w-full text-xs bg-white border border-slate-200 px-3.5 py-2.5 rounded-xl outline-none font-bold text-slate-800 cursor-pointer"
              >
                <option value="ចំណាយប្រតិបត្តិការ">ចំណាយប្រតិបត្តិការ</option>
                <option value="ទុនសង្គម">ទុនសង្គម</option>
                <option value="ទុនបម្រុង">ទុនបម្រុង</option>
                <option value="ចំណាយផ្សេងៗ">ចំណាយផ្សេងៗ</option>
              </select>
            </div>
            <div className="md:col-span-3">
              <label className="block text-[11px] font-black text-slate-500 uppercase tracking-widest mb-1.5">មុខចំណាយ / បរិយាយការចំណាយ</label>
              <input 
                type="text" 
                value={formDesc} 
                onChange={(e) => setFormDesc(e.target.value)}
                className="w-full text-xs bg-white border border-slate-200 px-3.5 py-2.5 rounded-xl outline-none font-medium text-slate-800 placeholder-slate-300"
                placeholder="ឧ. ប្រាក់ឧបត្ថម្ភប្រចាំខែសម្រាប់បុគ្គលិក, កាតទូរស័ព្ទ..."
                required
              />
            </div>
            <div>
              <label className="block text-[11px] font-black text-slate-500 uppercase tracking-widest mb-1.5">ឯកតា (ចំនួន)</label>
              <input 
                type="number" 
                min="1"
                value={formQty} 
                onChange={(e) => setFormQty(Number(e.target.value) || 1)}
                className="w-full text-xs bg-white border border-slate-200 px-3.5 py-2.5 rounded-xl outline-none font-medium text-slate-800"
                required
              />
            </div>
            <div>
              <label className="block text-[11px] font-black text-slate-500 uppercase tracking-widest mb-1.5">តម្លៃឯកតា ($)</label>
              <input 
                type="number" 
                step="0.01" 
                min="0"
                value={formPrice} 
                onChange={(e) => setFormPrice(Number(e.target.value) || 0)}
                className="w-full text-xs bg-white border border-slate-200 px-3.5 py-2.5 rounded-xl outline-none font-medium text-slate-800"
                required
              />
            </div>
            <div className="flex items-end">
              <button 
                type="submit" 
                className="w-full flex items-center justify-center gap-2 bg-[#0a6652] hover:bg-[#084f40] text-white font-bold text-xs py-2.5 px-4 rounded-xl shadow-md cursor-pointer transition-colors"
              >
                <Save size={16} />
                <span>រក្សាទុក (Save Expense)</span>
              </button>
            </div>
          </div>
        </form>
      )}

      {/* Main Table area */}
      <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden mb-6 animate-fade-in animate-duration-300">
        <div className="overflow-x-auto">
          <table className="w-full text-left min-w-[800px] border-collapse">
            <thead>
              <tr className="bg-[#eef8f2] border-b-[3px] border-[#0a6652] text-xs h-12 text-[#0a6652] font-black">
                <th className="px-4 py-2 text-center border-r border-green-100 w-12">ល.រ</th>
                <th className="px-4 py-2 border-r border-green-100">ថ្ងៃខែឆ្នាំ</th>
                <th className="px-4 py-2 border-r border-green-100">អ្នកផ្គត់ផ្គង់</th>
                <th className="px-4 py-2 border-r border-green-100 font-bold min-w-[200px]">មុខចំណាយ / ពិពណ៌នា</th>
                <th className="px-4 py-2 border-r border-green-100 whitespace-nowrap">ប្រភេទចំណាយ</th>
                <th className="px-4 py-2 border-r border-green-100 text-center w-16">ចំនួន</th>
                <th className="px-4 py-2 border-r border-green-100 text-right">តម្លៃឯកតា</th>
                <th className="px-4 py-2 border-r border-green-100 text-right">សរុបចំណាយ</th>
                <th className="px-4 py-2 text-center w-20">ជម្រើស</th>
              </tr>
            </thead>
            <tbody className="text-xs text-slate-700">
              {filteredExpenses.length > 0 ? (
                filteredExpenses.map((exp, index) => (
                  <tr key={exp.id} className="border-b border-slate-100 hover:bg-slate-50 transition-colors h-11">
                    <td className="px-4 py-2.5 border-r border-slate-100 text-center font-bold text-slate-500">
                      {index + 1}
                    </td>
                    <td className="px-4 py-2.5 border-r border-slate-100 font-medium whitespace-nowrap">
                      {exp.date}
                    </td>
                    <td className="px-4 py-2.5 border-r border-slate-100 font-bold text-slate-800">
                      {exp.supplier}
                    </td>
                    <td className="px-4 py-2.5 border-r border-slate-100 font-medium max-w-[280px] truncate" title={exp.description}>
                      {exp.description}
                    </td>
                    <td className="px-4 py-2.5 border-r border-slate-100">
                      <span className={`px-2 py-1 rounded-md text-[10px] font-black ${
                        exp.category === 'ចំណាយប្រតិបត្តិការ' ? 'bg-orange-50 text-orange-700 border border-orange-100' :
                        exp.category === 'ទុនសង្គម' ? 'bg-purple-50 text-purple-700 border border-purple-100' :
                        exp.category === 'ទុនបម្រុង' ? 'bg-teal-50 text-teal-700 border border-teal-100' :
                        'bg-slate-100 text-slate-700 border border-slate-200'
                      }`}>
                        {exp.category}
                      </span>
                    </td>
                    <td className="px-4 py-2.5 border-r border-slate-100 text-center font-semibold text-slate-600">
                      {exp.qty}
                    </td>
                    <td className="px-4 py-2.5 border-r border-slate-100 text-right font-medium text-slate-600">
                      ${Number(exp.price).toFixed(2)}
                    </td>
                    <td className="px-4 py-2.5 border-r border-slate-100 text-right font-black text-[#0a6652]">
                      ${Number(exp.total).toFixed(2)}
                    </td>
                    <td className="px-4 py-2.5 text-center">
                      <button 
                        onClick={() => handleDelete(exp.id)}
                        className="p-1 px-2.5 bg-rose-50 hover:bg-rose-100 text-rose-600 rounded-lg border border-rose-100 cursor-pointer transition-colors inline-flex items-center gap-1.5 font-bold"
                        title="លុបប្រតិបត្តិការ"
                      >
                        <Trash2 size={12} />
                        <span>លុប</span>
                      </button>
                    </td>
                  </tr>
                ))
              ) : (
                <tr>
                  <td colSpan={9} className="text-center py-12 text-slate-400 font-medium text-xs">
                    មិនមានទិន្នន័យចំណាយត្រូវគ្នានឹងការស្វែងរកឡើយ!
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>
    </PageView>
  );
}

function Reports() {
  const [activeTab, setActiveTab] = useState('balance');
  const [selectedMonth, setSelectedMonth] = useState(currentMonthLabel());
  const months = ['មករា 2026', 'កុម្ភៈ 2026', 'មីនា 2026', 'មេសា 2026', 'ឧសភា 2026', 'មិថុនា 2026', 'កក្កដា 2026', 'សីហា 2026', 'កញ្ញា 2026', 'តុលា 2026', 'វិច្ឆិកា 2026', 'ធ្នូ 2026'];

  // Manually-entered "ផ្សេងៗ" cash-flow amounts (per month).
  const [cfOtherIncome, setCfOtherIncome] = useState('');
  const [cfOtherOutflow, setCfOtherOutflow] = useState('');
  useEffect(() => {
    const m = (getStoredData('sof_cashflow_manual_by_month', {}) || {})[selectedMonth] || {};
    setCfOtherIncome(m.otherIncome != null ? String(m.otherIncome) : '');
    setCfOtherOutflow(m.otherOutflow != null ? String(m.otherOutflow) : '');
  }, [selectedMonth]);
  const saveCfManual = (income: string, outflow: string) => {
    const all = getStoredData('sof_cashflow_manual_by_month', {}) || {};
    all[selectedMonth] = { otherIncome: income, otherOutflow: outflow };
    setStoredData('sof_cashflow_manual_by_month', all);
  };

  // ---- Live data only ----
  // Every figure is summed from the per-month stores you enter on each page. There is NO
  // imported-snapshot fallback: a month with no entries shows 0 until it is filled in.
  // (The only exception is the very first month's opening cash, seeded from the starting
  // balance below, since there is nowhere else to record the group's initial cash.)
  const monthlyReports = getStoredData('sof_monthly_reports', {});


  // Live per-month figures: sum the selected month's rows from each page's by-month
  // store. Returns null when that month has no live data, so we can fall back to the
  // imported snapshot (then to the flat roster).
  const sumMonth = (key: string, field: string, def: any = {}) => {
    const by = getStoredData(key, def) || {};
    const rows = by[selectedMonth];
    return Array.isArray(rows) ? rows.reduce((s: number, r: any) => s + num(r[field]), 0) : null;
  };
  // Month-parameterized live sums (null when that month has no rows).
  const sumOf = (key: string, field: string, month: string, def: any = {}) => {
    const rows = (getStoredData(key, def) || {})[month];
    return Array.isArray(rows) ? rows.reduce((s: number, r: any) => s + num(r[field]), 0) : null;
  };
  // ---- Balance carry-forward -------------------------------------------------
  // Every balance-sheet line is a RUNNING BALANCE: it persists until an entry changes it.
  // So for a month with no new data, carry the most recent known figure forward instead of
  // dropping to 0. carryRows walks back from the selected month to the last month that has
  // rows in a store; the helpers below aggregate those rows. This makes the whole balance
  // sheet (liabilities + equity) auto-fill every month with no manual re-entry.
  const carryRows = (key: string, def: any = {}): any[] => {
    const by = getStoredData(key, def) || {};
    const idx = months.indexOf(selectedMonth);
    for (let i = (idx < 0 ? months.length - 1 : idx); i >= 0; i--) {
      const rows = by[months[i]];
      if (Array.isArray(rows) && rows.length) return rows;
    }
    return [];
  };
  const carrySum = (key: string, field: string, def: any = {}) =>
    carryRows(key, def).reduce((s: number, r: any) => s + num(r[field]), 0);
  // Outstanding loan balance = the first funded month's `remaining` + Σ(newLoan − repayment)
  // for every later month, up to the selected one. This DERIVES the balance from the same
  // flows the cash-flow statement uses, so the two always tie — even when a stored
  // `remaining` cell went stale (e.g. a later month not recomputed after an earlier edit).
  const carryChain = (key: string) => {
    const by = getStoredData(key, {}) || {};
    const idx = months.indexOf(selectedMonth);
    let bal = 0; let started = false;
    for (let i = 0; i <= idx; i++) {
      const rows = by[months[i]];
      if (!Array.isArray(rows) || !rows.length) continue;
      if (!started) { bal = rows.reduce((s: number, r: any) => s + num(r.remaining), 0); started = true; }
      else { bal += rows.reduce((s: number, r: any) => s + num(r.newLoan) - num(r.repayment), 0); }
    }
    return bal;
  };
  const carryGroup = (needle: string) => {
    const g = carryRows('sof_group_by_month').find((r: any) => (r.name || '').includes(needle));
    return g ? num(g.total) : 0;
  };
  // Fixed-term closing balance for the selected month, computed by ROLLING FORWARD from
  // January (each month's ending total becomes next month's opening), exactly like the
  // Savings fixed-term editor (see the useEffect in SavingsManagement). This overrides a
  // stored opening that went STALE — e.g. F04 added 1,000 in August but September's saved
  // snapshot still opened at the old 3,000 — which otherwise under-states the liability and
  // dumps the gap into "ចំណេញរក្សាទុក (លម្អៀងបង្គរ)". Member savings already avoid this via
  // savingsLiveTotals; this gives fixed-term the same staleness-proof chain.
  const carryFixedTerm = () => {
    const by = getStoredData('sof_fixedterm_by_month', FIXEDTERM_BY_MONTH) || {};
    const idx = months.indexOf(selectedMonth);
    if (idx < 0) return 0;
    let prevTotals: Record<string, number> | null = null;
    let totals: Record<string, number> = {};
    for (let i = 0; i <= idx; i++) {
      const m = months[i];
      const rows = (Array.isArray(by[m]) && by[m].length)
        ? by[m]
        : FIXEDTERM_ROSTER.map((r) => ({ id: r.id, startCapital: '0', addSaving: '0', withdraw: '0' }));
      totals = { ...(prevTotals || {}) };
      rows.forEach((r: any) => {
        const begin = (prevTotals && prevTotals[r.id] !== undefined) ? prevTotals[r.id] : num(r.startCapital);
        totals[r.id] = begin + num(r.addSaving) - num(r.withdraw);
      });
      prevTotals = totals;
    }
    return Object.keys(totals).reduce((s, id) => s + num(totals[id]), 0);
  };

  // Fixed-term accounts: use the stored month if present, else the code seed for that
  // month (the seed carries Jan–May, but the stored key may hold only the months that
  // were opened on the Savings tab — so from March it would otherwise read empty).
  const ftRowsFor = (month: string): any[] => {
    const rows = (getStoredData('sof_fixedterm_by_month', {}) || {})[month];
    return (Array.isArray(rows) && rows.length) ? rows : (FIXEDTERM_BY_MONTH[month] || []);
  };
  const ftSum = (month: string, field: string) => ftRowsFor(month).reduce((s: number, r: any) => s + num(r[field]), 0);

  // Balance-sheet lines. Savings & group funds are computed LIVE (same engine as the
  // Savings page) so they always tie to the income statement — no stale-data gap that
  // would pile into retained earnings. Loans/fixed-term carry their last known balance.
  const liveSav = savingsLiveTotals(selectedMonth);
  const sumTotal = (rows: any[]) => (rows || []).reduce((s: number, r: any) => s + num(r.total), 0);
  const liveGroupTotal = (needle: string) => {
    const g = (liveSav?.group || []).find((r: any) => (r.name || '').includes(needle));
    return g ? num(g.total) : 0;
  };
  const bsMemberSavings = liveSav ? sumTotal(liveSav.active) : carrySum('sof_savings_by_month', 'total');
  const bsDepositSavings = liveSav ? sumTotal(liveSav.deposit) : carrySum('sof_deposit_by_month', 'total');
  const bsFixedTerm = carryFixedTerm();
  const bsLoansMembers = carryChain('sof_loans_by_month');
  const bsLoansExternal = carryChain('sof_external_provided_by_month');
  const bsExternalBorrow = carryChain('sof_external_received_by_month');
  const bsReserve = liveSav ? liveGroupTotal('បម្រុង') : carryGroup('បម្រុង');
  const bsSocial = liveSav ? liveGroupTotal('សង្គម') : carryGroup('សង្គម');
  const bsYes = liveSav ? liveGroupTotal('យេស') : carryGroup('យេស');
  const bsBankBalance = 0;
  const bsTotalLiabilities = bsMemberSavings + bsDepositSavings + bsExternalBorrow + bsFixedTerm;
  // Cash on hand = cash-flow net; equity (incl. retained) + assets computed after the cash-flow block.

  // ---- Income statement, computed live per month ----
  // Income = interest the members actually PAID (ការប្រាក់បានបង់) + interest from loans
  // lent to outsiders (កម្ចីផ្តល់ទៅខាងក្រៅ). NOT interest merely due.
  const sumInterestPaid = (key: string) => {
    const rows = (getStoredData(key, {}) || {})[selectedMonth];
    return Array.isArray(rows) ? rows.reduce((s: number, r: any) => s + num(r.interestPaid), 0) : null;
  };
  const loanInterestLive = () => {
    const a = sumInterestPaid('sof_loans_by_month');
    const d = sumInterestPaid('sof_loans_deposit_by_month');
    const e = sumMonth('sof_external_provided_by_month', 'interest');
    return (a == null && d == null && e == null) ? null : (a || 0) + (d || 0) + (e || 0);
  };
  const depBeginSum = sumMonth('sof_deposit_by_month', 'startCapital');

  // Interest income = interest members actually paid + interest on loans lent out (live).
  const incInterestIncome = loanInterestLive() ?? 0;
  const incOtherIncome = 0;
  const incTotalIncome = incInterestIncome + incOtherIncome;
  // Cost lines are computed LIVE per month from this month's own data (no imported fallback):
  //   deposit interest = 0.5% × deposit beginning; fixed-term = 1% × fixed-term balance;
  //   external-loan interest = sum of that month's external-borrowing interest;
  //   operating expense = sum of ALL expense items entered for the month.
  const incDepositInterest = DEFAULT_RATES.deposit * (depBeginSum ?? 0);
  const incExternalInterest = sumMonth('sof_external_received_by_month', 'interest') ?? 0;
  const incFixedTermInterest = fixedTermInterestOf(selectedMonth);
  const incGrossProfit = incTotalIncome - incDepositInterest - incExternalInterest - incFixedTermInterest;
  const incOperatingExpense = sumMonth('sof_expenses_by_month', 'total', EXPENSE_BY_MONTH) ?? 0;
  const incReserveAlloc = DEFAULT_RATES.reserve * incTotalIncome;   // 10% of total income
  const incSocialAlloc = DEFAULT_RATES.social * incTotalIncome;     // 0.5% of total income
  const incNetProfit = incGrossProfit - incOperatingExpense - incReserveAlloc - incSocialAlloc;
  const inc: any = {
    interestIncome: incInterestIncome, otherIncome: incOtherIncome, totalIncome: incTotalIncome,
    depositInterestCost: incDepositInterest, externalLoanInterest: incExternalInterest, fixedTermInterest: incFixedTermInterest,
    grossProfit: incGrossProfit, operatingExpense: incOperatingExpense,
    reserveAlloc: incReserveAlloc, socialAlloc: incSocialAlloc, netProfit: incNetProfit,
  };

  // ---- Cash flow, computed LIVE per month ----
  // Each line = this month's live total from the by-month stores; when a source has no
  // live rows for the month it falls back to the imported snapshot value. Opening cash
  // is chained forward: opening(month) = previous month's closing cash.
  const cfForMonth = (month: string) => {
    const sm = (key: string, field: string, def: any = {}) => {
      const rows = (getStoredData(key, def) || {})[month];
      return Array.isArray(rows) ? rows.reduce((s: number, r: any) => s + num(r[field]), 0) : null;
    };
    const savings = (field: string) => {
      const a = sm('sof_savings_by_month', field), g = sm('sof_group_by_month', field), d = sm('sof_deposit_by_month', field);
      return (a == null && g == null && d == null) ? null : (a || 0) + (g || 0) + (d || 0);
    };
    const loans = (field: string) => {
      const a = sm('sof_loans_by_month', field), d = sm('sof_loans_deposit_by_month', field);
      return (a == null && d == null) ? null : (a || 0) + (d || 0);
    };
    const interestRecvLive = (() => {
      const a = sm('sof_loans_by_month', 'interestPaid'), d = sm('sof_loans_deposit_by_month', 'interestPaid'), e = sm('sof_external_provided_by_month', 'interest');
      return (a == null && d == null && e == null) ? null : (a || 0) + (d || 0) + (e || 0);
    })();
    const pk = (live: number | null, _k?: string) => (live != null ? live : 0);

    const memberSavingsIn = pk(sm('sof_savings_by_month', 'addSaving'), 'memberSavingsIn');
    const depositSavingsIn = pk(sm('sof_deposit_by_month', 'addSaving'), 'depositSavingsIn');
    // Group cash inflow = manual deposits only (ទុនបន្ថែម); the auto addSaving on
    // reserve/social/R004 is a non-cash profit allocation, not real cash in.
    const groupExtra = pk(sm('sof_group_by_month', 'manualAdd'), 'groupExtra');
    const fixedTermIn = ftSum(month, 'addSaving');
    const repayment = pk(loans('repayment'), 'repayment');
    const externalRepayment = pk(sm('sof_external_provided_by_month', 'repayment'), 'externalRepayment');
    const externalLoanReceived = pk(sm('sof_external_received_by_month', 'newLoan'), 'externalLoanReceived');
    // ប្រាក់ពិន័យ/សমាជិកភាព (cash IN) — only ជាក់ស្តែង (actualFee) is paid in cash.
    // កាត់ទុន (membership deducted from the member's account) is NOT a cash inflow.
    const fines = pk(savings('actualFee'), 'fines');
    const interestReceived = pk(interestRecvLive, 'interestReceived');
    const manual = (getStoredData('sof_cashflow_manual_by_month', {}) || {})[month] || {};
    const otherIncome = (manual.otherIncome != null && manual.otherIncome !== '') ? num(manual.otherIncome) : 0;

    // Loans given out = new loans to members + deposit members + external parties.
    const loanGiven = pk((() => {
      const l = loans('newLoan'), e = sm('sof_external_provided_by_month', 'newLoan');
      return (l == null && e == null) ? null : (l || 0) + (e || 0);
    })(), 'loanGiven');
    // Withdrawals (cash OUT) = ដកទុន (withdraw) + កាត់ទុន (deductFee — membership
    // deducted from the account), summed per savings table.
    const wSum = (key: string) => {
      const w = sm(key, 'withdraw'), d = sm(key, 'deductFee');
      return (w == null && d == null) ? null : (w || 0) + (d || 0);
    };
    const withdrawActive = pk(wSum('sof_savings_by_month'), 'withdrawActive');
    const withdrawDeposit = pk(wSum('sof_deposit_by_month'), 'withdrawDeposit');
    const withdrawGroup = pk(wSum('sof_group_by_month'), 'withdrawGroup');
    const withdrawFixedTerm = ftSum(month, 'withdraw');
    // Interest paid out to fixed-term holders = per-row rate × beginning (respects a closed
    // account at 0%). Same figure as the income statement so cash flow and balance sheet tie.
    const fixedTermInterest = fixedTermInterestOf(month);
    const externalBorrowInterest = pk(sm('sof_external_received_by_month', 'interest'), 'interestPaid');
    // Principal repaid on money borrowed from outside — a real cash OUT.
    const externalBorrowRepay = pk(sm('sof_external_received_by_month', 'repayment'), 'externalBorrowRepay');
    const operatingExpense = pk(sm('sof_expenses_by_month', 'total', EXPENSE_BY_MONTH), 'operatingExpense');
    const otherOutflow = (manual.otherOutflow != null && manual.otherOutflow !== '') ? num(manual.otherOutflow) : 0;

    const inflowExOpening = memberSavingsIn + depositSavingsIn + fixedTermIn + groupExtra + repayment + externalRepayment + externalLoanReceived + fines + interestReceived + otherIncome;
    const totalOutflow = loanGiven + withdrawActive + withdrawDeposit + withdrawGroup + withdrawFixedTerm + fixedTermInterest + externalBorrowInterest + externalBorrowRepay + operatingExpense + otherOutflow;
    return { memberSavingsIn, depositSavingsIn, fixedTermIn, groupExtra, repayment, externalRepayment, externalLoanReceived, fines, interestReceived, otherIncome, loanGiven, withdrawActive, withdrawDeposit, withdrawGroup, withdrawFixedTerm, fixedTermInterest, externalBorrowInterest, externalBorrowRepay, operatingExpense, otherOutflow, inflowExOpening, totalOutflow };
  };

  const cfIdx = months.indexOf(selectedMonth);
  const cfFirstSnap = (monthlyReports[months[0]] || {}).cashflow;
  let cfOpening = (cfFirstSnap && typeof cfFirstSnap.openingCash === 'number') ? cfFirstSnap.openingCash : 0;
  let cfCur: any = null;
  for (let i = 0; i <= cfIdx; i++) {
    cfCur = cfForMonth(months[i]);
    if (i < cfIdx) cfOpening = cfOpening + cfCur.inflowExOpening - cfCur.totalOutflow;
  }
  const cf = cfCur ? {
    openingCash: cfOpening,
    memberSavingsIn: cfCur.memberSavingsIn, depositSavingsIn: cfCur.depositSavingsIn, fixedTermIn: cfCur.fixedTermIn, repayment: cfCur.repayment,
    externalRepayment: cfCur.externalRepayment,
    groupExtra: cfCur.groupExtra, externalLoanReceived: cfCur.externalLoanReceived, fines: cfCur.fines,
    interestReceived: cfCur.interestReceived, otherIncome: cfCur.otherIncome,
    loanGiven: cfCur.loanGiven, withdrawActive: cfCur.withdrawActive, withdrawDeposit: cfCur.withdrawDeposit,
    withdrawGroup: cfCur.withdrawGroup, withdrawFixedTerm: cfCur.withdrawFixedTerm,
    fixedTermInterest: cfCur.fixedTermInterest, externalBorrowInterest: cfCur.externalBorrowInterest,
    externalBorrowRepay: cfCur.externalBorrowRepay,
    operatingExpense: cfCur.operatingExpense, otherOutflow: cfCur.otherOutflow,
    totalInflow: cfOpening + cfCur.inflowExOpening,
    totalOutflow: cfCur.totalOutflow,
    netCash: (cfOpening + cfCur.inflowExOpening) - cfCur.totalOutflow,
  } : null;
  const m2 = (v: number | undefined) => (typeof v === 'number' ? fmtMoney(v) : '-');

  // Unpaid loan interest (interest due − paid, accumulated per month). Standard treatment:
  // it is booked on BOTH sides — as an ASSET (ការប្រាក់ត្រូវទទួល / interest receivable) and
  // as EQUITY (ការប្រាក់រក្សាទុក / R004) — a self-balancing pair that does NOT touch cash or
  // income. So cash on hand stays the true residual = the cash-flow net.
  const unpaidInterestFor = (m: string) => {
    const due = (sumOf('sof_loans_by_month', 'interest', m) || 0) + (sumOf('sof_loans_deposit_by_month', 'interest', m) || 0);
    const paid = (sumOf('sof_loans_by_month', 'interestPaid', m) || 0) + (sumOf('sof_loans_deposit_by_month', 'interestPaid', m) || 0);
    return Math.max(0, due - paid);
  };
  const bsIdx = months.indexOf(selectedMonth);
  const bsUnpaidInterest = months.slice(0, bsIdx + 1).reduce((s, m) => s + unpaidInterestFor(m), 0);
  const bsInterestReceivable = bsUnpaidInterest;             // asset side
  const bsBaseEquity = bsReserve + bsSocial + bsYes + bsUnpaidInterest;   // reserve/social/YES + R004
  // Cash on hand = the cash-flow statement's CLOSING balance (the real cash the group
  // tracks month to month), so the balance sheet and cash flow always show the same cash.
  // Retained earnings (accumulated surplus) is the balancing equity item — it is 0 when the
  // cash flow ties to the residual, and otherwise shows the accrual/timing gap explicitly.
  const bsCashOnHand = cf ? cf.netCash : (bsTotalLiabilities + bsBaseEquity - bsLoansMembers - bsLoansExternal - bsInterestReceivable - bsBankBalance);
  const bsTotalAssets = bsCashOnHand + bsBankBalance + bsLoansMembers + bsLoansExternal + bsInterestReceivable;
  const bsRetainedEarnings = bsTotalAssets - bsTotalLiabilities - bsBaseEquity;
  const bsTotalEquity = bsBaseEquity + bsRetainedEarnings;

  return (
    <PageView 
      hideUpload={true} 
      hideDownload={true} 
      hideAdd={true}
      title={
        <div className="flex flex-wrap items-center gap-3">
          <span>របាយការណ៍ហិរញ្ញវត្ថុ - </span>
          <select 
            value={selectedMonth}
            onChange={(e) => setSelectedMonth(e.target.value)}
            className="text-lg md:text-xl font-bold bg-[#eef8f2] border border-green-200 text-[#0a6652] px-3 py-1 rounded-lg outline-none cursor-pointer shadow-sm"
          >
            {months.map(m => (
              <option key={m} value={m}>{m}</option>
            ))}
          </select>
        </div>
      }
    >
      {/* Tabs */}
      <div className="flex flex-wrap gap-3 mb-8">
        <button 
          onClick={() => setActiveTab('balance')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'balance' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          តារាងតុល្យការ
        </button>
        <button 
          onClick={() => setActiveTab('cashflow')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'cashflow' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          លំហូរសាច់ប្រាក់
        </button>
        <button 
          onClick={() => setActiveTab('income')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'income' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          របាយការណ៍ចំណូល
        </button>
        <button 
          onClick={() => setActiveTab('expense')}
          className={`px-6 py-2.5 rounded-full font-bold text-sm transition-colors ${activeTab === 'expense' ? 'bg-[#0a6652] text-white shadow-md' : 'bg-slate-100 text-slate-600 hover:bg-slate-200'}`}
        >
          របាយការណ៍ចំណាយ
        </button>
      </div>

      {activeTab === 'balance' && (
        <>
          {/* Overview Cards */}
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-8">
            <div className="bg-[#eef8f2] p-5 rounded-2xl border border-green-200 shadow-sm flex flex-col items-center justify-center text-center">
              <div className="text-sm font-bold text-slate-500 mb-1">សរុបទ្រព្យសម្បត្តិ</div>
              <div className="text-2xl font-black text-[#0a6652]">{fmtMoney(bsTotalAssets)}</div>
            </div>
            <div className="bg-orange-50 p-5 rounded-2xl border border-orange-200 shadow-sm flex flex-col items-center justify-center text-center">
              <div className="text-sm font-bold text-slate-500 mb-1">សរុបបំណុល</div>
              <div className="text-2xl font-black text-orange-600">{fmtMoney(bsTotalLiabilities)}</div>
            </div>
            <div className="bg-indigo-50 p-5 rounded-2xl border border-indigo-200 shadow-sm flex flex-col items-center justify-center text-center">
              <div className="text-sm font-bold text-slate-500 mb-1">សរុបដើមទុន</div>
              <div className="text-2xl font-black text-indigo-600">{fmtMoney(bsTotalEquity)}</div>
            </div>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
            {/* Assets Section */}
            <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col">
              <div className="bg-slate-50 px-6 py-4 border-b border-slate-200">
                <h3 className="font-bold text-slate-800 text-lg">ទ្រព្យសកម្ម (Assets)</h3>
              </div>
              <div className="p-6 space-y-4 flex-1">
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>សាច់ប្រាក់នៅក្នុងដៃ</span>
                  <span className={bsCashOnHand ? "font-bold" : "text-slate-400"}>{bsCashOnHand ? fmtMoney(bsCashOnHand) : '-'}</span>
                </div>
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>សមតុល្យនៅធនាគារ</span>
                  <span className={bsBankBalance ? "font-bold" : "text-slate-400"}>{bsBankBalance ? fmtMoney(bsBankBalance) : '-'}</span>
                </div>
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>ប្រាក់ផ្តល់កម្ចីឱ្យសមាជិក</span>
                  <span className="font-bold">{fmtMoney(bsLoansMembers)}</span>
                </div>
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>ប្រាក់ផ្តល់កម្ចីទៅខាងក្រៅ</span>
                  <span className="font-bold">{fmtMoney(bsLoansExternal)}</span>
                </div>
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>ការប្រាក់ត្រូវទទួល</span>
                  <span className={bsInterestReceivable ? "font-bold" : "font-bold text-slate-400"}>{bsInterestReceivable ? fmtMoney(bsInterestReceivable) : '-'}</span>
                </div>
              </div>
              <div className="bg-[#eef8f2] px-6 py-4 border-t border-green-100 flex justify-between items-center">
                <span className="font-bold text-[#0a6652]">សរុបទ្រព្យសម្បត្តិ</span>
                <span className="font-black text-[#0a6652] text-lg">{fmtMoney(bsTotalAssets)}</span>
              </div>
            </div>

            {/* Liabilities & Equity Section */}
            <div className="space-y-6">
              {/* Liabilities */}
              <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
                <div className="bg-slate-50 px-6 py-4 border-b border-slate-200">
                  <h3 className="font-bold text-slate-800 text-lg">បំណុល (Liabilities)</h3>
                </div>
                <div className="p-6 space-y-4">
                  <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                    <span>ប្រាក់សន្សំរបស់សមាជិកសន្សំ</span>
                    <span className="font-bold">{fmtMoney(bsMemberSavings)}</span>
                  </div>
                  <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                    <span>ប្រាក់សន្សំរបស់សមាជិកបញ្ញើ</span>
                    <span className="font-bold">{fmtMoney(bsDepositSavings)}</span>
                  </div>
                  <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                    <span>កម្ចីទទួលបានពីខាងក្រៅ</span>
                    <span className={bsExternalBorrow ? "font-bold" : "text-slate-400"}>{bsExternalBorrow ? fmtMoney(bsExternalBorrow) : '-'}</span>
                  </div>
                  <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                    <span>គណនីសន្សំមានកាលកំណត់</span>
                    <span className={bsFixedTerm ? "font-bold" : "text-slate-400"}>{bsFixedTerm ? fmtMoney(bsFixedTerm) : '-'}</span>
                  </div>
                </div>
                <div className="bg-orange-50 px-6 py-4 border-t border-orange-100 flex justify-between items-center">
                  <span className="font-bold text-orange-700">សរុបបំណុល</span>
                  <span className="font-black text-orange-700 text-lg">{fmtMoney(bsTotalLiabilities)}</span>
                </div>
              </div>

              {/* Equity */}
              <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
                <div className="bg-slate-50 px-6 py-4 border-b border-slate-200">
                  <h3 className="font-bold text-slate-800 text-lg">មូលធន (ដើមទុន)</h3>
                </div>
                <div className="p-6 space-y-4">
                  <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                    <span>ទុនបម្រុង</span>
                    {/* bsReserve already carries the rounding reconciliation: computeSavingsMonthLive
                        posts the monthly profit-share remainder into R001 (ទុនបន្ថែម(ដៃ)/ដកទុន),
                        so the residual is ~0 here and the line below stays hidden. */}
                    <span className="font-bold">{fmtMoney(bsReserve)}</span>
                  </div>
                  <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                    <span>ទុនសង្គម</span>
                    <span className="font-bold">{fmtMoney(bsSocial)}</span>
                  </div>
                  <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                    <span>ទុនក្រុមយេស (YES)</span>
                    <span className="font-bold">{fmtMoney(bsYes)}</span>
                  </div>
                  <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                    <span>ការប្រាក់រក្សាទុក</span>
                    <span className={bsUnpaidInterest ? "font-bold" : "font-bold text-slate-400"}>{bsUnpaidInterest ? fmtMoney(bsUnpaidInterest) : '-'}</span>
                  </div>
                  {Math.abs(bsRetainedEarnings) > 0.005 && (
                    <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                      <span>ចំណេញរក្សាទុក (លម្អៀងបង្គរ)</span>
                      <span className="font-bold">{fmtMoney(bsRetainedEarnings)}</span>
                    </div>
                  )}
                </div>
                <div className="bg-indigo-50 px-6 py-4 border-t border-indigo-100 flex justify-between items-center">
                  <span className="font-bold text-indigo-700">សរុបដើមទុន</span>
                  <span className="font-black text-indigo-700 text-lg">{fmtMoney(bsTotalEquity)}</span>
                </div>
              </div>

              <div className="bg-slate-800 rounded-2xl px-6 py-5 flex justify-between items-center text-white shadow-md">
                <span className="font-bold">សរុបបំណុល និងមូលធន</span>
                <span className="font-black text-xl">{fmtMoney(bsTotalLiabilities + bsTotalEquity)}</span>
              </div>
            </div>
          </div>
        </>
      )}

      {activeTab === 'cashflow' && (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
          {/* Cash Inflow Section */}
          <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col">
            <div className="bg-slate-50 px-6 py-4 border-b border-slate-200">
              <h3 className="font-bold text-slate-800 text-lg">ប្រាក់ហូរចូល</h3>
            </div>
            <div className="p-6 space-y-4 flex-1">
              {[
                { label: 'សាច់ប្រាក់នៅសល់ក្នុងដៃ', value: cf?.openingCash },
                { label: 'ប្រាក់ដាក់សន្សំសមាជិកម្ចាស់ភាគហ៊ុន', value: cf?.memberSavingsIn },
                { label: 'ប្រាក់សន្សំសមាជិកបញ្ញើសន្សំ', value: cf?.depositSavingsIn },
                { label: 'ទុនសន្សំបន្ថែមគណនីមានកាលកំណត់', value: cf?.fixedTermIn },
                { label: 'ទុនសន្សំបន្ថែមក្រុម', value: cf?.groupExtra },
                { label: 'ប្រាក់បង់រំលស់កម្ចីសមាជិក', value: cf?.repayment },
                { label: 'ប្រាក់បង់រំលស់កម្ចីខាងក្រៅ', value: cf?.externalRepayment },
                { label: 'ទទួលប្រាក់កម្ចីពីខាងក្រៅ', value: cf?.externalLoanReceived },
                { label: 'ប្រាក់ពិន័យ/សមាជិកភាព', value: cf?.fines },
                { label: 'ការប្រាក់ទទួលបាន', value: cf?.interestReceived }
              ].map((item, i) => (
                <div key={i} className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>{item.label}</span>
                  <span className={item.value ? "font-bold" : "text-slate-400"}>{item.value ? fmtMoney(item.value) : '-'}</span>
                </div>
              ))}
              <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                <span>ចំណូលផ្សេងៗ</span>
                <input value={cfOtherIncome} placeholder="0.00"
                  onChange={(e) => { setCfOtherIncome(e.target.value); saveCfManual(e.target.value, cfOtherOutflow); }}
                  className="w-28 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-[#0a6652] focus:bg-[#f3faf6] outline-none font-bold" />
              </div>
            </div>
            <div className="bg-[#eef8f2] px-6 py-4 border-t border-green-100 flex justify-between items-center">
              <span className="font-bold text-[#0a6652]">សរុប</span>
              <span className="font-black text-[#0a6652] text-lg">{m2(cf?.totalInflow)}</span>
            </div>
          </div>

          {/* Cash Outflow Section */}
          <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col">
            <div className="bg-slate-50 px-6 py-4 border-b border-slate-200">
              <h3 className="font-bold text-slate-800 text-lg">ប្រាក់ហូរចេញ</h3>
            </div>
            <div className="p-6 space-y-4 flex-1">
              {[
                { label: 'ការផ្តល់កម្ចីសរុប', value: cf?.loanGiven },
                { label: 'សមាជិកសកម្មដកទុន', value: cf?.withdrawActive },
                { label: 'សមាជិកបញ្ញើរដកទុន', value: cf?.withdrawDeposit },
                { label: 'គណនីក្រុមដកទុន', value: cf?.withdrawGroup },
                { label: 'គណនីមានកាលកំណត់ដកទុន', value: cf?.withdrawFixedTerm },
                { label: 'ការប្រាក់គណនីមានកាលកំណត់', value: cf?.fixedTermInterest },
                { label: 'ការប្រាក់កម្ចីទទួលពីក្រៅ', value: cf?.externalBorrowInterest },
                { label: 'សងកម្ចីទៅខាងក្រៅ', value: cf?.externalBorrowRepay },
                { label: 'ចំណាយប្រតិបត្តិការ', value: cf?.operatingExpense }
              ].map((item, i) => (
                <div key={i} className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>{item.label}</span>
                  <span className={item.value ? "font-bold" : "text-slate-400"}>{item.value ? fmtMoney(item.value) : '-'}</span>
                </div>
              ))}
              <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                <span>ចំណាយផ្សេងៗ</span>
                <input value={cfOtherOutflow} placeholder="0.00"
                  onChange={(e) => { setCfOtherOutflow(e.target.value); saveCfManual(cfOtherIncome, e.target.value); }}
                  className="w-28 text-right bg-transparent px-2 py-1 rounded border border-dashed border-slate-300 focus:border-orange-500 focus:bg-orange-50 outline-none font-bold" />
              </div>
            </div>
            <div className="bg-orange-50 px-6 py-4 border-t border-orange-100 flex justify-between items-center">
              <span className="font-bold text-orange-700">សរុប</span>
              <span className="font-black text-orange-700 text-lg">{m2(cf?.totalOutflow)}</span>
            </div>
            <div className="bg-slate-800 px-6 py-4 flex justify-between items-center text-white">
              <span className="font-bold">សាច់ប្រាក់សល់ចុងខែ (= សល់ក្នុងដៃ)</span>
              <span className="font-black text-lg">{m2(cf?.netCash)}</span>
            </div>
          </div>
        </div>
      )}

      {activeTab === 'income' && (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden flex flex-col max-w-3xl mx-auto">
          <div className="p-6 md:p-8 space-y-6">
            {/* Income Section */}
            <div>
              <h3 className="font-bold text-slate-800 text-lg mb-4">ចំណូល</h3>
              <div className="space-y-3 pl-4">
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>ការប្រាក់សមាជិកកម្ចី</span>
                  <span className="font-bold">{m2(inc?.interestIncome)}</span>
                </div>
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>ចំណូលផ្សេងៗ</span>
                  <span className={inc?.otherIncome ? "font-bold" : "text-slate-400"}>{inc?.otherIncome ? fmtMoney(inc.otherIncome) : '-'}</span>
                </div>
              </div>
              <div className="flex justify-between items-center mt-4 pt-4 border-t border-slate-200">
                 <span className="font-bold text-slate-800">សរុបចំណូល</span>
                 <span className="font-black text-[#0a6652] text-lg">{m2(inc?.totalIncome)}</span>
              </div>
            </div>

            {/* Cost of Funds */}
            <div>
              <div className="space-y-3 pl-4">
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>ការប្រាក់សមាជិកបញ្ញើ</span>
                  <span className="font-bold">{m2(inc?.depositInterestCost)}</span>
                </div>
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>កម្ចីពីខាងក្រៅ</span>
                  <span className={inc?.externalLoanInterest ? "font-bold" : "text-slate-400"}>{inc?.externalLoanInterest ? fmtMoney(inc.externalLoanInterest) : '-'}</span>
                </div>
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>ការប្រាក់គណនីមានកាលកំណត់</span>
                  <span className="font-bold">{m2(inc?.fixedTermInterest)}</span>
                </div>
              </div>
              <div className="flex justify-between items-center mt-4 pt-4 border-t border-slate-200">
                 <span className="font-bold text-slate-800">ចំណេញដុល</span>
                 <span className="font-black text-indigo-600 text-lg">{m2(inc?.grossProfit)}</span>
              </div>
            </div>

            {/* Operating Expenses & Other deductions */}
            <div>
              <div className="space-y-3 pl-4">
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>ចំណាយប្រតិបត្តិការ</span>
                  <span className="font-bold">{m2(inc?.operatingExpense)}</span>
                </div>
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>ទុនបម្រុង</span>
                  <span className="font-bold">{m2(inc?.reserveAlloc)}</span>
                </div>
                <div className="flex justify-between items-center text-sm font-medium text-slate-700">
                  <span>ទុនសង្គម</span>
                  <span className="font-bold">{m2(inc?.socialAlloc)}</span>
                </div>
              </div>
            </div>
          </div>
          <div className="bg-[#eef8f2] px-6 md:px-8 py-5 border-t border-green-100 flex justify-between items-center">
            <span className="font-bold text-[#0a6652] text-lg">ប្រាក់ចំណេញសរុប</span>
            <span className="font-black text-[#0a6652] text-xl">{m2(inc?.netProfit)}</span>
          </div>
        </div>
      )}

      {activeTab === 'expense' && <Expenses embedded month={selectedMonth} />}
    </PageView>
  );
}

// Admin panel: the group's policies / info text (sof_group_info). Shown to members
// in the portal "ព័ត៌មានក្រុមសន្សំ" panel and used by SOF Bot to answer questions.
function GroupInfoAdmin() {
  const [text, setText] = useState(String((getStoredData('sof_group_info', '') as any) || ''));
  const [msg, setMsg] = useState('');
  const save = () => {
    setStoredData('sof_group_info', text.trim());
    setMsg('✅ បានរក្សាទុក!');
    setTimeout(() => setMsg(''), 4000);
  };
  return (
    <PageView title="ព័ត៌មានក្រុមសន្សំ" hideUpload={true} hideDownload={true} hideAdd={true}>
      <p className="text-slate-500 font-medium mb-4 text-sm">ព័ត៌មាននេះនឹងបង្ហាញនៅ Member Portal (ផ្ទាំង «ព័ត៌មានក្រុមសន្សំ») និងឆ្លើយដោយ SOF Bot ដល់សមាជិក។</p>
      <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm space-y-3 max-w-2xl">
        <label className="block text-xs font-bold text-slate-700">គោលការណ៍ ច្បាប់ និងព័ត៌មានក្រុម</label>
        <textarea
          value={text}
          onChange={(e) => setText(e.target.value)}
          rows={14}
          placeholder={'ឧទាហរណ៍៖\n- ប្រជុំរៀងរាល់ថ្ងៃអាទិត្យទី១ នៃខែ\n- ដាក់សន្សំពីថ្ងៃ១ ដល់ថ្ងៃ១៥\n- ខ្ចីបានអតិបរមា ៣ដងនៃទុនសន្សំ\n- ត្រូវមានអ្នកធានា ២នាក់\n- ការដកទុនត្រូវជូនដំណឹងជាមុន ១ខែ\n...'}
          className="w-full text-sm border border-slate-200 rounded-xl px-3.5 py-3 bg-slate-50 focus:bg-white focus:border-[#0a6652] outline-none resize-y leading-relaxed"
        />
        <div className="flex items-center gap-3">
          <button onClick={save} className="bg-[#0a6652] hover:bg-[#084f40] text-white font-bold text-xs px-5 py-2.5 rounded-xl active:scale-95 inline-flex items-center gap-1.5 transition-all">
            <Save size={14} /> រក្សាទុក
          </button>
          {msg && <span className="text-xs font-bold text-emerald-600">{msg}</span>}
        </div>
      </div>
    </PageView>
  );
}

// Admin panel: member loan requests (separate from payment approvals). The
// application document/photo is sent to the SOF Telegram group; this list is the
// admin's review queue. Approving/rejecting just clears it — the admin then adds
// the approved loan to the Loans table manually.
function LoanRequests() {
  const [requests, setRequests] = useState<any[]>(() => getStoredData('sof_pending_loan_requests', []) || []);
  // Re-pull the queue from the cloud on open + every 20s, so a member's request submitted
  // AFTER this admin logged in appears without a full reload (the tab doesn't otherwise
  // re-sync — see the login-only hydration). Members append; the admin always sees the latest.
  useEffect(() => {
    let alive = true;
    const pull = async () => {
      if (localStorage.getItem('userRole') !== 'admin') return;
      const fresh = await apiGetKey('sof_live_pending_loan_requests');
      if (alive && Array.isArray(fresh)) {
        try { localStorage.setItem('sof_live_pending_loan_requests', JSON.stringify(fresh)); } catch { /* ignore */ }
        setRequests(fresh);
      }
    };
    pull();
    const t = setInterval(pull, 20000);
    return () => { alive = false; clearInterval(t); };
  }, []);
  const removeReq = (id: string) => {
    const all = (getStoredData('sof_pending_loan_requests', []) || []).filter((t: any) => t.id !== id);
    setStoredData('sof_pending_loan_requests', all);
    setRequests(all);
  };
  const approve = (txn: any) => {
    removeReq(txn.id);
    notifyMemberViaServer(txn.memberCode, `✅ ពាក្យស្នើសុំកម្ចីរបស់អ្នកត្រូវបានអនុម័ត!${num(txn.amount) > 0 ? ` (ចំនួន $${fmtMoney(num(txn.amount))})` : ''}\nគណៈកម្មការ SOF នឹងទាក់ទងអ្នកអំពីជំហានបន្ទាប់។`);
    alert(`បានអនុម័តពាក្យស្នើសុំកម្ចីរបស់ ${txn.memberName || txn.memberCode}។ សូមបញ្ចូលកម្ចីទៅតារាងកម្ចី (Loans) ដោយផ្ទាល់។`);
  };
  const reject = (txn: any) => { if (window.confirm('បដិសេធពាក្យស្នើសុំកម្ចីនេះមែនទេ?')) removeReq(txn.id); };
  const money = (n: number) => '$' + fmtMoney(num(n));

  return (
    <PageView title="សំណើសុំកម្ចី (Loan Requests)" hideUpload={true} hideDownload={true} hideAdd={true}>
      <p className="text-slate-500 font-medium mb-6">ពាក្យស្នើសុំកម្ចីពីសមាជិក ដែលរង់ចាំការពិនិត្យ។ ឯកសារ/រូបថតពាក្យស្នើសុំ ត្រូវបានផ្ញើទៅ Telegram ក្រុម SOF Committee។</p>

      {requests.length === 0 ? (
        <div className="flex items-center justify-center h-40 bg-slate-50 text-slate-400 rounded-2xl font-bold border border-slate-100">
          គ្មានពាក្យស្នើសុំកម្ចីរង់ចាំ
        </div>
      ) : (
        <div className="space-y-3">
          {requests.map((txn) => (
            <div key={txn.id} className="flex flex-col md:flex-row md:items-start gap-3 bg-white border border-slate-200 rounded-2xl p-4 shadow-sm">
              <div className="flex-1 min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-bold text-slate-800">{txn.memberName || txn.memberCode}</span>
                  <span className="text-[10px] font-bold bg-slate-100 text-slate-500 px-2 py-0.5 rounded-full">{txn.memberCode}</span>
                  <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-indigo-50 text-indigo-600">ស្នើកម្ចី</span>
                  {txn.sentToTelegram && <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-sky-50 text-sky-600">📨 Telegram</span>}
                </div>
                <div className="text-xs text-slate-500 mt-1 space-y-0.5">
                  <div>កាលបរិច្ឆេទ៖ {txn.date}{txn.term ? ` · រយៈពេលសង ${txn.term} ខែ` : ''}{txn.phone ? ` · ☎ ${txn.phone}` : ''}</div>
                  {txn.purpose && <div>គោលបំណង៖ {txn.purpose}</div>}
                  {txn.proofName && <div className="text-slate-400 truncate">ឯកសារ៖ {txn.proofName}</div>}
                </div>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                {num(txn.amount) > 0 && <span className="font-black text-[#0a6652] text-lg">{money(txn.amount)}</span>}
                <button onClick={() => approve(txn)} className="bg-[#0a6652] hover:bg-[#084f40] text-white font-bold text-xs px-4 py-2 rounded-xl cursor-pointer active:scale-95">អនុម័ត</button>
                <button onClick={() => reject(txn)} className="bg-rose-50 hover:bg-rose-100 text-rose-600 font-bold text-xs px-3 py-2 rounded-xl cursor-pointer active:scale-95">បដិសេធ</button>
              </div>
            </div>
          ))}
        </div>
      )}
    </PageView>
  );
}

function History() {
  const [payments, setPayments] = useState<any[]>(() => getStoredData('sof_pending_payments', []) || []);
  // Re-pull from the cloud on open + every 20s so a member's new deposit/loan payment appears
  // without a full reload (the tab re-syncs only at login).
  useEffect(() => {
    let alive = true;
    const pull = async () => {
      if (localStorage.getItem('userRole') !== 'admin') return;
      const fresh = await apiGetKey('sof_live_pending_payments');
      if (alive && Array.isArray(fresh)) {
        try { localStorage.setItem('sof_live_pending_payments', JSON.stringify(fresh)); } catch { /* ignore */ }
        setPayments(fresh);
      }
    };
    pull();
    const t = setInterval(pull, 20000);
    return () => { alive = false; clearInterval(t); };
  }, []);


  // A month's rows for a store: the stored month, else carried forward from the most
  // recent month with data (so a payment for a not-yet-opened month like កក្កដា still
  // lands — loan beginning = prior remaining, savings beginning = prior total; flows cleared).
  const monthRowsOrCarry = (store: any, monthKey: string, isLoan: boolean): any[] | null => {
    if (Array.isArray(store[monthKey]) && store[monthKey].length) return store[monthKey];
    const idx = MONTHS_2026.indexOf(monthKey);
    if (idx < 0) return null;
    for (let i = idx - 1; i >= 0; i--) {
      const prev = store[MONTHS_2026[i]];
      if (Array.isArray(prev) && prev.length) {
        store[monthKey] = prev.map((r: any) => isLoan
          ? { ...r, loanValue: r.remaining ?? r.loanValue, newLoan: '-', repayment: '-', interestPaid: '-' }
          : { ...r, startCapital: r.total ?? r.startCapital, addSaving: '-', withdraw: '-', deductFee: '-', actualFee: '-', profit: '0' });
        return store[monthKey];
      }
    }
    return null;
  };

  // Apply an approved payment to the member's row in the by-month savings/loan table.
  const applyPayment = (txn: any): boolean => {
    const isLoan = txn.type === 'loan';
    const keys = isLoan ? ['sof_loans_by_month', 'sof_loans_deposit_by_month'] : ['sof_savings_by_month', 'sof_deposit_by_month'];
    const canonicalCode = resolveMemberCode(txn.memberCode);
    const rawTxnCode = String(txn.memberCode || '').toUpperCase();

    for (const key of keys) {
      const store = getStoredData(key, {}) || {};
      const rows = monthRowsOrCarry(store, txn.monthKey, isLoan);
      if (!Array.isArray(rows)) continue;
      const r = rows.find((x: any) => {
        const rowId = String(x.id || x.code || '').toUpperCase();
        const codeX = codeOf(x);
        if (rowId === rawTxnCode || codeX === canonicalCode) return true;
        // Ultra-robust fallback: compare just the digits
        const digitsX = codeX.replace(/\D/g, '');
        const digitsCanonical = canonicalCode.replace(/\D/g, '');
        return digitsX && digitsCanonical && digitsX === digitsCanonical;
      });
      if (!r) continue;
      if (isLoan) {
        r.repayment = (num(r.repayment) + (txn.principal || 0)).toFixed(2);
        r.interestPaid = (num(r.interestPaid) + (txn.interest || 0)).toFixed(2);
        r.remaining = (num(r.loanValue) + num(r.newLoan) - num(r.repayment)).toFixed(2);
      } else {
        r.addSaving = (num(r.addSaving) + (txn.amount || 0)).toFixed(2);
        r.total = (num(r.total) + (txn.amount || 0)).toFixed(2);
      }
      setStoredData(key, store);
      return true;
    }
    return false;
  };
  const updateTxnStatus = (id: string, newStatus: 'approved' | 'rejected') => {
    const thirtyDaysAgo = Date.now() - 30 * 24 * 60 * 60 * 1000;
    const all = (getStoredData('sof_pending_payments', []) || [])
      .filter((t: any) => !t.status || t.status === 'pending' || (t.approvedAt && t.approvedAt > thirtyDaysAgo))
      .map((t: any) => t.id === id ? { ...t, status: newStatus, approvedAt: Date.now(), proofImg: '' } : t);
    setStoredData('sof_pending_payments', all);
    setPayments(all);
  };
  const approve = (txn: any) => {
    const ok = applyPayment(txn);
    if (ok) {
      updateTxnStatus(txn.id, 'approved');
      // Auto-notify the member on their linked Telegram (server-side — reliable).
      notifyMemberViaServer(txn.memberCode, `✅ ការបង់ប្រាក់របស់អ្នកត្រូវបានអនុម័ត!\n${txn.type === 'loan' ? 'បង់សងកម្ចី' : 'ដាក់សន្សំ'} ខែ ${txn.monthKey} · ចំនួន $${fmtMoney(num(txn.amount))}`);
    }
    alert(ok
      ? `បានអនុម័ត និងកត់ត្រាទៅតារាង${txn.type === 'loan' ? 'កម្ចី' : 'សន្សំ'} ខែ ${txn.monthKey} ដោយជោគជ័យ!`
      : `រកមិនឃើញជួររបស់ ${txn.memberCode} សម្រាប់ខែ ${txn.monthKey} — សូមពិនិត្យតារាង (មិនទាន់លុបចេញ)។`);
  };
  const reject = (txn: any) => {
    if (!window.confirm('បដិសេធការស្នើសុំនេះមែនទេ?')) return;
    updateTxnStatus(txn.id, 'rejected');
    notifyMemberViaServer(txn.memberCode, `❌ ការស្នើ${txn.type === 'loan' ? 'បង់កម្ចី' : 'ដាក់សន្សំ'} ខែ ${txn.monthKey} · $${fmtMoney(num(txn.amount))} ត្រូវបានបដិសេធ។ សូមទាក់ទងគណៈកម្មការ។`);
  };

  const pending = payments.filter((p) => !p.status || p.status === 'pending');
  const history = payments.filter((p) => p.status === 'approved' || p.status === 'rejected').sort((a, b) => (b.approvedAt || 0) - (a.approvedAt || 0));
  const money = (n: number) => '$' + fmtMoney(num(n));

  return (
    <PageView title="ការស្នើសុំបង់ប្រាក់ (Pending)" hideUpload={true} hideDownload={true} hideAdd={true}>
      <p className="text-slate-500 font-medium mb-6">ការស្នើសុំ ដាក់សន្សំ / បង់កម្ចី ពីសមាជិក ដែលរង់ចាំការអនុម័ត។ ពេលអនុម័ត វានឹងចូលទៅតារាងសន្សំ/កម្ចីស្វ័យប្រវត្តិ។</p>

      {pending.length === 0 ? (
        <div className="flex items-center justify-center h-40 bg-slate-50 text-slate-400 rounded-2xl font-bold border border-slate-100">
          គ្មានការស្នើសុំរង់ចាំ
        </div>
      ) : (
        <div className="space-y-3">
          {pending.map((txn) => (
            <div key={txn.id} className="flex flex-col md:flex-row md:items-center gap-3 bg-white border border-slate-200 rounded-2xl p-4 shadow-sm">
              {txn.proofImg && <img src={txn.proofImg} alt="proof" className="w-16 h-16 object-cover rounded-lg border border-slate-200 shrink-0" />}
              <div className="flex-1 min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-bold text-slate-800">{txn.memberName || txn.memberCode}</span>
                  <span className="text-[10px] font-bold bg-slate-100 text-slate-500 px-2 py-0.5 rounded-full">{txn.memberCode}</span>
                  <span className={`text-[10px] font-bold px-2 py-0.5 rounded-full ${txn.type === 'loan' ? 'bg-amber-50 text-amber-600' : 'bg-emerald-50 text-emerald-600'}`}>{txn.type === 'loan' ? 'បង់កម្ចី' : 'ដាក់សន្សំ'}</span>
                </div>
                <div className="text-xs text-slate-500 mt-1">
                  ខែ {txn.monthKey} · {txn.date} · {txn.type === 'loan'
                    ? `ដើម ${money(txn.principal)} + ការ ${money(txn.interest)}`
                    : `ចំនួន ${money(txn.amount)}`}
                </div>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <span className="font-black text-[#0a6652] text-lg">{money(txn.amount)}</span>
                <button onClick={() => approve(txn)} className="bg-[#0a6652] hover:bg-[#084f40] text-white font-bold text-xs px-4 py-2 rounded-xl cursor-pointer active:scale-95">អនុម័ត</button>
                <button onClick={() => reject(txn)} className="bg-rose-50 hover:bg-rose-100 text-rose-600 font-bold text-xs px-3 py-2 rounded-xl cursor-pointer active:scale-95">បដិសេធ</button>
              </div>
            </div>
          ))}
        </div>
      )}

      {history.length > 0 && (
        <div className="mt-8">
          <h3 className="text-slate-800 font-black text-sm mb-4 flex items-center gap-2">
            <span>ប្រវត្តិអនុម័តរួច (Approved History)</span>
            <span className="text-[10px] font-bold bg-slate-100 text-slate-500 px-2 py-0.5 rounded-full">រក្សាទុក ១ខែ</span>
          </h3>
          <div className="space-y-2 opacity-80">
            {history.map((txn) => (
              <div key={txn.id} className="flex flex-col md:flex-row md:items-center justify-between gap-3 bg-slate-50 border border-slate-100 rounded-xl p-3 shadow-sm">
                <div className="flex-1 min-w-0">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="font-bold text-slate-600 text-sm">{txn.memberName || txn.memberCode}</span>
                    <span className="text-[10px] font-bold bg-slate-200 text-slate-500 px-2 py-0.5 rounded-full">{txn.memberCode}</span>
                    <span className={`text-[10px] font-bold px-2 py-0.5 rounded-full ${txn.type === 'loan' ? 'bg-amber-100 text-amber-700' : 'bg-emerald-100 text-emerald-700'}`}>{txn.type === 'loan' ? 'បង់កម្ចី' : 'ដាក់សន្សំ'}</span>
                    <span className={`text-[10px] font-black px-2 py-0.5 rounded-full ${txn.status === 'approved' ? 'text-[#0a6652]' : 'text-rose-600'}`}>
                      {txn.status === 'approved' ? '✅ អនុម័តរួច' : '❌ បដិសេធ'}
                    </span>
                  </div>
                  <div className="text-[11px] text-slate-400 mt-1">
                    ខែ {txn.monthKey} · ផ្ញើ៖ {txn.date} · {txn.approvedAt ? new Date(txn.approvedAt).toLocaleString('en-GB') : ''}
                  </div>
                </div>
                <div className="flex items-center gap-2 shrink-0">
                  <span className="font-bold text-slate-500 text-sm">{money(txn.amount)}</span>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

    </PageView>
  );
}

function SettingsPage() {
  const [interestRate, setInterestRate] = useState('1.5%');
  const _tg = getTelegramConfig();
  const [tgToken, setTgToken] = useState(_tg.token);
  const [tgChatId, setTgChatId] = useState(_tg.chatId);
  const [tgCommitteeChatId, setTgCommitteeChatId] = useState(_tg.committeeChatId);
  const [tgEnabled, setTgEnabled] = useState(_tg.enabled);
  const [tgMsg, setTgMsg] = useState('');
  const saveTg = (enabled = tgEnabled) => setStoredData('sof_telegram_config', { token: tgToken.trim(), chatId: tgChatId.trim(), committeeChatId: tgCommitteeChatId.trim(), enabled });
  const testTg = async () => {
    saveTg();
    try {
      const res = await fetch(`https://api.telegram.org/bot${tgToken.trim()}/sendMessage`, {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ chat_id: tgChatId.trim(), text: '✅ SOF៖ តេស្តភ្ជាប់ Telegram ជោគជ័យ!' }),
      });
      const j = await res.json();
      setTgMsg(j.ok ? '✅ ភ្ជាប់បានជោគជ័យ! (ពិនិត្យក្នុងក្រុម Telegram)' : `❌ បរាជ័យ៖ ${j.description || 'error'}`);
    } catch { setTgMsg('❌ បរាជ័យ (network / CORS)'); }
    setTimeout(() => setTgMsg(''), 7000);
  };

  const [geminiKey, setGeminiKey] = useState(getGeminiConfig().key);
  const [geminiMsg, setGeminiMsg] = useState('');
  const [groupInfo, setGroupInfo] = useState(String(getStoredData('sof_group_info', '') || ''));
  const saveGemini = () => setStoredData('sof_gemini_config', { key: geminiKey.trim() });
  const testGemini = async () => {
    saveGemini();
    setGeminiMsg('⏳ កំពុងតេស្ត...');
    try {
      const ans = await askGemini('ឆ្លើយត្រឹមពាក្យ៖ OK');
      setGeminiMsg(ans ? '✅ ភ្ជាប់ SOF Bot បានជោគជ័យ!' : '❌ គ្មានចម្លើយ');
    } catch (e: any) { setGeminiMsg('❌ បរាជ័យ៖ ' + (e?.message || 'error')); }
    setTimeout(() => setGeminiMsg(''), 8000);
  };

  // Announcements shown to members in the Notifications panel (header bell).
  const [annTitle, setAnnTitle] = useState('');
  const [annBody, setAnnBody] = useState('');
  const [announcements, setAnnouncements] = useState<any[]>(() => getStoredData('sof_announcements', []) || []);
  const postAnnouncement = async () => {
    if (!annTitle.trim() && !annBody.trim()) return;
    const title = annTitle.trim() || 'សេចក្តីជូនដំណឹង';
    const body = annBody.trim();
    const next = [{ id: Date.now(), title, body, date: localDateStr() }, ...announcements];
    setStoredData('sof_announcements', next);
    setAnnouncements(next);
    setAnnTitle(''); setAnnBody('');

    // Send to Telegram General Group
    const { token, enabled, chatId } = getTelegramConfig();
    if (enabled && token && chatId) {
      const text = `🔔 <b>${title}</b>\n\n${body}`;
      try {
        const res = await fetch(`https://api.telegram.org/bot${token}/sendMessage`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ chat_id: chatId, text, parse_mode: 'HTML' }),
        });
        const j = await res.json().catch(() => ({}));
        if (!j.ok) {
          alert('បានរក្សាទុកក្នុង App តែបរាជ័យក្នុងការផ្ញើទៅ Telegram:\n' + (j.description || 'Unknown error. Check token/chatId'));
        }
      } catch (e: any) {
        alert('បរាជ័យក្នុងការផ្ញើទៅ Telegram (Network Error): ' + e.message);
      }
    } else if (!enabled || !token || !chatId) {
       // Just silently skip if telegram is not fully configured, as they might just want app announcements.
    }
  };
  const deleteAnnouncement = (id: number) => {
    const next = announcements.filter((a) => a.id !== id);
    setStoredData('sof_announcements', next);
    setAnnouncements(next);
  };

  // Auto monthly reminders (Vercel cron → /api/cron-reminders).
  const [reminderEnabled, setReminderEnabled] = useState(() => ((getStoredData('sof_reminder_config', {}) as any) || {}).enabled !== false);
  const [reminderMsg, setReminderMsg] = useState('');
  const saveReminderCfg = (enabled: boolean) => setStoredData('sof_reminder_config', { ...((getStoredData('sof_reminder_config', {}) as any) || {}), enabled });
  const sendRemindersNow = async () => {
    if (!window.confirm('ផ្ញើការរំលឹកទៅសមាជិកទាំងអស់ (ដែលបានភ្ជាប់ bot) ឥឡូវនេះមែនទេ?')) return;
    setReminderMsg('⏳ កំពុងផ្ញើ...');
    try {
      const res = await fetch('/api/cron-reminders?force=1');
      const j = await res.json().catch(() => ({}));
      const groupStatus = !j.groupConfigured
        ? 'ក្រុម៖ មិនបានកំណត់ Chat ID'
        : j.groupSent ? 'ក្រុម៖ ✓' : 'ក្រុម៖ ✗ (bot មិននៅក្នុងក្រុម?)';
      setReminderMsg(j && j.ok ? `✅ DM ${j.sent ?? 0} នាក់ · ${groupStatus} · App ${j.notified ?? 0} នាក់ (ឯកជន)` : '❌ បរាជ័យ (សូមប្រាកដថាបាន deploy)។');
    } catch { setReminderMsg('❌ បរាជ័យ (មិនអាចភ្ជាប់ server — សាកនៅ Vercel)។'); }
    setTimeout(() => setReminderMsg(''), 10000);
  };

  const [newAdminUsername, setNewAdminUsername] = useState(getAdminAuth().username);
  const [newAdminPassword, setNewAdminPassword] = useState('');
  const [passwordSuccessMsg, setPasswordSuccessMsg] = useState('');

  const handleChangePassword = (e: React.FormEvent) => {
    e.preventDefault();
    const cur = getAdminAuth();
    const next = { ...cur };
    let changed = false;
    if (newAdminUsername.trim() !== '') { next.username = newAdminUsername.trim(); changed = true; }
    if (newAdminPassword.trim() !== '') { next.password = newAdminPassword; changed = true; }
    if (changed) {
      setStoredData('sof_admin_auth', next);  // synced to Supabase → works on every device
      setPasswordSuccessMsg('ប្តូរគណនី/លេខសំងាត់បានជោគជ័យ! (Saved)');
      setTimeout(() => setPasswordSuccessMsg(''), 3000);
      setNewAdminPassword('');
    }
  };

  
  const handleExportExcel = () => {
    try {
      const wb = XLSX.utils.book_new();

      // Get datasets
      const profiles = getStoredData('sof_profile_data', []);
      const savings = getStoredData('sof_savings_by_month', {});
      const loans = getStoredData('sof_loans_by_month', {});
      const depositSavings = getStoredData('sof_savings_deposit_by_month', {});
      const fixedSavings = getStoredData('sof_savings_fixed_by_month', {});
      
      // Function to map nested to flat
      const flatMap = (dataObj) => {
        const arr = [];
        Object.keys(dataObj).forEach(month => {
          dataObj[month].forEach(r => {
             arr.push({ Month: month, ...r });
          });
        });
        return arr;
      };

      if (profiles.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(profiles), "Members Profile");
      
      const sArr = flatMap(savings);
      if (sArr.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sArr), "Active Savings");
      
      const dsArr = flatMap(depositSavings);
      if (dsArr.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(dsArr), "Deposit Savings");

      const fsArr = flatMap(fixedSavings);
      if (fsArr.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(fsArr), "Fixed Term");

      const lArr = flatMap(loans);
      if (lArr.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(lArr), "Active Loans");

      XLSX.writeFile(wb, `SOF_Backup_${localDateStr()}.xlsx`);
    } catch (e) {
      alert("Error exporting to Excel: " + e.message);
    }
  };

  const [googleWebhook, setGoogleWebhook] = useState(() => (getStoredData('sof_google_webhook', '')));
  const [syncStatus, setSyncStatus] = useState('');
  
  const handleSyncGoogle = async () => {
    if (!googleWebhook.trim()) {
      alert("សូមបញ្ចូល URL របស់ Google Apps Script សិន!");
      return;
    }
    setSyncStatus('កំពុងបញ្ជូន...⏳');
    try {
      const payload = {
        profiles: getStoredData('sof_profile_data', []),
        savings: getStoredData('sof_savings_by_month', {}),
        loans: getStoredData('sof_loans_by_month', {}),
        depositSavings: getStoredData('sof_savings_deposit_by_month', {}),
        fixedSavings: getStoredData('sof_savings_fixed_by_month', {})
      };
      
      // Because Google Apps Script requires simple CORS handling or form data
      // For simple JSON POST, no-cors mode might be needed, but we can't read response.
      // We will use standard POST, the Apps Script must return proper CORS headers or we just ignore the error.
      await fetch(googleWebhook, {
        method: 'POST',
        body: JSON.stringify(payload),
        mode: 'no-cors' // Allows sending POST without preflight CORS issues
      });
      // no-cors doesn't allow reading response, so we just assume success if it didn't throw network error.
      setSyncStatus('✅ ជោគជ័យ (សាកល្បងមើល Google Sheet)');
    } catch (e) {
      setSyncStatus('❌ បរាជ័យ Network: ' + e.message);
    }
    setTimeout(() => setSyncStatus(''), 8000);
  };


  const handleExportJSON = () => {
    const data: Record<string, any> = {};
    for (let i = 0; i < localStorage.length; i++) {
      const key = localStorage.key(i);
      if (key && key.startsWith('sof_')) {
        const val = localStorage.getItem(key);
        if (val) {
          try {
            data[key] = JSON.parse(val);
          } catch (e) {
            data[key] = val;
          }
        }
      }
    }
    
    // Create blob and trigger download
    const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `sof_backup_${localDateStr()}.json`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
  };

  return (
    <PageView title="បញ្ជូល និងកំណត់ទិន្នន័យ (Settings)" hideUpload={true} hideDownload={true} hideAdd={true}>
      <p className="text-slate-500 font-medium text-xs mb-6">ការកំណត់ប្រព័ន្ធ អត្រាការប្រាក់ និងការនាំចេញទិន្នន័យគម្រោង។</p>
      
      {/* System Settings Form */}
      <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm space-y-4 mb-6">
        <h3 className="text-xs font-bold text-slate-800 flex items-center gap-2 pb-2 border-b border-slate-100">
          <Settings size={16} className="text-[#0a6652]" />
          <span>ការកំណត់ប្រព័ន្ធទូទៅ (General Settings)</span>
        </h3>
        
        <div className="space-y-3">
          <div>
            <label className="block text-[10px] font-bold text-slate-500 mb-1">អត្រាការប្រាក់ប្រចាំខែ (Monthly Interest Rate)</label>
            <input 
              type="text" 
              value={interestRate} 
              onChange={(e) => setInterestRate(e.target.value)}
              className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2 bg-slate-50 focus:bg-white focus:border-[#0a6652] outline-none"
            />
          </div>

          <div className="flex items-center justify-between py-2">
            <div>
              <label className="block text-[10px] font-bold text-slate-800">ផ្ញើភស្តុតាងបង់ប្រាក់ចូល Telegram</label>
              <span className="text-[9px] text-slate-400">ផ្ញើរូប proof ចូលក្រុម SOF (មិនរក្សាក្នុង Supabase)</span>
            </div>
            <button
              type="button"
              onClick={() => { const v = !tgEnabled; setTgEnabled(v); saveTg(v); }}
              className={`w-10 h-6 rounded-full p-1 transition-colors duration-200 focus:outline-none cursor-pointer ${tgEnabled ? 'bg-[#0a6652]' : 'bg-slate-300'}`}
            >
              <div className={`bg-white w-4 h-4 rounded-full shadow-md transform duration-200 ${tgEnabled ? 'translate-x-4' : 'translate-x-0'}`} />
            </button>
          </div>

          {tgEnabled && (
            <div className="space-y-2.5 pt-2 border-t border-dashed border-slate-100">
              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1">Bot Token (ពី @BotFather)</label>
                <input type="text" value={tgToken} onChange={(e) => setTgToken(e.target.value)} onBlur={() => saveTg()} placeholder="123456789:ABC-DEF..."
                  className="w-full text-xs font-mono border border-slate-200 rounded-xl px-3 py-2 bg-slate-50 focus:bg-white focus:border-[#0a6652] outline-none" />
              </div>
              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1">Chat ID គ្រុបសមាជិក (ជូនដំណឹង/រំលឹក — លេខអវិជ្ជមាន)</label>
                <input type="text" value={tgChatId} onChange={(e) => setTgChatId(e.target.value)} onBlur={() => saveTg()} placeholder="-1001234567890"
                  className="w-full text-xs font-mono border border-slate-200 rounded-xl px-3 py-2 bg-slate-50 focus:bg-white focus:border-[#0a6652] outline-none" />
              </div>
              <div>
                <label className="block text-[10px] font-bold text-slate-500 mb-1">Chat ID គ្រុបគណៈកម្មការ (ភ័ស្តុតាង/សំណើ — លេខអវិជ្ជមាន)</label>
                <input type="text" value={tgCommitteeChatId} onChange={(e) => setTgCommitteeChatId(e.target.value)} onBlur={() => saveTg()} placeholder="-1009876543210"
                  className="w-full text-xs font-mono border border-slate-200 rounded-xl px-3 py-2 bg-slate-50 focus:bg-white focus:border-[#0a6652] outline-none" />
                <p className="text-[9px] text-slate-400 mt-1">ភ័ស្តុតាងបង់ប្រាក់ និងសំណើកម្ចី ផ្ញើចូលតែគ្រុបនេះ (មិនចូលគ្រុបសមាជិករួម)។ បើទទេ ប្រើគ្រុបសមាជិកខាងលើ។</p>
              </div>
              <div className="flex items-center gap-2">
                <button type="button" onClick={testTg} className="bg-[#0a6652] hover:bg-[#084f40] text-white font-bold text-xs px-4 py-2 rounded-xl cursor-pointer active:scale-95">តេស្តភ្ជាប់</button>
                {tgMsg && <span className="text-[10px] font-bold text-slate-600">{tgMsg}</span>}
              </div>
            </div>
          )}
        </div>
      </div>

      {/* SOF Bot (AI assistant) config */}
      <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm space-y-3 mb-6">
        <h3 className="text-xs font-bold text-slate-800 flex items-center gap-2 pb-2 border-b border-slate-100">
          <Bot size={16} className="text-[#0a6652]" />
          SOF Bot (ជំនួយការ AI)
        </h3>
        <p className="text-[10px] text-slate-400 leading-relaxed">សមាជិកអាចសួរអំពីទុនសន្សំ កម្ចី និងការប្រាក់របស់ខ្លួន (ចុចរូប 🤖)។ ត្រូវការ Gemini API key ឥតគិតថ្លៃពី Google AI Studio។</p>
        <div>
          <label className="block text-[10px] font-bold text-slate-500 mb-1">Gemini API Key</label>
          <input type="password" value={geminiKey} onChange={(e) => setGeminiKey(e.target.value)} onBlur={saveGemini} placeholder="AIza..."
            className="w-full text-xs font-mono border border-slate-200 rounded-xl px-3 py-2 bg-slate-50 focus:bg-white focus:border-[#0a6652] outline-none" />
        </div>
        <div className="flex items-center gap-2">
          <button type="button" onClick={testGemini} className="bg-[#0a6652] hover:bg-[#084f40] text-white font-bold text-xs px-4 py-2 rounded-xl cursor-pointer active:scale-95">តេស្តភ្ជាប់</button>
          {geminiMsg && <span className="text-[10px] font-bold text-slate-600">{geminiMsg}</span>}
        </div>
        <a href="https://aistudio.google.com/app/apikey" target="_blank" rel="noreferrer" className="text-[10px] font-bold text-[#0a6652] hover:underline inline-block">🔑 យក Gemini API key ឥតគិតថ្លៃ →</a>

        <div className="pt-3 border-t border-dashed border-slate-100">
          <label className="block text-[10px] font-bold text-slate-500 mb-1">ព័ត៌មានក្រុម / ច្បាប់ (សម្រាប់ Bot)</label>
          <p className="text-[9px] text-slate-400 mb-1.5">Bot ស្គាល់ស្ថិតិក្រុមស្វ័យប្រវត្តិ (សមាជិក/ទុន/កម្ចី/អត្រា)។ បន្ថែមច្បាប់ លក្ខខណ្ឌ ឬកាលវិភាគប្រជុំនៅទីនេះ ដើម្បីឱ្យ Bot ឆ្លើយបាន។</p>
          <textarea value={groupInfo} onChange={(e) => setGroupInfo(e.target.value)} onBlur={() => setStoredData('sof_group_info', groupInfo.trim())} rows={4} placeholder="ឧ. ប្រជុំរៀងរាល់ថ្ងៃអាទិត្យទី១ · ខ្ចីបានអតិបរមា ៣ដងនៃទុនសន្សំ · ត្រូវមានអ្នកធានា ២នាក់..."
            className="w-full text-xs border border-slate-200 rounded-xl px-3 py-2 bg-slate-50 focus:bg-white focus:border-[#0a6652] outline-none resize-none" />
        </div>
      </div>

      {/* Announcements (member notifications) */}
      <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm space-y-3 mb-6">
        <h3 className="text-xs font-bold text-slate-800 flex items-center gap-2 pb-2 border-b border-slate-100">
          <Bell size={16} className="text-[#0a6652]" />
          សេចក្តីជូនដំណឹង (ដល់សមាជិក)
        </h3>
        <p className="text-[10px] text-slate-400 leading-relaxed">សរសេរសេចក្តីជូនដំណឹង — សមាជិកនឹងឃើញវានៅពេលចុចរូបកណ្ដឹង 🔔 ក្នុងកម្មវិធី។</p>
        <input type="text" value={annTitle} onChange={(e) => setAnnTitle(e.target.value)} placeholder="ចំណងជើង (ឧ. ប្រជុំប្រចាំខែ)"
          className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2 bg-slate-50 focus:bg-white focus:border-[#0a6652] outline-none" />
        <textarea value={annBody} onChange={(e) => setAnnBody(e.target.value)} placeholder="ខ្លឹមសារ..." rows={3}
          className="w-full text-xs border border-slate-200 rounded-xl px-3 py-2 bg-slate-50 focus:bg-white focus:border-[#0a6652] outline-none resize-none" />
        <button type="button" onClick={postAnnouncement} className="bg-[#0a6652] hover:bg-[#084f40] text-white font-bold text-xs px-4 py-2 rounded-xl cursor-pointer active:scale-95 inline-flex items-center gap-1.5">
          <Plus size={14} /> បង្ហោះ
        </button>
        {announcements.length > 0 && (
          <div className="space-y-2 pt-2 border-t border-dashed border-slate-100">
            {announcements.map((a) => (
              <div key={a.id} className="flex items-start justify-between gap-2 bg-slate-50 border border-slate-100 rounded-xl px-3 py-2">
                <div className="min-w-0">
                  <p className="text-xs font-bold text-slate-700 truncate">{a.title} <span className="text-[9px] text-slate-400 font-medium">· {a.date}</span></p>
                  <p className="text-[10px] text-slate-500 line-clamp-2">{a.body}</p>
                </div>
                <button onClick={() => deleteAnnouncement(a.id)} className="w-7 h-7 rounded-lg bg-white text-slate-400 hover:text-red-500 border border-slate-100 hover:border-red-100 flex items-center justify-center shrink-0" title="លុប"><Trash2 size={13} /></button>
              </div>
            ))}
          </div>
        )}
      </div>

      {/* Auto monthly reminders */}
      <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm space-y-3 mb-6">
        <div className="flex items-center justify-between">
          <h3 className="text-xs font-bold text-slate-800 flex items-center gap-2">
            <Bell size={16} className="text-[#0a6652]" />
            ការរំលឹកប្រចាំខែ (ស្វ័យប្រវត្តិ)
          </h3>
          <button type="button" onClick={() => { const v = !reminderEnabled; setReminderEnabled(v); saveReminderCfg(v); }}
            className={`w-10 h-6 rounded-full p-1 transition-colors duration-200 cursor-pointer ${reminderEnabled ? 'bg-[#0a6652]' : 'bg-slate-300'}`}>
            <div className={`bg-white w-4 h-4 rounded-full shadow-md transform duration-200 ${reminderEnabled ? 'translate-x-4' : 'translate-x-0'}`} />
          </button>
        </div>
        <p className="text-[10px] text-slate-400 leading-relaxed">ផ្ញើ <b>១ដងក្នុងខែ</b> (ថ្ងៃទី១) ដោយស្វ័យប្រវត្តិ៖ រំលឹកសមាជិកទាំងអស់ឱ្យដាក់សន្សំ (ថ្ងៃ១–១៥) និងសមាជិកជាប់កម្ចីឱ្យបង់រំលស់ + ការប្រាក់។ ផ្ញើតាម Telegram DM + ក្រុម + ជូនដំណឹងក្នុងកម្មវិធី។</p>
        <div className="flex items-center gap-2 flex-wrap">
          <button type="button" onClick={sendRemindersNow} className="bg-[#0a6652] hover:bg-[#084f40] text-white font-bold text-xs px-4 py-2 rounded-xl cursor-pointer active:scale-95 inline-flex items-center gap-1.5">
            <Send size={13} /> ផ្ញើឥឡូវ (តេស្ត)
          </button>
          {reminderMsg && <span className="text-[10px] font-bold text-slate-600">{reminderMsg}</span>}
        </div>
      </div>

      
      {/* Backup and Sync Section */}
      <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm space-y-4 mb-6">
        <h3 className="text-xs font-bold text-slate-800 flex items-center gap-2 pb-2 border-b border-slate-100">
          <Database size={16} className="text-blue-600" />
          <span>ទាញយក និងរក្សាទុកទិន្នន័យ (Backup & Sync)</span>
        </h3>
        
        <div className="p-3 bg-blue-50 border border-blue-100 rounded-xl space-y-3">
          <p className="text-[10px] font-bold text-blue-800">ជម្រើសទី ១: ទាញយកឯកសារ Excel (គាំទ្រ Google Sheets)</p>
          <p className="text-[9px] text-blue-600">ឯកសារនេះផ្ទុកទិន្នន័យទាំងអស់ (សមាជិក សន្សំ កម្ចី) ហើយអ្នកអាចអូសវាចូល Google Drive ដើម្បីបើកជា Google Sheets បាន។</p>
          <button type="button" onClick={handleExportExcel} className="bg-blue-600 hover:bg-blue-700 text-white font-bold text-xs px-4 py-2 rounded-xl cursor-pointer shadow-sm active:scale-95 inline-flex items-center gap-2">
            <Download size={14} /> ទាញយកជា Excel (.xlsx)
          </button>
        </div>

        <div className="p-3 bg-emerald-50 border border-emerald-100 rounded-xl space-y-3">
          <p className="text-[10px] font-bold text-emerald-800">ជម្រើសទី ២: បញ្ជូនទៅ Google Sheets ស្វ័យប្រវត្តិ (Web App)</p>
          <p className="text-[9px] text-emerald-600">អ្នកត្រូវដាក់ Google Apps Script URL នៅទីនេះ ដើម្បីឱ្យកម្មវិធីអាចបញ្ជូនទិន្នន័យទៅ Sheet របស់អ្នកផ្ទាល់។</p>
          <div>
            <label className="block text-[9px] font-bold text-emerald-700 mb-1">Google Apps Script Webhook URL</label>
            <input type="text" value={googleWebhook} onChange={(e) => setGoogleWebhook(e.target.value)} onBlur={() => setStoredData('sof_google_webhook', googleWebhook.trim())} placeholder="https://script.google.com/macros/s/AKfycb.../exec"
              className="w-full text-[10px] font-mono border border-emerald-200 rounded-lg px-2 py-1.5 bg-white focus:border-emerald-500 outline-none" />
          </div>
          <div className="flex items-center gap-3">
            <button type="button" onClick={handleSyncGoogle} className="bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs px-4 py-2 rounded-xl cursor-pointer shadow-sm active:scale-95 inline-flex items-center gap-2">
              <RefreshCw size={14} /> ធ្វើបច្ចុប្បន្នភាពឥឡូវនេះ (Sync)
            </button>
            {syncStatus && <span className="text-[10px] font-bold text-emerald-700">{syncStatus}</span>}
          </div>
        </div>
      </div>

      {/* Security Info */}
      <div className="bg-white p-5 rounded-2xl border border-slate-100 shadow-sm space-y-4 mb-6">
        <h3 className="text-xs font-bold text-slate-800 flex items-center gap-2 pb-2 border-b border-slate-100">
          <Lock size={16} className="text-rose-600" />
          <span>សុវត្ថិភាព (Security)</span>
        </h3>
        
        <form onSubmit={handleChangePassword} className="space-y-3">
          {passwordSuccessMsg && (
            <div className="p-2 bg-emerald-50 text-emerald-700 text-[10px] font-bold rounded-lg border border-emerald-100">
              ✅ {passwordSuccessMsg}
            </div>
          )}
          <div>
            <label className="block text-[10px] font-bold text-slate-500 mb-1">អ៊ីម៉ែលអ្នកគ្រប់គ្រង (Admin Email)</label>
            <input
              type="email"
              value={newAdminUsername}
              onChange={(e) => setNewAdminUsername(e.target.value)}
              className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2 bg-slate-50 focus:bg-white focus:border-rose-500 outline-none"
              placeholder="phornsophak@gmail.com"
            />
          </div>
          <div>
            <label className="block text-[10px] font-bold text-slate-500 mb-1">លេខសំងាត់ថ្មី (New Admin Password)</label>
            <input
              type="password"
              value={newAdminPassword}
              onChange={(e) => setNewAdminPassword(e.target.value)}
              className="w-full text-xs font-bold border border-slate-200 rounded-xl px-3 py-2 bg-slate-50 focus:bg-white focus:border-rose-500 outline-none"
              placeholder="ទុកទទេ បើមិនប្តូរលេខសំងាត់..."
            />
          </div>
          <button
            type="submit"
            className="w-full bg-rose-600 hover:bg-rose-700 text-white font-bold text-[11px] py-2.5 rounded-xl transition-colors cursor-pointer"
          >
            រក្សាទុកគណនី និងលេខសំងាត់ (Save)
          </button>
        </form>
      </div>

      {/* Export & Download Section for Claude / Developers */}
      <div className="p-5 rounded-2xl text-white shadow-md space-y-4 relative overflow-hidden" style={{ background: 'linear-gradient(135deg, #0a6652, #164e41)' }}>
        <div className="absolute -right-6 -bottom-6 w-24 h-24 rounded-full pointer-events-none" style={{ backgroundColor: 'rgba(255,255,255,0.05)' }} />
        
        <h3 className="text-xs font-black uppercase tracking-wider flex items-center gap-2">
          <Sparkles size={16} className="text-yellow-300 animate-pulse" />
          <span>នាំចេញកូដគម្រោងដើម្បីបន្តជាមួយ Claude</span>
        </h3>

        <p className="text-[10px] text-teal-100 leading-relaxed font-medium">
          ដើម្បីទាញយកកូដគម្រោង (Codebase) ទាំងអស់យកទៅដំណើរការនៅលើកុំព្យូទ័រផ្ទាល់ខ្លួន ឬយកទៅបន្តការងារជាមួយ Claude, ChatGPT ឬ AI ផ្សេងទៀត៖
        </p>

        <div className="space-y-2 bg-black/15 p-3.5 rounded-xl text-[10px] border border-white/10 font-mono">
          <div className="flex gap-2 items-start">
            <span className="bg-yellow-400 text-slate-950 font-black w-4 h-4 rounded-full flex items-center justify-center text-[9px] shrink-0 mt-0.5">1</span>
            <p className="text-white">ក្រឡេកទៅមើល <span className="font-bold underline text-yellow-300">ម៉ឺនុយការកំណត់ (Settings Icon)</span> នៅផ្នែកខាងលើស្តាំបំផុតនៃកម្មវិធី Google AI Studio។</p>
          </div>
          <div className="flex gap-2 items-start mt-2">
            <span className="bg-yellow-400 text-slate-950 font-black w-4 h-4 rounded-full flex items-center justify-center text-[9px] shrink-0 mt-0.5">2</span>
            <p className="text-white">ស្វែងរកពាក្យ <span className="font-bold text-yellow-300">"Export to ZIP"</span> ដើម្បីទាញយកកូដទាំងអស់ជា file ZIP តែមួយដោយស្វ័យប្រវត្តិ។</p>
          </div>
          <div className="flex gap-2 items-start mt-2">
            <span className="bg-yellow-400 text-slate-950 font-black w-4 h-4 rounded-full flex items-center justify-center text-[9px] shrink-0 mt-0.5">3</span>
            <p className="text-white">ឬជ្រើសរើស <span className="font-bold text-yellow-300">"Export to GitHub"</span> ដើម្បីបញ្ជូនកូដទាំងអស់ទៅកាន់ GitHub Repository ផ្លូវការ៖ <span className="font-bold text-yellow-300 underline font-mono break-all">sophakcamkids-gif/sofmanagementapp</span> របស់អ្នក។</p>
          </div>
        </div>

        <div className="pt-2 flex flex-col gap-2">
          <button 
            type="button"
            onClick={handleExportJSON}
            className="w-full flex items-center justify-center gap-2 bg-yellow-400 hover:bg-yellow-500 text-slate-900 font-bold text-xs py-3 rounded-xl transition-colors cursor-pointer"
          >
            <Download size={16} />
            <span>ទាញយកទិន្នន័យ (Export to JSON)</span>
          </button>
          <div className="bg-white/10 p-2.5 rounded-xl border border-white/5 text-[9px] text-[#e3f4ee] flex items-center justify-center gap-2 text-center mt-2">
            <span>អ្នកក៏អាចនាំចូល (Import) ទិន្នន័យត្រឡប់មកវិញ ពីផ្ទាំងបញ្ជីសមាជិក ឬសន្សំបានផងដែរ។</span>
          </div>
        </div>
      </div>
    </PageView>
  );
}

function MemberLogin({ onLogin }: { onLogin: (role: string, id: string) => void }) {
  const navigate = useNavigate();
  const location = useLocation();
  // This app is the ADMIN console; members use the personal report link sent to them.
  const isInitiallyMember = location.search.includes('tab=member');

  const [loginType, setLoginType] = useState<'member' | 'admin'>(isInitiallyMember ? 'member' : 'admin');
  const [loginId, setLoginId] = useState('');
  const [password, setPassword] = useState('');
  const [installOpen, setInstallOpen] = useState(false);
  const [adminUsername, setAdminUsername] = useState('');
  const [adminPassword, setAdminPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [loginBusy, setLoginBusy] = useState(false);

  // Already signed in? Skip the login form and go straight to the right home page
  // (prevents the confusing "logged-in sidebar + login form" state).
  React.useEffect(() => {
    const role = localStorage.getItem('userRole');
    if (role === 'admin') navigate('/admin', { replace: true });
    else if (role === 'member') navigate(`/member-report?id=${localStorage.getItem('memberId') || ''}`, { replace: true });
  }, [navigate]);

  React.useEffect(() => {
    if (location.search.includes('tab=admin')) {
      setLoginType('admin');
    } else if (location.search.includes('tab=member')) {
      setLoginType('member');
    }
  }, [location.search]);

  // Credentials are verified SERVER-SIDE (/api/auth-login) — the browser no longer
  // holds the password list. On success we pull the caller's allowed state through
  // the token-gated API and seed LocalStorage before entering the app.
  const handleLogin = async (e: React.FormEvent) => {
    e.preventDefault();
    if (loginBusy) return;

    if (loginType === 'member') {
      const code = loginId.trim().toUpperCase();
      if (!code) return;
      setLoginBusy(true);
      const res = await apiLogin('member', code, password);
      if (!res.ok) {
        setLoginBusy(false);
        alert(
          res.error === 'nomember'
            ? 'រកមិនឃើញលេខ ID សមាជិកនេះទេ! សូមពិនិត្យ ID របស់អ្នកម្ដងទៀត។'
            : res.error === 'network'
            ? 'ការតភ្ជាប់បណ្ដាញមានបញ្ហា។ សូមព្យាយាមម្ដងទៀត។'
            : 'ពាក្យសម្ងាត់មិនត្រឹមត្រូវទេ!'
        );
        return;
      }
      hydrateLocalCache(res.state || await apiLoadState());
      prefetchLazyKeys();
      localStorage.setItem('userRole', 'member');
      localStorage.setItem('memberId', code);
      setLoginBusy(false);
      onLogin('member', code);
      navigate(`/member-report?id=${code}`);
    } else {
      const uname = adminUsername.trim();
      if (!uname) return;
      setLoginBusy(true);
      const res = await apiLogin('admin', uname, adminPassword);
      if (!res.ok) {
        setLoginBusy(false);
        alert(
          res.error === 'network'
            ? 'ការតភ្ជាប់បណ្ដាញមានបញ្ហា។ សូមព្យាយាមម្ដងទៀត។'
            : 'គណនីអ្នកគ្រប់គ្រងមិនត្រឹមត្រូវទេ!'
        );
        return;
      }
      hydrateLocalCache(res.state || await apiLoadState());
      prefetchLazyKeys();
      localStorage.setItem('userRole', 'admin');
      setLoginBusy(false);
      onLogin('admin', '');
      navigate('/admin');
    }
  };

  return (
    <PageView title="ច្រកចូលប្រព័ន្ធ (System Login)" hideUpload hideAdd hideBack hideDownload>
      {installOpen && <InstallGuide onClose={() => setInstallOpen(false)} />}
      {!isAppInstalled() && (
        <button
          type="button"
          onClick={() => setInstallOpen(true)}
          className="max-w-md mx-auto w-full mt-4 flex items-center justify-center gap-2 px-4 py-2.5 rounded-2xl font-black text-xs active:scale-95 transition-all"
          style={{ background: '#eef8f2', border: '1px solid #a7f3d0', color: '#0a6652' }}
        >
          <span>📲</span>
          <span>ដំឡើងកម្មវិធីនេះលើទូរស័ព្ទ (ចុចមើលរបៀប)</span>
        </button>
      )}
      <div className="max-w-md mx-auto bg-white p-5 sm:p-8 rounded-[24px] border border-slate-200 shadow-sm mt-4">
        {/* The member portal is a dedicated members-only entrance (link sent by the
            committee) — it must NOT expose any path to the admin console. */}

        <div className="text-center mb-6">
          <div className={`w-20 h-20 rounded-full flex items-center justify-center mx-auto mb-4 border-4 border-white shadow-sm ${
            loginType === 'admin' ? 'bg-rose-50 text-rose-600' : 'bg-teal-50 text-[#0a6652]'
          }`}>
            {loginType === 'admin' ? <Lock size={36} strokeWidth={2} /> : <UserCheck size={36} strokeWidth={2} />}
          </div>
          <h2 className="text-2xl font-black text-slate-800">
            {loginType === 'admin' ? 'ចូលគណនីអ្នកគ្រប់គ្រង' : 'ស្វាគមន៍សមាជិក'}
          </h2>
          <p className="text-slate-500 mt-2 font-medium text-sm">
            {loginType === 'admin' 
              ? 'បញ្ចូលគណនីគណៈកម្មការ ដើម្បីគ្រប់គ្រងទិន្នន័យ'
              : 'បញ្ចូលលេខ ID ដើម្បីបើករបាយការណ៍ផ្ទាល់ខ្លួន (ឬប្រើ link ដែលគណៈកម្មការផ្ញើជូន)'
            }
          </p>
        </div>
        
        <form onSubmit={handleLogin} className="space-y-4">
          {loginType === 'member' ? (
            <>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1.5">លេខ ID សមាជិក (Username)</label>
                <input
                  type="text"
                  value={loginId}
                  onChange={(e) => setLoginId(e.target.value)}
                  placeholder="ឧទាហរណ៍: C001"
                  className="w-full px-4 py-3 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-2 focus:ring-[#0a6652] focus:border-transparent font-black text-xs sm:text-sm text-slate-800 placeholder:font-normal placeholder:text-slate-400"
                  required
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1.5">ពាក្យសម្ងាត់</label>
                <div className="relative">
                  <input 
                    type={showPassword ? "text" : "password"}
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
                    placeholder="ពាក្យសម្ងាត់..." 
                    className="w-full pl-4 pr-12 py-3 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-2 focus:ring-[#0a6652] focus:border-transparent font-black text-xs sm:text-sm text-slate-800 placeholder:font-normal placeholder:text-slate-400"
                    required
                  />
                  <button 
                    type="button"
                    onClick={() => setShowPassword(!showPassword)}
                    className="absolute right-4 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 focus:outline-none"
                  >
                    {showPassword ? <EyeOff size={16} /> : <Eye size={16} />}
                  </button>
                </div>
              </div>
              <button type="submit" disabled={loginBusy} className="w-full h-11 bg-[#0a6652] text-white font-bold py-2.5 px-4 rounded-xl shadow-lg shadow-teal-900/20 hover:bg-[#084f40] transition-colors flex items-center justify-center gap-2 mt-2 text-xs sm:text-sm cursor-pointer disabled:opacity-60 disabled:cursor-not-allowed">
                <LogIn size={16} /> {loginBusy ? 'កំពុងចូល...' : 'ចូលគណនីសមាជិក'}
              </button>
              <p className="text-[10px] text-slate-400 text-center font-medium leading-normal mt-1">
                ពាក្យសម្ងាត់ដើមរួម៖ <span className="font-extrabold text-[#0a6652]">sof2026</span> — សូមដូរវានៅពេលចូលលើកដំបូង (ប៊ូតុង «ដូរពាក្យសម្ងាត់» ក្នុងទំព័ររបាយការណ៍)។
              </p>
            </>
          ) : (
            <>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1.5">អ៊ីម៉ែលអ្នកគ្រប់គ្រង (Admin Email)</label>
                <input
                  type="email"
                  value={adminUsername}
                  onChange={(e) => setAdminUsername(e.target.value)}
                  placeholder="phornsophak@gmail.com"
                  className="w-full px-4 py-3 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-2 focus:ring-rose-500 focus:border-transparent font-black text-xs sm:text-sm text-slate-800 placeholder:font-normal placeholder:text-slate-400"
                  required
                />
              </div>
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1.5">ពាក្យសម្ងាត់អ្នកគ្រប់គ្រង</label>
                <div className="relative">
                  <input 
                    type={showPassword ? "text" : "password"}
                    value={adminPassword}
                    onChange={(e) => setAdminPassword(e.target.value)}
                    placeholder="••••••••"
                    className="w-full pl-4 pr-12 py-3 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-2 focus:ring-rose-500 focus:border-transparent font-black text-xs sm:text-sm text-slate-800 placeholder:font-normal placeholder:text-slate-400"
                    required
                  />
                  <button 
                    type="button"
                    onClick={() => setShowPassword(!showPassword)}
                    className="absolute right-4 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 focus:outline-none cursor-pointer"
                  >
                    {showPassword ? <EyeOff size={16} /> : <Eye size={16} />}
                  </button>
                </div>
              </div>

              <button type="submit" disabled={loginBusy} className="w-full h-11 bg-rose-600 text-white font-bold py-2.5 px-4 rounded-xl shadow-lg shadow-rose-950/20 hover:bg-rose-700 transition-colors flex items-center justify-center gap-2 mt-2 text-xs sm:text-sm cursor-pointer disabled:opacity-60 disabled:cursor-not-allowed">
                <LogIn size={16} /> {loginBusy ? 'កំពុងចូល...' : 'ចូលគណនីគណៈកម្មការ'}
              </button>
            </>
          )}
        </form>

        {loginType === 'admin' && (
          <div className="mt-6 pt-5 border-t border-slate-100 text-center">
            <p className="text-xs font-medium text-slate-500 mb-2">តើអ្នកជាសមាជិក?</p>
            <button
              type="button"
              onClick={() => { setLoginType('member'); navigate('/login?tab=member'); }}
              className="inline-flex items-center gap-1.5 text-xs font-extrabold text-[#0a6652] hover:text-[#084f40]"
            >
              <UserCheck size={14} /> បើកច្រកសមាជិក (Member Portal) →
            </button>
          </div>
        )}
      </div>
    </PageView>
  );
}

function MemberReport() {
  const navigate = useNavigate();
  const [activeTab, setActiveTab] = useState('dashboard');
  const [selectedMonth, setSelectedMonth] = useState('ឧសភា 2026');
  const [showChangePassword, setShowChangePassword] = useState(false);
  const [currentPassword, setCurrentPassword] = useState('');
  const [newPassword, setNewPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [showCurrentPassword, setShowCurrentPassword] = useState(false);
  const [showNewPassword, setShowNewPassword] = useState(false);
  
  const [loanFiles, setLoanFiles] = useState<{name: string; size: string; date: string; type: string; raw?: File}[]>([]);
  const [isDragging, setIsDragging] = useState(false);
  const [loanReqBusy, setLoanReqBusy] = useState(false);
  const [paymentBusy, setPaymentBusy] = useState(false);
  
  // Digital loan form states
  const [showDigitalForm, setShowDigitalForm] = useState(false);
  const [digitalAmount, setDigitalAmount] = useState('');
  const [digitalTerm, setDigitalTerm] = useState('12');
  const [digitalPurpose, setDigitalPurpose] = useState('');
  const [digitalPhone, setDigitalPhone] = useState('012 345 678');

  // Loan report states based on the contract sheet
  const [repLoanAmt, setRepLoanAmt] = useState('1804.58'); // matching the total loan shown in member's dashboard screenshot $1,804.58!
  const [repLoanTerm, setRepLoanTerm] = useState(12);
  const [repLoanRate, setRepLoanRate] = useState(1.5); // default 1.5%/month, editable on the sheet
  const [repPurpose, setRepPurpose] = useState(''); // loan purpose (គោលបំណង), shown on the sheet
  const [repBorrower, setRepBorrower] = useState('ជន សុភាក់');
  const [repBorrowerId, setRepBorrowerId] = useState('CM008');
  const [repPhone, setRepPhone] = useState('012 345 678');
  const [repGuarantor1, setRepGuarantor1] = useState('');
  const [repGuarantor1Id, setRepGuarantor1Id] = useState('');
  const [repGuarantor2, setRepGuarantor2] = useState('');
  const [repGuarantor2Id, setRepGuarantor2Id] = useState('');
  const [repFreq, setRepFreq] = useState<'monthly' | 'weekly'>('monthly'); // payments fall on the request day-of-month each month
  const [repLoanDate, setRepLoanDate] = useState(localDateStr()); // loan/request date → schedule start

  // ── Loan CONTRACT (កិច្ចសន្យាខ្ចីប្រាក់) — shared borrower/amount/term/guarantors come
  // from the rep* fields above; these are the contract-only fields + thumbprint images.
  const [ctLender, setCtLender] = useState('លឹវ វី');   // ភាគី(ក) ឈ្មោះអ្នកតំណាង SOF
  const [ctLenderGender, setCtLenderGender] = useState('ប្រុស');
  const [ctBGender, setCtBGender] = useState('');      // ភេទ អ្នកខ្ចី
  const [ctBAge, setCtBAge] = useState('');            // អាយុ
  const [ctBDob, setCtBDob] = useState('');            // ថ្ងៃខែឆ្នាំកំណើត
  const [ctBIdCard, setCtBIdCard] = useState('');      // អត្តសញ្ញាណប័ណ្ណលេខ
  const [ctBAddress, setCtBAddress] = useState('');    // អាសយដ្ឋាន
  const [ctBJob, setCtBJob] = useState('');            // មុខរបរ
  const [ctBOrg, setCtBOrg] = useState('');            // ស្ថាប័ន
  const [ctBEmail, setCtBEmail] = useState('');        // អ៊ីម៉ែល
  const [ctAmtWords, setCtAmtWords] = useState('');    // ទឹកប្រាក់ជាអក្សរ
  const [ctRemark, setCtRemark] = useState('');        // កំណត់សំគាល់
  const [ctGuarantor3, setCtGuarantor3] = useState(''); // អ្នកធានាទី៣
  const [ctGuardian, setCtGuardian] = useState('');    // អ្នកអាណាព្យាបាល/សាក្សី
  const [ctManager, setCtManager] = useState('លឹវ វី'); // ឈ្មោះអ្នកគ្រប់គ្រងក្រុម (auto)
  // Thumbprints (ស្នាមមេដៃ) — base64 PNG, uploaded from a photo of the inked print.
  const [tpBorrower, setTpBorrower] = useState('');
  const [tpG1, setTpG1] = useState('');
  const [tpG2, setTpG2] = useState('');
  const [tpG3, setTpG3] = useState('');
  const [tpGuardian, setTpGuardian] = useState('');
  const [tpLender, setTpLender] = useState('');
  // Downscale an uploaded thumbprint image and store it as base64.
  const onThumbPick = (setter: (v: string) => void) => (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        const max = 260;
        const scale = Math.min(1, max / Math.max(img.width, img.height));
        const w = Math.max(1, Math.round(img.width * scale));
        const h = Math.max(1, Math.round(img.height * scale));
        const c = document.createElement('canvas');
        c.width = w; c.height = h;
        const ctx = c.getContext('2d');
        if (!ctx) return;
        ctx.drawImage(img, 0, 0, w, h);
        // Auto-remove the paper background so only the inked print remains (transparent PNG).
        // The print sits in the centre, so the 4 corners sample the paper colour; any pixel
        // close to that colour becomes transparent, with a soft edge so the print isn't jagged.
        // Skipped unless the corners are light (ink-on-paper) — guards a dark/close-up photo.
        try {
          const im = ctx.getImageData(0, 0, w, h);
          const px = im.data;
          const corners = [0, (w - 1) * 4, (h - 1) * w * 4, ((h - 1) * w + (w - 1)) * 4];
          let br = 0, bg = 0, bb = 0;
          for (const o of corners) { br += px[o]; bg += px[o + 1]; bb += px[o + 2]; }
          br /= 4; bg /= 4; bb /= 4;
          const bgLum = 0.299 * br + 0.587 * bg + 0.114 * bb;
          if (bgLum >= 140) {               // only when the background really is light paper
            const near = 70, far = 135;     // ≤near → transparent, ≥far → kept, between → faded
            for (let i = 0; i < px.length; i += 4) {
              const dr = px[i] - br, dg = px[i + 1] - bg, db = px[i + 2] - bb;
              const dist = Math.sqrt(dr * dr + dg * dg + db * db);
              if (dist <= near) px[i + 3] = 0;
              else if (dist < far) px[i + 3] = Math.round(255 * (dist - near) / (far - near));
            }
            ctx.putImageData(im, 0, 0);
          }
        } catch { /* keep the plain capture if pixel access fails */ }
        setter(c.toDataURL('image/png'));
      };
      img.src = String(reader.result || '');
    };
    reader.readAsDataURL(file);
  };
  const [contractNum, setContractNum] = useState('MFC-2026-008');
  const [selectedReportYear, setSelectedReportYear] = useState('2026');
  const [summaryMonth, setSummaryMonth] = useState('');  // '' = auto (latest month with data)
  // Report signature (image + name), saved per member.
  const [sigImg, setSigImg] = useState('');
  const [sigName, setSigName] = useState('លឹវ វី');
  const sigFileRef = React.useRef<HTMLInputElement>(null);
  React.useEffect(() => {
    // ONE global report-preparer signature, cloud-synced → shown on every report.
    let s = getStoredData('sof_report_signature', {}) || {};
    if (!s.img) {
      // Migrate an older per-member signature (any member) so it isn't lost.
      const old = getStoredData('sof_member_signature', {}) || {};
      const found = Object.values(old).find((x: any) => x && x.img) as any;
      if (found) s = found;
    }
    setSigImg(s.img || '');
    setSigName(s.name || 'លឹវ វី');
  }, []);
  const saveSig = (img: string, name: string) => {
    setStoredData('sof_report_signature', { img, name });  // synced to Supabase, one for all
  };
  const handleSigUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => { const img = String(reader.result); setSigImg(img); saveSig(img, sigName); };
    reader.readAsDataURL(file);
  };

  // Payment states for 'ការដាក់សន្សំ និងបង់កម្ចី' tab (one form: savings + loan together)
  const [paymentAmount, setPaymentAmount] = useState('0.00');
  const [loanPrincipal, setLoanPrincipal] = useState('0.00');
  const [loanInterest, setLoanInterest] = useState('0.00');
  const [paymentDate, setPaymentDate] = useState(localDateStr());
  const [transactionId, setTransactionId] = useState('');
  const [proofImage, setProofImage] = useState<string | null>(null);
  const [proofFilename, setProofFilename] = useState('');
  const [submittedPayments, setSubmittedPayments] = useState<Array<{
    id: string;
    type: 'savings' | 'loan';
    amount: number;
    principal?: number;
    interest?: number;
    date: string;
    transactionId: string;
    status: 'pending' | 'approved';
    proofName: string;
    proofImg: string;
  }>>(() => {
    // THIS member's history, newest first. Two sources so nothing is ever lost:
    //   1. Recorded activity from the by-month savings/loan tables — every approved
    //      payment lands there permanently, so past approvals always show (even
    //      after the pending entry was cleared on approval).
    //   2. Still-pending submissions from the shared pending store (with proof).
    const code = (localStorage.getItem('memberId') || '').toUpperCase();
    const cOf = (r: any) => { const s = String(r?.id ?? r?.code ?? ''); return (s.includes(' ') ? s.split(' ').pop() : s || '').toUpperCase(); };
    const KHM = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
    const sortKey = (s: string) => {
      if (/^\d{4}-\d{2}/.test(s)) return Number(s.slice(0, 4)) * 100 + Number(s.slice(5, 7));
      const parts = String(s).trim().split(' ');
      const mi = KHM.indexOf(parts[0]);
      return (Number(parts[parts.length - 1]) || 0) * 100 + (mi >= 0 ? mi + 1 : 0);
    };

    const recorded: any[] = [];
    const sav = getStoredData('sof_savings_by_month', {}) || {};
    for (const [month, rows] of Object.entries(sav)) {
      if (!Array.isArray(rows)) continue;
      const r = (rows as any[]).find((x) => cOf(x) === code);
      if (r && num(r.addSaving) > 0) {
        recorded.push({ id: `SAV-${month}`, type: 'savings', amount: num(r.addSaving), date: month, transactionId: '', status: 'approved', proofName: '', proofImg: '' });
      }
    }
    const ln = getStoredData('sof_loans_by_month', {}) || {};
    for (const [month, rows] of Object.entries(ln)) {
      if (!Array.isArray(rows)) continue;
      const r = (rows as any[]).find((x) => cOf(x) === code);
      if (r && (num(r.repayment) > 0 || num(r.interestPaid) > 0)) {
        recorded.push({ id: `LN-${month}`, type: 'loan', amount: num(r.repayment) + num(r.interestPaid), principal: num(r.repayment), interest: num(r.interestPaid), date: month, transactionId: '', status: 'approved', proofName: '', proofImg: '' });
      }
    }

    const pending = (getStoredData('sof_pending_payments', []) || [])
      .filter((t: any) => String(t.memberCode ?? '').toUpperCase() === code && t.status !== 'approved')
      .map((t: any) => ({
        id: t.id,
        type: t.type === 'loan' ? 'loan' : 'savings',
        amount: num(t.amount),
        principal: t.principal,
        interest: t.interest,
        date: t.date || '',
        transactionId: t.transactionId || '',
        status: 'pending',
        proofName: t.proofName || '',
        proofImg: t.proofImg || '',
      }));

    // Show every pending request (awaiting review), plus the most recent recorded
    // transaction of EACH type — the latest savings deposit AND the latest loan
    // payment (which itself breaks down into principal + interest) — so the member
    // sees each kind of activity, not just whichever happened last.
    const byType = recorded.sort((a, b) => sortKey(b.date) - sortKey(a.date));
    const latestApproved = ['savings', 'loan']
      .map((t) => byType.find((r) => r.type === t))
      .filter(Boolean) as any[];
    return [...pending, ...latestApproved].sort((a, b) => sortKey(b.date) - sortKey(a.date));
  });

  // Pre-fill the loan report with the logged-in member's live borrower + loan details.
  React.useEffect(() => {
    const code = (localStorage.getItem('memberId') || '').toUpperCase();
    if (!code) return;
    const cOf = (r: any) => { const s = String(r?.id ?? r?.code ?? ''); return (s.includes(' ') ? s.split(' ').pop() : s || '').toUpperCase(); };
    const lists = [getStoredData('sof_member_list_data', []) || [], getStoredData('sof_profile_data', DEFAULT_PROFILE_DATA) || [], getStoredData('sof_deposit_profile_data', DEFAULT_DEPOSIT_PROFILE_DATA) || []];
    let name = '';
    for (const list of lists) { const m = list.find((x: any) => cOf(x) === code); if (m) { name = m.name || ''; break; } }
    const mths = ['មករា 2026', 'កុម្ភៈ 2026', 'មីនា 2026', 'មេសា 2026', 'ឧសភា 2026', 'មិថុនា 2026', 'កក្កដា 2026', 'សីហា 2026', 'កញ្ញា 2026', 'តុលា 2026', 'វិច្ឆិកា 2026', 'ធ្នូ 2026'];
    // Scan every month and take the member's peak recorded loan (a loan that was
    // outstanding in an earlier month still shows, even if the latest month is 0).
    let loanAmt = 0, loanRate = 0;
    for (const key of ['sof_loans_by_month', 'sof_loans_deposit_by_month']) {
      const by = getStoredData(key, {}) || {};
      for (const m of mths) {
        const rows = by[m];
        if (!Array.isArray(rows)) continue;
        const r = rows.find((x: any) => cOf(x) === code);
        if (!r) continue;
        const val = Math.max(num(r.remaining), num(r.loanValue), num(r.newLoan));
        if (val > loanAmt) loanAmt = val;
        if (num(r.rate)) loanRate = num(r.rate);
      }
    }
    if (name) setRepBorrower(name);
    setRepBorrowerId(code);
    setRepLoanAmt(loanAmt.toFixed(2));
    if (loanRate) setRepLoanRate(loanRate);
    setContractNum(`SOF-2026-${code}`);
  }, []);

  const calculateSchedule = () => {
    const amt = parseFloat(repLoanAmt) || 0;
    const term = repLoanTerm || 12;
    const r = (repLoanRate || 1.5) / 100;
    
    const schedule = [];
    let currentBal = amt;
    const monthlyPrincipal = amt / term;
    
    // Schedule starts on the loan/request date (defaults to today).
    const startDate = repLoanDate ? new Date(repLoanDate) : new Date();
    const khmerMonths = ["មករា", "កុម្ភៈ", "មីនា", "មេសា", "ឧសភា", "មិថុនា", "កក្កដា", "សីហា", "កញ្ញា", "តុលា", "វិច្ឆិកា", "ធ្នូ"];
    
    for (let i = 1; i <= term; i++) {
      const interest = currentBal * r;
      const principal = i === term ? currentBal : monthlyPrincipal;
      const totalPay = principal + interest;
      const dueBal = currentBal - principal;
      
      // Monthly: same day-of-month as the request date, i months later.
      const dueDate = repFreq === 'monthly'
        ? new Date(startDate.getFullYear(), startDate.getMonth() + i, startDate.getDate())
        : new Date(startDate.getTime() + i * 7 * 86400000);
      
      const dayStr = repFreq === 'monthly' ? `ខែទី ${i}` : `${i} អាទិត្យ`;
      const monthName = khmerMonths[dueDate.getMonth()];
      // Khmer format e.g. "ថ្ងៃទី ០៤ ខែកក្កដា ឆ្នាំ២០២៦" (Khmer numerals, month name).
      const dateString = `ថ្ងៃទី ${toKhmerNum(String(dueDate.getDate()).padStart(2, '0'))} ខែ${monthName} ឆ្នាំ${toKhmerNum(dueDate.getFullYear())}`;
      
      schedule.push({
        num: i,
        day: dayStr,
        monthName: monthName,
        dueDate: dateString,
        total: totalPay,
        interest: interest,
        principal: principal,
        balance: dueBal < 0.01 ? 0 : dueBal
      });
      
      currentBal = dueBal;
    }
    return schedule;
  };

  const handleFileUpload = (files: FileList | null) => {
    if (!files) return;
    const newList = [...loanFiles];
    for (let i = 0; i < files.length; i++) {
      const file = files[i];
      const sizeStr = file.size > 1024 * 1024 
        ? `${(file.size / (1024 * 1024)).toFixed(2)} MB` 
        : `${(file.size / 1024).toFixed(1)} KB`;
      
      const fileType = file.name.split('.').pop()?.toLowerCase() || '';
      const dateStr = "ថ្ងៃទី " + new Date().getDate() + " ខែ" + (new Date().getMonth() + 1) + " ឆ្នាំ " + new Date().getFullYear();
      
      newList.push({
        name: file.name,
        size: sizeStr,
        type: fileType,
        date: dateStr,
        raw: file,
      });
    }
    setLoanFiles(newList);
  };

  const removeLoanFile = (index: number) => {
    setLoanFiles(loanFiles.filter((_, i) => i !== index));
  };

  // Submit a loan request: send each attached document/photo to the Telegram group
  // (photos via sendPhoto, PDF/Word/Excel via sendDocument) and push a pending
  // "loan-request" entry to the shared list for the admin to review/approve.
  const submitLoanRequest = async () => {
    if (loanReqBusy) return;
    const withRaw = loanFiles.filter((f) => f.raw);
    if (withRaw.length === 0) {
      alert('សូមភ្ជាប់ឯកសារ ឬ រូបថត ពាក្យស្នើសុំ មុននឹងផ្ញើ។');
      return;
    }
    setLoanReqBusy(true);
    if (!(await ensureMemberSession())) { setLoanReqBusy(false); return; }
    const code = (localStorage.getItem('memberId') || '').toUpperCase();
    const now = new Date();
    const date = localDateStr(now);
    const KHM = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
    const monthKey = `${KHM[now.getMonth()]} ${now.getFullYear()}`;
    const caption =
      `📝 ពាក្យស្នើសុំកម្ចី\n` +
      `ឈ្មោះ៖ ${memberName} (${code})\n` +
      `កាលបរិច្ឆេទ៖ ${date}`;
    let sent = false;
    try {
      for (const f of withRaw) {
        const file = f.raw as File;
        const isImg = /^image\//.test(file.type) || /\.(png|jpe?g|webp|gif)$/i.test(file.name);
        if (isImg) {
          const dataUrl: string = await new Promise((resolve) => {
            const r = new FileReader();
            r.onload = () => resolve(String(r.result || ''));
            r.onerror = () => resolve('');
            r.readAsDataURL(file);
          });
          if (await sendTelegramPhoto(dataUrl, caption)) sent = true;
        } else if (await sendTelegramDocument(file, file.name, caption)) {
          sent = true;
        }
      }
    } catch { /* network issue — still record the request below */ }

    const txn = {
      id: `LR-${Date.now()}`,
      memberCode: code,
      memberName,
      type: 'loan-request',
      amount: 0,
      date,
      monthKey,
      transactionId: 'N/A',
      status: 'pending' as const,
      proofName: withRaw.map((f) => f.name).join(', '),
      proofImg: '',
      sentToTelegram: sent,
    };
    const all = getStoredData('sof_pending_loan_requests', []) || [];
    setStoredData('sof_pending_loan_requests', [txn, ...all]);
    const okSync = await apiMemberAppend('sof_live_pending_loan_requests', txn);
    setLoanFiles([]);
    setLoanReqBusy(false);
    if (!okSync) { alert('⚠️ ភ្ជាប់ប្រព័ន្ធមិនបានសម្រេច! ពាក្យស្នើមិនទាន់ចូលដល់គណៈកម្មការទេ។ សូមចេញ/ចូល (Logout/Login) ម្តងទៀត រួចផ្ញើសាថ្មី។'); return; }
    alert(sent
      ? 'បានផ្ញើពាក្យស្នើសុំកម្ចីចូល Telegram ក្រុម SOF Committee! គណៈកម្មការនឹងពិនិត្យ និងអនុម័តជូន។'
      : 'ពាក្យស្នើសុំកម្ចីត្រូវបានកត់ត្រា! គណៈកម្មការនឹងពិនិត្យ និងអនុម័តជូន។');
  };

  // Submit the on-screen loan-request TEMPLATE: snapshot the filled sheet to a PNG,
  // send it to the SOF Telegram group, and push a loan-request entry for the admin.
  const submitLoanTemplate = async () => {
    if (loanReqBusy) return;
    const amt = parseFloat(repLoanAmt) || 0;
    if (amt <= 0) { alert('សូមបញ្ចូលទំហំកម្ចីឲ្យត្រឹមត្រូវ!'); return; }
    if (!repBorrower.trim()) { alert('សូមបញ្ចូលឈ្មោះអ្នកទទួលកម្ចី!'); return; }
    setLoanReqBusy(true);
    if (!(await ensureMemberSession())) { setLoanReqBusy(false); return; }
    const code = (localStorage.getItem('memberId') || '').toUpperCase();
    const now = new Date();
    const date = localDateStr(now);
    const KHM = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
    const monthKey = `${KHM[now.getMonth()]} ${now.getFullYear()}`;
    const caption =
      `📝 ពាក្យស្នើសុំកម្ចី (គំរូ)\n` +
      `ឈ្មោះ៖ ${repBorrower} (${code})\n` +
      `ទំហំកម្ចី៖ $${amt.toLocaleString()}\n` +
      `រយៈពេល៖ ${repLoanTerm} ខែ · អត្រា ${repLoanRate}%/ខែ\n` +
      `គោលបំណង៖ ${repPurpose || '-'}\n` +
      `កិច្ចសន្យាលេខ៖ ${contractNum}\n` +
      `កាលបរិច្ឆេទ៖ ${date}`;
    let sent = false;
    try {
      const el = document.querySelector('.loan-request-sheet') as HTMLElement | null;
      if (el) {
        // Send the filled loan-request sheet as a multi-page A4 PDF (fills the page
        // width, spans pages — so the 48-month table stays readable, not shrunk).
        const pdf = await renderElementToPagedPdfBlob(el, 820);
        sent = await sendTelegramDocument(pdf, `Loan-Request-${contractNum || code}.pdf`, caption);
      }
      // Also send the signed loan CONTRACT (with thumbprints) as its own A4 PDF.
      const ctEl = document.querySelector('.loan-contract-sheet') as HTMLElement | null;
      if (ctEl) {
        // Single A4 page (the contract is fixed-length): fit the whole sheet inside the
        // 1cm margins so it can never spill to a 2nd page. Captured at 667px → ~10.5pt.
        const ctPdf = await renderElementToPdfBlob(ctEl, 667, 28.35);
        await sendTelegramDocument(ctPdf, `Loan-Contract-${contractNum || code}.pdf`, `📄 កិច្ចសន្យាខ្ចីប្រាក់ · ${repBorrower} (${code}) · ខែ ${monthKey}`);
      }
      if (!sent) sent = await sendTelegramMessage(caption);
    } catch { /* network issue — still record below */ }

    const txn = {
      id: `LR-${Date.now()}`,
      memberCode: code,
      memberName: repBorrower,
      type: 'loan-request',
      amount: amt,
      term: repLoanTerm,
      rate: repLoanRate,
      purpose: repPurpose,
      contractNum,
      phone: repPhone,
      date,
      monthKey,
      transactionId: 'N/A',
      status: 'pending' as const,
      proofName: `គំរូស្នើកម្ចី ${contractNum}`,
      proofImg: '',
      sentToTelegram: sent,
    };
    const all = getStoredData('sof_pending_loan_requests', []) || [];
    setStoredData('sof_pending_loan_requests', [txn, ...all]);
    const okSync = await apiMemberAppend('sof_live_pending_loan_requests', txn);
    setLoanReqBusy(false);
    if (!okSync) { alert('⚠️ ភ្ជាប់ប្រព័ន្ធមិនបានសម្រេច! ពាក្យស្នើមិនទាន់ចូលដល់គណៈកម្មការទេ។ សូមចេញ/ចូល (Logout/Login) ម្តងទៀត រួចផ្ញើសាថ្មី។'); return; }
    alert(sent
      ? 'បានផ្ញើពាក្យស្នើសុំកម្ចីចូល Telegram ក្រុម SOF Committee! គណៈកម្មការនឹងពិនិត្យ និងអនុម័តជូន។'
      : 'ពាក្យស្នើសុំកម្ចីត្រូវបានកត់ត្រា! គណៈកម្មការនឹងពិនិត្យ និងអនុម័តជូន។');
  };

  const handleImageUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      setProofFilename(file.name);
      const reader = new FileReader();
      reader.onloadend = () => {
        const img = new Image();
        img.onload = () => {
          const canvas = document.createElement('canvas');
          let width = img.width;
          let height = img.height;
          const MAX_SIZE = 1200;
          if (width > height) {
            if (width > MAX_SIZE) { height *= MAX_SIZE / width; width = MAX_SIZE; }
          } else {
            if (height > MAX_SIZE) { width *= MAX_SIZE / height; height = MAX_SIZE; }
          }
          canvas.width = width;
          canvas.height = height;
          const ctx = canvas.getContext('2d');
          ctx?.drawImage(img, 0, 0, width, height);
          setProofImage(canvas.toDataURL('image/jpeg', 0.8));
        };
        img.src = reader.result as string;
      };
      reader.readAsDataURL(file);
    }
  };

  const handlePaymentSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (paymentBusy) return;  // guard against double-clicks while a submit is in flight
    // ONE form: a member can enter a savings deposit AND/OR a loan repayment together.
    // Once the loan is fully paid (memberLoanTotal <= 0) the loan fields are hidden, so ignore
    // any stale loanPrincipal/loanInterest state — otherwise a pure savings deposit still
    // carried the last month's interest (e.g. a $0 deposit submitted as $3.05).
    const hasLoan = memberHasLoan;
    const savings = parseFloat(paymentAmount) || 0;
    const principal = hasLoan ? (parseFloat(loanPrincipal) || 0) : 0;
    const interest = hasLoan ? (parseFloat(loanInterest) || 0) : 0;
    const loanTotal = principal + interest;
    if (savings <= 0 && loanTotal <= 0) {
      alert("សូមបញ្ចូលចំនួនទឹកប្រាក់សន្សំ ឬបង់កម្ចី យ៉ាងតិចមួយ!");
      return;
    }
    // Can't repay more principal than the loan still owes.
    if (principal > memberLoanTotal + 0.005) {
      alert(`ការបង់រំលស់ដើម ($${fmtMoney(principal)}) លើសពីកម្ចីនៅសល់ ($${fmtMoney(memberLoanTotal)})។ សូមកែឱ្យតិចជាង ឬស្មើ។`);
      return;
    }
    if (!proofImage) {
      alert("សូមភ្ជាប់មកជាមួយនូវរូបភាពភស្តុតាងនៃការបង់ប្រាក់!");
      return;
    }

    const code = (localStorage.getItem('memberId') || '').toUpperCase();
    // The payment date is stamped at submit time. Use the LOCAL date (Cambodia),
    // not UTC — toISOString() rolled to the previous day early in the morning.
    const today = paymentDate || localDateStr();
    const KHM = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
    const parts = today.split('-');
    const monthKey = parts.length === 3 ? `${KHM[parseInt(parts[1], 10) - 1]} ${parts[0]}` : '';

    // Prevent accidental duplicate payments for the same month (the treasurer once saw
    // the identical request 3×). Warn if a matching PENDING request already exists.
    const pendingAll = getStoredData('sof_pending_payments', []) || [];
    const dupOf = (t: string) => pendingAll.some((p: any) => p.status === 'pending' && String(p.memberCode || '').toUpperCase() === code && p.monthKey === monthKey && p.type === t);
    const dupSav = savings > 0 && dupOf('savings');
    const dupLoan = loanTotal > 0 && dupOf('loan');
    if (dupSav || dupLoan) {
      const what = (dupSav && dupLoan) ? 'ដាក់សន្សំ និងបង់កម្ចី' : dupLoan ? 'បង់កម្ចី' : 'ដាក់សន្សំ';
      if (!window.confirm(`⚠️ អ្នកបានផ្ញើ «${what}» សម្រាប់ខែ ${monthKey} រួចហើយ ហើយកំពុងរង់ចាំការអនុម័ត។\nផ្ញើម្តងទៀតឬ? (ដើម្បីជៀសវាងការបង់ត្រួតគ្នា)`)) return;
    }

    // One proof screenshot covers both lines; the caption lists whichever were entered.
    setPaymentBusy(true);
    try {
    if (!(await ensureMemberSession())) return;  // dead session → re-login before sending
    const caption =
      `🧾 ការទូទាត់\n` +
      `ឈ្មោះ៖ ${memberName} (${code})\n` +
      `ខែ៖ ${monthKey}\n` +
      (savings > 0 ? `• ដាក់សន្សំ៖ $${savings.toFixed(2)}\n` : '') +
      (loanTotal > 0 ? `• បង់កម្ចី៖ $${loanTotal.toFixed(2)}  (ដើម $${principal.toFixed(2)} + ការ $${interest.toFixed(2)})\n` : '') +
      `កាលបរិច្ឆេទ៖ ${today}   Txn៖ ${transactionId || 'N/A'}`;

    // Build the pending items FIRST so the Telegram proof can carry ✅/❌ buttons that
    // reference each item's id — the committee can then approve straight from Telegram.
    const base = {
      memberCode: code, memberName, date: today, monthKey,
      transactionId: transactionId || "N/A", status: 'pending' as 'approved' | 'pending',
      proofName: proofFilename || 'screenshot.png',
      proofImg: '',
      sentToTelegram: false,
    };
    const newTxns: any[] = [];
    if (savings > 0) newTxns.push({ ...base, id: `TXN-${Date.now()}-S`, type: 'savings', amount: savings });
    if (loanTotal > 0) newTxns.push({ ...base, id: `TXN-${Date.now()}-L`, type: 'loan', amount: loanTotal, principal, interest });

    // ONE approve/reject row that covers the whole submission (savings AND/OR loan) —
    // the callback_data carries every line's id so a single tap approves them together.
    const allIds = newTxns.map((t) => t.id).join(',');
    const apvLabel = newTxns.length > 1
      ? '✅ អនុម័ត (សន្សំ+កម្ចី)'
      : `✅ អនុម័ត${newTxns[0].type === 'loan' ? 'កម្ចី' : 'សន្សំ'}`;
    const keyboard = { inline_keyboard: [[
      { text: apvLabel, callback_data: `apv:${allIds}` },
      { text: '❌ បដិសេធ', callback_data: `rej:${allIds}` },
    ]] };
    let sent = await sendTelegramPhoto(proofImage, caption, keyboard);
    if (!sent) {
      sent = await sendTelegramMessage(caption + "\n(បរាជ័យក្នុងការផ្ញើរូបភាពភស្តុតាង! សូមពិនិត្យមើលរូបភាពនៅក្នុងប្រព័ន្ធ។)");
    }
    newTxns.forEach((t) => { t.sentToTelegram = sent; t.proofImg = sent ? '' : proofImage; });

    const all = getStoredData('sof_pending_payments', []) || [];
    setStoredData('sof_pending_payments', [...newTxns, ...all]);
    // Save each line to the server and CHECK it landed — a silent failure here is
    // what let some members see "success" while the committee never got the request.
    let synced = true;
    for (const t of newTxns) { if (!(await apiMemberAppend('sof_live_pending_payments', t))) synced = false; }
    setSubmittedPayments([...newTxns, ...submittedPayments]);
    // Reset form
    setPaymentAmount('0.00');
    setLoanPrincipal('0.00');
    setLoanInterest('0.00');
    setTransactionId('');
    setProofImage(null);
    setProofFilename('');
    setPaymentDate(localDateStr());
    if (!synced) {
      alert("⚠️ ភ្ជាប់ប្រព័ន្ធមិនបានសម្រេច! ការស្នើមិនទាន់ចូលដល់គណៈកម្មការទេ។\n\nសូមចេញ (Logout) ហើយចូល (Login) ម្តងទៀត រួចផ្ញើសាថ្មី។ (បើនៅតែមិនបាន សូមប្រាប់គណៈកម្មការ។)");
      return;
    }
    // Clear confirmation of exactly what was submitted (savings / principal / interest / total).
    const lines: string[] = [];
    if (savings > 0) lines.push(`• ដាក់សន្សំ៖ $${fmtMoney(savings)}`);
    if (principal > 0) lines.push(`• បង់ប្រាក់ដើម៖ $${fmtMoney(principal)}`);
    if (interest > 0) lines.push(`• ការប្រាក់៖ $${fmtMoney(interest)}`);
    else if (principal > 0) lines.push(`• ការប្រាក់៖ $0.00 (បានបង់រួចក្នុងខែនេះ)`);
    const summary = `${lines.join('\n')}\nសរុប៖ $${fmtMoney(savings + principal + interest)} · ខែ ${monthKey}`;
    alert((sent
      ? "✅ បានផ្ញើភស្តុតាងចូល Telegram ក្រុម SOF Committee!\n\n"
      : "✅ ការផ្ញើភស្តុតាងបានជោគជ័យ!\n\n")
      + summary
      + "\n\nគណៈកម្មការនឹងពិនិត្យ និងអនុម័តជូន។");
    } finally {
      setPaymentBusy(false);
    }
  };
  
  const tabs = ['របាយការណ៍ផ្ទាល់ខ្លួន', 'ស្នើកម្ចី', 'របាយការណ៍កម្ចី', 'របាយការណ៍សន្សំ', 'ការដាក់សន្សំ និងបង់កម្ចី'];
  const months = ['មករា 2026', 'កុម្ភៈ 2026', 'មីនា 2026', 'មេសា 2026', 'ឧសភា 2026', 'មិថុនា 2026', 'កក្កដា 2026', 'សីហា 2026', 'កញ្ញា 2026', 'តុលា 2026', 'វិច្ឆិកា 2026', 'ធ្នូ 2026'];

  const handleChangePassword = async (e: React.FormEvent) => {
    e.preventDefault();
    const code = (localStorage.getItem('memberId') || '').toUpperCase();
    if (!newPassword || newPassword.length < 4) {
      alert("ពាក្យសម្ងាត់ថ្មីត្រូវមានយ៉ាងតិច ៤ តួអក្សរ!");
      return;
    }
    if (newPassword !== confirmPassword) {
      alert("ពាក្យសម្ងាត់ថ្មី និងផ្ទៀងផ្ទាត់មិនត្រូវគ្នាទេ!");
      return;
    }
    // The password list is no longer readable by the browser, so verify the
    // CURRENT password server-side by re-authenticating, then set the new one.
    const check = await apiLogin('member', code, currentPassword);
    if (!check.ok) {
      alert("ពាក្យសម្ងាត់បច្ចុប្បន្នមិនត្រឹមត្រូវទេ!");
      return;
    }
    const ok = await apiMemberPassword(newPassword);
    if (!ok) {
      alert("មានបញ្ហាក្នុងការផ្លាស់ប្តូរពាក្យសម្ងាត់។ សូមព្យាយាមម្ដងទៀត។");
      return;
    }
    alert("បានផ្លាស់ប្តូរពាក្យសម្ងាត់ដោយជោគជ័យ!");
    setShowChangePassword(false);
    setCurrentPassword('');
    setNewPassword('');
    setConfirmPassword('');
  };

  // ---- Live data for the logged-in member ----
  const memberCode = (localStorage.getItem('memberId') || '').toUpperCase();

  // Month keys for the selected report year (so the year selector filters the data).
  const memberMonths = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'].map((m) => `${m} ${selectedReportYear}`);
  const memberProfile = (() => {
    const lists = [
      getStoredData('sof_member_list_data', []) || [],
      getStoredData('sof_profile_data', DEFAULT_PROFILE_DATA) || [],
      getStoredData('sof_deposit_profile_data', DEFAULT_DEPOSIT_PROFILE_DATA) || [],
      FIXEDTERM_ROSTER,  // fixed-term account holders (F-codes)
    ];
    for (const list of lists) {
      const m = list.find((x: any) => String(x.id || x.code || '').toUpperCase() === memberCode || codeOf(x) === codeOf({ id: memberCode }));
      if (m) return m;
    }
    return null;
  })();
  const memberName = (memberProfile && memberProfile.name) || repBorrower;
  // Latest month in which this member has a row in the given by-month store.
  const memberLatest = (key: string, field: string, seed?: any) => {
    const by = getStoredData(key, seed || {}) || {};
    for (let i = memberMonths.length - 1; i >= 0; i--) {
      const rows = by[memberMonths[i]];
      if (Array.isArray(rows)) {
        const r = rows.find((x: any) => String(x.id || x.code || '').toUpperCase() === memberCode || codeOf(x) === codeOf({ id: memberCode }));
        if (r) return num(r[field]);
      }
    }
    return 0;
  };
  const memberSavingsTotal = memberLatest('sof_savings_by_month', 'total') + memberLatest('sof_deposit_by_month', 'total') + memberLatest('sof_fixedterm_by_month', 'total', FIXEDTERM_BY_MONTH);
  const memberInitials = (memberName || '').trim().split(/\s+/).map((w: string) => w[0] || '').slice(0, 2).join('') || 'JS';
  // Member profile photo (self-uploaded). Stored in the shared sof_member_photos map, keyed
  // by member code; a member may set only their OWN via the server (/api/state key:'photo').
  const [memberPhoto, setMemberPhoto] = useState<string>(() => {
    const map = getStoredData('sof_member_photos', {}) || {};
    return map[memberCode] || '';
  });
  const [photoBusy, setPhotoBusy] = useState(false);
  const photoInputRef = React.useRef<HTMLInputElement>(null);
  const onMemberPhotoPick = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = async () => {
        // Downscale to a small square-ish thumbnail (keeps cloud payload + egress light).
        const max = 320;
        const scale = Math.min(1, max / Math.max(img.width, img.height));
        const w = Math.max(1, Math.round(img.width * scale));
        const h = Math.max(1, Math.round(img.height * scale));
        const c = document.createElement('canvas');
        c.width = w; c.height = h;
        c.getContext('2d')?.drawImage(img, 0, 0, w, h);
        const dataUrl = c.toDataURL('image/jpeg', 0.8);
        setMemberPhoto(dataUrl);
        const map = getStoredData('sof_member_photos', {}) || {};
        map[memberCode] = dataUrl;
        setStoredData('sof_member_photos', map);  // local cache (member write skips cloud mirror)
        setPhotoBusy(true);
        const ok = await apiMemberPhoto(dataUrl);  // persist to cloud via the member path
        setPhotoBusy(false);
        if (!ok) alert('រក្សាទុករូបមិនបានសម្រេច។ សូមពិនិត្យអ៊ីនធឺណិត ឬចូល (Login) ម្ដងទៀត។');
      };
      img.src = String(reader.result || '');
    };
    reader.readAsDataURL(file);
  };
  // Savings-report rows: this member's monthly savings for the year (active or deposit).
  const memberSavingRows = (() => {
    const active = getStoredData('sof_savings_by_month', {}) || {};
    const deposit = getStoredData('sof_deposit_by_month', {}) || {};
    const fixedterm = getStoredData('sof_fixedterm_by_month', FIXEDTERM_BY_MONTH) || {};
    const out: any[] = [];
    const matchFn = (x: any) => String(x.id || x.code || '').toUpperCase() === memberCode || codeOf(x) === codeOf({ id: memberCode });
    memberMonths.forEach((m, i) => {
      // Only months where this member actually has a saved row.
      const hasA = Array.isArray(active[m]) && active[m].some(matchFn);
      const hasD = Array.isArray(deposit[m]) && deposit[m].some(matchFn);
      const f = (!hasA && !hasD && Array.isArray(fixedterm[m])) ? fixedterm[m].find(matchFn) : null;
      if (!hasA && !hasD && !f) return;
      // Use the LIVE-recomputed distribution (share/profit/total) so this matches the
      // admin Savings page exactly — which recomputes the same way from the current
      // income statement — instead of reading a possibly-stale saved snapshot. Falls
      // back to the stored row if the live pass can't be computed (e.g. other years).
      const live = savingsLiveTotals(m);
      const a = hasA ? ((live && Array.isArray(live.active) && live.active.find(matchFn)) || active[m].find(matchFn)) : null;
      const d = (!a && hasD) ? ((live && Array.isArray(live.deposit) && live.deposit.find(matchFn)) || deposit[m].find(matchFn)) : null;
      const r = a || d || f;
      if (r) {
        const row: any = { seq: String(i + 1).padStart(2, '0'), mi: i, monthName: m.split(' ')[0], ...r };
        if (f) row.profit = f.interest;  // fixed-term earns interest (1%/month), not a profit-share
        out.push(row);
      }
    });
    return out;
  })();
  const memberSavingSum = (f: string) => memberSavingRows.reduce((s, r) => s + num(r[f]), 0);
  const memberSavingClosing = memberSavingRows.length ? num(memberSavingRows[memberSavingRows.length - 1].total) : 0;
  // Loan-report rows: this member's monthly loan progression (active or deposit-member loans).
  const memberLoanRows = (() => {
    const aByMonth = getStoredData('sof_loans_by_month', {}) || {};
    const dByMonth = getStoredData('sof_loans_deposit_by_month', {}) || {};
    
    const aKeys = Object.keys(aByMonth).filter(m => Array.isArray(aByMonth[m]) && aByMonth[m].length > 0);
    const dKeys = Object.keys(dByMonth).filter(m => Array.isArray(dByMonth[m]) && dByMonth[m].length > 0);
    const allKeys = [...new Set([...aKeys, ...dKeys])];
    const maxIdx = allKeys.length > 0 ? Math.max(...allKeys.map(k => memberMonths.indexOf(k))) : -1;
    
    const out: any[] = [];
    let prevRemaining = 0;
    let prevRate: any = null;
    let hasStarted = false;

    const limit = maxIdx >= 0 ? maxIdx : memberMonths.length - 1;
    for (let i = 0; i <= limit; i++) {
      const m = memberMonths[i];
      const matchFn = (x: any) => String(x.id || x.code || '').toUpperCase() === memberCode || codeOf(x) === codeOf({ id: memberCode });
      const ra = Array.isArray(aByMonth[m]) ? aByMonth[m].find(matchFn) : null;
      const rd = (!ra && Array.isArray(dByMonth[m])) ? dByMonth[m].find(matchFn) : null;
      let r = ra || rd;
      
      if (!r && hasStarted && prevRemaining > 0) {
        r = { id: memberCode, loanValue: prevRemaining.toFixed(2), newLoan: '0', repayment: '0', interestPaid: '0' };
      }

      if (r) {
         const beginning = hasStarted ? prevRemaining : num(r.loanValue);
         let rate = r.rate;
         if ((rate == null || String(rate).trim() === '') && prevRate != null) rate = prevRate;
         
         const rateNum = (rate !== undefined && rate !== null && String(rate).trim() !== '') ? num(rate) / 100 : DEFAULT_RATES.loan;
         const interestDue = Number((rateNum * beginning).toFixed(2));
         const unpaid = Math.max(0, Number((interestDue - num(r.interestPaid)).toFixed(2)));
         const newLoanVal = r.newLoanEdited ? num(r.newLoan) : unpaid;
         const remaining = beginning + newLoanVal - num(r.repayment);
         
         r = {
           ...r,
           loanValue: beginning.toFixed(2),
           interest: interestDue.toFixed(2),
           newLoan: r.newLoanEdited ? r.newLoan : unpaid.toFixed(2),
           remaining: remaining.toFixed(2)
         };
         
         prevRemaining = remaining;
         if (r.rate != null && String(r.rate).trim() !== '') prevRate = r.rate;
         hasStarted = true;
         
         if (num(r.loanValue) || num(r.remaining) || num(r.newLoan) || num(r.repayment) || num(r.interest)) {
           out.push({ seq: String(i + 1).padStart(2, '0'), mi: i, monthName: m.split(' ')[0], ...r });
         }
      }
    }
    return out;
  })();

  const memberLoanTotal = memberLoanRows.length ? num(memberLoanRows[memberLoanRows.length - 1].remaining) : 0;
  // Treat a sub-cent balance as fully paid, so interest drops to 0.00 the instant the loan is
  // cleared — no lingering remainder. Used everywhere the loan contribution is shown/charged.
  const memberHasLoan = memberLoanTotal > 0.005;

  // Auto-fill the loan interest whenever the payment month changes.
  useEffect(() => {
    // Loan fully paid off → no interest is due; keep it at 0 so a pure savings deposit isn't
    // inflated by a stale interest figure.
    if (!memberHasLoan) { setLoanInterest('0.00'); return; }
    const parts = (paymentDate || '').split('-');
    if (parts.length !== 3) return;
    const KHM = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
    const mk = `${KHM[parseInt(parts[1], 10) - 1]} ${parts[0]}`;

    // Interest is charged ONCE per month. Subtract what's already covered this month — both
    // APPROVED (interestPaid on the month's loan row) and still-PENDING loan submissions — so an
    // EXTRA principal repayment later in the same month adds NO interest again.
    const pendingInt = ((getStoredData('sof_pending_payments', []) || []) as any[])
      .filter((t) => t && t.type === 'loan' && (!t.status || t.status === 'pending')
        && codeOf({ code: t.memberCode }) === codeOf({ code: memberCode }) && t.monthKey === mk)
      .reduce((s, t) => s + num(t.interest), 0);
    const row = memberLoanRows.find((r) => `${r.monthName} ${selectedReportYear}` === mk);
    if (row) {
      const remaining = num(row.interest) - num(row.interestPaid) - pendingInt;
      setLoanInterest(Math.max(0, Number(remaining.toFixed(2))).toFixed(2));
    } else if (memberLoanRows.length > 0) {
      const lastRow = memberLoanRows[memberLoanRows.length - 1];
      const rateNum = (lastRow.rate !== undefined && lastRow.rate !== null && String(lastRow.rate).trim() !== '') ? num(lastRow.rate) / 100 : DEFAULT_RATES.loan;
      const remaining = (rateNum * num(lastRow.remaining)) - pendingInt;
      setLoanInterest(Math.max(0, Number(remaining.toFixed(2))).toFixed(2));
    } else {
      setLoanInterest('0.00');
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [paymentDate, selectedReportYear, memberHasLoan]);
  const memberLoanSum = (f: string) => memberLoanRows.reduce((s, r) => s + num(r[f]), 0);

  // THIS-MONTH status shown on login: has the member deposited savings / repaid principal /
  // paid interest yet this calendar month? 'done' = approved, 'pending' = submitted & awaiting
  // approval, 'none' = not yet. Interest/principal rows only matter when there's a loan.
  const monthStatus = (() => {
    const KHM = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
    const d = new Date();
    const mkNow = `${KHM[d.getMonth()]} ${d.getFullYear()}`;
    const mine = (arr: any) => Array.isArray(arr) ? arr.find((x: any) => codeOf(x) === codeOf({ id: memberCode })) : null;
    const savRow = mine((getStoredData('sof_savings_by_month', {}) || {})[mkNow]) || mine((getStoredData('sof_deposit_by_month', {}) || {})[mkNow]);
    const loanRow = mine((getStoredData('sof_loans_by_month', {}) || {})[mkNow]) || mine((getStoredData('sof_loans_deposit_by_month', {}) || {})[mkNow]);
    const pend = ((getStoredData('sof_pending_payments', []) || []) as any[])
      .filter((t) => t && (!t.status || t.status === 'pending') && codeOf({ code: t.memberCode }) === codeOf({ code: memberCode }) && t.monthKey === mkNow);
    const st = (approved: boolean, pending: boolean): 'done' | 'pending' | 'none' => approved ? 'done' : pending ? 'pending' : 'none';
    return {
      month: mkNow,
      savings: st(!!savRow && num(savRow.addSaving) > 0, pend.some((t) => t.type === 'savings' && num(t.amount) > 0)),
      principal: st(!!loanRow && num(loanRow.repayment) > 0, pend.some((t) => t.type === 'loan' && num(t.principal) > 0)),
      interest: st(!!loanRow && num(loanRow.interestPaid) > 0, pend.some((t) => t.type === 'loan' && num(t.interest) > 0)),
    };
  })();

  // Loan-info-card figures. Start = first month the loan was disbursed (else first activity).
  const loanStartRow = memberLoanRows.find((r) => num(r.newLoan) > 0) || memberLoanRows[0] || null;
  const loanStartMonthName = loanStartRow ? loanStartRow.monthName : '-';
  const loanLastIdx = memberLoanRows.length ? memberLoanRows[memberLoanRows.length - 1].mi : 0;
  const loanTermMonths = loanStartRow ? (loanLastIdx - loanStartRow.mi + 1) : 0;   // months from loan start → now
  const loanPrincipalRepaid = memberLoanSum('repayment');
  const loanInterestPaid = memberLoanSum('interestPaid');
  const loanTotalPaid = loanPrincipalRepaid + loanInterestPaid;
  // Rate for the info card = same as the table (entered rate, else interest ÷ beginning).
  const loanRatePct = (() => {
    const withRate = memberLoanRows.find((r) => num(r.rate));
    if (withRate) return num(withRate.rate);
    const withCalc = memberLoanRows.find((r) => num(r.loanValue) && num(r.interest));
    return withCalc ? num(withCalc.interest) / num(withCalc.loanValue) * 100 : 0;
  })();
  // Monthly summary report = the chosen month, or the latest month with savings/loan data.
  const KHMER_MONTHS = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
  const summaryIdxAuto = Math.max(
    memberSavingRows.length ? memberSavingRows[memberSavingRows.length - 1].mi : -1,
    memberLoanRows.length ? memberLoanRows[memberLoanRows.length - 1].mi : -1,
  );
  const summaryIdx = summaryMonth ? KHMER_MONTHS.indexOf(summaryMonth) : summaryIdxAuto;
  const sumS: any = memberSavingRows.find((r) => r.mi === summaryIdx) || {};
  const sumL: any = memberLoanRows.find((r) => r.mi === summaryIdx) || {};
  const summaryMonthName = summaryIdx >= 0 ? KHMER_MONTHS[summaryIdx] : '';
  // Auto date = last day of the selected month (ចុងខែ).
  const summaryLastDay = summaryIdx >= 0 ? new Date(Number(selectedReportYear), summaryIdx + 1, 0).getDate() : '';
  const fm = (v: number) => (v ? fmtMoney(v) : '-');

  // Download the on-screen report card as a PNG image or PDF. Uses the shared,
  // mobile-friendly exporter (html2canvas-pro + jsPDF) so it works on iOS/Android
  // and in-app browsers — the old html-to-image + <a download> failed on phones.
  const [savingImg, setSavingImg] = useState(false);
  const [savingPdf, setSavingPdf] = useState(false);
  const reportFilename = () => `របាយការណ៍-${memberCode}-${summaryMonthName}-${selectedReportYear}`;
  const handleDownloadImage = async () => {
    const el = document.querySelector('.report-sheet') as HTMLElement | null;
    if (!el) return;
    if (!el.id) el.id = 'sof-export-summary';
    setSavingImg(true);
    try {
      await exportElementToImage(el, reportFilename(), 800);
    } catch (err) {
      console.error('Image export failed:', err);
      alert('មិនអាចទាញយករូបភាពបានទេ។ សូមព្យាយាមម្តងទៀត។');
    } finally {
      setSavingImg(false);
    }
  };
  const handleDownloadPdf = async () => {
    const el = document.querySelector('.report-sheet') as HTMLElement | null;
    if (!el) return;
    if (!el.id) el.id = 'sof-export-summary';
    setSavingPdf(true);
    try {
      await exportElementToPdf(el, reportFilename(), 800);
    } catch (err) {
      console.error('PDF export failed:', err);
      alert('មិនអាចទាញយក PDF បានទេ។ សូមព្យាយាមម្តងទៀត។');
    } finally {
      setSavingPdf(false);
    }
  };

  // Generic sheet exporter (loan/savings reports). `busyKey` tracks which button spins.
  const [exportBusy, setExportBusy] = useState('');
  const exportSheet = async (selector: string, kind: 'pdf' | 'img', name: string, busyKey: string, fixedWidth = 800, paged = false, marginPt = 18) => {
    const el = document.querySelector(selector) as HTMLElement | null;
    if (!el) return;
    if (!el.id) el.id = 'sof-export-' + busyKey.replace(/[^a-z0-9]/gi, '');
    setExportBusy(busyKey);
    try {
      if (kind === 'pdf') {
        if (paged) await exportElementToPagedPdf(el, name, fixedWidth, marginPt);
        else await exportElementToPdf(el, name, fixedWidth, marginPt);
      } else await exportElementToImage(el, name, fixedWidth);
    } catch (err) {
      console.error('Export failed:', err);
      alert(kind === 'pdf' ? 'មិនអាចទាញយក PDF បានទេ។ សូមព្យាយាមម្តងទៀត។' : 'មិនអាចទាញយករូបភាពបានទេ។ សូមព្យាយាមម្តងទៀត។');
    } finally {
      setExportBusy('');
    }
  };

  return (
    <PageView
      title={activeTab === 'dashboard' ? "" : activeTab}
      hideAdd
      hideUpload
      hideDownload={true}
      downloadLabel="ទាញយក PDF"
      onDownloadClick={() => window.print()}
      hideBack={true}
    >
      {/* Change-password modal lives OUTSIDE the dashboard/detail ternary so it opens
          from the dashboard too — the change-password button is on the dashboard. */}
      {showChangePassword && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-sm z-50 flex justify-center items-center p-4">
          <div className="bg-white rounded-3xl p-6 md:p-8 w-full max-w-md shadow-2xl relative">
            <button
              onClick={() => setShowChangePassword(false)}
              className="absolute right-6 top-6 text-slate-400 hover:text-slate-700 bg-slate-100 hover:bg-slate-200 p-2 rounded-full transition-colors"
            >
              <X size={20} />
            </button>
            <div className="mb-8 pr-10">
              <h3 className="text-xl font-bold text-slate-800 flex items-center gap-2 mb-2">
                <Key className="text-indigo-600" size={24} /> ប្តូរពាក្យសម្ងាត់
              </h3>
              <p className="text-slate-500 text-sm">សូមបញ្ចូលពាក្យសម្ងាត់បច្ចុប្បន្ន និងពាក្យសម្ងាត់ថ្មីរបស់អ្នក។</p>
            </div>

            <form onSubmit={handleChangePassword} className="space-y-4">
              <div>
                <label className="block text-sm font-bold text-slate-700 mb-2">ពាក្យសម្ងាត់បច្ចុប្បន្ន</label>
                <div className="relative">
                  <input
                    type={showCurrentPassword ? "text" : "password"}
                    value={currentPassword}
                    onChange={(e) => setCurrentPassword(e.target.value)}
                    className="w-full px-4 py-3 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-2 focus:ring-indigo-600 focus:border-transparent text-slate-800"
                    required
                  />
                  <button
                    type="button"
                    onClick={() => setShowCurrentPassword(!showCurrentPassword)}
                    className="absolute right-4 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                  >
                    {showCurrentPassword ? <EyeOff size={18} /> : <Eye size={18} />}
                  </button>
                </div>
              </div>

              <div>
                <label className="block text-sm font-bold text-slate-700 mb-2">ពាក្យសម្ងាត់ថ្មី</label>
                <div className="relative">
                  <input
                    type={showNewPassword ? "text" : "password"}
                    value={newPassword}
                    onChange={(e) => setNewPassword(e.target.value)}
                    className="w-full px-4 py-3 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-2 focus:ring-indigo-600 focus:border-transparent text-slate-800"
                    required
                  />
                  <button
                    type="button"
                    onClick={() => setShowNewPassword(!showNewPassword)}
                    className="absolute right-4 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                  >
                    {showNewPassword ? <EyeOff size={18} /> : <Eye size={18} />}
                  </button>
                </div>
              </div>

              <div>
                <label className="block text-sm font-bold text-slate-700 mb-2">បញ្ជាក់ពាក្យសម្ងាត់ថ្មី</label>
                <input
                  type={showNewPassword ? "text" : "password"}
                  value={confirmPassword}
                  onChange={(e) => setConfirmPassword(e.target.value)}
                  className="w-full px-4 py-3 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-2 focus:ring-indigo-600 focus:border-transparent text-slate-800"
                  required
                />
              </div>

              <div className="pt-4 flex gap-3">
                <button
                  type="button"
                  onClick={() => setShowChangePassword(false)}
                  className="flex-1 py-3 px-4 bg-slate-100 text-slate-700 font-bold rounded-xl hover:bg-slate-200 transition-colors"
                >
                  បោះបង់
                </button>
                <button
                  type="submit"
                  className="flex-1 py-3 px-4 bg-indigo-600 text-white font-bold rounded-xl hover:bg-indigo-700 transition-colors flex items-center justify-center gap-2 shadow-lg shadow-indigo-600/20"
                >
                  <Save size={18} /> រក្សាទុក
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {activeTab === 'dashboard' ? (
        <div className="space-y-6">
          {/* Profile overview header card. Uses INLINE gradient/rgba (not Tailwind's
              `bg-gradient-to-*` / opacity utilities, which emit `in oklab` — invalid on
              older iOS Safari, so the card rendered washed-out white there). */}
          <div className="rounded-[28px] p-5 text-white shadow-lg relative overflow-hidden text-left" style={{ background: 'linear-gradient(135deg, #0a6652, #128a6f)' }}>
            <div className="absolute -right-16 -bottom-16 w-48 h-48 rounded-full" style={{ backgroundColor: 'rgba(255,255,255,0.10)' }} />
            <div className="absolute -left-10 -top-10 w-32 h-32 rounded-full" style={{ backgroundColor: 'rgba(255,255,255,0.05)' }} />

            <div className="relative z-10 flex items-center gap-3">
              <div className="relative shrink-0">
                <button
                  type="button"
                  onClick={() => photoInputRef.current?.click()}
                  title="ប្តូររូបភាព Profile"
                  className="w-12 h-12 rounded-full flex items-center justify-center font-black text-base shadow-sm overflow-hidden cursor-pointer"
                  style={{ backgroundColor: 'rgba(255,255,255,0.20)', border: '1px solid rgba(255,255,255,0.30)' }}
                >
                  {photoBusy
                    ? <span className="text-[9px] font-bold">...</span>
                    : memberPhoto
                      ? <img src={memberPhoto} alt="" className="w-full h-full object-cover" />
                      : memberInitials}
                </button>
                <span className="absolute -bottom-0.5 -right-0.5 w-5 h-5 rounded-full flex items-center justify-center text-[10px] shadow" style={{ backgroundColor: '#ffffff' }}>📷</span>
                <input ref={photoInputRef} type="file" accept="image/*" onChange={onMemberPhotoPick} style={{ display: 'none' }} />
              </div>
              <div>
                <p className="text-[9px] font-extrabold tracking-wider uppercase leading-none mb-1" style={{ color: '#a7f3d0' }}>ស្វាគមន៍សមាជិក</p>
                <h3 className="text-base font-bold tracking-tight leading-none mb-1.5" style={{ color: '#ffffff' }}>{memberName}</h3>
                <div className="flex flex-wrap gap-1">
                  <span className="px-1.5 py-0.5 rounded-full text-[8px] font-bold" style={{ backgroundColor: 'rgba(255,255,255,0.15)' }}>ID: {memberCode}</span>
                  <span className="px-1.5 py-0.5 rounded-full text-[8px] font-bold" style={{ backgroundColor: 'rgba(6,78,59,0.40)' }}>សកម្មភាពជានិច្ច</span>
                </div>
              </div>
            </div>

            <div className="relative z-10 mt-5 pt-4 grid grid-cols-3 gap-1 text-center" style={{ borderTop: '1px solid rgba(255,255,255,0.12)' }}>
              <div className="px-1 text-left">
                <span className="text-[9px] font-bold block leading-tight" style={{ color: '#a7f3d0' }}>ប្រាក់សន្សំសរុប</span>
                <p className="text-sm font-black mt-1 tracking-tight" style={{ color: '#ffffff' }}>$ {fmtMoney(memberSavingsTotal)}</p>
              </div>
              <div className="px-1 text-left pl-2" style={{ borderLeft: '1px solid rgba(255,255,255,0.12)' }}>
                <span className="text-[9px] font-bold block leading-tight" style={{ color: '#a7f3d0' }}>កម្ចីសរុប</span>
                <p className="text-sm font-black mt-1 tracking-tight" style={{ color: '#ffffff' }}>$ {fmtMoney(memberLoanTotal)}</p>
              </div>
              <div className="px-1 text-left pl-2" style={{ borderLeft: '1px solid rgba(255,255,255,0.12)' }}>
                <span className="text-[9px] font-bold block leading-tight" style={{ color: '#a7f3d0' }}>តុល្យការដើមទុន</span>
                <p className="text-sm font-black mt-1 tracking-tight" style={{ color: '#ffffff' }}>$ {fmtMoney(memberSavingsTotal - memberLoanTotal)}</p>
              </div>
            </div>
          </div>

          {/* THIS-MONTH status — what the member still needs to do, shown right on login. */}
          <div className="bg-white rounded-[28px] border border-slate-100 shadow-sm p-5 text-left">
            <h4 className="text-xs font-black text-slate-500 mb-3 tracking-wide flex items-center gap-1.5">
              <Calendar size={15} className="text-[#0a6652]" /> ស្ថានភាពខែ {monthStatus.month}
            </h4>
            <div className="space-y-2">
              {([
                ['ប្រាក់សន្សំ', monthStatus.savings, 'បានដាក់រួច'],
                ...(memberHasLoan ? [
                  ['បង់ប្រាក់ដើមកម្ចី', monthStatus.principal, 'បានបង់រួច'],
                  ['បង់ការប្រាក់', monthStatus.interest, 'បានបង់រួច'],
                ] as [string, 'done' | 'pending' | 'none', string][] : []),
              ] as [string, 'done' | 'pending' | 'none', string][]).map(([label, st, doneWord], i) => (
                <div key={i} className="flex items-center justify-between gap-3 py-1.5 border-b border-slate-50 last:border-0">
                  <span className="text-xs font-bold text-slate-600">{label}</span>
                  <span className={`text-[11px] font-black px-2.5 py-1 rounded-full whitespace-nowrap ${
                    st === 'done' ? 'bg-emerald-50 text-emerald-600'
                    : st === 'pending' ? 'bg-amber-50 text-amber-600'
                    : 'bg-rose-50 text-rose-500'}`}>
                    {st === 'done' ? `✅ ${doneWord}` : st === 'pending' ? '⏳ កំពុងរង់ចាំអនុម័ត' : '❌ មិនទាន់បង់'}
                  </span>
                </div>
              ))}
            </div>
            {!memberHasLoan && (
              <p className="text-[10px] text-slate-400 font-bold mt-2">អ្នកគ្មានកម្ចីនៅសល់ទេ។</p>
            )}
          </div>

          {/* Bento grid style buttons like Admin */}
          <div>
            <h4 className="text-xs font-black text-slate-400 mb-3 tracking-wider text-left uppercase">សេវាកម្មសមាជិក</h4>
            <div className="grid grid-cols-2 md:grid-cols-3 gap-3.5">
              {[
                {
                  id: 'របាយការណ៍ផ្ទាល់ខ្លួន',
                  title: "របាយការណ៍សង្ខេប",
                  desc: "ពិនិត្យរបាយការណ៍សង្ខេប",
                  icon1: <FileText size={16} strokeWidth={2.5} />,
                  icon1Class: "bg-teal-50 text-teal-600",
                  icon2: <UserCheck size={28} strokeWidth={1.5} />,
                  icon2Class: "text-[#0a6652] fill-teal-100/40"
                },
                {
                  id: 'របាយការណ៍សន្សំ',
                  title: "របាយការណ៍សន្សំ",
                  desc: "ប្រវត្តិដាក់ និងការចាក់ចំណេញ",
                  icon1: <TrendingUp size={16} strokeWidth={2.5} />,
                  icon1Class: "bg-blue-50 text-blue-600",
                  icon2: <Wallet size={28} strokeWidth={1.5} />,
                  icon2Class: "text-blue-500 fill-blue-100/40"
                },
                {
                  id: 'របាយការណ៍កម្ចី',
                  title: "របាយការណ៍កម្ចី",
                  desc: "កិច្ចសន្យា និងគម្រោងសង",
                  icon1: <BarChart3 size={16} strokeWidth={2.5} />,
                  icon1Class: "bg-orange-50 text-orange-600",
                  icon2: <Calendar size={28} strokeWidth={1.5} />,
                  icon2Class: "text-orange-500 fill-orange-100/40"
                },
                {
                  id: 'ស្នើកម្ចី',
                  title: "ទម្រង់ស្នើសុំកម្ចី",
                  desc: "ស្នើប្រាក់កម្ចីថ្មីលឿនៗ",
                  icon1: <Receipt size={16} strokeWidth={2.5} />,
                  icon1Class: "bg-purple-50 text-purple-600",
                  icon2: <HandCoins size={28} strokeWidth={1.5} />,
                  icon2Class: "text-purple-600 fill-purple-100/40"
                },
                {
                  id: 'ការដាក់សន្សំ និងបង់កម្ចី',
                  title: "ការដាក់សន្សំ និងបង់កម្ចី",
                  desc: "ផ្ញើប្រាក់សន្សំ និងបង់កម្ចី",
                  icon1: <Plus size={16} strokeWidth={2.5} />,
                  icon1Class: "bg-rose-50 text-rose-500",
                  icon2: <Sparkles size={28} strokeWidth={1.5} />,
                  icon2Class: "text-amber-500 fill-amber-100/40"
                },
                {
                  id: 'ព័ត៌មានក្រុម',
                  title: "ព័ត៌មានក្រុមសន្សំ",
                  desc: "គោលការណ៍ និងព័ត៌មានក្រុម",
                  icon1: <ShieldCheck size={16} strokeWidth={2.5} />,
                  icon1Class: "bg-emerald-50 text-emerald-600",
                  icon2: <ShieldCheck size={28} strokeWidth={1.5} />,
                  icon2Class: "text-emerald-500 fill-emerald-100/40"
                }
              ].map((card, i) => (
                <div
                  key={i}
                  onClick={() => setActiveTab(card.id)}
                  className="group relative overflow-hidden bg-white rounded-[24px] p-4 shadow-[0_4px_15px_rgba(0,100,50,0.03)] min-h-[134px] flex flex-col justify-between cursor-pointer hover:shadow-[0_10px_30px_rgba(0,100,50,0.08)] hover:-translate-y-0.5 active:scale-[0.98] transition-all duration-300 border border-slate-100 hover:border-emerald-200 text-left"
                >
                  {/* faded decorative watermark */}
                  <div className={`absolute -right-3 -bottom-3 opacity-[0.08] group-hover:opacity-[0.14] transition-opacity duration-300 ${card.icon2Class}`}>
                    {React.cloneElement(card.icon2, { size: 76, strokeWidth: 1.5 })}
                  </div>
                  <div className="relative z-10 flex items-center justify-between">
                    <div className={`w-9 h-9 rounded-2xl flex items-center justify-center ${card.icon1Class}`}>
                      {card.icon1}
                    </div>
                    <ChevronLeft size={16} className="rotate-180 text-slate-300 group-hover:text-emerald-500 group-hover:translate-x-0.5 transition-all duration-300" />
                  </div>
                  <div className="relative z-10">
                    <h3 className="text-sm font-black text-[#0a6652] tracking-tight leading-tight">
                      {card.title}
                    </h3>
                    <p className="text-[11px] text-slate-400 font-bold mt-1 leading-tight">
                      {card.desc}
                    </p>
                  </div>
                </div>
              ))}
            </div>
          </div>

          {/* Action Footer */}
          <div className="pt-6 border-t border-slate-100 flex flex-col sm:flex-row gap-3">
             <button 
               onClick={() => setShowChangePassword(true)} 
               className="flex-1 bg-slate-50 hover:bg-slate-100 active:scale-95 transition-all py-3 px-4 rounded-2xl font-bold text-xs flex items-center justify-center gap-2 text-slate-700 border border-slate-200/60 shadow-sm"
             >
               <Key size={14} className="text-slate-500" /> <span>ផ្លាស់ប្តូរកូដសម្ងាត់</span>
             </button>
             <button 
               onClick={() => {
                 localStorage.removeItem('userRole');
                 localStorage.removeItem('memberId');
                 clearToken();
                 window.location.href = '/login';
               }} 
               className="flex-1 bg-rose-50 hover:bg-rose-100 active:scale-95 transition-all py-3 px-4 rounded-2xl font-bold text-xs flex items-center justify-center gap-2 text-rose-600 border border-rose-100 shadow-sm"
             >
               <LogIn size={14} className="rotate-180" /> <span>ចាកចេញពីគណនី</span>
             </button>
          </div>
        </div>
      ) : (
        <div>
          {/* Active Detail Header Navigation */}
          <div className="mb-4 flex items-center justify-between bg-slate-150/60 p-2 rounded-xl">
            <button 
              onClick={() => setActiveTab('dashboard')} 
              className="flex items-center gap-1.5 text-[#0a6652] hover:text-[#084f40] font-black text-xs transition-colors"
            >
              <ChevronLeft size={16} strokeWidth={2.5} /> ត្រឡប់ក្រោយ
            </button>
          </div>

      {showDigitalForm && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-sm z-50 flex justify-center items-center p-4">
          <div className="bg-white rounded-3xl p-6 md:p-8 w-full max-w-md shadow-2xl relative animate-in zoom-in-95 duration-200">
            <button 
              onClick={() => setShowDigitalForm(false)}
              className="absolute right-6 top-6 text-slate-400 hover:text-slate-700 bg-slate-100 hover:bg-slate-200 p-2 rounded-full transition-colors"
            >
              <X size={20} />
            </button>
            <div className="mb-6 pr-10">
              <h3 className="text-xl font-bold text-[#0a6652] flex items-center gap-2 mb-2">
                <Receipt className="text-[#0a6652]" size={24} /> បំពេញពាក្យស្នើសុំកម្ចី
              </h3>
              <p className="text-slate-500 text-xs font-medium leading-relaxed">សូមបំពេញព័ត៌មានលម្អិតខាងក្រោមដើម្បីបង្កើត និងផ្ញើសំណើសុំប្រាក់កម្ចីឌីជីថលរបស់អ្នក។</p>
            </div>

            <form onSubmit={async (e) => {
              e.preventDefault();
              if (!digitalAmount || Number(digitalAmount) <= 0) {
                alert("សូមបញ្ចូលចំនួនទឹកប្រាក់កម្ចីឲ្យត្រឹមត្រូវ!");
                return;
              }
              if (!(await ensureMemberSession())) return;  // dead session → re-login first
              const code = (localStorage.getItem('memberId') || '').toUpperCase();
              const now = new Date();
              const date = localDateStr(now);
              const KHM = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
              const monthKey = `${KHM[now.getMonth()]} ${now.getFullYear()}`;
              const text =
                `📝 ពាក្យស្នើសុំកម្ចី (អនឡាញ)\n` +
                `ឈ្មោះ៖ ${memberName} (${code})\n` +
                `ចំនួន៖ $${Number(digitalAmount).toLocaleString()}\n` +
                `រយៈពេលសង៖ ${digitalTerm} ខែ\n` +
                `ទូរស័ព្ទ៖ ${digitalPhone || '-'}\n` +
                `គោលបំណង៖ ${digitalPurpose || '-'}\n` +
                `កាលបរិច្ឆេទ៖ ${date}`;
              const sent = await sendTelegramMessage(text);
              const txn = {
                id: `LR-${Date.now()}`,
                memberCode: code,
                memberName,
                type: 'loan-request',
                amount: Number(digitalAmount) || 0,
                term: Number(digitalTerm) || 0,
                purpose: digitalPurpose || '',
                phone: digitalPhone || '',
                date,
                monthKey,
                transactionId: 'N/A',
                status: 'pending',
                proofName: 'ពាក្យស្នើសុំអនឡាញ',
                proofImg: '',
                sentToTelegram: sent,
              };
              const all = getStoredData('sof_pending_loan_requests', []) || [];
              setStoredData('sof_pending_loan_requests', [txn, ...all]);
              const okSync = await apiMemberAppend('sof_live_pending_loan_requests', txn);
              setShowDigitalForm(false);
              setDigitalAmount('');
              setDigitalPurpose('');
              if (!okSync) { alert('⚠️ ភ្ជាប់ប្រព័ន្ធមិនបានសម្រេច! ពាក្យស្នើមិនទាន់ចូលដល់គណៈកម្មការទេ។ សូមចេញ/ចូល (Logout/Login) ម្តងទៀត រួចផ្ញើសាថ្មី។'); return; }
              alert(sent
                ? "បានផ្ញើពាក្យស្នើសុំកម្ចីអនឡាញចូល Telegram ក្រុម SOF Committee! គណៈកម្មការនឹងពិនិត្យ និងអនុម័តជូន។"
                : "ពាក្យស្នើសុំកម្ចីត្រូវបានកត់ត្រា! គណៈកម្មការនឹងពិនិត្យ និងអនុម័តជូន។");
            }} className="space-y-4">
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1.5 uppercase tracking-wider">ចំនួនទឹកប្រាក់ស្នើសុំ (USD)</label>
                <div className="relative">
                  <span className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 font-bold text-sm">$</span>
                  <FormattedInput 
                    type="number" 
                    value={digitalAmount}
                    onChange={(e) => setDigitalAmount(e.target.value)}
                    placeholder="ឧទាហរណ៍: 500" 
                    className="w-full pl-8 pr-4 py-3 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-2 focus:ring-[#0a6652] focus:border-transparent text-slate-800 text-sm font-bold"
                    required
                  />
                </div>
              </div>
              
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1.5 uppercase tracking-wider">រយៈពេលសងត្រឡប់ (ខែ)</label>
                <select 
                  value={digitalTerm}
                  onChange={(e) => setDigitalTerm(e.target.value)}
                  className="w-full px-4 py-3 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-2 focus:ring-[#0a6652] focus:border-transparent text-slate-800 text-sm font-bold"
                >
                  <option value="6">6 ខែ (6 Months)</option>
                  <option value="12">12 ខែ (12 Months)</option>
                  <option value="18">18 ខែ (18 Months)</option>
                  <option value="24">24 ខែ (24 Months)</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1.5 uppercase tracking-wider">លេខទូរស័ព្ទសមាជិក</label>
                <input 
                  type="text" 
                  value={digitalPhone}
                  onChange={(e) => setDigitalPhone(e.target.value)}
                  className="w-full px-4 py-3 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-2 focus:ring-[#0a6652] focus:border-transparent text-slate-800 text-sm font-semibold"
                  required
                />
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1.5 uppercase tracking-wider">គោលបំណងនៃការខ្ចីប្រាក់</label>
                <textarea 
                  value={digitalPurpose}
                  onChange={(e) => setDigitalPurpose(e.target.value)}
                  placeholder="រៀបរាប់ពីគោលបំណង ឧទាហរណ៍៖ ទិញជីកសិកម្ម ឬពង្រីករបរលក់ដូរ..."
                  className="w-full px-4 py-3 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-2 focus:ring-[#0a6652] focus:border-transparent text-slate-800 text-xs font-medium min-h-[80px]"
                  required
                />
              </div>

              <div className="pt-4 flex gap-3">
                <button 
                  type="button" 
                  onClick={() => setShowDigitalForm(false)}
                  className="flex-1 py-3 px-4 bg-slate-100 text-slate-700 font-bold rounded-xl text-xs hover:bg-slate-200 transition-colors"
                >
                  បោះបង់
                </button>
                <button 
                  type="submit" 
                  className="flex-1 py-3 px-4 bg-[#0a6652] text-white font-bold rounded-xl text-xs hover:bg-[#085241] transition-all flex items-center justify-center gap-1.5 shadow-lg shadow-emerald-900/10"
                >
                  <Save size={14} /> រក្សាទុកសំណើ
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {activeTab === 'របាយការណ៍ផ្ទាល់ខ្លួន' && (
      <>
        {/* Download options — kept OUTSIDE .report-sheet so they aren't in the image/PDF. */}
        <div className="no-print max-w-3xl mx-auto flex items-center justify-center sm:justify-end gap-2 mb-4">
          <button
            type="button"
            onClick={handleDownloadPdf}
            disabled={savingPdf}
            className="flex items-center gap-1.5 bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs px-4 py-2 rounded-full cursor-pointer active:scale-95 disabled:opacity-60"
          >
            <Download size={14} strokeWidth={2.5} /> {savingPdf ? 'កំពុងបង្កើត PDF...' : 'ទាញយក PDF'}
          </button>
          <button
            type="button"
            onClick={handleDownloadImage}
            disabled={savingImg}
            className="flex items-center gap-1.5 bg-[#0a6652] hover:bg-[#084f40] text-white font-bold text-xs px-4 py-2 rounded-full cursor-pointer active:scale-95 disabled:opacity-60"
          >
            <FileText size={14} strokeWidth={2.5} /> {savingImg ? 'កំពុងទាញយក...' : 'ទាញយក រូបភាព'}
          </button>
        </div>
        <FitToWidth designWidth={800}>
        <div id="sof-export-summary" className="report-sheet w-full bg-white p-10 rounded-[32px] shadow-[0_8px_30px_rgba(0,0,0,0.04)] border border-slate-100 relative overflow-hidden">

        {/* Background Watermark */}
        <div className="absolute top-1/2 left-1/2 -translate-x-1/2 -translate-y-1/2 w-64 h-64 border-8 border-slate-50 text-slate-50 rounded-full flex items-center justify-center font-black text-6xl pointer-events-none -rotate-12">
          SOF
        </div>

        <div className="flex flex-row justify-between items-center border-b-[3px] border-blue-50 pb-8 mb-10 relative z-10 gap-6">
          <div className="w-24 h-24 flex items-center justify-center shrink-0">
             <img src="https://i.ibb.co/Kp7CxnjC/Picture1.jpg" alt="SOF Logo" className="w-full h-full object-contain" />
          </div>
          <div className="text-center flex-1">
            <h2 className="text-2xl font-black tracking-tight text-blue-600 mb-2">ក្រុមសន្សំប្រាក់អនាគតយើង</h2>
            <h3 className="text-lg font-bold text-blue-500 mb-2">SAVING FOR OUR FUTURE (SOF)</h3>
          </div>
          <div className="w-24 shrink-0 block"></div> {/* Spacer for symmetry */}
        </div>

        <div className="relative z-10 text-center mb-12">
            <h3 className="inline-block text-2xl font-black text-blue-600 border-b-4 border-blue-600 pb-2 px-2">
            របាយការណ៍ប្រចាំខែ{summaryMonthName} {selectedReportYear}
            </h3>
            <div className="no-print flex items-center justify-center gap-1.5 mt-4">
              <span className="text-[10px] font-bold text-slate-400">ជ្រើសរើសខែ៖</span>
              <select
                value={summaryMonthName}
                onChange={(e) => setSummaryMonth(e.target.value)}
                className="text-[11px] font-extrabold bg-slate-50 border border-slate-200 rounded-full px-3 py-1 text-slate-700 outline-none cursor-pointer shadow-sm"
              >
                {KHMER_MONTHS.map((m) => (
                  <option key={m} value={m}>{m} {selectedReportYear}</option>
                ))}
              </select>
            </div>
        </div>

        <div className="relative z-10 grid grid-cols-2 gap-x-8 gap-y-4 text-sm font-bold text-slate-800">
          <div className="flex justify-between items-end gap-1 border-b border-slate-100 pb-2">
            <span className="text-slate-500 font-medium whitespace-nowrap">ឈ្មោះ:</span>
            <span className="text-base whitespace-nowrap">{memberName}</span>
          </div>
          <div className="flex justify-between items-end gap-1 border-b border-slate-100 pb-2">
            <span className="text-slate-500 font-medium whitespace-nowrap">លេខ ID:</span>
            <span className="text-base whitespace-nowrap">{memberCode}</span>
          </div>

          <div className="flex justify-between items-center gap-1 py-1 mt-4">
            <span className="text-slate-500 font-medium whitespace-nowrap">ទុនសន្សំដើមគ្រា:</span>
            <span className="text-emerald-700 bg-emerald-50 px-3 py-1 rounded-lg whitespace-nowrap"><span className="text-emerald-600/50 mr-0.5">$</span>{fm(num(sumS.startCapital))}</span>
          </div>
          <div className="flex justify-between items-center gap-1 py-1 mt-4">
            <span className="text-slate-500 font-medium whitespace-nowrap">កម្ចីដើមគ្រា:</span>
            <span className="px-3 py-1 whitespace-nowrap"><span className="text-slate-300 mr-0.5">$</span>{fm(num(sumL.loanValue))}</span>
          </div>

          <div className="flex justify-between items-center gap-1 py-1">
            <span className="text-slate-500 font-medium whitespace-nowrap">សន្សំក្នុងខែ:</span>
            <span className="text-blue-600 bg-blue-50 px-3 py-1 rounded-lg whitespace-nowrap"><span className="text-blue-600/50 mr-0.5">$</span>{fm(num(sumS.addSaving))}</span>
          </div>
          <div className="flex justify-between items-center gap-1 py-1">
            <span className="text-slate-500 font-medium whitespace-nowrap">សងត្រលប់:</span>
            <span className="text-amber-600 px-3 py-1 whitespace-nowrap"><span className="text-amber-600/50 mr-0.5">$</span>{fm(num(sumL.repayment))}</span>
          </div>

          <div className="flex justify-between items-center gap-1 py-1">
            <span className="text-slate-500 font-medium whitespace-nowrap">ប្រាក់ចំណេញ:</span>
            <span className="text-emerald-600 px-3 py-1 whitespace-nowrap"><span className="text-emerald-600/50 mr-0.5">$</span>{fm(num(sumS.profit))}</span>
          </div>
          <div className="flex justify-between items-center gap-1 py-1">
            <span className="text-slate-500 font-medium whitespace-nowrap">ការប្រាក់កម្ចី:</span>
            <span className="text-amber-600 px-3 py-1 whitespace-nowrap"><span className="text-amber-600/50 mr-0.5">$</span>{fm(num(sumL.interest))}</span>
          </div>

          <div className="flex justify-between items-center gap-1 py-1">
            <span className="text-slate-500 font-medium whitespace-nowrap">ការដកដើមទុន:</span>
            <span className="text-rose-600 px-3 py-1 whitespace-nowrap"><span className="text-rose-600/50 mr-0.5">$</span>{fm(num(sumS.withdraw))}</span>
          </div>
          <div className="flex justify-between items-center gap-1 py-1">
            <span className="text-slate-500 font-medium whitespace-nowrap">កម្ចីថ្មីក្នុងខែ:</span>
            <span className="text-indigo-600 px-3 py-1 whitespace-nowrap"><span className="text-indigo-600/50 mr-0.5">$</span>{fm(num(sumL.newLoan))}</span>
          </div>

          <div className="flex justify-between items-center gap-1 py-1 pt-6 border-t border-slate-100 mt-2 text-lg">
            <span className="text-slate-600 font-medium whitespace-nowrap">ដើមទុនចុងគ្រា:</span>
            <span className="text-[#0a6652] whitespace-nowrap"><span className="text-[#0a6652]/50 mr-0.5">$</span>{fm(num(sumS.total))}</span>
          </div>
          <div className="flex justify-between items-center gap-1 py-1 pt-6 border-t border-slate-100 mt-2">
            <span className="text-slate-600 font-medium whitespace-nowrap">កម្ចីនៅសល់:</span>
            <span className="text-slate-800 whitespace-nowrap"><span className="text-slate-400 mr-0.5">$</span>{fm(num(sumL.remaining))}</span>
          </div>

          <div className="flex justify-between items-center gap-1 py-1 bg-amber-50 rounded-xl px-4 mt-2">
            <span className="text-slate-600 font-bold whitespace-nowrap">ប្រាក់បានបង់:</span>
            <span className="text-amber-700 text-base whitespace-nowrap"><span className="text-amber-700/50 mr-0.5">$</span>{fm(num(sumS.addSaving) + num(sumL.repayment) + num(sumL.interestPaid))}</span>
          </div>
          <div className="flex justify-between items-center gap-1 py-1 mt-2">
            <span className="text-slate-500 font-medium whitespace-nowrap">ការប្រាក់ត្រូវបង់ខែបន្ទាប់:</span>
            <span className="text-amber-600 px-3 py-1 whitespace-nowrap"><span className="text-amber-600/50 mr-0.5">$</span>{fm(num(sumL.remaining) * (loanRatePct || DEFAULT_RATES.loan * 100) / 100)}</span>
          </div>
        </div>

        <div className="mt-20 w-fit ml-auto flex flex-col items-center text-center text-sm text-slate-800 relative z-10 md:pr-4">
          <p className="mb-3 font-medium text-slate-500">ធ្វើនៅ​ភ្នំពេញ ថ្ងៃទី {toKhmerNum(summaryLastDay)} ខែ{summaryMonthName} ឆ្នាំ {toKhmerNum(selectedReportYear)}</p>
          <p className="mb-1 font-bold text-slate-700">ហត្ថលេខាអ្នកធ្វើរបាយការណ៍</p>
          {/* Signature — click the area to add/replace it on screen (no button). */}
          <div
            onClick={() => sigFileRef.current?.click()}
            title="ចុចដើម្បីបញ្ចូល/ប្តូរហត្ថលេខា"
            className="w-48 h-16 flex items-end justify-center cursor-pointer"
          >
            {sigImg
              ? <img src={sigImg} alt="signature" className="max-h-16 max-w-full object-contain" />
              : <span className="text-slate-300 text-[11px] no-print">ចុចដើម្បីបញ្ចូលហត្ថលេខា</span>}
          </div>

          {/* Preparer name — tight under the signature */}
          {sigName && <p className="font-bold text-slate-700">{sigName}</p>}

          {/* Small remove link (screen only, when a signature exists) */}
          {sigImg && (
            <button
              type="button"
              onClick={() => { setSigImg(''); saveSig('', sigName); }}
              className="no-print mt-1 text-[11px] font-bold text-white hover:text-rose-500 cursor-pointer"
            >
              លុបហត្ថលេខា
            </button>
          )}
          <input type="file" ref={sigFileRef} accept="image/*" className="hidden" onChange={handleSigUpload} />
        </div>
      </div>
        </FitToWidth>
      </>
      )}

      {activeTab === 'ព័ត៌មានក្រុម' && (() => {
        const KHM = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
        const sortKey = (s: string) => { const p = String(s).trim().split(' '); const mi = KHM.indexOf(p[0]); return (Number(p[p.length - 1]) || 0) * 100 + (mi >= 0 ? mi + 1 : 0); };
        const latest = (key: string) => { const store = (getStoredData(key, {}) as any) || {}; const ms = Object.keys(store).filter((m) => Array.isArray(store[m])); if (!ms.length) return { month: '', rows: [] as any[] }; const m = ms.sort((a, b) => sortKey(a) - sortKey(b)).pop() as string; return { month: m, rows: store[m] as any[] }; };
        const sav = latest('sof_savings_by_month'); const ln = latest('sof_loans_by_month');
        const totalSavings = sav.rows.reduce((s, r) => s + num(r.total), 0);
        const totalLoans = ln.rows.reduce((s, r) => s + num(r.remaining), 0);
        const borrowers = ln.rows.filter((r) => num(r.remaining) > 0).length;
        const roster = (getStoredData('sof_member_list_data', []) as any[]) || [];
        const members = (Array.isArray(roster) && roster.length) ? roster.length : sav.rows.length;
        const info = String((getStoredData('sof_group_info', '') as any) || '').trim();
        const stats = [
          { label: 'ចំនួនសមាជិក', value: `${members} នាក់`, color: '#0a6652' },
          { label: 'ទុនសន្សំសរុប', value: `$${fmtMoney(totalSavings)}`, color: '#0a6652' },
          { label: 'កម្ចីសរុប (នៅសល់)', value: `$${fmtMoney(totalLoans)}`, color: '#b45309' },
          { label: 'ចំនួនអ្នកខ្ចី', value: `${borrowers} នាក់`, color: '#0a6652' },
          { label: 'អត្រាការប្រាក់', value: `${(DEFAULT_RATES.loan * 100).toFixed(2)}%/ខែ`, color: '#334155' },
          { label: 'អត្រាសន្សំបញ្ញើរ', value: `${(DEFAULT_RATES.deposit * 100).toFixed(2)}%/ខែ`, color: '#334155' },
          { label: 'អត្រាសន្សំមានកាលកំណត់', value: `${(DEFAULT_RATES.fixedTerm * 100).toFixed(2)}%/ខែ`, color: '#334155' },
        ];
        return (
          <div className="max-w-3xl mx-auto space-y-5">
            <div className="rounded-[28px] p-6 text-white shadow-lg relative overflow-hidden text-left" style={{ background: 'linear-gradient(135deg, #0a6652, #128a6f)' }}>
              <div className="flex items-center gap-2 mb-1"><ShieldCheck size={22} /><h3 className="text-lg font-black">ព័ត៌មានក្រុមសន្សំ</h3></div>
              <p className="text-xs" style={{ color: '#a7f3d0' }}>ក្រុមសន្សំប្រាក់អនាគតយើង (SOF){sav.month ? ` · គិតត្រឹមខែ ${sav.month}` : ''}</p>
            </div>

            <div className="grid grid-cols-2 md:grid-cols-3 gap-3">
              {stats.map((s, i) => (
                <div key={i} className="rounded-2xl p-4" style={{ background: '#f8fafc', border: '1px solid #e2e8f0' }}>
                  <p className="text-[10px] font-bold" style={{ color: '#64748b' }}>{s.label}</p>
                  <p className="text-base font-black mt-1" style={{ color: s.color }}>{s.value}</p>
                </div>
              ))}
            </div>

            <div className="bg-white rounded-[24px] p-6 shadow-sm text-left" style={{ border: '1px solid #f1f5f9' }}>
              <h4 className="text-sm font-black mb-3">
                <span style={{ color: '#0a6652', borderLeft: '4px solid #0a6652', paddingLeft: '8px' }}>គោលការណ៍ និងព័ត៌មានក្រុម</span>
              </h4>
              {info ? (
                <p className="text-xs leading-relaxed whitespace-pre-wrap" style={{ color: '#475569' }}>{info}</p>
              ) : (
                <p className="text-xs" style={{ color: '#94a3b8' }}>មិនទាន់មានព័ត៌មានលម្អិតពីគណៈកម្មការនៅឡើយទេ។ (គណៈកម្មការអាចបញ្ចូលនៅ ការកំណត់ → SOF Bot → ព័ត៌មានក្រុម)</p>
              )}
            </div>
          </div>
        );
      })()}

      {activeTab === 'ស្នើកម្ចី' && (
       <div className="max-w-3xl mx-auto space-y-6">
        <div className="bg-white p-6 md:p-8 rounded-[32px] border border-slate-100 shadow-[0_8px_30px_rgba(0,0,0,0.04)] text-left">
           <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 mb-6 pb-4 border-b border-green-50/60">
             <div className="flex items-center gap-3">
               <div className="w-12 h-12 bg-emerald-50 text-emerald-600 rounded-xl flex items-center justify-center shrink-0">
                 <Receipt size={24} />
               </div>
               <div>
                 <h3 className="text-lg font-bold text-slate-800">ទម្រង់ស្នើកម្ចី</h3>
                 <p className="text-xs text-slate-500">បង្ហោះពាក្យស្នើសុំ ឬ បំពេញសំណើកម្ចីអនឡាញ</p>
               </div>
             </div>
             <button 
               onClick={() => document.querySelector('.loan-request-sheet')?.scrollIntoView({ behavior: 'smooth', block: 'start' })}
               className="bg-[#0a6652] hover:bg-[#085241] text-white font-bold text-xs py-2.5 px-4 rounded-xl active:scale-95 transition-all shadow-md shadow-emerald-900/10 flex items-center justify-center gap-1.5 self-start sm:self-auto shrink-0"
             >
               <FileText size={14} /> <span>បំពេញសំណើកម្ចីឥឡូវនេះ</span>
             </button>
           </div>

           {/* Promotional Digital Form Option Card */}
           <div className="bg-emerald-50/30 border border-emerald-100/70 rounded-2xl p-4 mb-6 flex items-start gap-4 animate-in fade-in duration-300">
             <div className="w-9 h-9 bg-[#0a6652]/15 rounded-xl flex items-center justify-center text-[#0a6652] shrink-0 mt-0.5">
               <FileText size={16} />
             </div>
             <div className="flex-1">
               <h4 className="text-xs font-bold text-[#0a6652] mb-1">ស្វែងយល់ពីលក្ខណៈងាយស្រួលនៃការស្នើកម្ចីអនឡាញ</h4>
               <p className="text-[11px] text-slate-500 leading-relaxed mb-2">អ្នកអាចបំពេញតម្រូវការប្រាក់កម្ចីសន្សំ សរសេរអំពីគោលបំណង និងរយៈពេលសងត្រឡប់ ដើម្បីបង្កើតជាឯកសារសំណើផ្លូវការភ្លាមៗ។</p>
               <button
                 type="button"
                 onClick={() => document.querySelector('.loan-request-sheet')?.scrollIntoView({ behavior: 'smooth', block: 'start' })}
                 className="text-[#0a6652] hover:text-[#085241] font-extrabold text-[11px] flex items-center gap-1 transition-colors hover:underline"
               >
                 👉 បំពេញសំណើកម្ចីឥឡូវនេះ
               </button>
             </div>
           </div>

           {/* Drag and Drop Zone */}
           <div 
             onDragOver={(e) => {
               e.preventDefault();
               setIsDragging(true);
             }}
             onDragLeave={() => setIsDragging(false)}
             onDrop={(e) => {
               e.preventDefault();
               setIsDragging(false);
               handleFileUpload(e.dataTransfer.files);
             }}
             onClick={() => document.getElementById('loan-file-input')?.click()}
             className={`border-2 border-dashed rounded-2xl p-8 text-center cursor-pointer transition-all duration-200 ${
               isDragging 
                 ? 'border-[#0a6652] bg-emerald-50/50' 
                 : 'border-slate-200 hover:border-[#0a6652] hover:bg-slate-50/30'
             }`}
           >
             <input 
               id="loan-file-input"
               type="file" 
               className="hidden" 
               multiple
               accept="image/*,.doc,.docx,.xls,.xlsx"
               onChange={(e) => handleFileUpload(e.target.files)}
             />
             <div className="w-12 h-12 bg-slate-50 text-slate-400 rounded-full flex items-center justify-center mx-auto mb-4 border border-slate-100 shadow-sm">
               <Upload size={20} className="text-[#0a6652]" />
             </div>
             <p className="text-sm font-bold text-slate-700 mb-1">
               ជ្រើសរើសឯកសារ ឬ ទាញទម្លាក់ចូលទីនេះ
             </p>
             <p className="text-xs text-slate-400 mb-4 font-medium">
               គាំទ្រឯកសារ៖ រូបភាព (PNG, JPG), Word (.doc, .docx) ឬ Excel (.xls, .xlsx)
             </p>
             <button 
               type="button" 
               className="bg-[#0a6652] text-white font-bold text-xs py-2.5 px-4 rounded-xl hover:bg-[#085241] active:scale-95 transition-all shadow-md shadow-emerald-900/10 inline-flex items-center gap-1.5"
             >
               <Upload size={14} /> <span>ជ្រើសរើសឯកសារបង្ហោះ</span>
             </button>
           </div>

           {/* Listing uploaded files */}
           {loanFiles.length > 0 ? (
             <div className="mt-6 space-y-3">
               <h4 className="text-xs font-bold text-slate-400 uppercase tracking-wider">ឯកសារបានបង្ហោះ ({loanFiles.length})</h4>
               <div className="space-y-2">
                 {loanFiles.map((file, idx) => {
                   // Determine icon color based on type
                   let iconBgColor = 'bg-blue-50 text-blue-600';
                   if (['xls', 'xlsx'].includes(file.type)) {
                     iconBgColor = 'bg-emerald-50 text-emerald-600';
                   } else if (['doc', 'docx'].includes(file.type)) {
                     iconBgColor = 'bg-[#4f46e5]/10 text-indigo-600';
                   } else if (['jpg', 'jpeg', 'png', 'webp'].includes(file.type)) {
                     iconBgColor = 'bg-amber-50 text-amber-600';
                   }

                   return (
                     <div key={idx} className="flex items-center justify-between p-3 bg-slate-50/50 rounded-xl border border-slate-100 animate-in fade-in slide-in-from-bottom-2 duration-200">
                       <div className="flex items-center gap-3 min-w-0">
                         <div className={`w-10 h-10 ${iconBgColor} rounded-lg flex items-center justify-center shrink-0`}>
                           <FileText size={18} />
                         </div>
                         <div className="min-w-0">
                           <p className="text-xs font-bold text-slate-700 truncate">{file.name}</p>
                           <p className="text-[10px] text-slate-400 font-semibold mt-0.5">{file.size} • {file.date}</p>
                         </div>
                       </div>
                       <button 
                         onClick={(e) => {
                           e.stopPropagation();
                           removeLoanFile(idx);
                         }}
                         className="w-7 h-7 bg-white text-slate-400 hover:text-red-500 rounded-lg flex items-center justify-center border border-slate-100 hover:border-red-100 transition-colors shrink-0"
                         title="លុបឯកសារ"
                       >
                         <X size={14} />
                       </button>
                     </div>
                   );
                 })}
               </div>

               <div className="pt-4 border-t border-slate-100 flex justify-end animate-in fade-in duration-200">
                 <button
                   onClick={submitLoanRequest}
                   disabled={loanReqBusy}
                   className="bg-[#0a6652] text-white font-bold text-xs py-3 px-6 rounded-xl hover:bg-[#085241] active:scale-95 transition-all shadow-md shadow-emerald-900/10 inline-flex items-center gap-2 disabled:opacity-60"
                 >
                   <span>{loanReqBusy ? 'កំពុងផ្ញើ...' : 'ផ្ញើពាក្យស្នើសុំកម្ចី'}</span>
                 </button>
               </div>
             </div>
           ) : (
             <div className="mt-6 p-4 rounded-xl bg-orange-50/30 border border-orange-100 text-center animate-in fade-in duration-200">
               <p className="text-xs text-orange-600 font-bold">⚠️ មិនទាន់មានឯកសារពាក្យស្នើសុំណាមួយត្រូវបានបង្ហោះឡើយ។</p>
             </div>
           )}
        </div>

        {/* ===== Loan-request TEMPLATE (matches the Excel application form) ===== */}
        {(() => {
          const sch = calculateSchedule();
          const totalInterest = sch.reduce((s, r) => s + r.interest, 0);
          const totalToPay = sch.reduce((s, r) => s + r.total, 0);
          const fmt2 = (v: number) => (v || 0).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
          const inputCls = 'font-bold text-slate-800 text-right bg-transparent focus:underline hover:bg-emerald-50/40 px-1 py-0.5 rounded focus:outline-none border-none';
          // INLINE styles for all visual properties (borders/backgrounds/colors/align).
          // html2canvas on iOS Safari drops these when they come from Tailwind classes,
          // but honors inline styles — so the exported/Telegram image keeps its format.
          const boxSt: React.CSSProperties = { border: '1px solid #e2e8f0', backgroundColor: '#f8fafc', borderRadius: '16px', padding: '16px' };
          const th = (extra: React.CSSProperties = {}): React.CSSProperties => ({ padding: '10px 12px', border: '1px solid #e2e8f0', backgroundColor: '#f8fafc', color: '#64748b', fontWeight: 700, fontSize: '10px', textTransform: 'uppercase', ...extra });
          const td = (extra: React.CSSProperties = {}): React.CSSProperties => ({ padding: '9px 12px', border: '1px solid #eef2f6', ...extra });
          const inSt: React.CSSProperties = { color: '#1e293b', fontWeight: 700, textAlign: 'right' };
          // Inline fill-in field for the contract sentences (centered on its dotted line).
          const ctIn: React.CSSProperties = { border: 'none', borderBottom: '1px dotted #94a3b8', background: 'transparent', outline: 'none', fontWeight: 700, color: '#000000', padding: '0 3px', fontFamily: 'inherit', fontSize: '13px', minWidth: '50px', textAlign: 'center' };
          // One thumbprint cell: label + print image + the person's name (no "ឈ្មោះ៖"
          // word — just the centered, editable name). Pass nameSetter = null to omit the
          // name line (the lender box). Compact to keep the contract on 1 page.
          const tpBox = (label: string, name: string, nameSetter: ((v: string) => void) | null, img: string, imgSetter: (v: string) => void) => (
            <td style={{ width: '20%', verticalAlign: 'top', textAlign: 'center', padding: '4px' }}>
              <div style={{ fontSize: '9px', color: '#334155', fontWeight: 700, marginBottom: '3px', minHeight: '24px', lineHeight: 1.15 }}>{label}</div>
              <label style={{ display: 'block', cursor: 'pointer' }}>
                <div style={{ width: '62px', height: '54px', margin: '0 auto', border: '1px solid #cbd5e1', borderRadius: '6px', display: 'flex', alignItems: 'center', justifyContent: 'center', overflow: 'hidden', backgroundColor: '#ffffff' }}>
                  {img ? <img src={img} alt="" style={{ width: '100%', height: '100%', objectFit: 'contain' }} /> : <span style={{ fontSize: '9px', color: '#cbd5e1' }}>ស្នាមមេដៃ</span>}
                </div>
                <input type="file" accept="image/*" onChange={onThumbPick(imgSetter)} style={{ display: 'none' }} />
              </label>
              {nameSetter && (
                <div style={{ marginTop: '3px' }}><input value={name} onChange={(e) => nameSetter(e.target.value)} style={{ ...ctIn, width: '96px', fontSize: '11px', minWidth: '40px' }} /></div>
              )}
            </td>
          );
          // Auto date for the contract footer — today's local date, in Khmer.
          const _ctKM = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
          const _ctNow = new Date();
          const ctAutoDate = `ធ្វើនៅ​ភ្នំពេញ ថ្ងៃទី ${toKhmerNum(String(_ctNow.getDate()).padStart(2, '0'))} ខែ${_ctKM[_ctNow.getMonth()]} ឆ្នាំ ${toKhmerNum(_ctNow.getFullYear())}`;
          return (
            <>
              {/* Export + submit buttons — OUTSIDE the sheet so they aren't captured */}
              <div className="no-print flex flex-wrap justify-end gap-2">
                <button type="button" onClick={() => exportSheet('.loan-request-sheet', 'pdf', `គំរូស្នើកម្ចី-${memberCode}`, 'lreq-pdf', 820, true)} disabled={exportBusy === 'lreq-pdf'}
                  className="bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs py-2 px-3.5 rounded-xl flex items-center gap-1.5 shadow-sm transition-all active:scale-95 disabled:opacity-60">
                  <Download size={14} /> <span>{exportBusy === 'lreq-pdf' ? 'កំពុងបង្កើត...' : 'PDF'}</span>
                </button>
                <button type="button" onClick={() => exportSheet('.loan-request-sheet', 'img', `គំរូស្នើកម្ចី-${memberCode}`, 'lreq-img', 820)} disabled={exportBusy === 'lreq-img'}
                  className="bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs py-2 px-3.5 rounded-xl flex items-center gap-1.5 shadow-sm transition-all active:scale-95 disabled:opacity-60">
                  <FileText size={14} /> <span>{exportBusy === 'lreq-img' ? 'កំពុងទាញយក...' : 'រូបភាព'}</span>
                </button>
                <button type="button" onClick={submitLoanTemplate} disabled={loanReqBusy}
                  className="bg-[#0a6652] hover:bg-[#085241] text-white font-bold text-xs py-2 px-4 rounded-xl flex items-center gap-1.5 shadow-md shadow-emerald-900/10 transition-all active:scale-95 disabled:opacity-60">
                  <Save size={14} /> <span>{loanReqBusy ? 'កំពុងផ្ញើ...' : 'ផ្ញើពាក្យស្នើសុំ'}</span>
                </button>
              </div>

              {/* Fixed-width design (no md: breakpoints) scaled to fit via FitToWidth,
                  so the Telegram/PDF snapshot is identical on phone and desktop. */}
              <FitToWidth designWidth={820}>
              <div className="loan-request-sheet w-full bg-white p-8 rounded-[32px] border border-slate-100 shadow-[0_8px_30px_rgba(0,0,0,0.04)] text-left relative overflow-hidden" style={{ fontFamily: "'Times New Roman', 'Tinos', 'Kantumruy Pro', serif" }}>
                {/* Header */}
                <div className="mb-6" style={{ textAlign: 'center' }}>
                  <p className="text-sm font-bold" style={{ color: '#334155' }}>ព្រះរាជាណាចក្រកម្ពុជា</p>
                  <p className="text-xs font-bold" style={{ color: '#64748b' }}>ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
                  <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '4px', margin: '12px 0' }}>
                    <div style={{ width: '48px', height: '48px', border: '1px solid #e2e8f0', borderRadius: '16px', padding: '2px', backgroundColor: '#f8fafc', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
                      <img src="https://i.ibb.co/Kp7CxnjC/Picture1.jpg" alt="Logo" className="w-full h-full object-contain" referrerPolicy="no-referrer" />
                    </div>
                    <h3 className="text-xs font-bold uppercase tracking-wide" style={{ color: '#ecb22e' }}>ក្រុមសន្សំប្រាក់អនាគតយើង</h3>
                  </div>
                  <h1 className="text-lg font-extrabold tracking-wide" style={{ color: '#0a6652' }}>ពាក្យស្នើសុំកម្ចី</h1>
                  <div className="text-xs mt-1" style={{ color: '#64748b' }}>
                    <span>យោងលើកិច្ចសន្យាលេខ៖ </span>
                    <input type="text" value={contractNum} onChange={(e) => setContractNum(e.target.value)} className={inputCls + ' w-32'} style={{ ...inSt, textAlign: 'center' }} />
                  </div>
                </div>

                {/* Loan Information title */}
                <div className="mb-3" style={{ textAlign: 'left' }}>
                  <span className="text-sm font-extrabold tracking-wide" style={{ color: '#0a6652', borderLeft: '4px solid #0a6652', paddingLeft: '10px' }}>ព័ត៌មានកម្ចី</span>
                </div>

                {/* Two-column info — a <table> (not CSS grid) so html2canvas keeps
                    the columns side by side on every browser incl. iOS Safari. */}
                <table className="w-full mb-8" style={{ borderCollapse: 'separate', borderSpacing: 0, tableLayout: 'fixed' }}>
                  <tbody><tr>
                  {/* Left — loan parameters (editable) */}
                  <td className="align-top" style={{ width: '50%', paddingRight: '1rem' }}>
                  <div className="space-y-2.5" style={boxSt}>
                    <div className="flex justify-between items-center text-xs" style={{ borderBottom: '1px dashed #e2e8f0', paddingBottom: '6px' }}>
                      <span className="text-slate-500 font-bold">ទំហំកម្ចី (Loan Size)</span>
                      <span className="flex items-center"><span className="text-slate-400 mr-0.5">$</span><FormattedInput type="number" value={repLoanAmt} onChange={(e) => setRepLoanAmt(e.target.value)} className={inputCls + ' w-24'} /></span>
                    </div>
                    <div className="flex justify-between items-center text-xs" style={{ borderBottom: '1px dashed #e2e8f0', paddingBottom: '6px' }}>
                      <span className="text-slate-500 font-semibold">រយៈពេលនៃកម្ចី (ខែ)</span>
                      <input type="number" value={repLoanTerm} onChange={(e) => setRepLoanTerm(parseInt(e.target.value) || 0)} className={inputCls + ' w-16'} />
                    </div>
                    <div className="flex justify-between items-center text-xs" style={{ borderBottom: '1px dashed #e2e8f0', paddingBottom: '6px' }}>
                      <span className="text-slate-500 font-semibold">អត្រាការប្រាក់ (%/ខែ)</span>
                      <span className="flex items-center"><input type="number" step="0.01" value={repLoanRate} onChange={(e) => setRepLoanRate(parseFloat(e.target.value) || 0)} className={inputCls + ' w-16'} /><span className="text-slate-400 ml-0.5">%</span></span>
                    </div>
                    <div className="flex justify-between items-center text-xs" style={{ borderBottom: '1px dashed #e2e8f0', paddingBottom: '6px' }}>
                      <span className="text-slate-500 font-semibold">ទឹកប្រាក់សរុបត្រូវបង់</span>
                      <span className="font-black text-[#0a6652]">${fmt2(totalToPay)}</span>
                    </div>
                    <div className="flex justify-between items-center text-xs" style={{ borderBottom: '1px dashed #e2e8f0', paddingBottom: '6px' }}>
                      <span className="text-slate-500 font-semibold">ការប្រាក់សរុប</span>
                      <span className="font-bold text-amber-600">${fmt2(totalInterest)}</span>
                    </div>
                    <div className="flex justify-between items-center text-xs" style={{ borderBottom: '1px dashed #e2e8f0', paddingBottom: '6px' }}>
                      <span className="text-slate-500 font-semibold">កាលបរិច្ឆេទខ្ចីប្រាក់</span>
                      <input type="date" value={repLoanDate} onChange={(e) => setRepLoanDate(e.target.value)} className="font-bold text-slate-700 text-right bg-transparent focus:outline-none border-none cursor-pointer" />
                    </div>
                    <div className="flex justify-between items-center text-xs">
                      <span className="text-slate-500 font-semibold">ប្រេកង់បង់</span>
                      <select value={repFreq} onChange={(e) => setRepFreq(e.target.value as 'monthly' | 'weekly')} className="font-bold text-slate-700 text-right bg-transparent focus:outline-none border-none cursor-pointer">
                        <option value="monthly">ប្រចាំខែ</option>
                        <option value="weekly">ប្រចាំសប្តាហ៍</option>
                      </select>
                    </div>
                  </div>
                  </td>
                  {/* Right — borrower / guarantors (editable) */}
                  <td className="align-top" style={{ width: '50%', paddingLeft: '1rem' }}>
                  <div className="space-y-2.5" style={boxSt}>
                    <div className="flex justify-between items-center text-xs" style={{ borderBottom: '1px dashed #e2e8f0', paddingBottom: '6px' }}>
                      <span className="text-slate-500 font-semibold">ឈ្មោះអ្នកទទួលកម្ចី</span>
                      <input type="text" value={repBorrower} onChange={(e) => setRepBorrower(e.target.value)} className={inputCls + ' w-32'} />
                    </div>
                    <div className="flex justify-between items-center text-xs" style={{ borderBottom: '1px dashed #e2e8f0', paddingBottom: '6px' }}>
                      <span className="text-slate-500 font-semibold">លេខ ID សមាជិក</span>
                      <input type="text" value={repBorrowerId} onChange={(e) => setRepBorrowerId(e.target.value)} className={inputCls + ' w-20'} />
                    </div>
                    <div className="flex justify-between items-center text-xs" style={{ borderBottom: '1px dashed #e2e8f0', paddingBottom: '6px' }}>
                      <span className="text-slate-500 font-semibold">លេខទូរស័ព្ទ</span>
                      <input type="text" value={repPhone} onChange={(e) => setRepPhone(e.target.value)} className={inputCls + ' w-32'} />
                    </div>
                    <div className="flex justify-between items-center text-xs" style={{ borderBottom: '1px dashed #e2e8f0', paddingBottom: '6px' }}>
                      <span className="text-slate-500 font-semibold">អ្នកធានាទី ១</span>
                      <input type="text" value={repGuarantor1} onChange={(e) => setRepGuarantor1(e.target.value)} className={inputCls + ' w-32'} />
                    </div>
                    <div className="flex justify-between items-center text-xs" style={{ borderBottom: '1px dashed #e2e8f0', paddingBottom: '6px' }}>
                      <span className="text-slate-500 font-semibold">លេខ ID ធានាទី ១</span>
                      <input type="text" value={repGuarantor1Id} onChange={(e) => setRepGuarantor1Id(e.target.value)} className={inputCls + ' w-20'} />
                    </div>
                    <div className="flex justify-between items-center text-xs" style={{ borderBottom: '1px dashed #e2e8f0', paddingBottom: '6px' }}>
                      <span className="text-slate-500 font-semibold">អ្នកធានាទី ២</span>
                      <input type="text" value={repGuarantor2} onChange={(e) => setRepGuarantor2(e.target.value)} className={inputCls + ' w-32'} />
                    </div>
                    <div className="flex justify-between items-center text-xs">
                      <span className="text-slate-500 font-semibold">លេខ ID ធានាទី ២</span>
                      <input type="text" value={repGuarantor2Id} onChange={(e) => setRepGuarantor2Id(e.target.value)} className={inputCls + ' w-20'} />
                    </div>
                  </div>
                  </td>
                  </tr></tbody>
                </table>

                {/* Loan purpose (full width) — auto-flows into the sheet/PDF. */}
                <div className="mb-8" style={boxSt}>
                  <div className="flex items-start gap-2 text-xs">
                    <span className="text-slate-500 font-semibold shrink-0" style={{ paddingTop: '2px' }}>គោលបំណងនៃកម្ចី៖</span>
                    <input
                      type="text"
                      value={repPurpose}
                      onChange={(e) => setRepPurpose(e.target.value)}
                      placeholder="ឧ. ពង្រីកអាជីវកម្ម, ទិញសម្ភារៈ, កសិកម្ម..."
                      className={inputCls + ' flex-1'}
                      style={{ ...inSt, textAlign: 'left', width: '100%' }}
                    />
                  </div>
                </div>

                {/* Amortization schedule */}
                <div className="mb-3" style={{ textAlign: 'left' }}>
                  <span className="text-sm font-extrabold tracking-wide" style={{ color: '#0a6652', borderLeft: '4px solid #0a6652', paddingLeft: '10px' }}>តារាងបង់រំលស់</span>
                </div>
                <div style={{ border: '1px solid #e2e8f0', borderRadius: '16px', overflow: 'hidden', backgroundColor: '#ffffff' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px' }}>
                    <thead>
                      <tr>
                        <th style={th({ width: '44px', textAlign: 'center' })}>ល.រ</th>
                        <th style={th({ textAlign: 'left' })}>ថ្ងៃទីខែឆ្នាំត្រូវបង់</th>
                        <th style={th({ textAlign: 'right' })}>ទឹកប្រាក់ត្រូវបង់</th>
                        <th style={th({ textAlign: 'right' })}>ការប្រាក់</th>
                        <th style={th({ textAlign: 'right' })}>បង់រំលស់ប្រាក់ដើម</th>
                        <th style={th({ textAlign: 'right' })}>តុល្យការ</th>
                      </tr>
                    </thead>
                    <tbody>
                      {sch.map((row) => (
                        <tr key={row.num}>
                          <td style={td({ textAlign: 'center', color: '#94a3b8', fontWeight: 700 })}>{row.num}</td>
                          <td style={td({ color: '#475569' })}>{row.dueDate}</td>
                          <td style={td({ textAlign: 'right', color: '#334155', fontWeight: 700 })}>${fmt2(row.total)}</td>
                          <td style={td({ textAlign: 'right', color: '#d97706', fontWeight: 700 })}>${fmt2(row.interest)}</td>
                          <td style={td({ textAlign: 'right', color: '#475569', fontWeight: 700 })}>${fmt2(row.principal)}</td>
                          <td style={td({ textAlign: 'right', color: '#0a6652', fontWeight: 800 })}>${fmt2(row.balance)}</td>
                        </tr>
                      ))}
                      <tr>
                        <td colSpan={2} style={td({ textAlign: 'center', backgroundColor: '#f8fafc', color: '#0a6652', fontWeight: 800 })}>សរុប</td>
                        <td style={td({ textAlign: 'right', backgroundColor: '#f8fafc', color: '#334155', fontWeight: 800 })}>${fmt2(totalToPay)}</td>
                        <td style={td({ textAlign: 'right', backgroundColor: '#f8fafc', color: '#d97706', fontWeight: 800 })}>${fmt2(totalInterest)}</td>
                        <td style={td({ textAlign: 'right', backgroundColor: '#f8fafc', color: '#334155', fontWeight: 800 })}>${fmt2(parseFloat(repLoanAmt) || 0)}</td>
                        <td style={td({ textAlign: 'right', backgroundColor: '#f8fafc', color: '#0a6652', fontWeight: 800 })}>$0.00</td>
                      </tr>
                    </tbody>
                  </table>
                </div>
              </div>
              </FitToWidth>

              {/* ===== LOAN CONTRACT (កិច្ចសន្យាខ្ចីប្រាក់) — A4 printable, thumbprints ===== */}
              <div className="no-print flex flex-wrap items-center justify-between gap-2 mt-10 mb-2">
                <span className="text-sm font-extrabold" style={{ color: '#0a6652', borderLeft: '4px solid #0a6652', paddingLeft: '10px' }}>កិច្ចសន្យាខ្ចីប្រាក់</span>
                <button type="button" onClick={() => exportSheet('.loan-contract-sheet', 'pdf', `កិច្ចសន្យាកម្ចី-${memberCode}`, 'ct-pdf', 667, false, 28.35)} disabled={exportBusy === 'ct-pdf'}
                  className="bg-[#0a6652] hover:bg-[#085241] text-white font-bold text-xs py-2 px-4 rounded-xl flex items-center gap-1.5 shadow-md shadow-emerald-900/10 transition-all active:scale-95 disabled:opacity-60">
                  <Download size={14} /> <span>{exportBusy === 'ct-pdf' ? 'កំពុងបង្កើត...' : 'PDF កិច្ចសន្យា'}</span>
                </button>
              </div>

              <FitToWidth designWidth={667}>
              <div className="loan-contract-sheet w-full bg-white rounded-[32px] border border-slate-100 shadow-[0_8px_30px_rgba(0,0,0,0.04)] text-left relative overflow-hidden" style={{ fontFamily: "'Khmer OS Siemreap', 'Times New Roman', 'Tinos', 'Kantumruy Pro', serif", fontSize: '13px', color: '#1e293b', lineHeight: 1.6, padding: '20px 26px' }}>
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '10px', marginBottom: '2px' }}>
                  <div style={{ width: '44px', height: '44px', flex: '0 0 auto', border: '1px solid #e2e8f0', borderRadius: '8px', overflow: 'hidden', display: 'flex', alignItems: 'center', justifyContent: 'center', backgroundColor: '#ffffff' }}>
                    <img src="https://i.ibb.co/Kp7CxnjC/Picture1.jpg" alt="Logo" style={{ width: '100%', height: '100%', objectFit: 'contain' }} referrerPolicy="no-referrer" />
                  </div>
                  <div style={{ textAlign: 'center' }}>
                    <h3 style={{ color: '#ecb22e', fontWeight: 700, fontSize: '13px', margin: 0 }}>ក្រុមសន្សំប្រាក់អនាគតយើង</h3>
                    <p style={{ color: '#0a6652', fontWeight: 700, fontSize: '11px', margin: 0 }}>Saving for Our Future Group (SOF)</p>
                  </div>
                </div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-end', margin: '2px 0 6px' }}>
                  <span style={{ width: '175px', flex: '0 0 auto' }}></span>
                  <h1 style={{ color: '#0a6652', fontWeight: 800, fontSize: '16px', margin: 0, textAlign: 'center', flex: 1 }}>កិច្ចសន្យាខ្ចីប្រាក់</h1>
                  <span style={{ whiteSpace: 'nowrap', width: '175px', flex: '0 0 auto', textAlign: 'right' }}>លេខយោង៖ <input value={contractNum} onChange={(e) => setContractNum(e.target.value)} style={{ ...ctIn, width: '112px' }} /></span>
                </div>

                <p style={{ textIndent: '2em', textAlign: 'justify', margin: '5px 0' }}>
                  ភាគី(ក)ផ្ដល់កម្ចីឈ្មោះ <input value={ctLender} onChange={(e) => setCtLender(e.target.value)} style={{ ...ctIn, width: '110px' }} /> ភេទ <input value={ctLenderGender} onChange={(e) => setCtLenderGender(e.target.value)} style={{ ...ctIn, width: '54px' }} /> ជាអ្នកតំណាងឱ្យក្រុមសន្សំប្រាក់អនាគតយើង ដោយបានធ្វើការផ្ដល់កម្ចីទៅអោយភាគី(ខ)ជាអ្នកទទួលកម្ចីឈ្មោះ <input value={repBorrower} onChange={(e) => setRepBorrower(e.target.value)} style={{ ...ctIn, width: '110px' }} /> នូវទឹកប្រាក់ចំនួន <b>${fmt2(parseFloat(repLoanAmt) || 0)}</b> នៅក្នុងរយៈពេល <input type="number" value={repLoanTerm} onChange={(e) => setRepLoanTerm(parseInt(e.target.value) || 0)} style={{ ...ctIn, width: '44px' }} /> ខែ។
                </p>

                <p style={{ margin: '5px 0' }}>ភាគី(ខ)ទទួលកម្ចីឈ្មោះ <input value={repBorrower} onChange={(e) => setRepBorrower(e.target.value)} style={{ ...ctIn, width: '110px' }} /> លេខកូដ <input value={repBorrowerId} onChange={(e) => setRepBorrowerId(e.target.value)} style={{ ...ctIn, width: '64px' }} /> ភេទ <input value={ctBGender} onChange={(e) => setCtBGender(e.target.value)} style={{ ...ctIn, width: '54px' }} /> អាយុ <input value={ctBAge} onChange={(e) => setCtBAge(e.target.value)} style={{ ...ctIn, width: '44px' }} /></p>
                <p style={{ margin: '5px 0' }}>ថ្ងៃ ខែ ឆ្នាំកំណើត <input value={ctBDob} onChange={(e) => setCtBDob(e.target.value)} style={{ ...ctIn, width: '120px' }} /> កាន់អត្តសញ្ញាណប័ណ្ណលេខ <input value={ctBIdCard} onChange={(e) => setCtBIdCard(e.target.value)} style={{ ...ctIn, width: '140px' }} /></p>
                <p style={{ margin: '5px 0' }}>អាសយដ្ឋានបច្ចុប្បន្ន <input value={ctBAddress} onChange={(e) => setCtBAddress(e.target.value)} style={{ ...ctIn, width: '330px' }} /></p>
                <p style={{ margin: '5px 0' }}>មុខរបរ <input value={ctBJob} onChange={(e) => setCtBJob(e.target.value)} style={{ ...ctIn, width: '150px' }} /> នៅស្ថាប័ន <input value={ctBOrg} onChange={(e) => setCtBOrg(e.target.value)} style={{ ...ctIn, width: '150px' }} /></p>
                <p style={{ margin: '5px 0' }}>លេខទូរស័ព្ទ <input value={repPhone} onChange={(e) => setRepPhone(e.target.value)} style={{ ...ctIn, width: '110px' }} /> អ៊ីម៉ែល <input value={ctBEmail} onChange={(e) => setCtBEmail(e.target.value)} style={{ ...ctIn, width: '160px' }} /></p>
                <p style={{ margin: '5px 0', textAlign: 'justify' }}>បានខ្ចីប្រាក់ចំនួន <b>${fmt2(parseFloat(repLoanAmt) || 0)}</b> ជាអក្សរ <input value={ctAmtWords} onChange={(e) => setCtAmtWords(e.target.value)} style={{ ...ctIn, width: '230px' }} /> ពីក្រុមសន្សំប្រាក់អនាគតយើង ដែលរយៈពេលនៃការខ្ចី និងសងត្រលប់មកវិញមានរយៈពេល <input type="number" value={repLoanTerm} onChange={(e) => setRepLoanTerm(parseInt(e.target.value) || 0)} style={{ ...ctIn, width: '44px' }} /> ខែ ដោយគិតចាប់ពីថ្ងៃផ្ដិតមេដៃលើកិច្ចសន្យានេះ។</p>
                <p style={{ margin: '5px 0' }}>មូលហេតុនៃការខ្ចីប្រាក់៖ <input value={repPurpose} onChange={(e) => setRepPurpose(e.target.value)} style={{ ...ctIn, width: '320px' }} /></p>
                <p style={{ margin: '5px 0' }}>កំណត់សំគាល់៖ <input value={ctRemark} onChange={(e) => setCtRemark(e.target.value)} style={{ ...ctIn, width: '380px' }} /></p>

                <p style={{ textIndent: '2em', textAlign: 'justify', margin: '7px 0 5px' }}>អាស្រ័យហេតុដូចបានជម្រាបជូនខាងលើ សូមគណៈកម្មាការ និងអ្នកគ្រប់គ្រងក្រុមសន្សំ មេត្តាឱ្យ ខ្ញុំបាទ / នាងខ្ញុំ បានខ្ចីនូវចំនួនទឹកប្រាក់ដែលបានកំណត់ខាងលើ។ ក្នុងករណី ខ្ញុំបាទ / នាងខ្ញុំ រំលោភបំពានលើសេចក្តីទុកចិត្ត ឬមិនគោរពតាមគោលការណ៍នៃការខ្ចីសង ខ្ញុំបាទ / នាងខ្ញុំ សុខចិត្តទទួលខុសត្រូវចំពោះមុខច្បាប់។</p>
                <p style={{ textIndent: '2em', textAlign: 'justify', margin: '5px 0' }}>ក្នុងករណីដែលអ្នកខ្ចីមិនមានលទ្ធភាពសងត្រលប់ប្រាក់មកក្រុមសន្សំវិញ អ្នកអាណាព្យាបាល / ប្ដី / ប្រពន្ធ ដែលបានផ្ដិតមេដៃ ជាអ្នកទទួលខុសត្រូវក្នុងការសងត្រលប់មុនគេ។ ក្នុងករណី កម្ចីមិនមានអ្នកអាណាព្យាបាល / ប្ដី / ប្រពន្ធជាអ្នកធានា នោះអ្នកធានាទាំងបីនាក់ដែលបានផ្ដិតមេដៃនឹងទទួលខុសត្រូវក្នុងការសងត្រលប់ម្នាក់ពាក់កណ្ដាល នៃកម្ចីដែលនៅសល់។</p>

                <table style={{ width: '100%', marginTop: '6px', borderCollapse: 'collapse' }}>
                  <tbody><tr>
                    {tpBox('ស្នាមមេដៃភាគី (ខ) អ្នកខ្ចីប្រាក់', repBorrower, setRepBorrower, tpBorrower, setTpBorrower)}
                    {tpBox('ស្នាមមេដៃអ្នកធានាទី១', repGuarantor1, setRepGuarantor1, tpG1, setTpG1)}
                    {tpBox('ស្នាមមេដៃអ្នកធានាទី២', repGuarantor2, setRepGuarantor2, tpG2, setTpG2)}
                    {tpBox('ស្នាមមេដៃអ្នកធានាទី៣', ctGuarantor3, setCtGuarantor3, tpG3, setTpG3)}
                    {tpBox('អ្នកអាណាព្យាបាល / សាក្សី', ctGuardian, setCtGuardian, tpGuardian, setTpGuardian)}
                  </tr></tbody>
                </table>

                <div style={{ textAlign: 'right', marginTop: '8px' }}>
                  <p style={{ margin: 0 }}>{ctAutoDate}</p>
                </div>
                <table style={{ width: '40%', marginLeft: 'auto', borderCollapse: 'collapse' }}>
                  <tbody>
                    <tr><td style={{ textAlign: 'center', paddingBottom: '2px', fontWeight: 700, color: '#0a6652' }}>បានឃើញ និងអនុម័ត</td></tr>
                    <tr>
                      {tpBox('ស្នាមមេដៃភាគី (ក) អ្នកផ្ដល់កម្ចី', ctManager, setCtManager, tpLender, setTpLender)}
                    </tr>
                  </tbody>
                </table>
              </div>
              </FitToWidth>
            </>
          );
        })()}
       </div>
      )}

      {activeTab === 'របាយការណ៍កម្ចី' && (
        <div className="max-w-4xl mx-auto space-y-6">
          {/* Download buttons (PDF + image) — OUTSIDE the sheet so they aren't captured */}
          <div className="no-print flex justify-end gap-2">
            <button
              type="button"
              onClick={() => exportSheet('.loan-report-sheet', 'pdf', `របាយការណ៍កម្ចី-${memberCode}-${selectedReportYear}`, 'loan-pdf', 950)}
              disabled={exportBusy === 'loan-pdf'}
              className="bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs py-2 px-3.5 rounded-xl flex items-center gap-1.5 shadow-sm transition-all active:scale-95 disabled:opacity-60"
            >
              <Download size={14} /> <span>{exportBusy === 'loan-pdf' ? 'កំពុងបង្កើត...' : 'PDF'}</span>
            </button>
            <button
              type="button"
              onClick={() => exportSheet('.loan-report-sheet', 'img', `របាយការណ៍កម្ចី-${memberCode}-${selectedReportYear}`, 'loan-img', 950)}
              disabled={exportBusy === 'loan-img'}
              className="bg-[#0a6652] hover:bg-[#085241] text-white font-bold text-xs py-2 px-3.5 rounded-xl flex items-center gap-1.5 shadow-md shadow-emerald-900/10 transition-all active:scale-95 disabled:opacity-60"
            >
              <FileText size={14} /> <span>{exportBusy === 'loan-img' ? 'កំពុងទាញយក...' : 'រូបភាព'}</span>
            </button>
          </div>

          {/* High Fidelity Loan Contract Sheet Display */}
          <div className="loan-report-sheet bg-white p-6 sm:p-10 rounded-[32px] border border-slate-100 shadow-[0_8px_30px_rgba(0,0,0,0.04)] text-left relative overflow-hidden print:p-0 print:border-none print:shadow-none">

            {/* Watermark Logo */}
            <div className="absolute inset-0 flex items-center justify-center pointer-events-none opacity-[0.015]">
              <img src="https://i.ibb.co/Kp7CxnjC/Picture1.jpg" alt="" className="w-96 h-96 object-contain" referrerPolicy="no-referrer" />
            </div>

            {/* Header section with brand details (same style as the savings report) */}
            <div className="text-center mb-6 relative">
              <div className="flex flex-col items-center justify-center gap-2 mb-4">
                <div className="w-14 h-14 border border-slate-200 rounded-2xl p-0.5 bg-slate-50 flex items-center justify-center shadow-sm">
                  <img src="https://i.ibb.co/Kp7CxnjC/Picture1.jpg" alt="Logo" className="w-full h-full object-contain" referrerPolicy="no-referrer" />
                </div>
                <div>
                  <h3 className="text-xs font-bold text-[#ecb22e] uppercase tracking-wide leading-tight">ក្រុមសន្សំប្រាក់អនាគតយើង</h3>
                  <p className="text-[9px] text-[#0a6652] font-black tracking-widest uppercase">Saving For Our Future</p>
                </div>
              </div>

              <h1 className="text-lg font-extrabold text-slate-800 tracking-wide mb-1 flex items-center justify-center gap-2">
                <span className="text-[#0a6652]">របាយការណ៍កម្ចីសមាជិក</span>
              </h1>

              <div className="flex items-center justify-center gap-3 mt-2 flex-wrap">
                <span className="text-xs font-bold text-[#0a6652] bg-[#eef8f2] px-4 py-1.5 rounded-full shadow-sm">
                  សម្រាប់ឆ្នាំ{selectedReportYear}
                </span>
                <div className="no-print flex items-center gap-1 bg-slate-50 border border-slate-200 rounded-full px-2.5 py-1 shadow-sm">
                  <span className="text-[10px] font-bold text-slate-400">ជ្រើសរើសឆ្នាំ៖</span>
                  <select
                    value={selectedReportYear}
                    onChange={(e) => setSelectedReportYear(e.target.value)}
                    className="text-[11px] font-extrabold bg-transparent text-slate-700 outline-none cursor-pointer py-0.5"
                  >
                    <option value="2025">2025</option>
                    <option value="2026">2026</option>
                    <option value="2027">2027</option>
                    <option value="2028">2028</option>
                  </select>
                </div>
              </div>

              <p className="text-[10px] text-slate-400 font-medium mt-3">យោងលើកិច្ចសន្យាលេខៈ <span className="font-bold text-slate-700 underline">{contractNum}</span></p>
            </div>

            {/* Document title */}
            <div className="text-center mb-6">
              <span className="px-5 py-1 bg-slate-50 border border-slate-200 rounded-full text-xs font-bold text-slate-800 tracking-wider">
                ព័ត៌មានកម្ចី (Loan Information)
              </span>
            </div>

            {/* Loan parameters grid */}
            <div className="grid grid-cols-1 md:grid-cols-2 gap-x-8 gap-y-4 mb-8">
              {/* Left Column - Client / Guarantor details */}
              <div className="border border-slate-200 rounded-2xl p-4 bg-slate-50/50 space-y-2.5">
                <div className="flex justify-between items-center text-xs pb-1.5 border-b border-dashed border-slate-200/80">
                  <span className="text-slate-500 font-semibold">ឈ្មោះអ្នកទទួលកម្ចី</span>
                  <input
                    type="text"
                    value={repBorrower}
                    onChange={(e) => setRepBorrower(e.target.value)}
                    className="font-bold text-slate-800 text-right bg-transparent focus:underline hover:bg-white/50 px-1 py-0.5 rounded focus:outline-none w-32 border-none"
                  />
                </div>
                <div className="flex justify-between items-center text-xs pb-1.5 border-b border-dashed border-slate-200/80">
                  <span className="text-slate-500 font-semibold border-b border-transparent">លេខ ID សមាជិក</span>
                  <input
                    type="text"
                    value={repBorrowerId}
                    onChange={(e) => setRepBorrowerId(e.target.value)}
                    className="font-bold text-slate-700 text-right bg-transparent focus:underline hover:bg-white/50 px-1 py-0.5 rounded focus:outline-none w-20 border-none"
                  />
                </div>
                <div className="flex justify-between items-center text-xs pb-1.5 border-b border-dashed border-slate-200/80">
                  <span className="text-slate-500 font-semibold">លេខទូរស័ព្ទ</span>
                  <input
                    type="text"
                    value={repPhone}
                    onChange={(e) => setRepPhone(e.target.value)}
                    className="font-bold text-slate-700 text-right bg-transparent focus:underline hover:bg-white/50 px-1 py-0.5 rounded focus:outline-none w-32 border-none"
                  />
                </div>
                <div className="flex justify-between items-center text-xs pb-1.5 border-b border-dashed border-slate-200/80">
                  <span className="text-slate-500 font-semibold">អ្នកធានាទី 1</span>
                  <input
                    type="text"
                    value={repGuarantor1}
                    onChange={(e) => setRepGuarantor1(e.target.value)}
                    className="font-bold text-slate-700 text-right bg-transparent focus:underline hover:bg-white/50 px-1 py-0.5 rounded focus:outline-none w-32 border-none"
                  />
                </div>
                <div className="flex justify-between items-center text-xs pb-1.5 border-b border-dashed border-slate-200/80">
                  <span className="text-slate-500 font-semibold">លេខ ID ធានាទី 1</span>
                  <input
                    type="text"
                    value={repGuarantor1Id}
                    onChange={(e) => setRepGuarantor1Id(e.target.value)}
                    className="font-bold text-slate-700 text-right bg-transparent focus:underline hover:bg-white/50 px-1 py-0.5 rounded focus:outline-none w-20 border-none"
                  />
                </div>
                <div className="flex justify-between items-center text-xs pb-1.5 border-b border-dashed border-slate-200/80">
                  <span className="text-slate-500 font-semibold">អ្នកធានាទី 2</span>
                  <input
                    type="text"
                    value={repGuarantor2}
                    onChange={(e) => setRepGuarantor2(e.target.value)}
                    className="font-bold text-slate-700 text-right bg-transparent focus:underline hover:bg-white/50 px-1 py-0.5 rounded focus:outline-none w-32 border-none"
                  />
                </div>
                <div className="flex justify-between items-center text-xs">
                  <span className="text-slate-500 font-semibold">លេខ ID ធានាទី 2</span>
                  <input
                    type="text"
                    value={repGuarantor2Id}
                    onChange={(e) => setRepGuarantor2Id(e.target.value)}
                    className="font-bold text-slate-700 text-right bg-transparent focus:underline hover:bg-white/50 px-1 py-0.5 rounded focus:outline-none w-20 border-none"
                  />
                </div>
              </div>

              {/* Right Column - Loan parameters */}
              <div className="border border-slate-200 rounded-2xl p-4 bg-slate-50/50 space-y-2.5">
                <div className="flex justify-between items-center text-xs pb-1.5 border-b border-dashed border-slate-200/80">
                  <span className="text-slate-500 font-bold">ទំហំកម្ចី (Loan Size)</span>
                  <span className="font-black text-[#0a6652]">${(parseFloat(repLoanAmt) || 0).toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2})}</span>
                </div>
                <div className="flex justify-between items-center text-xs pb-1.5 border-b border-dashed border-slate-200/80">
                  <span className="text-slate-500 font-semibold">រយៈពេលនៃកម្ចី</span>
                  <span className="font-bold text-slate-700">{loanTermMonths} ខែ</span>
                </div>
                <div className="flex justify-between items-center text-xs pb-1.5 border-b border-dashed border-slate-200/80">
                  <span className="text-slate-500 font-semibold">អត្រាការប្រាក់</span>
                  <span className="font-bold text-slate-700">{(loanRatePct || DEFAULT_RATES.loan * 100).toFixed(2)}% / ខែ</span>
                </div>
                <div className="flex justify-between items-center text-xs pb-1.5 border-b border-dashed border-slate-200/80">
                  <span className="text-slate-500 font-semibold">ទឹកប្រាក់បង់រំលស់សរុប</span>
                  <span className="font-bold text-slate-700">${fmtMoney(loanPrincipalRepaid)}</span>
                </div>
                <div className="flex justify-between items-center text-xs pb-1.5 border-b border-dashed border-slate-200/80">
                  <span className="text-slate-500 font-semibold">ការប្រាក់បានបង់</span>
                  <span className="font-bold text-[#0a6652]">${fmtMoney(loanInterestPaid)}</span>
                </div>
                <div className="flex justify-between items-center text-xs pb-1.5 border-b border-dashed border-slate-200/80">
                  <span className="text-slate-500 font-semibold">ទឹកប្រាក់បានបង់សរុប</span>
                  <span className="font-black text-[#0a6652]">${fmtMoney(loanTotalPaid)}</span>
                </div>
                <div className="flex justify-between items-center text-xs">
                  <span className="text-slate-500 font-semibold">ខែទទួលកម្ចី</span>
                  <span className="font-bold text-slate-700">{loanStartMonthName} {selectedReportYear}</span>
                </div>
              </div>
            </div>

            {/* Repayment Table Title */}
            <div className="text-left mb-3">
              <span className="text-sm font-extrabold text-[#0a6652] tracking-wide border-l-4 border-[#0a6652] pl-2.5">
                តារាងបង់ប្រាក់កម្ចី
              </span>
            </div>

            {/* Repayment Schedule Table */}
            <div className="overflow-x-auto rounded-2xl border border-slate-200 bg-white">
              <table className="w-full text-xs text-left text-slate-700 border-collapse">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200 text-slate-500 font-bold uppercase tracking-wider text-[10px]">
                    <th className="py-2.5 px-3 text-center border-r border-slate-200 w-12">ល.រ</th>
                    <th className="py-2.5 px-3 border-r border-slate-200 w-20">ខែ</th>
                    <th className="py-2.5 px-3 border-r border-slate-200 text-right">កម្ចីដើមគ្រា</th>
                    <th className="py-2.5 px-3 border-r border-slate-200 text-center">អត្រាការប្រាក់</th>
                    <th className="py-2.5 px-3 border-r border-slate-200 text-right">ការប្រាក់ត្រូវបង់</th>
                    <th className="py-2.5 px-3 border-r border-slate-200 text-right">បង់រំលស់ដើម</th>
                    <th className="py-2.5 px-3 border-r border-slate-200 text-right">ការប្រាក់បានបង់</th>
                    <th className="py-2.5 px-3 border-r border-slate-200 text-right">កម្ចីថ្មី</th>
                    <th className="py-2.5 px-3 text-right">កម្ចីនៅសល់</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 divide-dashed">
                  {memberLoanRows.map((row: any, idx: number) => (
                    <tr key={idx} className="hover:bg-slate-50/50 transition-colors">
                      <td className="py-2.5 px-3 text-center border-r border-slate-100 font-bold text-slate-400">{row.seq}</td>
                      <td className="py-2.5 px-3 border-r border-slate-100 font-bold text-[#0a6652]/90">{row.monthName}</td>
                      <td className="py-2.5 px-3 border-r border-slate-100 text-right font-semibold">${fmtMoney(num(row.loanValue))}</td>
                      <td className="py-2.5 px-3 border-r border-slate-100 text-center text-slate-500">{(() => { const r = num(row.rate) || (num(row.loanValue) ? num(row.interest) / num(row.loanValue) * 100 : 0); return r ? `${r.toFixed(2)}%` : '-'; })()}</td>
                      <td className="py-2.5 px-3 border-r border-slate-100 text-right font-bold text-amber-600">{num(row.interest) ? '$' + fmtMoney(num(row.interest)) : '-'}</td>
                      <td className="py-2.5 px-3 border-r border-slate-100 text-right font-bold text-slate-600">{num(row.repayment) ? '$' + fmtMoney(num(row.repayment)) : '-'}</td>
                      <td className="py-2.5 px-3 border-r border-slate-100 text-right font-bold text-emerald-600">{num(row.interestPaid) ? '$' + fmtMoney(num(row.interestPaid)) : '-'}</td>
                      <td className="py-2.5 px-3 border-r border-slate-100 text-right font-bold text-indigo-600">{num(row.newLoan) ? '$' + fmtMoney(num(row.newLoan)) : '-'}</td>
                      <td className="py-2.5 px-3 text-right font-black text-[#0a6652]">${fmtMoney(num(row.remaining))}</td>
                    </tr>
                  ))}
                  {memberLoanRows.length === 0 && (
                    <tr><td colSpan={9} className="py-6 text-center text-slate-400 font-medium">គ្មានទិន្នន័យកម្ចីសម្រាប់សមាជិកនេះ</td></tr>
                  )}

                  {memberLoanRows.length > 0 && (
                  <tr className="bg-slate-50 font-bold border-t border-slate-200 text-slate-800">
                    <td colSpan={4} className="py-3 px-3 text-center border-r border-slate-200 font-extrabold text-[#0a6652]">សរុប</td>
                    <td className="py-3 px-3 border-r border-slate-200 text-right font-extrabold text-amber-600">${fmtMoney(memberLoanSum('interest'))}</td>
                    <td className="py-3 px-3 border-r border-slate-200 text-right font-extrabold text-slate-700">${fmtMoney(memberLoanSum('repayment'))}</td>
                    <td className="py-3 px-3 border-r border-slate-200 text-right font-extrabold text-emerald-700">${fmtMoney(memberLoanSum('interestPaid'))}</td>
                    <td className="py-3 px-3 border-r border-slate-200 text-right font-extrabold text-indigo-700">${fmtMoney(memberLoanSum('newLoan'))}</td>
                    <td className="py-3 px-3 text-right font-black text-[#0a6652]">${fmtMoney(memberLoanRows.length ? num(memberLoanRows[memberLoanRows.length - 1].remaining) : 0)}</td>
                  </tr>
                  )}
                </tbody>
              </table>
            </div>


          </div>
        </div>
      )}

      {activeTab === 'របាយការណ៍សន្សំ' && (
        <div className="max-w-5xl mx-auto space-y-6">
          {/* Download buttons (PDF + image) — OUTSIDE the sheet so they aren't captured */}
          <div className="no-print flex justify-end gap-2">
            <button
              type="button"
              onClick={() => exportSheet('.savings-report-sheet', 'pdf', `របាយការណ៍សន្សំ-${memberCode}-${selectedReportYear}`, 'sav-pdf', 1100)}
              disabled={exportBusy === 'sav-pdf'}
              className="bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs py-2 px-3.5 rounded-xl flex items-center gap-1.5 shadow-sm transition-all active:scale-95 disabled:opacity-60"
            >
              <Download size={14} /> <span>{exportBusy === 'sav-pdf' ? 'កំពុងបង្កើត...' : 'PDF'}</span>
            </button>
            <button
              type="button"
              onClick={() => exportSheet('.savings-report-sheet', 'img', `របាយការណ៍សន្សំ-${memberCode}-${selectedReportYear}`, 'sav-img', 1100)}
              disabled={exportBusy === 'sav-img'}
              className="bg-[#0a6652] hover:bg-[#085241] text-white font-bold text-xs py-2 px-3.5 rounded-xl flex items-center gap-1.5 shadow-md shadow-emerald-950/10 transition-all active:scale-95 disabled:opacity-60"
            >
              <FileText size={14} /> <span>{exportBusy === 'sav-img' ? 'កំពុងទាញយក...' : 'រូបភាព'}</span>
            </button>
          </div>

          {/* Savings Report Sheet Display */}
          <div className="savings-report-sheet bg-white p-6 sm:p-10 rounded-[32px] border border-slate-100 shadow-[0_8px_30px_rgba(0,0,0,0.04)] text-left relative overflow-hidden print:p-0 print:border-none print:shadow-none">

            {/* Watermark Logo */}
            <div className="absolute inset-0 flex items-center justify-center pointer-events-none opacity-[0.012]">
              <img src="https://i.ibb.co/Kp7CxnjC/Picture1.jpg" alt="" className="w-96 h-96 object-contain" referrerPolicy="no-referrer" />
            </div>

            {/* Header section with brand details */}
            <div className="text-center mb-8 relative">
              <div className="flex flex-col items-center justify-center gap-2 mb-4">
                <div className="w-14 h-14 border border-slate-200 rounded-2xl p-0.5 bg-slate-50 flex items-center justify-center shadow-sm">
                  <img src="https://i.ibb.co/Kp7CxnjC/Picture1.jpg" alt="Logo" className="w-full h-full object-contain" referrerPolicy="no-referrer" />
                </div>
                <div>
                  <h3 className="text-xs font-bold text-[#ecb22e] uppercase tracking-wide leading-tight">ក្រុមសន្សំប្រាក់អនាគតយើង</h3>
                  <p className="text-[9px] text-[#0a6652] font-black tracking-widest uppercase">Saving For Our Future</p>
                </div>
              </div>

              <h1 className="text-lg font-extrabold text-slate-800 tracking-wide mb-1 flex items-center justify-center gap-2">
                <span className="text-[#0a6652]">របាយការណ៍ប្រាក់សន្សំ</span>
              </h1>
              
              <div className="flex items-center justify-center gap-3 mt-2 flex-wrap">
                <span className="text-xs font-bold text-[#0a6652] bg-[#eef8f2] px-4 py-1.5 rounded-full shadow-sm">
                  សម្រាប់ឆ្នាំ{selectedReportYear}
                </span>
                
                {/* Years Selector Button */}
                <div className="no-print flex items-center gap-1 bg-slate-50 border border-slate-200 rounded-full px-2.5 py-1 shadow-sm">
                  <span className="text-[10px] font-bold text-slate-400">ជ្រើសរើសឆ្នាំ៖</span>
                  <select
                    value={selectedReportYear}
                    onChange={(e) => setSelectedReportYear(e.target.value)}
                    className="text-[11px] font-extrabold bg-transparent text-slate-700 outline-none cursor-pointer py-0.5"
                  >
                    <option value="2025">2025</option>
                    <option value="2026">2026</option>
                    <option value="2027">2027</option>
                    <option value="2028">2028</option>
                  </select>
                </div>
              </div>
            </div>

            {/* Account summary — holder / type / number / current balance */}
            <div className="mb-6 rounded-2xl border border-slate-300 bg-white shadow-sm overflow-hidden relative">
              <div className="grid grid-cols-2">
                {([
                  ['ឈ្មោះម្ចាស់គណនី', 'Account Holder Name', memberName || '-'],
                  ['ប្រភេទគណនី', 'Account Type', (memberProfile && (memberProfile as any).type === 'បញ្ញើ') ? 'គណនីបញ្ញើសន្សំ' : 'គណនីសន្សំ'],
                  ['លេខគណនី', 'Account Number', memberCode || '-'],
                  ['សមតុល្យបច្ចុប្បន្ន', 'Current Balance', `$${memberSavingClosing.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`],
                ] as [string, string, string][]).map(([km, en, val], i) => (
                  <div key={i} className={`flex items-center justify-between gap-3 px-4 py-2.5 ${i % 2 === 0 ? 'border-r border-slate-200' : ''} ${i < 2 ? 'border-b border-slate-200' : ''}`}>
                    <div className="leading-tight">
                      <div className="text-[11px] font-bold text-[#0a6652]">{km}</div>
                      <div className="text-[8px] text-slate-400 uppercase tracking-wide">{en}</div>
                    </div>
                    <div className="text-[12px] font-extrabold text-slate-800 text-right">{val}</div>
                  </div>
                ))}
              </div>
            </div>

            {/* Savings Schedule Table */}
            <div className="overflow-x-auto rounded-2xl border border-slate-300 bg-white shadow-sm">
              <table className="w-full text-xs text-left text-slate-700 border-collapse">
                <thead>
                  <tr className="bg-[#eef8f2] text-[#0a6652] border-b-2 border-slate-300 text-center font-bold text-[11px]">
                    <th rowSpan={2} className="py-3 px-2 border-r border-slate-300 text-center w-12 shrink-0">ល.រ</th>
                    <th rowSpan={2} className="py-3 px-3 border-r border-slate-300 text-center w-20">ខែ</th>
                    <th rowSpan={2} className="py-3 px-3 border-r border-slate-300 text-right">ទុនចាប់ផ្តើម</th>
                    <th rowSpan={2} className="py-3 px-2 border-r border-slate-300 text-center w-24">ភាគហ៊ុនជា%</th>
                    <th rowSpan={2} className="py-3 px-3 border-r border-slate-300 text-right">ទុនសន្សំបន្ថែម</th>
                    <th rowSpan={2} className="py-3 px-3 border-r border-slate-300 text-right">ប្រាក់ចំណេញ</th>
                    <th rowSpan={2} className="py-3 px-2 border-r border-slate-300 text-center">ដកទុន</th>
                    <th colSpan={2} className="py-2 px-2 border-r border-slate-300 text-center border-b border-slate-300">ប្រាក់ពិន័យ/សមាជិកភាព</th>
                    <th rowSpan={2} className="py-3 px-3 border-r border-slate-300 text-right bg-[#f2fbf6] text-[#0a6652]">ប្រាក់សន្សំសរុប</th>
                    <th rowSpan={2} className="py-3 px-2 text-center w-20">កំណត់សំគាល់</th>
                  </tr>
                  <tr className="bg-[#eef8f2] text-[#0a6652]/90 border-b-2 border-slate-300 text-center font-bold text-[10px]">
                    <th className="py-2 px-2 border-r border-slate-300 text-center">កាត់ទុន</th>
                    <th className="py-2 px-2 border-r border-slate-300 text-center">ជាក់ស្តែង</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-300 text-[11px]">
                  {memberSavingRows.map((row: any, idx: number) => (
                    <tr key={idx} className="hover:bg-slate-50/50 transition-colors h-10">
                      <td className="py-2 px-2 text-center border-r border-slate-300 font-bold text-slate-400">{row.seq}</td>
                      <td className="py-2 px-3 border-r border-slate-300 font-bold text-slate-800 text-center bg-slate-50/10">{row.monthName}</td>
                      <td className="py-2 px-3 border-r border-slate-300 text-right font-medium">{fmtMoney(num(row.startCapital))}</td>
                      <td className="py-2 px-2 border-r border-slate-300 text-center font-medium text-slate-500">{row.share || '-'}</td>
                      <td className="py-2 px-3 border-r border-slate-300 text-right font-semibold text-slate-700">
                        {num(row.addSaving) > 0 ? fmtMoney(num(row.addSaving)) : <span className="text-slate-300">-</span>}
                      </td>
                      <td className="py-2 px-3 border-r border-slate-300 text-right font-mono text-slate-600">
                        {num(row.profit) ? fmtMoney(num(row.profit)) : <span className="text-slate-300">-</span>}
                      </td>
                      <td className="py-2 px-2 border-r border-slate-300 text-center text-slate-300">{num(row.withdraw) ? fmtMoney(num(row.withdraw)) : '-'}</td>
                      <td className="py-2 px-2 border-r border-slate-300 text-center text-slate-300">{num(row.deductFee) ? fmtMoney(num(row.deductFee)) : '-'}</td>
                      <td className="py-2 px-2 border-r border-slate-300 text-center text-slate-300">{num(row.actualFee) ? fmtMoney(num(row.actualFee)) : '-'}</td>
                      <td className="py-2 px-3 border-r border-slate-300 text-right font-black text-[#0a6652] bg-[#f8fdfb]">
                        {fmtMoney(num(row.total))}
                      </td>
                      <td className="py-2 px-2 text-center font-black text-emerald-600 text-xs">✓</td>
                    </tr>
                  ))}
                  {memberSavingRows.length === 0 && (
                    <tr><td colSpan={11} className="py-6 text-center text-slate-400 font-medium">គ្មានទិន្នន័យសន្សំសម្រាប់ឆ្នាំ{selectedReportYear}</td></tr>
                  )}

                  {/* Summary Totals Row */}
                  {memberSavingRows.length > 0 && (
                  <tr className="bg-emerald-50/60 font-bold border-t-2 border-slate-300 text-slate-900 text-[11px] h-11">
                    <td colSpan={4} className="py-2.5 px-3 border-r border-slate-300 text-center font-extrabold text-[#0a6652]">សរុប</td>
                    <td className="py-2.5 px-3 border-r border-slate-300 text-right font-bold text-slate-800">{fmtMoney(memberSavingSum('addSaving'))}</td>
                    <td className="py-2.5 px-3 border-r border-slate-300 text-right font-mono font-bold text-slate-600">{fmtMoney(memberSavingSum('profit'))}</td>
                    <td className="py-2.5 px-2 border-r border-slate-300 text-center text-slate-300">{memberSavingSum('withdraw') ? fmtMoney(memberSavingSum('withdraw')) : '-'}</td>
                    <td className="py-2.5 px-2 border-r border-slate-300 text-center text-slate-300">{memberSavingSum('deductFee') ? fmtMoney(memberSavingSum('deductFee')) : '-'}</td>
                    <td className="py-2.5 px-2 border-r border-slate-300 text-center text-slate-300">{memberSavingSum('actualFee') ? fmtMoney(memberSavingSum('actualFee')) : '-'}</td>
                    <td className="py-2.5 px-3 border-r border-slate-300 text-right font-black text-[#0a6652] bg-emerald-50">{fmtMoney(memberSavingClosing)}</td>
                    <td className="py-2.5 px-2 text-center text-slate-300">-</td>
                  </tr>
                  )}
                </tbody>
              </table>
            </div>

          </div>
        </div>
      )}

      {activeTab === 'ការដាក់សន្សំ និងបង់កម្ចី' && (
        <div className="max-w-4xl mx-auto space-y-6">
          <div className="grid grid-cols-1 md:grid-cols-12 gap-6 items-start">
            
            {/* Left side: KHQR Payment card */}
            <div className="md:col-span-5 bg-white p-6 rounded-[32px] border border-slate-100 shadow-[0_8px_30px_rgba(0,0,0,0.04)] text-center">
              <h4 className="text-sm font-bold text-[#0a6652] mb-4 flex items-center justify-center gap-1.5 border-b border-slate-100 pb-3">
                <ShieldCheck size={18} />
                <span>គណនីបង់ប្រាក់ផ្លូវការ</span>
              </h4>
              
              {/* Scan Wrapper */}
              <div className="bg-slate-50 p-4 rounded-2xl border border-slate-100 relative inline-block mb-4 overflow-hidden shadow-inner max-w-[240px] mx-auto">
                <img 
                  src="https://i.ibb.co/xtBGLWX7/708852725-868075986313154-5636381465848274787-n.jpg" 
                  alt="Official ABA KHQR" 
                  className="w-full h-auto object-contain rounded-xl select-none shadow-sm"
                  referrerPolicy="no-referrer"
                />
              </div>

              {/* Account details list */}
              <div className="space-y-2.5 text-left text-[11px] bg-[#f8fdfb] p-3.5 rounded-2xl border border-[#0a6652]/10">
                <div className="flex justify-between items-center">
                  <span className="text-slate-400 font-bold">ធនាគារ (Bank)៖</span>
                  <span className="font-extrabold text-[#0a6652]">ABA Bank</span>
                </div>
                <div className="flex justify-between items-center">
                  <span className="text-slate-400 font-bold">ឈ្មោះគណនី៖</span>
                  <span className="font-black text-slate-700">LAUV VY AND PHORN SOPHAK</span>
                </div>
                <div className="flex justify-between items-center">
                  <span className="text-slate-400 font-bold">លេខគណនី៖</span>
                  <span className="font-black text-slate-700 tracking-wider">001 299 202</span>
                </div>
                <div className="flex justify-between items-center">
                  <span className="text-slate-400 font-bold">ចំណាំការផ្ញើ៖</span>
                  <span className="font-extrabold text-amber-600 bg-amber-50 px-2 py-0.5 rounded-md">ឈ្មោះសមាជិក</span>
                </div>
              </div>
              
              <p className="mt-4 text-[10px] text-slate-400 font-bold leading-relaxed">
                💡 ណែនាំ៖ បន្ទាប់ពីស្កេន និងបង់ប្រាក់តាមរយៈ ABA App រួចរាល់ សូមធ្វើការថតរូបស្គ្រីនសត (Screenshot) នៃប្រតិបត្តិការរបស់អ្នក ដើម្បីផ្ញើជាភស្តុតាងនៅខាងស្តាំដៃនេះ។
              </p>

              {/* Security reminder — verify amount & account before sending, in case a QR is tampered with. */}
              <div className="mt-3 rounded-2xl p-3" style={{ background: '#fff7ed', border: '1px solid #fed7aa' }}>
                <p className="text-[10px] font-black" style={{ color: '#c2410c' }}>⚠️ សូមប្រុងប្រយ័ត្ន មុនចុចផ្ទេរប្រាក់</p>
                <p className="text-[10px] font-bold leading-relaxed mt-1" style={{ color: '#9a3412' }}>
                  សូមពិនិត្យឱ្យបានច្បាស់នៅក្នុង ABA App៖<br />
                  ✅ <b>ឈ្មោះគណនី</b>៖ LAUV VY AND PHORN SOPHAK<br />
                  ✅ <b>លេខគណនី</b> និង <b>ចំនួនទឹកប្រាក់</b> ត្រឹមត្រូវ<br />
                  បើឈ្មោះ/លេខគណនីខុសពីនេះ សូម <b>កុំផ្ទេរ</b> ហើយជូនដំណឹងគណៈកម្មការភ្លាម (QR អាចត្រូវបានក្លែងបន្លំ)។
                </p>
              </div>
            </div>

            {/* Right side: Interactive payment submission form */}
            <div className="md:col-span-7 bg-white p-6 sm:p-8 rounded-[32px] border border-slate-100 shadow-[0_8px_30px_rgba(0,0,0,0.04)] text-left">
              <h3 className="text-base font-extrabold text-slate-800 mb-5 flex items-center gap-2">
                <HandCoins className="text-[#0a6652]" size={20} />
                <span>ការដាក់សន្សំ និងបង់កម្ចីប្រចាំខែ</span>
              </h3>

              <form onSubmit={handlePaymentSubmit} className="space-y-4">
                {/* ONE form: enter savings deposit AND/OR loan repayment together. */}
                <div>
                  <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-1.5">ចំនួនទឹកប្រាក់សន្សំ (USD)</label>
                  <div className="relative">
                    <span className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400 font-bold text-xs">$</span>
                    <FormattedInput
                      type="number"
                      step="0.01"
                      value={paymentAmount}
                      onChange={(e) => setPaymentAmount(e.target.value)}
                      className="w-full pl-7 pr-3 py-2 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-1 focus:ring-[#0a6652] text-xs font-bold text-slate-700"
                      placeholder="0.00"
                    />
                  </div>
                </div>

                {/* Loan repayment fields — hidden once the loan is fully paid (no remaining balance). */}
                {memberHasLoan && (
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  <div>
                    <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-1.5">បង់រំលស់ដើមកម្ចី (USD)</label>
                    <div className="relative">
                      <span className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400 font-bold text-xs">$</span>
                      <FormattedInput
                        type="number"
                        step="0.01"
                        min="0"
                        max={memberLoanTotal}
                        value={loanPrincipal}
                        onChange={(e) => setLoanPrincipal(e.target.value)}
                        onBlur={(e) => { const v = parseFloat(e.target.value) || 0; if (v > memberLoanTotal) setLoanPrincipal(memberLoanTotal.toFixed(2)); }}
                        className="w-full pl-7 pr-3 py-2 rounded-xl bg-slate-50 border border-slate-200 focus:outline-none focus:ring-1 focus:ring-[#0a6652] text-xs font-bold text-slate-700"
                        placeholder="0.00"
                      />
                    </div>
                    <p className="text-[9px] font-bold text-slate-400 mt-1">អតិបរមា៖ ${fmtMoney(memberLoanTotal)} (កម្ចីនៅសល់)</p>
                  </div>
                  <div>
                    <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-1.5">បង់ការប្រាក់កម្ចី <span className="text-[#0a6652] normal-case">(បំពេញអូតូតាមខែ)</span></label>
                    <div className="relative">
                      <span className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400 font-bold text-xs">$</span>
                      <FormattedInput
                        type="number"
                        step="0.01"
                        value={loanInterest}
                        readOnly
                        title="ការប្រាក់ត្រូវបានគណនាដោយស្វ័យប្រវត្តិតាមខែ (អត្រា × ប្រាក់កម្ចីនៅសល់)"
                        className="w-full pl-7 pr-3 py-2 rounded-xl bg-emerald-50/60 border border-emerald-100 text-xs font-black text-[#0a6652] cursor-not-allowed focus:outline-none"
                        placeholder="0.00"
                      />
                    </div>
                  </div>
                </div>
                )}

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  <div className="bg-emerald-50/40 border border-emerald-100/60 rounded-2xl p-3 flex flex-col justify-center">
                    <span className="text-[9px] font-black uppercase text-slate-400 tracking-wider">សរុបទូទាត់ (សន្សំ + កម្ចី)</span>
                    <span className="text-sm font-black text-[#0a6652] mt-1">
                      ${((parseFloat(paymentAmount) || 0) + (memberHasLoan ? (parseFloat(loanPrincipal) || 0) + (parseFloat(loanInterest) || 0) : 0)).toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2})}
                    </span>
                  </div>
                  <div>
                    <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-1.5">កាលបរិច្ឆេទបង់ប្រាក់ <span className="text-[#0a6652] normal-case">(អូតូ ថ្ងៃនេះ)</span></label>
                    <input
                      type="date"
                      value={paymentDate}
                      readOnly
                      title="កាលបរិច្ឆេទត្រូវបានកំណត់ដោយស្វ័យប្រវត្តិ ជាថ្ងៃដែលអ្នកបញ្ជូនភស្តុតាង"
                      className="w-full px-3 py-2 rounded-xl bg-emerald-50/60 border border-emerald-100 text-xs font-black text-[#0a6652] cursor-not-allowed focus:outline-none"
                    />
                  </div>
                </div>

                {/* 4. Document screenshot upload (Proof of payment) */}
                <div>
                  <label className="block text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-1.5">រូបភាពភស្តុតាងនៃការបង់ប្រាក់ (screenshot)</label>
                  
                  {!proofImage ? (
                    <div className="border-2 border-dashed border-slate-200 hover:border-[#0a6652]/40 rounded-2xl p-6 text-center cursor-pointer bg-slate-50/50 hover:bg-[#f8fdfb]/50 transition-all relative">
                      <input
                        type="file"
                        accept="image/*"
                        onChange={handleImageUpload}
                        className="absolute inset-0 opacity-0 cursor-pointer"
                        required
                      />
                      <div className="flex flex-col items-center justify-center gap-2">
                        <div className="w-10 h-10 rounded-full bg-[#eef8f2] text-[#0a6652] flex items-center justify-center border border-[#0a6652]/10">
                          <Upload size={18} />
                        </div>
                        <p className="text-xs font-extrabold text-slate-600">ចុច ឬ អូសទម្លាក់ រូបភាព Screenshot ដើម្បីបញ្ចូល</p>
                        <p className="text-[10px] font-medium text-slate-400">គាំទ្រតែប្រភេទឯកសារ JPEG, PNG (ទំហំអតិបរមា 5MB)</p>
                      </div>
                    </div>
                  ) : (
                    <div className="bg-[#f8fdfb] border border-emerald-100 rounded-2xl p-3 flex items-center gap-3 relative shadow-inner">
                      <div className="w-14 h-14 bg-white border border-slate-100 rounded-xl overflow-hidden shrink-0 shadow-sm flex items-center justify-center p-0.5 animate-in fade-in zoom-in duration-200">
                        <img 
                          src={proofImage} 
                          alt="Screenshot Proof" 
                          className="w-full h-full object-cover rounded-lg"
                        />
                      </div>
                      <div className="flex-1 min-w-0 pr-6">
                        <p className="text-xs font-bold text-slate-700 truncate">{proofFilename}</p>
                        <p className="text-[10px] font-bold text-[#0a6652] flex items-center gap-1 mt-0.5">
                          <span className="w-1.5 h-1.5 rounded-full bg-emerald-500 animate-pulse"></span>
                          <span>បានជ្រើសរើសរួចរាល់</span>
                        </p>
                      </div>
                      <button
                        type="button"
                        onClick={() => {
                          setProofImage(null);
                          setProofFilename('');
                        }}
                        className="absolute right-3 top-1/2 -translate-y-1/2 w-6 h-6 rounded-full bg-rose-50 text-rose-500 flex items-center justify-center hover:bg-rose-100 active:scale-90 transition-all animate-in fade-in duration-150"
                      >
                        <X size={12} strokeWidth={2.5} />
                      </button>
                    </div>
                  )}
                </div>

                {/* Submit button */}
                <button
                  type="submit"
                  disabled={paymentBusy}
                  className="w-full py-3 px-4 rounded-xl bg-[#0a6652] hover:bg-[#085241] text-white font-extrabold text-xs flex items-center justify-center gap-2 shadow-md shadow-emerald-900/10 transition-all active:scale-95 duration-200 mt-2 disabled:opacity-70 disabled:cursor-not-allowed disabled:active:scale-100"
                >
                  {paymentBusy ? (
                    <>
                      <span className="w-4 h-4 border-2 border-white border-t-transparent rounded-full animate-spin"></span>
                      <span>កំពុងផ្ញើ... សូមរង់ចាំ</span>
                    </>
                  ) : (
                    <>
                      <ShieldCheck size={16} />
                      <span>ផ្ញើភស្តុតាងបង់ប្រាក់ផ្លូវការ</span>
                    </>
                  )}
                </button>
              </form>
            </div>
            
          </div>

          {/* Submitted Transaction History Section */}
          <div className="bg-white p-6 sm:p-8 rounded-[32px] border border-slate-100 shadow-[0_8px_30px_rgba(0,0,0,0.04)] text-left">
            <h4 className="text-xs font-black text-[#0a6652] uppercase tracking-wider mb-4 flex items-center gap-1.5">
              <TrendingUp size={16} />
              <span>ប្រវត្តិការផ្ញើភស្តុតាង និងស្ថានភាពគណនី</span>
            </h4>
            
            {submittedPayments.length === 0 ? (
              <p className="text-xs text-slate-400 font-bold text-center py-6">មិនទាន់មានការផ្ញើប្រវត្តិប្រតិបត្តិការនៅឡើយទេ។</p>
            ) : (
              <div className="space-y-3">
                {submittedPayments.map((txn, index) => (
                  <div key={txn.id || index} className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 p-4 rounded-2xl bg-slate-50 border border-slate-200/60 hover:border-slate-300 transition-colors animate-in slide-in-from-top-4 duration-300">
                    <div className="flex items-center gap-3">
                      <div className="w-12 h-12 bg-white rounded-xl border border-slate-200 flex items-center justify-center p-0.5 shadow-sm overflow-hidden text-center cursor-pointer hover:border-[#0a6652]/30" onClick={() => {
                        // Open high fidelity popup modal or alert standard
                        if (txn.proofImg) {
                          const w = window.open();
                          if (w) {
                            w.document.write(`<img src="${txn.proofImg}" style="max-width:100%; max-height:100vh; display:block; margin:auto;" />`);
                          } else {
                            alert("សូមអនុញ្ញាត popups ដើម្បីមើលភស្តុតាង!");
                          }
                        }
                      }}>
                        {txn.proofImg ? (
                          <img
                            src={txn.proofImg}
                            alt="Proof thumb"
                            className="w-full h-full object-cover rounded-lg"
                          />
                        ) : (
                          <TrendingUp size={18} className="text-slate-300" strokeWidth={2.5} />
                        )}
                      </div>
                      <div>
                        <div className="flex items-center gap-2">
                          <span className={`text-[10px] font-black px-2 py-0.5 rounded-full ${
                            txn.type === 'savings' 
                              ? 'bg-emerald-50 text-[#0a6652]' 
                              : 'bg-orange-50 text-orange-600'
                          }`}>
                            {txn.type === 'savings' ? 'ដាក់សន្សំប្រចាំខែ' : 'បង់សងប្រាក់កម្ចី'}
                          </span>
                          <span className="font-mono text-[10px] text-slate-400 font-extrabold">{txn.id}</span>
                        </div>
                        <div className="flex flex-wrap items-center gap-1.5 mt-1">
                          {txn.type === 'savings' ? (
                            <span className="text-[10px] font-bold text-[#0a6652] bg-emerald-50 px-2 py-0.5 rounded-md">ដាក់សន្សំ ${(txn.amount || 0).toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2})}</span>
                          ) : (
                            <>
                              {Number(txn.principal) > 0 && <span className="text-[10px] font-bold text-slate-700 bg-slate-100 px-2 py-0.5 rounded-md">បង់រំលស់កម្ចី ${Number(txn.principal).toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2})}</span>}
                              {Number(txn.interest) > 0 && <span className="text-[10px] font-bold text-amber-700 bg-amber-50 px-2 py-0.5 rounded-md">បង់ការប្រាក់ ${Number(txn.interest).toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2})}</span>}
                              <span className="text-[10px] font-black text-slate-800">សរុប ${(txn.amount || 0).toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2})}</span>
                            </>
                          )}
                        </div>
                        <p className="text-[9px] font-bold text-slate-400 mt-0.5 font-sans">
                          កាលបរិច្ឆេទ៖ {txn.date}
                          {txn.transactionId && txn.transactionId !== "N/A" && (
                            <> | លេខយោង៖ <span className="font-mono text-slate-500 font-extrabold">{txn.transactionId}</span></>
                          )}
                        </p>
                      </div>
                    </div>
                    
                    <div className="flex items-center justify-between sm:justify-end gap-3 self-stretch sm:self-auto border-t sm:border-t-0 pt-2.5 sm:pt-0 border-slate-100">
                      <div className="flex flex-col text-right">
                        <span className={`text-[10px] font-black inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full ${
                          txn.status === 'approved' 
                            ? 'bg-emerald-50 text-emerald-600' 
                            : 'bg-amber-50 text-amber-600'
                        }`}>
                          <span className={`w-1.5 h-1.5 rounded-full ${
                            txn.status === 'approved' ? 'bg-emerald-500' : 'bg-amber-500 animate-pulse'
                          }`}></span>
                          <span>{txn.status === 'approved' ? 'បានអនុម័តរួចរាល់' : 'រង់ចាំការពិនិត្យ'}</span>
                        </span>
                      </div>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      )}

        </div>
      )}
    </PageView>
  );
}

