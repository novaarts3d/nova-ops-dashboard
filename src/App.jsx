import React, { useState, useEffect, useLayoutEffect, useMemo, useRef } from "react";
import * as XLSX from "xlsx";
import {
  LayoutDashboard, Package, Users, CalendarCheck, Wallet, Briefcase,
  CreditCard, Plus, Trash2, AlertTriangle, X, Loader2, Pencil, Truck, Printer, Receipt, ShieldCheck, Boxes, Search, Building2, Workflow, ArrowRight, ArrowLeft, FileSpreadsheet, ArrowUpDown, Lock, LogOut, ClipboardList, FileText, Upload, CheckCircle2, Download, MessageCircle, CalendarDays, Mail, Send, Clock, XCircle, Info, Trophy, Layers, Settings, Coins
} from "lucide-react";
import { supabase } from "./supabaseClient.js";
import { useAuth } from "./auth/AuthContext.jsx";

// ---------- storage helpers ----------
const KEYS = {
  inventory: "nova-inventory-items",
  attendance: "nova-attendance-records",
  employees: "nova-employees",
  finance: "nova-finance-entries",
  orders: "nova-orders-projects",
  payments: "nova-payments",
  deliveryDocs: "nova-delivery-challans",
  company: "nova-company-profile",
  payroll: "nova-payroll-slips",
  legalDocs: "nova-legal-documents",
  assets: "nova-assets",
  partyRegistrations: "nova-party-registrations",
  productionWorkflow: "nova-production-workflow",
  legalDocCategories: "nova-legal-doc-categories",
  materialRequests: "nova-material-requests",
  purchaseOrders: "nova-purchase-orders",
  whatsappRecipients: "nova-whatsapp-recipients",
  quotations: "nova-quotations",
  quotationMachines: "nova-quotation-machines",
  quotationTimelineTags: "nova-quotation-timeline-tags",
  employeeMasters: "nova-employee-masters",
  inventoryMasters: "nova-inventory-masters",
  hrPolicies: "nova-hr-policies",
  directorDesk: "nova-directors-desk",
};

// Persistence: Supabase Postgres (table `app_storage`, one row per key) - real
// shared data across every device and every logged-in user. Function
// signatures are unchanged so every existing loadList/saveList/loadObj/saveObj
// call site elsewhere in this file needs zero edits.
async function loadObj(key, fallback) {
  try {
    const { data, error } = await supabase.from("app_storage").select("value").eq("key", key).maybeSingle();
    if (error || !data) return fallback;
    return data.value ?? fallback;
  } catch {
    return fallback;
  }
}
async function saveObj(key, value) {
  try {
    const { error } = await supabase.from("app_storage").upsert({ key, value, updated_at: new Date().toISOString() });
    if (error) console.error("save failed", key, error);
  } catch (e) {
    console.error("save failed", key, e);
  }
}

async function loadList(key) {
  try {
    const { data, error } = await supabase.from("app_storage").select("value").eq("key", key).maybeSingle();
    if (error || !data) return [];
    return Array.isArray(data.value) ? data.value : [];
  } catch {
    return [];
  }
}
async function saveList(key, value) {
  try {
    const { error } = await supabase.from("app_storage").upsert({ key, value, updated_at: new Date().toISOString() });
    if (error) console.error("save failed", key, error);
  } catch (e) {
    console.error("save failed", key, e);
  }
}

const uid = () => Math.random().toString(36).slice(2, 10);

function fileToDataUrl(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

// Generic table export helpers - `columns` is [{ label, value(row) }, ...]
function downloadBlob(content, filename, mime) {
  const blob = new Blob([content], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  // target=_blank + rel=noopener lets the browser open/download this outside a
  // sandboxed preview iframe (which blocks a same-frame forced download unless
  // the parent explicitly sets allow-downloads) - the sandbox still permits
  // popups to escape it, so this is what actually gets the file to save.
  a.target = "_blank";
  a.rel = "noopener noreferrer";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

function exportCSV(rows, columns, filename) {
  const escape = (val) => {
    const s = String(val ?? "");
    return /[",\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  const lines = [
    columns.map((c) => escape(c.label)).join(","),
    ...rows.map((r) => columns.map((c) => escape(c.value(r))).join(",")),
  ];
  downloadBlob(lines.join("\n"), `${filename}.csv`, "text/csv;charset=utf-8;");
}

function exportExcel(rows, columns, filename, sheetName = "Sheet1") {
  const data = [columns.map((c) => c.label), ...rows.map((r) => columns.map((c) => c.value(r)))];
  const ws = XLSX.utils.aoa_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  // XLSX.writeFile builds its own anchor internally (no way to add target=_blank
  // to it), which gets blocked the same way in a sandboxed preview iframe - build
  // the bytes ourselves and go through the shared downloadBlob() so the fix above
  // applies here too.
  const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  downloadBlob(wbout, `${filename}.xlsx`, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
}

function formatAadhaar(raw) {
  const digits = raw.replace(/\D/g, "").slice(0, 12);
  return digits.replace(/(\d{4})(?=\d)/g, "$1-");
}
function formatPan(raw) {
  return raw.replace(/[^a-zA-Z0-9]/g, "").toUpperCase().slice(0, 10);
}
const PAN_REGEX = /^[A-Z]{5}[0-9]{4}[A-Z]$/;
// Enforces the PAN shape live, position by position, instead of just warning after
// the fact: first 5 characters must be letters, next 4 must be digits, last 1 must
// be a letter. A wrong-type keystroke for the current position is simply dropped.
function formatPanStrict(raw) {
  const cleaned = raw.toUpperCase().replace(/[^A-Z0-9]/g, "");
  let result = "";
  for (const ch of cleaned) {
    if (result.length < 5) {
      if (/[A-Z]/.test(ch)) result += ch;
    } else if (result.length < 9) {
      if (/[0-9]/.test(ch)) result += ch;
    } else if (result.length < 10) {
      if (/[A-Z]/.test(ch)) result += ch;
    }
    if (result.length === 10) break;
  }
  return result;
}

function formatPhone10(raw) {
  return raw.replace(/\D/g, "").slice(0, 10);
}
function formatSalary(raw) {
  return raw.replace(/\D/g, "").slice(0, 6);
}
function sanitizeDateInput(value, previous) {
  // Native date inputs can, in some browsers, let a fast typist accumulate more
  // than 4 digits in the year segment before the value settles - this rejects
  // any change where the year portion isn't exactly 4 digits.
  const year = (value || "").split("-")[0];
  if (year && year.length !== 4) return previous;
  return value;
}
// Bank account numbers are always numeric - real ones run roughly 9-18 digits
// depending on the bank, so this strips anything non-numeric and caps length
// generously rather than enforcing one exact length like PAN/GSTIN do.
function formatAccountNumber(raw) {
  return raw.replace(/\D/g, "").slice(0, 18);
}

const fmt = (n) =>
  "\u20B9" + (Number(n) || 0).toLocaleString("en-IN", { maximumFractionDigits: 0 });
const todayISO = () => new Date().toISOString().slice(0, 10);
const monthKey = (d) => (d ? d.slice(0, 7) : "");
const thisMonthKey = () => todayISO().slice(0, 7);

// ---------- generic UI bits ----------
// Red pulsing highlight used for unpaid vendor bills that are due soon / overdue. It stops by itself
// once those bills are marked Paid (they drop out of the due list).
const BLINK_CSS = `@keyframes novaBlinkRed{0%,100%{background-color:#fff;border-color:#e5e5e5;box-shadow:0 0 0 0 rgba(220,38,38,0)}50%{background-color:#fee2e2;border-color:#dc2626;box-shadow:0 0 0 4px rgba(220,38,38,.25)}}
.nova-blink-red{animation:novaBlinkRed 1.2s ease-in-out infinite}
@media (prefers-reduced-motion:reduce){.nova-blink-red{animation:none;background-color:#fee2e2;border-color:#dc2626}}`;

const CARD_ACCENTS = {
  purple: "bg-violet-100 text-violet-600",
  red: "bg-red-100 text-red-600",
  amber: "bg-amber-100 text-amber-600",
  blue: "bg-blue-100 text-blue-600",
  green: "bg-emerald-100 text-emerald-600",
};

// With an `icon` the card uses the dashboard style (tinted icon tile on the left); without one it keeps the
// compact style used on the other tabs.
function Card({ label, value, sub, tone = "default", blink = false, icon: Icon, accent = "purple" }) {
  const toneMap = {
    default: "text-neutral-900",
    danger: "text-red-600",
    good: "text-emerald-600",
  };
  if (Icon) {
    return (
      <div className={`border rounded-2xl p-4 shadow-sm flex items-center gap-4 min-w-0 ${blink ? "nova-blink-red border-red-200 bg-red-50/60" : "bg-white border-neutral-200"}`}>
        {blink && <style>{BLINK_CSS}</style>}
        <div className={`w-14 h-14 rounded-2xl flex items-center justify-center shrink-0 ${CARD_ACCENTS[accent] || CARD_ACCENTS.purple}`}>
          <Icon size={26} strokeWidth={2} />
        </div>
        <div className="min-w-0">
          <div className="text-xs font-bold uppercase tracking-wide text-neutral-600 truncate">{label}</div>
          <div className={`text-3xl font-extrabold leading-tight mt-0.5 ${toneMap[tone]}`}>{value}</div>
          {sub && <div className="text-sm text-neutral-500 truncate" title={typeof sub === "string" ? sub : undefined}>{sub}</div>}
        </div>
      </div>
    );
  }
  return (
    <div className={`bg-white border border-neutral-200 rounded-xl p-4 shadow-sm ${blink ? "nova-blink-red" : ""}`}>
      {blink && <style>{BLINK_CSS}</style>}
      <div className="text-xs font-semibold uppercase tracking-wide text-neutral-500">
        {label}
      </div>
      <div className={`text-2xl font-bold mt-1 ${toneMap[tone]}`}>{value}</div>
      {sub && <div className="text-xs text-neutral-400 mt-1">{sub}</div>}
    </div>
  );
}

function Field({ label, children }) {
  return (
    <label className="flex flex-col gap-1 text-sm">
      <span className="text-neutral-600 font-medium">{label}</span>
      {children}
    </label>
  );
}

const inputCls =
  "border border-neutral-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-red-500 focus:border-red-500 bg-white";

// Dropdown that pulls names from Client / Vendor Registration records, with a manual
// fallback for a one-off party that hasn't been registered yet. `onPick` (optional)
// receives the full matched registration record so callers can auto-fill other fields
// (e.g. GSTIN, address). Give it a `key` that changes whenever the surrounding modal
// opens for a new/different row, so its "custom text" state resets correctly.
function PartyPicker({ label, value, onChange, records, onPick, placeholder, registry = "Client Registration" }) {
  const names = records.map((r) => r.name);
  const [custom, setCustom] = useState(!!value && !names.includes(value));
  return (
    <Field label={label}>
      <select
        className={inputCls}
        value={custom ? "__other__" : value}
        onChange={(e) => {
          const v = e.target.value;
          if (v === "__other__") {
            setCustom(true);
            onChange("");
            onPick && onPick(null);
          } else if (v === "") {
            setCustom(false);
            onChange("");
            onPick && onPick(null);
          } else {
            setCustom(false);
            onChange(v);
            onPick && onPick(records.find((r) => r.name === v) || null);
          }
        }}
      >
        <option value="">&#x2014; select from {registry} &#x2014;</option>
        {records.map((r) => (
          <option key={r.id} value={r.name}>{r.name}</option>
        ))}
        <option value="__other__">+ Other / not registered yet</option>
      </select>
      {custom && (
        <input
          className={`${inputCls} mt-1.5`}
          placeholder={placeholder || "Type name\u2026"}
          value={value}
          onChange={(e) => onChange(e.target.value)}
        />
      )}
      {records.length === 0 && (
        <span className="text-[11px] text-neutral-400 mt-0.5">
          No one registered yet &#x2014; add them in Client / Vendor Registration first, or type a name manually above.
        </span>
      )}
    </Field>
  );
}

function Modal({ title, onClose, children, wide, xl }) {
  return (
    <div className="fixed inset-0 bg-black/40 z-50 overflow-y-auto p-4">
      <div className="min-h-full flex items-start justify-center py-8">
        <div className={`bg-white rounded-2xl shadow-xl w-full ${xl ? "max-w-5xl" : wide ? "max-w-3xl" : "max-w-lg"}`}>
          <div className="flex items-center justify-between px-5 py-4 border-b border-neutral-200 sticky top-0 bg-white rounded-t-2xl z-10">
            <h3 className="font-bold text-lg text-neutral-900">{title}</h3>
            <button
              onClick={onClose}
              className="text-neutral-400 hover:text-neutral-700 transition"
            >
              <X size={20} />
            </button>
          </div>
          <div className="p-5">{children}</div>
        </div>
      </div>
    </div>
  );
}

// Date field that always shows and accepts dd/mm/yyyy (typing auto-inserts the slashes) and still has a
// calendar picker. The stored value stays ISO (yyyy-mm-dd), so nothing else in the app changes. It calls
// onChange with an event-like { target: { value } } so it drops in wherever <input type="date"> was used.
function isoToDMY(iso) {
  const m = String(iso || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : "";
}
function dmyToISO(t) {
  const m = String(t || "").match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return null;
  const d = Number(m[1]), mo = Number(m[2]), y = Number(m[3]);
  const dt = new Date(Date.UTC(y, mo - 1, d));
  if (y < 1900 || dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
  return `${m[3]}-${m[2]}-${m[1]}`;
}
function DateInput({ value, onChange, className = "", min, max, disabled, placeholder = "dd/mm/yyyy", style }) {
  const [text, setText] = useState(isoToDMY(value));
  const [bad, setBad] = useState(false);
  const picker = useRef(null);
  useEffect(() => { setText(isoToDMY(value)); setBad(false); }, [value]);
  const inRange = (iso) => (!min || iso >= min) && (!max || iso <= max);
  const emit = (iso) => onChange && onChange({ target: { value: iso } });
  const onType = (raw) => {
    const digits = raw.replace(/\D/g, "").slice(0, 8);
    let t = digits;
    if (digits.length > 4) t = `${digits.slice(0, 2)}/${digits.slice(2, 4)}/${digits.slice(4)}`;
    else if (digits.length > 2) t = `${digits.slice(0, 2)}/${digits.slice(2)}`;
    setText(t);
    if (!digits) { setBad(false); emit(""); return; }
    if (t.length === 10) {
      const iso = dmyToISO(t);
      if (iso && inRange(iso)) { setBad(false); emit(iso); } else setBad(true);
    } else setBad(false);
  };
  const toks = String(className).split(/\s+/).filter(Boolean);
  const outer = toks.filter((c) => /^(w-|flex-|col-span-|min-w-|max-w-|shrink|grow)/.test(c));
  const inner = toks.filter((c) => !outer.includes(c));
  return (
    <div className={`relative ${outer.join(" ") || "w-full"}`} style={style}>
      <input
        type="text"
        inputMode="numeric"
        autoComplete="off"
        placeholder={placeholder}
        maxLength={10}
        disabled={disabled}
        className={`${inner.join(" ")} w-full pr-8 ${bad ? "border-red-400" : ""}`}
        value={text}
        onChange={(e) => onType(e.target.value)}
        onBlur={() => { if (dmyToISO(text) === null || !inRange(dmyToISO(text))) { setText(isoToDMY(value)); setBad(false); } }}
      />
      <button
        type="button"
        tabIndex={-1}
        disabled={disabled}
        aria-label="Pick date"
        onClick={() => { const el = picker.current; if (!el) return; if (el.showPicker) { try { el.showPicker(); return; } catch (e) { /* fall through */ } } el.focus(); el.click(); }}
        className="absolute right-2 top-1/2 -translate-y-1/2 text-neutral-400 hover:text-red-600"
      >
        <CalendarDays size={15} />
      </button>
      <input
        ref={picker}
        type="date"
        tabIndex={-1}
        aria-hidden="true"
        value={/^\d{4}-\d{2}-\d{2}$/.test(String(value || "")) ? value : ""}
        min={min}
        max={max}
        disabled={disabled}
        onChange={(e) => { if (e.target.value) emit(e.target.value); }}
        style={{ position: "absolute", right: 8, bottom: 0, width: 1, height: 1, opacity: 0, pointerEvents: "none" }}
      />
    </div>
  );
}

function Table({ columns, rows, onDelete, onEdit, emptyMsg, hideActions }) {
  if (!rows.length) {
    return (
      <div className="text-center text-neutral-400 text-sm py-14 border border-dashed border-neutral-200 rounded-xl">
        {emptyMsg}
      </div>
    );
  }
  return (
    <div className="overflow-x-auto border border-neutral-200 rounded-xl">
      <table className="w-full text-sm">
        <thead>
          <tr className="bg-neutral-50 text-left text-neutral-500 text-xs uppercase tracking-wide">
            {columns.map((c) => (
              <th key={c.key} className="px-4 py-3 font-semibold">
                {c.label}
              </th>
            ))}
            {!hideActions && <th className="px-4 py-3 w-10"></th>}
          </tr>
        </thead>
        <tbody>
          {rows.map((r, i) => (
            <tr
              key={r.id ?? i}
              className={`border-t border-neutral-100 ${
                i % 2 ? "bg-white" : "bg-neutral-50/40"
              }`}
            >
              {columns.map((c) => (
                <td key={c.key} className="px-4 py-3 text-neutral-800">
                  {c.render ? c.render(r) : /^\d{4}-\d{2}-\d{2}$/.test(String(r[c.key] ?? "")) ? formatDateDMY(r[c.key]) : r[c.key]}
                </td>
              ))}
              {!hideActions && (
                <td className="px-4 py-3 text-right whitespace-nowrap">
                  {onEdit && (
                    <button
                      onClick={() => onEdit(r)}
                      className="text-neutral-300 hover:text-red-600 transition mr-2"
                      title="Edit"
                    >
                      <Pencil size={15} />
                    </button>
                  )}
                  <button
                    onClick={() => { if (window.confirm("Are you sure you want to delete this?")) onDelete(r.id); }}
                    className="text-neutral-300 hover:text-red-600 transition"
                    title="Remove"
                  >
                    <Trash2 size={15} />
                  </button>
                </td>
              )}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function AddButton({ onClick, text = "Add", disabled = false }) {
  return (
    <button
      onClick={onClick}
      disabled={disabled}
      className="inline-flex items-center gap-1.5 bg-red-600 hover:bg-red-700 text-white text-sm font-semibold px-4 py-2 rounded-lg transition shadow-sm disabled:opacity-40 disabled:cursor-not-allowed disabled:hover:bg-red-600"
    >
      <Plus size={16} /> {text}
    </button>
  );
}

function Pill({ children, tone }) {
  const tones = {
    green: "bg-emerald-50 text-emerald-700 border-emerald-200",
    amber: "bg-amber-50 text-amber-700 border-amber-200",
    red: "bg-red-50 text-red-700 border-red-200",
    gray: "bg-neutral-100 text-neutral-600 border-neutral-200",
    blue: "bg-blue-50 text-blue-700 border-blue-200",
  };
  return (
    <span
      className={`inline-block text-xs font-semibold px-2 py-0.5 rounded-full border ${tones[tone] || tones.gray}`}
    >
      {children}
    </span>
  );
}

// Reusable attachment uploader - stores each record's files under their own
// storage key (nova-doc-<recordId>) so attachments never bloat the parent list.
const MAX_ATTACHMENT_BYTES = 1.5 * 1024 * 1024;

function AttachmentsField({ recordId, label = "Attachments", accept = "image/*,application/pdf", emptyText = "No files attached yet \u2014 bills, POs, or invoices you attach here stay linked to this record.", sizeHint = "try a smaller photo or a compressed PDF" }) {
  const [files, setFiles] = useState([]);
  const [loaded, setLoaded] = useState(false);
  const [error, setError] = useState("");

  useEffect(() => {
    let cancelled = false;
    setLoaded(false);
    (async () => {
      const data = await loadObj(`nova-doc-${recordId}`, { files: [] });
      if (!cancelled) {
        setFiles(data.files || []);
        setLoaded(true);
      }
    })();
    return () => { cancelled = true; };
  }, [recordId]);

  useEffect(() => {
    if (loaded) saveObj(`nova-doc-${recordId}`, { files });
  }, [files, loaded]);

  const handleUpload = async (e) => {
    setError("");
    const picked = Array.from(e.target.files || []);
    for (const file of picked) {
      if (file.size > MAX_ATTACHMENT_BYTES) {
        setError(`"${file.name}" is over 1.5 MB \u2014 ${sizeHint}.`);
        continue;
      }
      try {
        const dataUrl = await fileToDataUrl(file);
        setFiles((prev) => [...prev, { id: uid(), name: file.name, size: file.size, dataUrl }]);
      } catch {
        setError(`Couldn't read "${file.name}" \u2014 try again.`);
      }
    }
    e.target.value = "";
  };

  const removeFile = (id) => setFiles(files.filter((f) => f.id !== id));

  return (
    <div className="border-t border-neutral-100 pt-3">
      <div className="flex justify-between items-center mb-2">
        <div className="text-sm font-semibold text-neutral-700">{label}</div>
        <label className="text-xs font-semibold text-red-600 hover:text-red-700 cursor-pointer inline-flex items-center gap-1">
          <Plus size={13} /> Attach file
          <input type="file" accept={accept} multiple className="hidden" onChange={handleUpload} />
        </label>
      </div>
      {error && <p className="text-xs text-red-600 mb-2">{error}</p>}
      {!loaded ? (
        <p className="text-xs text-neutral-400">Loading attachments&#x2026;</p>
      ) : files.length === 0 ? (
        <p className="text-xs text-neutral-400">{emptyText}</p>
      ) : (
        <div className="space-y-1">
          {files.map((f) => (
            <div key={f.id} className="flex items-center justify-between text-xs bg-neutral-50 border border-neutral-200 rounded-lg px-3 py-2">
              <a href={f.dataUrl} download={f.name} target="_blank" rel="noopener noreferrer" className="text-neutral-700 hover:text-red-600 truncate">
                {f.name} <span className="text-neutral-400">({(f.size / 1024).toFixed(0)} KB)</span>
              </a>
              <button onClick={() => { if (window.confirm(`Delete "${f.name}"? This can't be undone.`)) removeFile(f.id); }} className="text-neutral-300 hover:text-red-600 ml-2 shrink-0">
                <Trash2 size={13} />
              </button>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// Admin-only panel: manage who can log in to what. Only creates/edits rows in
// user_permissions - it can't create the underlying Supabase Auth user itself
// (that needs the Supabase dashboard, since the anon key has no admin rights).
function AccessControlTab({ currentEmail }) {
  const [rows, setRows] = useState([]);
  const [loading, setLoading] = useState(true);
  const [form, setForm] = useState({ email: "", display_name: "", is_admin: false, allowed_tabs: [] });
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState("");

  const refresh = () => {
    setLoading(true);
    supabase
      .from("user_permissions")
      .select("*")
      .order("created_at", { ascending: true })
      .then(({ data, error }) => {
        if (error) setError(error.message);
        else setRows(data || []);
        setLoading(false);
      });
  };
  useEffect(refresh, []);

  const toggleTab = (tabId) => {
    setForm((f) => ({
      ...f,
      allowed_tabs: f.allowed_tabs.includes(tabId) ? f.allowed_tabs.filter((t) => t !== tabId) : [...f.allowed_tabs, tabId],
    }));
  };

  const addUser = async () => {
    if (!form.email.trim()) return;
    setSaving(true);
    setError("");
    const { error } = await supabase.from("user_permissions").insert({
      email: form.email.trim().toLowerCase(),
      display_name: form.display_name.trim(),
      is_admin: form.is_admin,
      allowed_tabs: form.allowed_tabs,
    });
    setSaving(false);
    if (error) {
      setError(error.message);
    } else {
      setForm({ email: "", display_name: "", is_admin: false, allowed_tabs: [] });
      refresh();
    }
  };

  const updateRow = async (row, patch) => {
    const { error } = await supabase.from("user_permissions").update(patch).eq("id", row.id);
    if (error) setError(error.message);
    else setRows((prev) => prev.map((r) => (r.id === row.id ? { ...r, ...patch } : r)));
  };

  const removeRow = async (row) => {
    if (row.email === currentEmail) return; // guard: can't remove yourself by accident
    const { error } = await supabase.from("user_permissions").delete().eq("id", row.id);
    if (error) setError(error.message);
    else setRows((prev) => prev.filter((r) => r.id !== row.id));
  };

  const rowToggleTab = (row, tabId) => {
    const next = row.allowed_tabs.includes(tabId)
      ? row.allowed_tabs.filter((t) => t !== tabId)
      : [...row.allowed_tabs, tabId];
    updateRow(row, { allowed_tabs: next });
  };

  return (
    <div className="space-y-4">
      <div>
        <h2 className="font-bold text-lg text-neutral-900">Access Control</h2>
        <p className="text-xs text-neutral-400 mt-0.5">
          Who can log in and which tabs they can see. Admins always see everything. To create the login itself, add the person in Supabase &#x2192; Authentication &#x2192; Users first &#x2014; this panel only sets what they can access once they sign in.
        </p>
      </div>

      {error && <p className="text-xs text-red-600">{error}</p>}

      <div className="bg-white border border-neutral-200 rounded-xl p-4">
        <div className="text-sm font-semibold text-neutral-800 mb-3">Add a user</div>
        <div className="grid grid-cols-2 gap-3 mb-3">
          <label className="flex flex-col gap-1 text-sm">
            <span className="text-neutral-600 font-medium">Email (must match their Supabase Auth login)</span>
            <input
              type="email"
              className="border border-neutral-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-red-500 focus:border-red-500"
              value={form.email}
              onChange={(e) => setForm({ ...form, email: e.target.value })}
            />
          </label>
          <label className="flex flex-col gap-1 text-sm">
            <span className="text-neutral-600 font-medium">Display name</span>
            <input
              className="border border-neutral-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-red-500 focus:border-red-500"
              placeholder="e.g. Anbararsan"
              value={form.display_name}
              onChange={(e) => setForm({ ...form, display_name: e.target.value })}
            />
          </label>
        </div>
        <label className="flex items-center gap-2 text-sm mb-3">
          <input type="checkbox" className="w-4 h-4 accent-red-600" checked={form.is_admin} onChange={(e) => setForm({ ...form, is_admin: e.target.checked })} />
          <span className="text-neutral-700">Admin (sees every tab, can manage other users)</span>
        </label>
        {!form.is_admin && (
          <div className="mb-3">
            <div className="text-xs font-semibold text-neutral-500 mb-1.5">Allowed tabs</div>
            <div className="flex flex-wrap gap-1.5">
              {ALL_TABS.map((t) => (
                <button
                  key={t.id}
                  type="button"
                  onClick={() => toggleTab(t.id)}
                  className={`text-xs font-semibold px-2.5 py-1 rounded-full border transition ${
                    form.allowed_tabs.includes(t.id)
                      ? "bg-red-600 text-white border-red-600"
                      : "bg-white text-neutral-500 border-neutral-200 hover:border-red-300"
                  }`}
                >
                  {t.label}
                </button>
              ))}
            </div>
          </div>
        )}
        <button
          onClick={addUser}
          disabled={saving || !form.email.trim()}
          className="inline-flex items-center gap-1.5 bg-red-600 hover:bg-red-700 disabled:opacity-50 text-white text-sm font-semibold px-4 py-2 rounded-lg transition"
        >
          <Plus size={15} /> Add user
        </button>
      </div>

      <div className="bg-white border border-neutral-200 rounded-xl overflow-hidden">
        <table className="w-full text-sm">
          <thead className="bg-neutral-50 text-neutral-500 text-xs uppercase tracking-wide">
            <tr>
              <th className="text-left px-4 py-2.5">User</th>
              <th className="text-left px-4 py-2.5">Admin</th>
              <th className="text-left px-4 py-2.5">Allowed tabs</th>
              <th className="px-4 py-2.5"></th>
            </tr>
          </thead>
          <tbody>
            {loading && (
              <tr><td colSpan={4} className="px-4 py-6 text-center text-neutral-400 text-sm">Loading&#x2026;</td></tr>
            )}
            {!loading && rows.length === 0 && (
              <tr><td colSpan={4} className="px-4 py-6 text-center text-neutral-400 text-sm">No users added yet.</td></tr>
            )}
            {rows.map((row) => (
              <tr key={row.id} className="border-t border-neutral-100 align-top">
                <td className="px-4 py-3">
                  <div className="font-semibold text-neutral-800">{row.display_name || "\u2014"}</div>
                  <div className="text-xs text-neutral-400">{row.email}</div>
                </td>
                <td className="px-4 py-3">
                  <input
                    type="checkbox"
                    className="w-4 h-4 accent-red-600 cursor-pointer"
                    checked={row.is_admin}
                    onChange={(e) => updateRow(row, { is_admin: e.target.checked })}
                  />
                </td>
                <td className="px-4 py-3">
                  {row.is_admin ? (
                    <span className="text-xs text-neutral-400">Everything (admin)</span>
                  ) : (
                    <div className="flex flex-wrap gap-1">
                      {ALL_TABS.map((t) => (
                        <button
                          key={t.id}
                          onClick={() => rowToggleTab(row, t.id)}
                          className={`text-[11px] font-semibold px-2 py-0.5 rounded-full border transition ${
                            row.allowed_tabs.includes(t.id)
                              ? "bg-red-50 text-red-700 border-red-200"
                              : "bg-neutral-50 text-neutral-400 border-neutral-200 hover:border-red-300"
                          }`}
                        >
                          {t.label}
                        </button>
                      ))}
                    </div>
                  )}
                </td>
                <td className="px-4 py-3 text-right">
                  <button
                    onClick={() => { if (window.confirm(`Remove access for ${row.email}? They will no longer be able to log in.`)) removeRow(row); }}
                    disabled={row.email === currentEmail}
                    title={row.email === currentEmail ? "You can't remove yourself" : "Remove access"}
                    className="text-neutral-400 hover:text-red-600 disabled:opacity-30 disabled:cursor-not-allowed"
                  >
                    <Trash2 size={15} />
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// Every real dashboard tab (excludes "access", which is admin-only and injected
// separately) - shared between the sidebar nav and the Access Control panel so
// the two never drift out of sync.
const ALL_TABS = [
  { id: "overview", label: "Overview", icon: LayoutDashboard },
  { id: "directorDesk", label: "Director's Desk", icon: CalendarDays },
  { id: "inventory", label: "Inventory", icon: Package },
  { id: "quotation", label: "Quotation", icon: FileText },
  { id: "orders", label: "Orders / Projects", icon: Briefcase },
  { id: "trackSheet", label: "Project Track Sheet", icon: FileSpreadsheet },
  { id: "delivery", label: "Delivery Documents", icon: Truck },
  { id: "purchaseOrders", label: "Purchase Orders", icon: ClipboardList },
  { id: "clientPayments", label: "Client Payments", icon: CreditCard },
  { id: "vendorPayments", label: "Vendor Payments", icon: CreditCard },
  { id: "employerMaster", label: "Employer Master Data", icon: Building2 },
  { id: "employees", label: "Employee Master Data", icon: Users },
  { id: "attendance", label: "Attendance", icon: CalendarCheck },
  { id: "payroll", label: "Payroll", icon: Receipt },
  { id: "partyReg", label: "Client / Vendor Registration", icon: Building2 },
  { id: "opex", label: "OpEx", icon: Wallet },
  { id: "capex", label: "CapEx", icon: Wallet },
  { id: "assets", label: "Asset Management", icon: Boxes },
  { id: "legal", label: "Legal Documents", icon: ShieldCheck },
];

// ---------- QUOTATION ----------
// Machine-hour-rate master list (the dropdown in the MHR section). Seeded with
// three common machines; rates start blank so nothing is quoted with a made-up
// number - fill them in once via "Manage machines" and they're remembered.
const DEFAULT_QUOTATION_MACHINES = [
  { id: "m-cnc", name: "CNC Machine", rate: "" },
  { id: "m-5axis", name: "5 Axis Machine", rate: "" },
  { id: "m-3axis", name: "3 Axis Machine", rate: "" },
];
// Timeline tags (Plan / Design / Work -) - managed through "Manage Timeline".
const DEFAULT_TIMELINE_TAGS = [
  { id: "t-plan", name: "Plan" },
  { id: "t-design", name: "Design" },
  { id: "t-work", name: "Work" },
];
const DESIGN_FILE_ACCEPT = ".pdf,.dwg,.dxf,.step,.stp,.iges,.igs,.stl,.3dm,.sldprt,.sldasm,.f3d,.obj,image/*";

const blankQuotation = () => ({
  projectId: "",
  date: todayISO(),
  mockupNotes: "",
  ownership: "",
  designCost: "", // legacy single design cost - superseded by designCosts rows below
  designCosts: [{ id: uid(), projectId: "", partId: "", hours: "", rate: "", cost: "" }], // { id, projectId, partId, hours, rate (-/hr), cost = hours - rate }
  materials: [], // { id, itemId, name, unit, qty, unitCost }
  mhr: [],       // { id, machineId, name, hours, rate }
  labour: [],    // { id, srcId?, employeeId, employeeName, hours, shiftType, cost, date }
  outsourcing: [{ id: uid(), text: "", cost: "" }],
  partBilling: [{ id: uid(), projectId: "", partId: "", part: "", amount: "" }],
  showSeal: false,       // company seal appears on the PDF only when ticked
  showSignatures: false, // approval signatures appear on the PDF only when ticked
  overheadPct: "",       // internal only - typed fresh for each quotation
  gstType: "cgst_sgst",  // "cgst_sgst" | "igst" | "none" - rates are entered by hand
  sgstRate: "", cgstRate: "", igstRate: "",
  timeline: [], // { id, tagId, tag, from, to }
  signatoryCount: 1, // 1 = right - 2 = left + right - 3 = left + middle + right
  signatories: [0, 1, 2].map(() => ({ employeeId: "", name: "", designation: "" })),
  terms: [{ id: uid(), text: "" }],
});

// Design cost for one part = hours - rate per hour (blank until at least one is entered).
const designCostFrom = (hours, rate) => {
  if (!hours && !rate) return "";
  return String(Math.round(Number(hours || 0) * Number(rate || 0) * 100) / 100);
};
function quotationTotals(q) {
  const design = q.designCosts && q.designCosts.length
    ? q.designCosts.reduce((s, d) => s + Number(d.cost || 0), 0)
    : Number(q.designCost || 0);
  const material = (q.materials || []).reduce((s, m) => s + Number(m.qty || 0) * Number(m.unitCost || 0), 0);
  const mhr = (q.mhr || []).reduce((s, m) => s + Number(m.hours || 0) * Number(m.rate || 0), 0);
  const labour = (q.labour || []).reduce((s, l) => s + Number(l.cost || 0), 0);
  const outsourcing = (q.outsourcing || []).reduce((s, o) => s + Number(o.cost || 0), 0);
  const billing = (q.partBilling || []).reduce((s, p) => s + Number(p.amount || 0), 0);
  const total = design + material + mhr + labour + outsourcing; // total production cost (internal)
  const overhead = Math.round(total * Number(q.overheadPct || 0)) / 100;
  const gstType = q.gstType || "cgst_sgst";
  const sgst = gstType === "cgst_sgst" ? Math.round(billing * Number(q.sgstRate || 0)) / 100 : 0;
  const cgst = gstType === "cgst_sgst" ? Math.round(billing * Number(q.cgstRate || 0)) / 100 : 0;
  const igst = gstType === "igst" ? Math.round(billing * Number(q.igstRate || 0)) / 100 : 0;
  const gst = sgst + cgst + igst;
  return { design, material, mhr, labour, outsourcing, billing, total, overhead, costWithOverhead: total + overhead, gstType, sgst, cgst, igst, gst, finalQuote: billing + gst };
}

// Whole days between two ISO dates, counting BOTH the From and the To day
// (1 Dec - 5 Dec = 5 days; same day = 1). Done in UTC so DST/timezones can't shift it.
function daysInclusive(from, to) {
  const f = String(from || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const t = String(to || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!f || !t) return 0;
  const ms = Date.UTC(+t[1], +t[2] - 1, +t[3]) - Date.UTC(+f[1], +f[2] - 1, +f[3]);
  return ms < 0 ? 0 : Math.round(ms / 86400000) + 1;
}
const dayLabel = (n) => (n ? `${n} day${n === 1 ? "" : "s"}` : "\u2014");

// Part IDs must be unique within a table. Returns the set of normalised IDs
// (trimmed, case-insensitive) that appear more than once.
const partKey = (v) => String(v || "").trim().toLowerCase();
function duplicatePartIds(rows) {
  const seen = new Set(), dup = new Set();
  (rows || []).forEach((r) => {
    const k = partKey(r.partId);
    if (!k) return;
    if (seen.has(k)) dup.add(k); else seen.add(k);
  });
  return dup;
}

function QuotationSection({ number, title, subtitle, children }) {
  return (
    <div className="border border-neutral-200 rounded-xl p-4 bg-white">
      <div className="flex items-center gap-2 mb-3">
        <span className="w-6 h-6 rounded-full bg-red-600 text-white text-xs font-bold flex items-center justify-center shrink-0">{number}</span>
        <div>
          <h4 className="font-bold text-neutral-900 text-sm">{title}</h4>
          {subtitle && <p className="text-[11px] text-neutral-400">{subtitle}</p>}
        </div>
      </div>
      {children}
    </div>
  );
}

function QuotationTab({ quotations, setQuotations, inventory, machines, setMachines, timelineTags, setTimelineTags, orders, employees, company, setPrintContent, setPrintTitle }) {
  const [open, setOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [activeId, setActiveId] = useState(null);
  const [form, setForm] = useState(blankQuotation());
  const [showMachines, setShowMachines] = useState(false);
  const [newMachine, setNewMachine] = useState({ name: "", rate: "" });
  const [matPick, setMatPick] = useState({ itemId: "", qty: "" });
  const [mhrPick, setMhrPick] = useState({ machineId: "", hours: "", rate: "" });
  const [labForm, setLabForm] = useState({ employeeId: "", hours: "", shiftType: "GS", cost: "", date: todayISO() });
  const [showTimelineTags, setShowTimelineTags] = useState(false);
  const [newTag, setNewTag] = useState("");
  const [tlPick, setTlPick] = useState({ tagId: "", from: "", to: "" });

  const openAdd = () => {
    setForm(blankQuotation());
    setEditingId(null);
    setActiveId(uid());
    setMatPick({ itemId: "", qty: "" });
    setMhrPick({ machineId: "", hours: "", rate: "" });
    setLabForm({ employeeId: "", hours: "", shiftType: "GS", cost: "", date: todayISO() });
    setTlPick({ tagId: "", from: "", to: "" });
    setShowTimelineTags(false);
    setShowMachines(false);
    setOpen(true);
  };
  const openEdit = (row) => {
    const b = blankQuotation();
    setForm({
      ...b,
      ...row,
      outsourcing: row.outsourcing?.length ? row.outsourcing : b.outsourcing,
      partBilling: row.partBilling?.length ? row.partBilling : b.partBilling,
      showSeal: row.showSeal ?? true,           // quotations saved before the tick-boxes keep showing both
      showSignatures: row.showSignatures ?? true,
      signatoryCount: row.signatoryCount || 1,
      signatories: [0, 1, 2].map((i) => (row.signatories && row.signatories[i]) || b.signatories[i]),
      // Quotations saved before design cost became a table carry one lump sum - keep it as a first row.
      designCosts: row.designCosts?.length
        ? row.designCosts
        : Number(row.designCost) ? [{ id: uid(), projectId: "", partId: "", cost: String(row.designCost) }] : b.designCosts,
      terms: row.terms?.length ? row.terms : b.terms,
    });
    setEditingId(row.id);
    setActiveId(row.id);
    setMatPick({ itemId: "", qty: "" });
    setMhrPick({ machineId: "", hours: "", rate: "" });
    setLabForm({ employeeId: "", hours: "", shiftType: "GS", cost: "", date: todayISO() });
    setTlPick({ tagId: "", from: "", to: "" });
    setShowTimelineTags(false);
    setShowMachines(false);
    setOpen(true);
  };

  const idWarning = useMemo(() => {
    const v = form.projectId.trim().toLowerCase();
    if (!v) return "";
    return quotations.some((q) => q.id !== editingId && (q.projectId || "").trim().toLowerCase() === v)
      ? "This Internal Quotation ID is already used by another quotation."
      : "";
  }, [form.projectId, quotations, editingId]);

  const dupDesign = duplicatePartIds(form.designCosts);
  const dupBilling = duplicatePartIds(form.partBilling);
  const hasDupPartIds = dupDesign.size > 0 || dupBilling.size > 0;
  const totals = quotationTotals(form);
  const labSplit = (type) => {
    const rows = form.labour.filter((l) => (l.shiftType || "GS") === type);
    return { hours: rows.reduce((s, l) => s + Number(l.hours || 0), 0), cost: rows.reduce((s, l) => s + Number(l.cost || 0), 0) };
  };
  const labGs = labSplit("GS");
  const labOt = labSplit("OT");
  const pickedItem = inventory.find((i) => i.id === matPick.itemId);

  const addMaterial = () => {
    if (!pickedItem || !Number(matPick.qty)) return;
    setForm({
      ...form,
      materials: [
        ...form.materials,
        { id: uid(), itemId: pickedItem.id, name: pickedItem.name, unit: pickedItem.unit || "", qty: matPick.qty, unitCost: String(pickedItem.unitCost || 0) },
      ],
    });
    setMatPick({ itemId: "", qty: "" });
  };
  const addMhr = () => {
    const m = machines.find((x) => x.id === mhrPick.machineId);
    if (!m || !Number(mhrPick.hours)) return;
    setForm({
      ...form,
      mhr: [...form.mhr, { id: uid(), machineId: m.id, name: m.name, hours: mhrPick.hours, rate: mhrPick.rate || m.rate || "0" }],
    });
    setMhrPick({ machineId: "", hours: "", rate: "" });
  };

  const addMachineType = () => {
    const name = newMachine.name.trim();
    if (!name || machines.some((m) => m.name.toLowerCase() === name.toLowerCase())) return;
    setMachines([...machines, { id: uid(), name, rate: newMachine.rate }]);
    setNewMachine({ name: "", rate: "" });
  };

  // ----- Labour (pulled from the Employee Master Data tab) -----
  // Hourly rate = monthly salary - 30 days - 8 hours - the same -30 per-day
  // convention Payroll uses. The cost auto-fills from hours but stays editable.
  const hourlyRateOf = (emp) => (emp ? Number(emp.salary || 0) / 30 / 8 : 0);
  const labEmp = employees.find((e) => e.id === labForm.employeeId);
  const updateLabForm = (patch) => {
    const next = { ...labForm, ...patch };
    if ("employeeId" in patch || "hours" in patch) {
      const emp = employees.find((e) => e.id === next.employeeId);
      next.cost = emp && Number(next.hours) ? String(Math.round(Number(next.hours) * hourlyRateOf(emp))) : "";
    }
    setLabForm(next);
  };
  const addLabour = () => {
    const emp = employees.find((e) => e.id === labForm.employeeId);
    if (!emp || !labForm.cost) return;
    setForm({
      ...form,
      labour: [...form.labour, { id: uid(), employeeId: emp.id, employeeName: emp.name, hours: labForm.hours, shiftType: labForm.shiftType, cost: labForm.cost, date: labForm.date }],
    });
    setLabForm({ employeeId: "", hours: "", shiftType: "GS", cost: "", date: todayISO() });
  };

  // ----- Approval signatures -----
  const pickSignatory = (index, employeeId) => {
    const emp = employees.find((e) => e.id === employeeId);
    const next = form.signatories.map((x, i) =>
      i === index ? (emp ? { employeeId: emp.id, name: emp.name, designation: emp.role || "" } : { employeeId: "", name: "", designation: "" }) : x
    );
    setForm({ ...form, signatories: next });
  };

  // ----- Timeline -----
  const addTimelineTag = () => {
    const name = newTag.trim();
    if (!name || timelineTags.some((t) => t.name.toLowerCase() === name.toLowerCase())) return;
    setTimelineTags([...timelineTags, { id: uid(), name }]);
    setNewTag("");
  };
  const tlBad = tlPick.from && tlPick.to && tlPick.to < tlPick.from;
  const addTimeline = () => {
    const tag = timelineTags.find((t) => t.id === tlPick.tagId);
    if (!tag || !tlPick.from || !tlPick.to || tlBad) return;
    setForm({ ...form, timeline: [...form.timeline, { id: uid(), tagId: tag.id, tag: tag.name, from: tlPick.from, to: tlPick.to }] });
    setTlPick({ tagId: "", from: "", to: "" });
  };

  // ----- Repeatable boxes (outsourcing / part billing / terms) -----
  const updateRow = (key, id, patch) => setForm({ ...form, [key]: form[key].map((r) => (r.id === id ? { ...r, ...patch } : r)) });
  // New rows in the Project-linked tables start on the same project as the row above.
  const addRow = (key, blank) => {
    const last = form[key][form[key].length - 1];
    const inherit = "projectId" in blank && last ? { projectId: last.projectId || "" } : {};
    setForm({ ...form, [key]: [...form[key], { id: uid(), ...blank, ...inherit }] });
  };
  const projectOptions = (current) => {
    const names = orders.map((o) => o.name).filter(Boolean);
    return current && !names.includes(current) ? [...names, current] : names; // keep a value whose order was since renamed/deleted
  };
  const projectLabel = (name) => {
    const o = orders.find((x) => x.name === name);
    return o && o.client ? `${name} \u2014 ${o.client}` : name;
  };
  const removeRow = (key, id) => setForm({ ...form, [key]: form[key].length > 1 ? form[key].filter((r) => r.id !== id) : form[key] });

  // ----- Print / PDF -----
  const printQuotation = async (q, recordId, mode = "customer") => {
    const files = {};
    for (const k of ["design", "mockup", "ownership"]) {
      const d = await loadObj(`nova-doc-${recordId}-${k}`, { files: [] });
      files[k] = (d.files || []).map((f) => f.name);
    }
    setPrintTitle(`${mode === "internal" ? "Internal-Costing" : "Quotation"}-${q.projectId || recordId}`);
    setPrintContent(<QuotationPrintLayout q={q} company={company} files={files} mode={mode} />);
  };

  const save = () => {
    if (!form.projectId.trim() || idWarning || hasDupPartIds) return;
    const clean = { ...form, projectId: form.projectId.trim() };
    if (editingId) {
      setQuotations(quotations.map((q) => (q.id === editingId ? { ...q, ...clean, id: editingId } : q)));
    } else {
      setQuotations([...quotations, { id: activeId, ...clean }]);
    }
    setForm(blankQuotation());
    setEditingId(null);
    setOpen(false);
  };

  return (
    <div className="space-y-4">
      <div>
        <h2 className="font-bold text-lg text-neutral-900">Quotation</h2>
        <p className="text-xs text-neutral-400 mt-0.5">Prepare a project quotation &#x2014; pre-order requirement, design files and costing (design, material from Inventory, machine hours).</p>
      </div>
      <div className="flex justify-end">
        <AddButton onClick={openAdd} text="New Quotation" />
      </div>
      <Table
        emptyMsg="No quotations yet. Click &#x201C;New Quotation&#x201D; to start one."
        columns={[
          { key: "projectId", label: "Internal Quotation ID", render: (r) => <span className="font-semibold">{r.projectId}</span> },
          { key: "date", label: "Date", render: (r) => formatDateDMY(r.date) },
          { key: "design", label: "Design Cost", render: (r) => fmt(quotationTotals(r).design) },
          { key: "material", label: "Material Cost", render: (r) => fmt(quotationTotals(r).material) },
          { key: "mhr", label: "MHR Cost", render: (r) => fmt(quotationTotals(r).mhr) },
          { key: "labour", label: "Labour Cost", render: (r) => fmt(quotationTotals(r).labour) },
          { key: "outsourcing", label: "Outsourcing", render: (r) => fmt(quotationTotals(r).outsourcing) },
          { key: "total", label: "Production Cost", render: (r) => <span className="font-bold">{fmt(quotationTotals(r).total)}</span> },
          { key: "finalQuote", label: "Final Quote", render: (r) => <span className="font-bold text-red-600">{fmt(quotationTotals(r).finalQuote)}</span> },
          {
            key: "download",
            label: "",
            render: (r) => (
              <div className="flex flex-col gap-1">
                <button onClick={() => printQuotation(r, r.id, "customer")} className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700 whitespace-nowrap">
                  <Printer size={13} /> Customer Quote PDF
                </button>
                <button onClick={() => printQuotation(r, r.id, "internal")} className="inline-flex items-center gap-1 text-xs font-semibold text-neutral-500 hover:text-red-600 whitespace-nowrap">
                  <Printer size={13} /> Internal Costing PDF
                </button>
              </div>
            ),
          },
        ]}
        rows={[...quotations].reverse()}
        onDelete={(id) => setQuotations(quotations.filter((q) => q.id !== id))}
        onEdit={openEdit}
      />

      {open && (
        <Modal title={editingId ? "Edit Quotation" : "New Quotation"} onClose={() => setOpen(false)} wide>
          <div className="space-y-4">
            {/* 1 - Internal Quotation ID */}
            <QuotationSection number="1" title="Internal Quotation ID">
              <div className="grid grid-cols-3 gap-3">
                <div className="col-span-2">
                  <Field label="Internal Quotation ID">
                    <input
                      className={inputCls}
                      value={form.projectId}
                      onChange={(e) => setForm({ ...form, projectId: e.target.value })}
                      autoFocus
                    />
                    {idWarning && <span className="text-xs text-red-600">{idWarning}</span>}
                  </Field>
                </div>
                <Field label="Date">
                  <DateInput className={inputCls} value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} />
                </Field>
              </div>
            </QuotationSection>

            {/* 2 - Pre-order Requirement */}
            <QuotationSection number="2" title="Pre-order Requirement" subtitle="Mockup, Ownership and Design &#x2014; attach files with the + button (CAD files or PDF).">
              <div className="space-y-4">
                <div>
                  <h5 className="text-sm font-semibold text-neutral-700 mb-1">Mockup</h5>
                  <Field label="Mockup requirements &#x2014; product dimensions and all details">
                    <textarea
                      className={`${inputCls} min-h-[180px] resize-y`}
                      value={form.mockupNotes}
                      onChange={(e) => setForm({ ...form, mockupNotes: e.target.value })}
                      placeholder="Product dimensions (L &#xD7; W &#xD7; H), material, finish, tolerances, quantity, special instructions&#x2026;"
                    />
                  </Field>
                  <div className="mt-2">
                    <AttachmentsField
                      recordId={`${activeId}-mockup`}
                      label="Mockup files"
                      accept={DESIGN_FILE_ACCEPT}
                      emptyText="No mockup files attached yet."
                      sizeHint="compress the file or share a smaller export"
                    />
                  </div>
                </div>

                <div className="border-t border-neutral-100 pt-3">
                  <h5 className="text-sm font-semibold text-neutral-700 mb-1">Ownership</h5>
                  <Field label="Design / IP ownership">
                    <input
                      className={inputCls}
                      list="quotation-ownership-options"
                      value={form.ownership}
                      onChange={(e) => setForm({ ...form, ownership: e.target.value })}
                      placeholder="e.g. Client-owned, NOVA-owned, Joint"
                    />
                    <datalist id="quotation-ownership-options">
                      <option value="Client-owned design" />
                      <option value="NOVA-owned design" />
                      <option value="Joint ownership" />
                    </datalist>
                  </Field>
                  <div className="mt-2">
                    <AttachmentsField
                      recordId={`${activeId}-ownership`}
                      label="Ownership documents"
                      accept={DESIGN_FILE_ACCEPT}
                      emptyText="No ownership documents attached yet."
                      sizeHint="compress the file or share a smaller export"
                    />
                  </div>
                </div>

                <div className="border-t border-neutral-100 pt-3">
                  <h5 className="text-sm font-semibold text-neutral-700 mb-1">Design</h5>
                  <AttachmentsField
                    recordId={`${activeId}-design`}
                    label="Design files (CAD or PDF)"
                    accept={DESIGN_FILE_ACCEPT}
                    emptyText="No design files attached yet &#x2014; attach CAD files (DWG, DXF, STEP, IGES, STL&#x2026;) or PDF."
                    sizeHint="compress the file or share a smaller export"
                  />
                </div>
              </div>
            </QuotationSection>

            {/* 3 - Costing */}
            <QuotationSection number="3" title="Costing" subtitle="Design cost + material cost (from Inventory) + machine hour running cost.">
              <div className="space-y-5">
                {/* Design cost - one row per part; Quotation ID comes from the Internal Quotation ID in section 1 */}
                <div>
                  <h5 className="text-sm font-semibold text-neutral-700 mb-2">Design Cost &#x2014; 3D design done by the company</h5>
                  <div className="space-y-2">
                    <div className="grid grid-cols-12 gap-2 text-[11px] font-semibold text-neutral-500 uppercase px-1">
                      <span className="col-span-3">Quotation ID</span>
                      <span className="col-span-2">Part ID</span>
                      <span className="col-span-2">Hrs</span>
                      <span className="col-span-2">Rate / Hr (&#x20B9;)</span>
                      <span className="col-span-2">Design Cost (&#x20B9;)</span>
                      <span className="col-span-1"></span>
                    </div>
                    {form.designCosts.map((d) => (
                      <div key={d.id} className="grid grid-cols-12 gap-2 items-center">
                        <div className={`${inputCls} col-span-3 bg-neutral-50 text-neutral-700 flex items-center truncate`}>
                          {form.projectId || <span className="text-neutral-400">From 1</span>}
                        </div>
                        <div className="col-span-2">
                          <input
                            className={`${inputCls} w-full ${dupDesign.has(partKey(d.partId)) ? "border-red-400 bg-red-50" : ""}`}
                            placeholder="Part ID"
                            value={d.partId || ""}
                            onChange={(e) => updateRow("designCosts", d.id, { partId: e.target.value })}
                          />
                          {dupDesign.has(partKey(d.partId)) && <span className="text-[11px] text-red-600">Part ID already used</span>}
                        </div>
                        <input className={`${inputCls} col-span-2`} type="number" min="0" step="0.01" placeholder="Hrs" value={d.hours || ""}
                          onChange={(e) => updateRow("designCosts", d.id, { hours: e.target.value, cost: designCostFrom(e.target.value, d.rate) })} />
                        <input className={`${inputCls} col-span-2`} type="number" min="0" step="0.01" placeholder="&#x20B9; / hr" value={d.rate || ""}
                          onChange={(e) => updateRow("designCosts", d.id, { rate: e.target.value, cost: designCostFrom(d.hours, e.target.value) })} />
                        {d.hours || d.rate ? (
                          <div className={`${inputCls} col-span-2 bg-neutral-50 font-semibold text-neutral-800 flex items-center`}>{fmt(d.cost)}</div>
                        ) : (
                          // Rows saved before Hrs / Rate existed (or typed as a lump sum) stay editable until hours or rate is entered.
                          <input className={`${inputCls} col-span-2`} type="number" min="0" placeholder="&#x20B9; Design cost" value={d.cost || ""} onChange={(e) => updateRow("designCosts", d.id, { cost: e.target.value })} />
                        )}
                        <div className="col-span-1 flex justify-center">
                          {form.designCosts.length > 1 && (
                            <button onClick={() => removeRow("designCosts", d.id)} className="text-neutral-300 hover:text-red-600" title="Remove"><Trash2 size={15} /></button>
                          )}
                        </div>
                      </div>
                    ))}
                    <div className="flex justify-between items-center">
                      <button onClick={() => addRow("designCosts", { projectId: "", partId: "", hours: "", rate: "", cost: "" })} className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700">
                        <Plus size={14} /> Add part
                      </button>
                      <div className="text-sm">Design cost total: <span className="font-bold">{fmt(totals.design)}</span></div>
                    </div>
                  </div>
                </div>

                {/* Material cost */}
                <div className="border-t border-neutral-100 pt-3">
                  <h5 className="text-sm font-semibold text-neutral-700 mb-2">Material Cost &#x2014; from Inventory</h5>
                  {form.materials.length > 0 && (
                    <div className="border border-neutral-200 rounded-lg overflow-hidden mb-2">
                      <table className="w-full text-sm">
                        <thead className="bg-neutral-50 text-xs text-neutral-500 uppercase">
                          <tr>
                            <th className="px-3 py-2 text-left">Material</th>
                            <th className="px-3 py-2 text-right">Qty</th>
                            <th className="px-3 py-2 text-right">Unit Cost</th>
                            <th className="px-3 py-2 text-right">Cost</th>
                            <th className="w-8"></th>
                          </tr>
                        </thead>
                        <tbody>
                          {form.materials.map((m) => (
                            <tr key={m.id} className="border-t border-neutral-100">
                              <td className="px-3 py-2">{m.name}</td>
                              <td className="px-3 py-2 text-right whitespace-nowrap">{m.qty} {m.unit}</td>
                              <td className="px-3 py-2 text-right">{fmt(m.unitCost)}</td>
                              <td className="px-3 py-2 text-right font-semibold">{fmt(Number(m.qty || 0) * Number(m.unitCost || 0))}</td>
                              <td className="px-2 text-right">
                                <button
                                  onClick={() => setForm({ ...form, materials: form.materials.filter((x) => x.id !== m.id) })}
                                  className="text-neutral-300 hover:text-red-600"
                                  title="Remove"
                                >
                                  <Trash2 size={14} />
                                </button>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                  <div className="flex gap-2 items-center bg-neutral-50 border border-neutral-200 rounded-lg p-2">
                    <select
                      className={`${inputCls} flex-1 min-w-0`}
                      value={matPick.itemId}
                      onChange={(e) => setMatPick({ ...matPick, itemId: e.target.value })}
                    >
                      <option value="">&#x2014; select material from Inventory &#x2014;</option>
                      {[...inventory]
                        .sort((a, b) => (a.name || "").localeCompare(b.name || ""))
                        .map((i) => (
                          <option key={i.id} value={i.id}>
                            {i.name}{i.category ? ` (${i.category})` : ""} &#x2014; {fmt(i.unitCost)}/{i.unit || "unit"}
                          </option>
                        ))}
                    </select>
                    <input
                      type="number"
                      min="0"
                      className={`${inputCls} w-28`}
                      placeholder={pickedItem ? `Qty (${pickedItem.unit || "unit"})` : "Qty"}
                      value={matPick.qty}
                      onChange={(e) => setMatPick({ ...matPick, qty: e.target.value })}
                    />
                    <span className="text-xs text-neutral-500 w-24 text-right shrink-0">
                      {pickedItem && Number(matPick.qty) ? fmt(Number(matPick.qty) * Number(pickedItem.unitCost || 0)) : "\u2014"}
                    </span>
                    <button
                      onClick={addMaterial}
                      disabled={!pickedItem || !Number(matPick.qty)}
                      className="text-red-600 hover:text-red-700 disabled:opacity-30 px-2"
                      title="Add material"
                    >
                      <Plus size={18} />
                    </button>
                  </div>
                  <p className="text-[11px] text-neutral-400 mt-1">Unit cost is taken from Inventory when you add the row and kept with this quotation. Nothing is deducted from stock.</p>
                  <div className="text-right text-sm mt-1">Material total: <span className="font-bold">{fmt(totals.material)}</span></div>
                </div>

                {/* MHR */}
                <div className="border-t border-neutral-100 pt-3">
                  <div className="flex justify-between items-center mb-2">
                    <h5 className="text-sm font-semibold text-neutral-700">Machine Hour Running cost (MHR)</h5>
                    <button onClick={() => setShowMachines(!showMachines)} className="text-xs font-semibold text-red-600 hover:text-red-700">
                      {showMachines ? "Hide machine list" : "Manage machines"}
                    </button>
                  </div>

                  {showMachines && (
                    <div className="border border-neutral-200 rounded-lg p-3 mb-3 bg-neutral-50 space-y-2">
                      <p className="text-xs text-neutral-500">Your machine list &#x2014; appears in the dropdown below. Set the hourly rate (&#x20B9;/hr) once; it pre-fills each time.</p>
                      {machines.map((m) => (
                        <div key={m.id} className="flex gap-2 items-center">
                          <span className="flex-1 text-sm">{m.name}</span>
                          <input
                            type="number"
                            min="0"
                            className={`${inputCls} w-32`}
                            placeholder="&#x20B9; / hour"
                            value={m.rate}
                            onChange={(e) => setMachines(machines.map((x) => (x.id === m.id ? { ...x, rate: e.target.value } : x)))}
                          />
                          <button
                            onClick={() => { if (window.confirm(`Remove "${m.name}" from the machine list?`)) setMachines(machines.filter((x) => x.id !== m.id)); }}
                            className="text-neutral-300 hover:text-red-600"
                            title="Remove machine"
                          >
                            <Trash2 size={14} />
                          </button>
                        </div>
                      ))}
                      <div className="flex gap-2 items-center border-t border-neutral-200 pt-2">
                        <input
                          className={`${inputCls} flex-1`}
                          placeholder="New machine name (e.g. Laser Cutter)"
                          value={newMachine.name}
                          onChange={(e) => setNewMachine({ ...newMachine, name: e.target.value })}
                        />
                        <input
                          type="number"
                          min="0"
                          className={`${inputCls} w-32`}
                          placeholder="&#x20B9; / hour"
                          value={newMachine.rate}
                          onChange={(e) => setNewMachine({ ...newMachine, rate: e.target.value })}
                        />
                        <button onClick={addMachineType} disabled={!newMachine.name.trim()} className="text-red-600 hover:text-red-700 disabled:opacity-30 px-2" title="Add machine">
                          <Plus size={18} />
                        </button>
                      </div>
                    </div>
                  )}

                  {form.mhr.length > 0 && (
                    <div className="border border-neutral-200 rounded-lg overflow-hidden mb-2">
                      <table className="w-full text-sm">
                        <thead className="bg-neutral-50 text-xs text-neutral-500 uppercase">
                          <tr>
                            <th className="px-3 py-2 text-left">Machine</th>
                            <th className="px-3 py-2 text-right">Hours</th>
                            <th className="px-3 py-2 text-right">Rate / hr</th>
                            <th className="px-3 py-2 text-right">Cost</th>
                            <th className="w-8"></th>
                          </tr>
                        </thead>
                        <tbody>
                          {form.mhr.map((m) => (
                            <tr key={m.id} className="border-t border-neutral-100">
                              <td className="px-3 py-2">{m.name}</td>
                              <td className="px-3 py-2 text-right">{m.hours}</td>
                              <td className="px-3 py-2 text-right">{fmt(m.rate)}</td>
                              <td className="px-3 py-2 text-right font-semibold">{fmt(Number(m.hours || 0) * Number(m.rate || 0))}</td>
                              <td className="px-2 text-right">
                                <button
                                  onClick={() => setForm({ ...form, mhr: form.mhr.filter((x) => x.id !== m.id) })}
                                  className="text-neutral-300 hover:text-red-600"
                                  title="Remove"
                                >
                                  <Trash2 size={14} />
                                </button>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                  <div className="flex gap-2 items-center bg-neutral-50 border border-neutral-200 rounded-lg p-2">
                    <select
                      className={`${inputCls} flex-1 min-w-0`}
                      value={mhrPick.machineId}
                      onChange={(e) => {
                        const m = machines.find((x) => x.id === e.target.value);
                        setMhrPick({ ...mhrPick, machineId: e.target.value, rate: m ? String(m.rate || "") : "" });
                      }}
                    >
                      <option value="">&#x2014; select machine &#x2014;</option>
                      {machines.map((m) => (
                        <option key={m.id} value={m.id}>{m.name}</option>
                      ))}
                    </select>
                    <input
                      type="number"
                      min="0"
                      className={`${inputCls} w-24`}
                      placeholder="Hours"
                      value={mhrPick.hours}
                      onChange={(e) => setMhrPick({ ...mhrPick, hours: e.target.value })}
                    />
                    <input
                      type="number"
                      min="0"
                      className={`${inputCls} w-28`}
                      placeholder="&#x20B9; / hour"
                      value={mhrPick.rate}
                      onChange={(e) => setMhrPick({ ...mhrPick, rate: e.target.value })}
                    />
                    <span className="text-xs text-neutral-500 w-20 text-right shrink-0">
                      {Number(mhrPick.hours) && Number(mhrPick.rate) ? fmt(Number(mhrPick.hours) * Number(mhrPick.rate)) : "\u2014"}
                    </span>
                    <button
                      onClick={addMhr}
                      disabled={!mhrPick.machineId || !Number(mhrPick.hours)}
                      className="text-red-600 hover:text-red-700 disabled:opacity-30 px-2"
                      title="Add machine hours"
                    >
                      <Plus size={18} />
                    </button>
                  </div>
                  <div className="text-right text-sm mt-1">MHR total: <span className="font-bold">{fmt(totals.mhr)}</span></div>
                </div>

                {/* Labour - from Employee Master Data */}
                <div className="border-t border-neutral-100 pt-3">
                  <h5 className="text-sm font-semibold text-neutral-700 mb-2">Labour Costs &#x2014; from Employee Master Data</h5>
                  <div className="grid grid-cols-2 md:grid-cols-4 gap-2 mb-3">
                    <div className="bg-neutral-50 border border-neutral-200 rounded-lg p-2.5"><div className="text-[10px] font-semibold text-neutral-400 uppercase">GS Hours</div><div className="text-sm font-bold text-neutral-800">{labGs.hours}</div></div>
                    <div className="bg-neutral-50 border border-neutral-200 rounded-lg p-2.5"><div className="text-[10px] font-semibold text-neutral-400 uppercase">GS Cost</div><div className="text-sm font-bold text-neutral-800">{fmt(labGs.cost)}</div></div>
                    <div className="bg-amber-50 border border-amber-200 rounded-lg p-2.5"><div className="text-[10px] font-semibold text-amber-600 uppercase">OT Hours</div><div className="text-sm font-bold text-amber-700">{labOt.hours}</div></div>
                    <div className="bg-amber-50 border border-amber-200 rounded-lg p-2.5"><div className="text-[10px] font-semibold text-amber-600 uppercase">OT Cost</div><div className="text-sm font-bold text-amber-700">{fmt(labOt.cost)}</div></div>
                  </div>
                  {form.labour.length > 0 && (
                    <div className="border border-neutral-200 rounded-lg overflow-hidden mb-2">
                      <table className="w-full text-xs">
                        <thead className="bg-neutral-50 text-neutral-500">
                          <tr>
                            <th className="text-left px-3 py-2">Employee</th>
                            <th className="text-right px-3 py-2">Hours</th>
                            <th className="text-left px-3 py-2">Type</th>
                            <th className="text-right px-3 py-2">Cost</th>
                            <th className="text-left px-3 py-2">Date</th>
                            <th className="px-3 py-2"></th>
                          </tr>
                        </thead>
                        <tbody>
                          {form.labour.map((l) => (
                            <tr key={l.id} className="border-t border-neutral-100">
                              <td className="px-3 py-1.5">{l.employeeName}</td>
                              <td className="px-3 py-1.5 text-right">{l.hours || "\u2014"}</td>
                              <td className="px-3 py-1.5"><Pill tone={l.shiftType === "OT" ? "amber" : "gray"}>{l.shiftType === "OT" ? "OT" : "GS"}</Pill></td>
                              <td className="px-3 py-1.5 text-right">{fmt(l.cost)}</td>
                              <td className="px-3 py-1.5">{formatDateDMY(l.date)}</td>
                              <td className="px-3 py-1.5 text-right">
                                <button onClick={() => setForm({ ...form, labour: form.labour.filter((x) => x.id !== l.id) })} className="text-neutral-400 hover:text-red-600" title="Remove">
                                  <Trash2 size={13} />
                                </button>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                  <div className="grid grid-cols-12 gap-1.5 items-center bg-neutral-50 border border-neutral-200 rounded-lg p-2">
                    <select className={`${inputCls} col-span-3 px-2`} value={labForm.employeeId} onChange={(e) => updateLabForm({ employeeId: e.target.value })}>
                      <option value="">&#x2014; select employee &#x2014;</option>
                      {employees.map((e) => (
                        <option key={e.id} value={e.id}>{e.name}{e.role ? ` \u00B7 ${e.role}` : ""}</option>
                      ))}
                    </select>
                    <input className={`${inputCls} col-span-2 px-2`} type="number" min="0" placeholder="Hours" value={labForm.hours} onChange={(e) => updateLabForm({ hours: e.target.value })} />
                    <select className={`${inputCls} col-span-2 px-2`} value={labForm.shiftType} onChange={(e) => setLabForm({ ...labForm, shiftType: e.target.value })}>
                      <option value="GS">GS (General Shift)</option>
                      <option value="OT">OT (Overtime)</option>
                    </select>
                    <input className={`${inputCls} col-span-2 px-2`} type="number" min="0" placeholder="&#x20B9; Cost" value={labForm.cost} onChange={(e) => setLabForm({ ...labForm, cost: e.target.value })} />
                    <DateInput className={`${inputCls} col-span-2 px-2`} value={labForm.date} onChange={(e) => setLabForm({ ...labForm, date: e.target.value })} />
                    <button onClick={addLabour} disabled={!labForm.employeeId || !labForm.cost} className="col-span-1 text-red-600 hover:text-red-700 disabled:opacity-30 flex justify-center" title="Add labour entry">
                      <Plus size={16} />
                    </button>
                  </div>
                  {labEmp ? (
                    <p className="text-[11px] text-neutral-400 mt-1.5">{labEmp.name}: monthly salary {fmt(labEmp.salary)} &#x2192; {fmt(hourlyRateOf(labEmp))}/hour (salary &#xF7; 30 days &#xF7; 8 hrs). Cost fills in from the hours &#x2014; you can still edit it.</p>
                  ) : (
                    <p className="text-[11px] text-neutral-400 mt-1.5">Pick an employee &#x2014; the cost is worked out from the monthly salary in Employee Master Data.</p>
                  )}
                  {employees.length === 0 && <p className="text-[11px] text-neutral-400 mt-1">No employees added yet &#x2014; add some in Employee Master Data first.</p>}
                  <div className="text-right text-sm mt-1">Labour total: <span className="font-bold">{fmt(totals.labour)}</span></div>
                </div>

                {/* Outsourcing Requirements */}
                <div className="border-t border-neutral-100 pt-3">
                  <h5 className="text-sm font-semibold text-neutral-700 mb-2">Outsourcing Requirements</h5>
                  <div className="space-y-2">
                    {form.outsourcing.map((o, idx) => (
                      <div key={o.id} className="flex gap-2 items-start">
                        <span className="text-xs text-neutral-400 mt-2.5 w-5 shrink-0">{idx + 1}.</span>
                        <textarea
                          className={`${inputCls} flex-1 min-h-[70px] resize-y`}
                          value={o.text}
                          onChange={(e) => updateRow("outsourcing", o.id, { text: e.target.value })}
                          placeholder="Describe the outsourcing requirement&#x2026;"
                        />
                        <input
                          className={`${inputCls} w-36`}
                          type="number"
                          min="0"
                          placeholder="&#x20B9; Cost"
                          value={o.cost || ""}
                          onChange={(e) => updateRow("outsourcing", o.id, { cost: e.target.value })}
                        />
                        {form.outsourcing.length > 1 && (
                          <button onClick={() => removeRow("outsourcing", o.id)} className="text-neutral-300 hover:text-red-600 mt-2" title="Remove"><Trash2 size={15} /></button>
                        )}
                      </div>
                    ))}
                    <div className="flex justify-between items-center">
                      <button onClick={() => addRow("outsourcing", { text: "", cost: "" })} className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700">
                        <Plus size={14} /> Add outsourcing requirement
                      </button>
                      <div className="text-sm">Outsourcing total: <span className="font-bold">{fmt(totals.outsourcing)}</span></div>
                    </div>
                  </div>
                </div>

                {/* Summary */}
                <div className="border-t border-neutral-200 pt-3 grid grid-cols-3 md:grid-cols-6 gap-2 text-center">
                  <div className="bg-neutral-50 rounded-lg p-2"><div className="text-[11px] uppercase text-neutral-500">Design</div><div className="font-bold">{fmt(totals.design)}</div></div>
                  <div className="bg-neutral-50 rounded-lg p-2"><div className="text-[11px] uppercase text-neutral-500">Material</div><div className="font-bold">{fmt(totals.material)}</div></div>
                  <div className="bg-neutral-50 rounded-lg p-2"><div className="text-[11px] uppercase text-neutral-500">MHR</div><div className="font-bold">{fmt(totals.mhr)}</div></div>
                  <div className="bg-neutral-50 rounded-lg p-2"><div className="text-[11px] uppercase text-neutral-500">Labour</div><div className="font-bold">{fmt(totals.labour)}</div></div>
                  <div className="bg-neutral-50 rounded-lg p-2"><div className="text-[11px] uppercase text-neutral-500">Outsourcing</div><div className="font-bold">{fmt(totals.outsourcing)}</div></div>
                  <div className="bg-red-50 border border-red-200 rounded-lg p-2"><div className="text-[11px] uppercase text-red-600">Production Cost</div><div className="font-bold text-red-700">{fmt(totals.total)}</div></div>
                </div>
                <div className="flex items-center justify-end gap-3 flex-wrap text-sm">
                  <span className="text-neutral-600">Overheads (internal, %)</span>
                  <input type="number" min="0" step="0.01" className={`${inputCls} w-24`} placeholder="e.g. 5" value={form.overheadPct || ""} onChange={(e) => setForm({ ...form, overheadPct: e.target.value })} />
                  {Number(form.overheadPct) > 0 && (
                    <span className="text-neutral-600">+ {fmt(totals.overhead)} = <span className="font-bold text-red-700">{fmt(totals.costWithOverhead)}</span></span>
                  )}
                </div>
              </div>
            </QuotationSection>

            {/* 4 - Part-wise Billing Amount */}
            <QuotationSection number="4" title="Part-wise Billing Amount" subtitle="Quotation ID (from the Internal Quotation ID in 1), Part ID, Part Name and Amount &#x2014; use + to add more parts.">
              <div className="space-y-2">
                <div className="grid grid-cols-12 gap-2 text-[11px] font-semibold text-neutral-500 uppercase px-1">
                  <span className="col-span-3">Quotation ID</span>
                  <span className="col-span-2">Part ID</span>
                  <span className="col-span-4">Part Name</span>
                  <span className="col-span-2">Amount</span>
                  <span className="col-span-1"></span>
                </div>
                {form.partBilling.map((p) => (
                  <div key={p.id} className="grid grid-cols-12 gap-2 items-center">
                    <div className={`${inputCls} col-span-3 bg-neutral-50 text-neutral-700 flex items-center truncate`}>
                      {form.projectId || <span className="text-neutral-400">From 1</span>}
                    </div>
                    <div className="col-span-2">
                      <input
                        className={`${inputCls} w-full ${dupBilling.has(partKey(p.partId)) ? "border-red-400 bg-red-50" : ""}`}
                        placeholder="Part ID"
                        value={p.partId || ""}
                        onChange={(e) => updateRow("partBilling", p.id, { partId: e.target.value })}
                      />
                      {dupBilling.has(partKey(p.partId)) && <span className="text-[11px] text-red-600">Already used</span>}
                    </div>
                    <input className={`${inputCls} col-span-4`} placeholder="Part name" value={p.part || ""} onChange={(e) => updateRow("partBilling", p.id, { part: e.target.value })} />
                    <input className={`${inputCls} col-span-2`} type="number" min="0" placeholder="&#x20B9; Amount" value={p.amount || ""} onChange={(e) => updateRow("partBilling", p.id, { amount: e.target.value })} />
                    <div className="col-span-1 flex justify-center">
                      {form.partBilling.length > 1 && (
                        <button onClick={() => removeRow("partBilling", p.id)} className="text-neutral-300 hover:text-red-600" title="Remove"><Trash2 size={15} /></button>
                      )}
                    </div>
                  </div>
                ))}
                <div className="flex justify-between items-center">
                  <button onClick={() => addRow("partBilling", { projectId: "", partId: "", part: "", amount: "" })} className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700">
                    <Plus size={14} /> Add part
                  </button>
                  <div className="text-sm">Total billing amount: <span className="font-bold">{fmt(totals.billing)}</span></div>
                </div>

                {/* GST - type and rates typed by hand */}
                <div className="border-t border-neutral-200 pt-3 mt-2 space-y-2">
                  <div className="flex items-center gap-3 flex-wrap">
                    <span className="text-sm font-semibold text-neutral-700">GST</span>
                    <select className={`${inputCls} w-44`} value={form.gstType || "cgst_sgst"} onChange={(e) => setForm({ ...form, gstType: e.target.value })}>
                      <option value="cgst_sgst">SGST + CGST</option>
                      <option value="igst">IGST</option>
                      <option value="none">No GST</option>
                    </select>
                  </div>
                  {(form.gstType || "cgst_sgst") === "cgst_sgst" && (
                    <div className="grid grid-cols-2 gap-3 max-w-md">
                      <label className="text-xs text-neutral-500">SGST rate (%)
                        <input type="number" min="0" step="0.01" className={`${inputCls} w-full`} placeholder="e.g. 9" value={form.sgstRate || ""} onChange={(e) => setForm({ ...form, sgstRate: e.target.value })} />
                      </label>
                      <label className="text-xs text-neutral-500">CGST rate (%)
                        <input type="number" min="0" step="0.01" className={`${inputCls} w-full`} placeholder="e.g. 9" value={form.cgstRate || ""} onChange={(e) => setForm({ ...form, cgstRate: e.target.value })} />
                      </label>
                    </div>
                  )}
                  {form.gstType === "igst" && (
                    <label className="text-xs text-neutral-500 block max-w-[14rem]">IGST rate (%)
                      <input type="number" min="0" step="0.01" className={`${inputCls} w-full`} placeholder="e.g. 18" value={form.igstRate || ""} onChange={(e) => setForm({ ...form, igstRate: e.target.value })} />
                    </label>
                  )}
                  <div className="text-sm text-right space-y-0.5">
                    {totals.gstType === "cgst_sgst" && (<>
                      <div>SGST: <span className="font-semibold">{fmt(totals.sgst)}</span></div>
                      <div>CGST: <span className="font-semibold">{fmt(totals.cgst)}</span></div>
                    </>)}
                    {totals.gstType === "igst" && <div>IGST: <span className="font-semibold">{fmt(totals.igst)}</span></div>}
                    <div className="text-red-700">Final Quote: <span className="font-bold">{fmt(totals.finalQuote)}</span></div>
                  </div>
                </div>
              </div>
            </QuotationSection>

            {/* 5 - Timeline */}
            <QuotationSection number="5" title="Timeline" subtitle="Add timeline stages (Plan, Design, Work &#x2026;) with From and To dates. Stages are managed with &#x201C;Manage Timeline&#x201D;.">
              <div className="space-y-3">
                <div className="flex justify-end">
                  <button onClick={() => setShowTimelineTags(!showTimelineTags)} className="text-xs font-semibold text-red-600 hover:text-red-700">
                    {showTimelineTags ? "Hide Manage Timeline" : "Manage Timeline"}
                  </button>
                </div>
                {showTimelineTags && (
                  <div className="border border-neutral-200 rounded-lg p-3 bg-neutral-50 space-y-2">
                    <p className="text-xs text-neutral-500">Timeline tags &#x2014; these appear in the dropdown below.</p>
                    <div className="flex flex-wrap gap-2">
                      {timelineTags.map((t) => (
                        <span key={t.id} className="inline-flex items-center gap-1 bg-white border border-neutral-200 rounded-full pl-3 pr-2 py-1 text-sm">
                          {t.name}
                          <button
                            onClick={() => { if (window.confirm(`Remove the "${t.name}" tag from the list?`)) setTimelineTags(timelineTags.filter((x) => x.id !== t.id)); }}
                            className="text-neutral-300 hover:text-red-600"
                            title="Remove tag"
                          >
                            <Trash2 size={12} />
                          </button>
                        </span>
                      ))}
                    </div>
                    <div className="flex gap-2 items-center border-t border-neutral-200 pt-2">
                      <input
                        className={`${inputCls} flex-1`}
                        placeholder="New timeline tag (e.g. Testing, Dispatch)"
                        value={newTag}
                        onChange={(e) => setNewTag(e.target.value)}
                        onKeyDown={(e) => { if (e.key === "Enter") addTimelineTag(); }}
                      />
                      <button onClick={addTimelineTag} disabled={!newTag.trim()} className="text-red-600 hover:text-red-700 disabled:opacity-30 px-2" title="Add tag">
                        <Plus size={18} />
                      </button>
                    </div>
                  </div>
                )}

                {form.timeline.length > 0 && (
                  <div className="border border-neutral-200 rounded-lg overflow-hidden">
                    <table className="w-full text-sm">
                      <thead className="bg-neutral-50 text-xs text-neutral-500 uppercase">
                        <tr>
                          <th className="px-3 py-2 text-left">Stage</th>
                          <th className="px-3 py-2 text-left">From</th>
                          <th className="px-3 py-2 text-left">To</th>
                          <th className="px-3 py-2 text-right">No. of Days</th>
                          <th className="w-8"></th>
                        </tr>
                      </thead>
                      <tbody>
                        {form.timeline.map((t) => (
                          <tr key={t.id} className="border-t border-neutral-100">
                            <td className="px-3 py-2 font-medium">{t.tag}</td>
                            <td className="px-3 py-2">{formatDateDMY(t.from)}</td>
                            <td className="px-3 py-2">{formatDateDMY(t.to)}</td>
                            <td className="px-3 py-2 text-right font-semibold">{dayLabel(daysInclusive(t.from, t.to))}</td>
                            <td className="px-2 text-right">
                              <button onClick={() => setForm({ ...form, timeline: form.timeline.filter((x) => x.id !== t.id) })} className="text-neutral-300 hover:text-red-600" title="Remove">
                                <Trash2 size={14} />
                              </button>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}

                <div className="grid grid-cols-12 gap-2 items-end bg-neutral-50 border border-neutral-200 rounded-lg p-2">
                  <div className="col-span-4">
                    <select className={`${inputCls} w-full`} value={tlPick.tagId} onChange={(e) => setTlPick({ ...tlPick, tagId: e.target.value })}>
                      <option value="">&#x2014; select stage &#x2014;</option>
                      {timelineTags.map((t) => (<option key={t.id} value={t.id}>{t.name}</option>))}
                    </select>
                  </div>
                  <div className="col-span-3">
                    <span className="text-[11px] text-neutral-500">From</span>
                    <DateInput className={`${inputCls} w-full`} value={tlPick.from} onChange={(e) => setTlPick({ ...tlPick, from: e.target.value })} />
                  </div>
                  <div className="col-span-3">
                    <span className="text-[11px] text-neutral-500">To</span>
                    <DateInput className={`${inputCls} w-full`} min={tlPick.from || undefined} value={tlPick.to} onChange={(e) => setTlPick({ ...tlPick, to: e.target.value })} />
                  </div>
                  <button
                    onClick={addTimeline}
                    disabled={!tlPick.tagId || !tlPick.from || !tlPick.to || tlBad}
                    className="col-span-2 text-red-600 hover:text-red-700 disabled:opacity-30 flex justify-center pb-2"
                    title="Add timeline stage"
                  >
                    <Plus size={18} />
                  </button>
                </div>
                {tlBad && <p className="text-xs text-red-600">The &#x201C;To&#x201D; date can&#x2019;t be before the &#x201C;From&#x201D; date.</p>}
                {tlPick.from && tlPick.to && !tlBad && (
                  <p className="text-xs text-neutral-600">Duration: <span className="font-bold">{dayLabel(daysInclusive(tlPick.from, tlPick.to))}</span> <span className="text-neutral-400">(counting both the From and To dates)</span></p>
                )}
              </div>
            </QuotationSection>

            {/* 6 - Terms and Conditions */}
            <QuotationSection number="6" title="Terms and Conditions" subtitle="Use + to add another term.">
              <div className="space-y-2">
                {form.terms.map((t, idx) => (
                  <div key={t.id} className="flex gap-2 items-start">
                    <span className="text-xs text-neutral-400 mt-2.5 w-5 shrink-0">{idx + 1}.</span>
                    <textarea
                      className={`${inputCls} flex-1 min-h-[60px] resize-y`}
                      value={t.text}
                      onChange={(e) => updateRow("terms", t.id, { text: e.target.value })}
                      placeholder="e.g. Payment: 50% advance, balance before delivery"
                    />
                    {form.terms.length > 1 && (
                      <button onClick={() => removeRow("terms", t.id)} className="text-neutral-300 hover:text-red-600 mt-2" title="Remove"><Trash2 size={15} /></button>
                    )}
                  </div>
                ))}
                <button onClick={() => addRow("terms", { text: "" })} className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700">
                  <Plus size={14} /> Add term
                </button>
              </div>
            </QuotationSection>

            {/* Final Quote (what the customer pays) - production cost stays internal */}
            <div className="border-2 border-red-200 bg-red-50 rounded-xl p-4">
              <div className="flex justify-between items-center flex-wrap gap-3">
                <div>
                  <div className="text-xs font-semibold uppercase tracking-wide text-red-600">Final Quote</div>
                  <div className="text-[11px] text-neutral-500 mt-0.5">
                    Part-wise billing {fmt(totals.billing)} + GST {fmt(totals.gst)}
                  </div>
                </div>
                <div className="text-3xl font-bold text-red-700">{fmt(totals.finalQuote)}</div>
              </div>
              <div className="flex justify-between text-xs border-t border-red-200 mt-3 pt-2 text-neutral-500">
                <span>Internal total production cost (not shown to the customer)</span>
                <span className="font-semibold text-neutral-700">{fmt(totals.total)}{Number(form.overheadPct) > 0 ? ` \u00B7 incl. overheads ${fmt(totals.costWithOverhead)}` : ""}</span>
              </div>
            </div>

            {/* Company seal - on demand */}
            <div className="border border-neutral-200 rounded-xl p-4 bg-white">
              <label className="flex items-center gap-2 cursor-pointer select-none">
                <input type="checkbox" className="w-4 h-4 accent-red-600" checked={!!form.showSeal} onChange={(e) => setForm({ ...form, showSeal: e.target.checked })} />
                <span className="font-bold text-neutral-900 text-sm">Include Company Seal</span>
                <span className="text-[11px] text-neutral-400">Tick to show the seal circle in the PDF.</span>
              </label>
              {form.showSeal && (
                <div className="flex justify-end pr-2 mt-3">
                  <div className="w-28 h-28 rounded-full border-2 border-dashed border-neutral-400 flex items-center justify-center text-center text-xs font-semibold text-neutral-400 uppercase tracking-wide">
                    Company<br />seal
                  </div>
                </div>
              )}
            </div>

            {/* Approval signatures - on demand */}
            <div className="border border-neutral-200 rounded-xl p-4 bg-white">
              <label className="flex items-center gap-2 cursor-pointer select-none">
                <input type="checkbox" className="w-4 h-4 accent-red-600" checked={!!form.showSignatures} onChange={(e) => setForm({ ...form, showSignatures: e.target.checked })} />
                <span className="font-bold text-neutral-900 text-sm">Include Approval Signatures</span>
                <span className="text-[11px] text-neutral-400">Tick to show signature blocks in the PDF.</span>
              </label>
              {form.showSignatures && (<>
              <div className="flex justify-between items-center flex-wrap gap-2 mb-4 mt-3">
                <p className="text-[11px] text-neutral-400">Choose how many signatures the document needs, then pick each Authorised Signatory from Employee Master Data.</p>
                <div className="inline-flex rounded-lg border border-neutral-300 overflow-hidden">
                  {[1, 2, 3].map((n) => (
                    <button
                      key={n}
                      type="button"
                      onClick={() => setForm({ ...form, signatoryCount: n })}
                      className={`px-3 py-1.5 text-xs font-semibold transition ${form.signatoryCount === n ? "bg-red-600 text-white" : "bg-white text-neutral-600 hover:bg-neutral-50"}`}
                    >
                      {n} sign{n > 1 ? "s" : ""}
                    </button>
                  ))}
                </div>
              </div>
              <div className={`flex ${form.signatoryCount === 1 ? "justify-end" : "justify-between"} gap-4`}>
                {form.signatories.slice(0, form.signatoryCount).map((sg, i) => (
                  <div key={i} className="w-56 text-center">
                    <select className={`${inputCls} w-full text-xs`} value={sg.employeeId} onChange={(e) => pickSignatory(i, e.target.value)}>
                      <option value="">&#x2014; select Authorised Signatory &#x2014;</option>
                      {employees
                        .filter((e) => e.workStatus === "Active" || e.id === sg.employeeId)
                        .map((e) => (<option key={e.id} value={e.id}>{e.name}{e.role ? ` \u00B7 ${e.role}` : ""}</option>))}
                    </select>
                    <div className="h-12" />
                    <div className="border-t border-neutral-500 pt-1">
                      <div className="text-sm font-bold text-neutral-800 min-h-[20px]">{sg.name}</div>
                      <div className="text-xs text-neutral-500 min-h-[16px]">{sg.designation}</div>
                    </div>
                  </div>
                ))}
              </div>
              {employees.length === 0 && <p className="text-[11px] text-neutral-400 mt-2">No employees added yet &#x2014; add some in Employee Master Data first.</p>}
              </>)}
            </div>

            <div className="flex justify-end gap-2 items-center">
              <button
                onClick={() => printQuotation({ ...form, projectId: form.projectId.trim() }, activeId, "internal")}
                className="inline-flex items-center gap-1.5 border border-neutral-300 hover:border-red-400 hover:text-red-600 text-neutral-700 text-sm font-semibold px-4 py-2 rounded-lg transition"
              >
                <Printer size={15} /> Internal Costing PDF
              </button>
              <button
                onClick={() => printQuotation({ ...form, projectId: form.projectId.trim() }, activeId, "customer")}
                className="inline-flex items-center gap-1.5 border border-neutral-300 hover:border-red-400 hover:text-red-600 text-neutral-700 text-sm font-semibold px-4 py-2 rounded-lg transition"
              >
                <Printer size={15} /> Customer Quote PDF
              </button>
              <button onClick={() => setOpen(false)} className="px-4 py-2 text-sm font-semibold text-neutral-600 hover:text-neutral-900">Cancel</button>
              {hasDupPartIds && <span className="text-xs text-red-600 mr-1">Fix the duplicate Part IDs to save.</span>}
              <AddButton onClick={save} text={editingId ? "Save changes" : "Save Quotation"} disabled={!form.projectId.trim() || !!idWarning || hasDupPartIds} />
            </div>
          </div>
        </Modal>
      )}
    </div>
  );
}


function QuotationPrintLayout({ q, company, files, mode = "customer" }) {
  const internal = mode === "internal";
  const t = quotationTotals(q);
  const th = { textAlign: "left", padding: 6, borderBottom: "1px solid #333" };
  const thr = { ...th, textAlign: "right" };
  const td = { padding: 6, borderBottom: "1px solid #eee" };
  const tdr = { ...td, textAlign: "right" };
  const h3 = { fontSize: 13, margin: "18px 0 6px", borderBottom: "2px solid #dc2626", paddingBottom: 3 };
  const tbl = { width: "100%", borderCollapse: "collapse", fontSize: 11 };
  const fileLine = (label, list) =>
    list && list.length ? (
      <p style={{ fontSize: 11, margin: "2px 0" }}><strong>{label}:</strong> {list.join(", ")}</p>
    ) : null;
  const filled = (arr, key) => (arr || []).filter((r) => String(r[key] || "").trim());
  const outsourcing = (q.outsourcing || []).filter((o) => String(o.text || "").trim() || Number(o.cost));
  const parts = (q.partBilling || []).filter((p) => String(p.part || "").trim() || String(p.partId || "").trim() || Number(p.amount));
  const timeline = (q.timeline || []);
  const signCount = [1, 2, 3].includes(q.signatoryCount) ? q.signatoryCount : 1;
  const signers = [0, 1, 2].slice(0, signCount).map((i) => (q.signatories && q.signatories[i]) || {});
  const designRows = q.designCosts && q.designCosts.length ? q.designCosts : [{ id: "legacy", projectId: "", partId: "", cost: q.designCost }];
  const terms = filled(q.terms, "text");

  return (
    <>
    {/* Footer repeats at the bottom of every printed page (fixed) - the table's tfoot reserves its space so content never runs under it. */}
    <div style={{ position: "fixed", left: 0, right: 0, bottom: 0, background: "#fff", padding: "0 24px" }}>
      <div style={{ borderTop: "2px solid #dc2626", paddingTop: 5, textAlign: "center", fontSize: 10, color: "#444" }}>
        1-8, Rajeshwari Nagar, kavalcheri Road, Thirumazhisai, Chennai - 600124
      </div>
    </div>
    <table style={{ width: "100%", borderCollapse: "collapse" }}>
    <tbody><tr><td style={{ padding: 0 }}>
    <div style={{ fontFamily: "Arial, sans-serif", padding: 24 }}>
      <div style={{ display: "flex", justifyContent: "space-between" }}>
        <div>
          <h1 style={{ fontSize: 20, marginBottom: 2 }}>{company?.name || "Company"}</h1>
          <p style={{ fontSize: 12, color: "#666", margin: 0 }}>{company?.address}</p>
          <p style={{ fontSize: 12, color: "#666", margin: 0 }}>GSTIN: {company?.gstin || "\u2014"}</p>
        </div>
        <div style={{ textAlign: "right" }}>
          <h2 style={{ fontSize: 18, margin: 0 }}>{internal ? "INTERNAL COSTING SHEET" : "QUOTATION"}</h2>
          {internal && <p style={{ fontSize: 11, color: "#dc2626", margin: 0, fontWeight: "bold" }}>Confidential &#x2014; not for the customer</p>}
          <p style={{ fontSize: 12, margin: 0 }}>Internal Quotation ID: <strong>{q.projectId}</strong></p>
          <p style={{ fontSize: 12, margin: 0 }}>Date: {formatDateDMY(q.date)}</p>
        </div>
      </div>

      <h3 style={h3}>Pre-order Requirement</h3>
      <p style={{ fontSize: 12, fontWeight: "bold", margin: "4px 0 2px" }}>Mockup requirements</p>
      <p style={{ fontSize: 11, whiteSpace: "pre-wrap", margin: 0 }}>{q.mockupNotes || "\u2014"}</p>
      <p style={{ fontSize: 11, margin: "8px 0 2px" }}><strong>Ownership:</strong> {q.ownership || "\u2014"}</p>
      {fileLine("Mockup files", files?.mockup)}
      {fileLine("Ownership documents", files?.ownership)}
      {fileLine("Design files", files?.design)}

      {internal && (<>
      <h3 style={h3}>Costing</h3>
      <p style={{ fontSize: 12, fontWeight: "bold", margin: "4px 0 4px" }}>Design Cost (3D design)</p>
      <table style={tbl}>
        <thead><tr><th style={th}>Quotation ID</th><th style={th}>Part ID</th><th style={thr}>Hrs</th><th style={thr}>Rate / Hr</th><th style={thr}>Design Cost</th></tr></thead>
        <tbody>
          {designRows.map((d) => (
            <tr key={d.id}><td style={td}>{q.projectId || "\u2014"}</td><td style={td}>{d.partId || "\u2014"}</td><td style={tdr}>{d.hours || "\u2014"}</td><td style={tdr}>{d.rate ? fmt(d.rate) : "\u2014"}</td><td style={tdr}>{fmt(d.cost)}</td></tr>
          ))}
          <tr style={{ fontWeight: "bold", color: "#dc2626" }}><td style={td} colSpan={4}>Design cost total</td><td style={tdr}>{fmt(t.design)}</td></tr>
        </tbody>
      </table>

      {(q.materials || []).length > 0 && (
        <>
          <p style={{ fontSize: 12, fontWeight: "bold", margin: "12px 0 4px" }}>Material Cost</p>
          <table style={tbl}>
            <thead><tr><th style={th}>Material</th><th style={thr}>Qty</th><th style={thr}>Unit Cost</th><th style={thr}>Cost</th></tr></thead>
            <tbody>
              {q.materials.map((m) => (
                <tr key={m.id}><td style={td}>{m.name}</td><td style={tdr}>{m.qty} {m.unit}</td><td style={tdr}>{fmt(m.unitCost)}</td><td style={tdr}>{fmt(Number(m.qty || 0) * Number(m.unitCost || 0))}</td></tr>
              ))}
              <tr style={{ fontWeight: "bold", color: "#dc2626" }}><td style={td} colSpan={3}>Material total</td><td style={tdr}>{fmt(t.material)}</td></tr>
            </tbody>
          </table>
        </>
      )}

      {(q.mhr || []).length > 0 && (
        <>
          <p style={{ fontSize: 12, fontWeight: "bold", margin: "12px 0 4px" }}>Machine Hour Running Cost (MHR)</p>
          <table style={tbl}>
            <thead><tr><th style={th}>Machine</th><th style={thr}>Hours</th><th style={thr}>Rate / hr</th><th style={thr}>Cost</th></tr></thead>
            <tbody>
              {q.mhr.map((m) => (
                <tr key={m.id}><td style={td}>{m.name}</td><td style={tdr}>{m.hours}</td><td style={tdr}>{fmt(m.rate)}</td><td style={tdr}>{fmt(Number(m.hours || 0) * Number(m.rate || 0))}</td></tr>
              ))}
              <tr style={{ fontWeight: "bold", color: "#dc2626" }}><td style={td} colSpan={3}>MHR total</td><td style={tdr}>{fmt(t.mhr)}</td></tr>
            </tbody>
          </table>
        </>
      )}

      {(q.labour || []).length > 0 && (
        <>
          <p style={{ fontSize: 12, fontWeight: "bold", margin: "12px 0 4px" }}>Labour Costs</p>
          <table style={tbl}>
            <thead><tr><th style={th}>Employee</th><th style={thr}>Hours</th><th style={th}>Type</th><th style={th}>Date</th><th style={thr}>Cost</th></tr></thead>
            <tbody>
              {q.labour.map((l) => (
                <tr key={l.id}><td style={td}>{l.employeeName}</td><td style={tdr}>{l.hours || "\u2014"}</td><td style={td}>{l.shiftType === "OT" ? "OT" : "GS"}</td><td style={td}>{formatDateDMY(l.date)}</td><td style={tdr}>{fmt(l.cost)}</td></tr>
              ))}
              <tr style={{ fontWeight: "bold", color: "#dc2626" }}><td style={td} colSpan={4}>Labour total</td><td style={tdr}>{fmt(t.labour)}</td></tr>
            </tbody>
          </table>
        </>
      )}

      {outsourcing.length > 0 && (
        <>
          <p style={{ fontSize: 12, fontWeight: "bold", margin: "12px 0 4px" }}>Outsourcing Requirements</p>
          <table style={tbl}>
            <thead><tr><th style={th}>#</th><th style={th}>Requirement</th><th style={thr}>Cost</th></tr></thead>
            <tbody>
              {outsourcing.map((o, i) => (
                <tr key={o.id}><td style={td}>{i + 1}</td><td style={{ ...td, whiteSpace: "pre-wrap" }}>{o.text}</td><td style={tdr}>{fmt(o.cost)}</td></tr>
              ))}
              <tr style={{ fontWeight: "bold", color: "#dc2626" }}><td style={td} colSpan={2}>Outsourcing total cost</td><td style={tdr}>{fmt(t.outsourcing)}</td></tr>
            </tbody>
          </table>
        </>
      )}

      <div style={{ display: "flex", justifyContent: "flex-end", marginTop: 12 }}>
        <table style={{ fontSize: 12, width: 280 }}>
          <tbody>
            <tr><td style={{ padding: 3 }}>Design</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(t.design)}</td></tr>
            <tr><td style={{ padding: 3 }}>Material</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(t.material)}</td></tr>
            <tr><td style={{ padding: 3 }}>MHR</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(t.mhr)}</td></tr>
            <tr><td style={{ padding: 3 }}>Labour</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(t.labour)}</td></tr>
            <tr><td style={{ padding: 3 }}>Outsourcing</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(t.outsourcing)}</td></tr>
            <tr style={{ borderTop: "2px solid #dc2626", fontWeight: "bold", color: "#dc2626" }}><td style={{ padding: 3 }}>Total Production Cost</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(t.total)}</td></tr>
            {Number(q.overheadPct) > 0 && (<>
              <tr style={{ color: "#dc2626" }}><td style={{ padding: 3 }}>Overheads ({q.overheadPct}%)</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(t.overhead)}</td></tr>
              <tr style={{ fontWeight: "bold", color: "#dc2626" }}><td style={{ padding: 3 }}>Cost incl. overheads</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(t.costWithOverhead)}</td></tr>
            </>)}
          </tbody>
        </table>
      </div>

      </>)}

      {parts.length > 0 && (
        <>
          <h3 style={h3}>Part-wise Billing Amount</h3>
          <table style={tbl}>
            <thead><tr><th style={th}>Quotation ID</th><th style={th}>Part ID</th><th style={th}>Part Name</th><th style={thr}>Amount</th></tr></thead>
            <tbody>
              {parts.map((p) => (
                <tr key={p.id}><td style={td}>{q.projectId || "\u2014"}</td><td style={td}>{p.partId || "\u2014"}</td><td style={td}>{p.part}</td><td style={tdr}>{fmt(p.amount)}</td></tr>
              ))}
              <tr style={{ fontWeight: "bold", color: "#dc2626" }}><td style={td} colSpan={3}>Total billing amount</td><td style={tdr}>{fmt(t.billing)}</td></tr>
              {t.gstType === "cgst_sgst" && (<>
                <tr><td style={td} colSpan={3}>SGST @ {Number(q.sgstRate || 0)}%</td><td style={tdr}>{fmt(t.sgst)}</td></tr>
                <tr><td style={td} colSpan={3}>CGST @ {Number(q.cgstRate || 0)}%</td><td style={tdr}>{fmt(t.cgst)}</td></tr>
              </>)}
              {t.gstType === "igst" && <tr><td style={td} colSpan={3}>IGST @ {Number(q.igstRate || 0)}%</td><td style={tdr}>{fmt(t.igst)}</td></tr>}
            </tbody>
          </table>
        </>
      )}

      {timeline.length > 0 && (
        <>
          <h3 style={h3}>Timeline</h3>
          <table style={tbl}>
            <thead><tr><th style={th}>Stage</th><th style={th}>From</th><th style={th}>To</th><th style={thr}>No. of Days</th></tr></thead>
            <tbody>
              {timeline.map((x) => (
                <tr key={x.id}><td style={td}>{x.tag}</td><td style={td}>{formatDateDMY(x.from)}</td><td style={td}>{formatDateDMY(x.to)}</td><td style={tdr}>{dayLabel(daysInclusive(x.from, x.to))}</td></tr>
              ))}
            </tbody>
          </table>
        </>
      )}

      {terms.length > 0 && (
        <>
          <h3 style={h3}>Terms and Conditions</h3>
          <ol style={{ fontSize: 11, margin: 0, paddingLeft: 18 }}>
            {terms.map((x) => (<li key={x.id} style={{ whiteSpace: "pre-wrap", marginBottom: 4 }}>{x.text}</li>))}
          </ol>
        </>
      )}

      <div style={{ marginTop: 20, border: "2px solid #dc2626", borderRadius: 6, padding: "10px 14px", display: "flex", justifyContent: "space-between", alignItems: "center", pageBreakInside: "avoid" }}>
        <span style={{ fontSize: 13, fontWeight: "bold", textTransform: "uppercase", color: "#dc2626" }}>Final Quote{t.gst > 0 ? " (incl. GST)" : ""}</span>
        <span style={{ fontSize: 20, fontWeight: "bold", color: "#dc2626" }}>{fmt(t.finalQuote)}</span>
      </div>

      {(q.showSeal !== false || q.showSignatures !== false) && (
      <div style={{ pageBreakInside: "avoid" }}>
        {q.showSeal !== false && (
        <div style={{ display: "flex", justifyContent: "flex-end", marginTop: 40 }}>
          <div style={{ width: 120, height: 120, borderRadius: "50%", border: "2px dashed #888", display: "flex", alignItems: "center", justifyContent: "center", textAlign: "center", fontSize: 11, fontWeight: "bold", color: "#888", textTransform: "uppercase" }}>
            Company<br />seal
          </div>
        </div>
        )}

        {/* Approval signatures: 1 - right - 2 - left + right - 3 - left + middle + right */}
        {q.showSignatures !== false && (
        <div style={{ display: "flex", justifyContent: signCount === 1 ? "flex-end" : "space-between", marginTop: q.showSeal !== false ? 16 : 40 }}>
          {signers.map((sg, i) => (
            <div key={i} style={{ width: 190, textAlign: "center" }}>
              <div style={{ height: 48 }} />
              <div style={{ borderTop: "1px solid #333", paddingTop: 4 }}>
                <div style={{ fontSize: 12, fontWeight: "bold", minHeight: 16 }}>{sg.name || ""}</div>
                <div style={{ fontSize: 11, color: "#555", minHeight: 14 }}>{sg.designation || ""}</div>
              </div>
            </div>
          ))}
        </div>
        )}
      </div>
      )}
    </div>
    </td></tr></tbody>
    <tfoot><tr><td style={{ padding: 0 }}><div style={{ height: 44 }} /></td></tr></tfoot>
    </table>
    </>
  );
}

// ---------- main app ----------
export default function NovaOps() {
  const { session, permissions, signOut } = useAuth();
  const isAdmin = !!permissions?.is_admin;
  const allowedTabIds = isAdmin ? null : (permissions?.allowed_tabs || []);

  const [loading, setLoading] = useState(true);
  const [tab, setTab] = useState("overview");

  const [inventory, setInventory] = useState([]);
  const [attendance, setAttendance] = useState([]);
  const [employees, setEmployees] = useState([]);
  const [finance, setFinance] = useState([]);
  const [orders, setOrders] = useState([]);
  const [payments, setPayments] = useState([]);
  const [deliveryDocs, setDeliveryDocs] = useState([]);
  const [payrollSlips, setPayrollSlips] = useState([]);
  const [legalDocs, setLegalDocs] = useState([]);
  const [assets, setAssets] = useState([]);
  const [partyRegistrations, setPartyRegistrations] = useState([]);
  const [productionWorkflow, setProductionWorkflow] = useState([]);
  const [legalDocCategories, setLegalDocCategories] = useState([]);
  const [materialRequests, setMaterialRequests] = useState([]);
  const [purchaseOrders, setPurchaseOrders] = useState([]);
  const [quotations, setQuotations] = useState([]);
  const [quotationMachines, setQuotationMachines] = useState(DEFAULT_QUOTATION_MACHINES);
  const [timelineTags, setTimelineTags] = useState(DEFAULT_TIMELINE_TAGS);
  const [whatsappRecipients, setWhatsappRecipients] = useState([]);
  const [hrPolicies, setHrPolicies] = useState(DEFAULT_HR_POLICIES);
  const [directorDesk, setDirectorDesk] = useState({ reminders: [], categories: DEFAULT_DESK_CATEGORIES });
  const [employeeMasters, setEmployeeMasters] = useState(DEFAULT_EMPLOYEE_MASTERS);
  const [inventoryMasters, setInventoryMasters] = useState(DEFAULT_INVENTORY_MASTERS);
  const [company, setCompany] = useState({ name: "NOVA", address: "", gstin: "" });
  const [printContent, setPrintContent] = useState(null);
  const [printTitle, setPrintTitle] = useState("nova-document");

  useEffect(() => {
    if (printContent) {
      const t = setTimeout(() => {
        const node = document.getElementById("global-print-area");
        const html = node ? node.innerHTML : "";
        const fullHtml = `<!DOCTYPE html>
<html>
  <head>
    <meta charset="utf-8" />
    <title>${printTitle}</title>
    <style>
      body { margin: 0; padding: 16px; font-family: Arial, sans-serif; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
      table { border-collapse: collapse; }
      @media print { @page { margin: 12mm; } body { padding: 0; } }
    </style>
  </head>
  <body>${html}
    <script>
      window.onload = function () { setTimeout(function () { window.print(); }, 300); };
    </script>
  </body>
</html>`;
        const blob = new Blob([fullHtml], { type: "text/html" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${printTitle}.html`;
        a.target = "_blank";
        a.rel = "noopener noreferrer";
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 4000);
        setPrintContent(null);
      }, 80);
      return () => clearTimeout(t);
    }
  }, [printContent]);

  useEffect(() => {
    (async () => {
      const [inv, att, emp, fin, ord, pay, dd, co, pr, ld, as, pReg, pw, ldc, mr, po, wr, qt, qm, tt] = await Promise.all([
        loadList(KEYS.inventory),
        loadList(KEYS.attendance),
        loadList(KEYS.employees),
        loadList(KEYS.finance),
        loadList(KEYS.orders),
        loadList(KEYS.payments),
        loadList(KEYS.deliveryDocs),
        loadObj(KEYS.company, { name: "NOVA", address: "", gstin: "" }),
        loadList(KEYS.payroll),
        loadList(KEYS.legalDocs),
        loadList(KEYS.assets),
        loadList(KEYS.partyRegistrations),
        loadList(KEYS.productionWorkflow),
        loadList(KEYS.legalDocCategories),
        loadList(KEYS.materialRequests),
        loadList(KEYS.purchaseOrders),
        loadList(KEYS.whatsappRecipients),
        loadList(KEYS.quotations),
        loadList(KEYS.quotationMachines),
        loadList(KEYS.quotationTimelineTags),
      ]);
      setInventory(inv);
      setAttendance(att);
      setEmployees(emp);
      setFinance(fin);
      setOrders(ord);
      setPayments(pay);
      setDeliveryDocs(dd);
      setCompany(co);
      setPayrollSlips(pr);
      setLegalDocs(ld);
      setAssets(as);
      setPartyRegistrations(pReg);
      setProductionWorkflow(pw);
      setLegalDocCategories(ldc);
      setMaterialRequests(mr);
      setPurchaseOrders(po);
      setWhatsappRecipients(wr);
      setQuotations(qt);
      setEmployeeMasters({ ...DEFAULT_EMPLOYEE_MASTERS, ...(await loadObj(KEYS.employeeMasters, {})) });
      setInventoryMasters({ ...DEFAULT_INVENTORY_MASTERS, ...(await loadObj(KEYS.inventoryMasters, {})) });
      setDirectorDesk({ reminders: [], categories: DEFAULT_DESK_CATEGORIES, ...(await loadObj(KEYS.directorDesk, {})) });
      { const hp = await loadObj(KEYS.hrPolicies, null); if (hp && Array.isArray(hp.list)) setHrPolicies(hp.list); }
      if (qm.length) setQuotationMachines(qm);
      if (tt.length) setTimelineTags(tt);
      setLoading(false);
    })();
  }, []);

  // persist on change (after initial load)
  useEffect(() => {
    if (!loading) saveList(KEYS.inventory, inventory);
  }, [inventory, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.attendance, attendance);
  }, [attendance, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.employees, employees);
  }, [employees, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.finance, finance);
  }, [finance, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.orders, orders);
  }, [orders, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.payments, payments);
  }, [payments, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.deliveryDocs, deliveryDocs);
  }, [deliveryDocs, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.payroll, payrollSlips);
  }, [payrollSlips, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.legalDocs, legalDocs);
  }, [legalDocs, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.assets, assets);
  }, [assets, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.partyRegistrations, partyRegistrations);
  }, [partyRegistrations, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.productionWorkflow, productionWorkflow);
  }, [productionWorkflow, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.legalDocCategories, legalDocCategories);
  }, [legalDocCategories, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.materialRequests, materialRequests);
  }, [materialRequests, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.purchaseOrders, purchaseOrders);
  }, [purchaseOrders, loading]);
  // Every Purchase Order gets a linked Vendor Payments record (payable). PO-owned fields
  // (vendor, amount, date, PO no., items) always follow the PO; status, due date, project
  // and installments stay under Vendor Payments' control. Deleting a PO removes its record
  // (done in the Purchase Orders tab).
  useEffect(() => {
    if (loading) return;
    setPayments((prev) => {
      let changed = false;
      const next = [...prev];
      purchaseOrders.forEach((po) => {
        if (!po.vendorName) return;
        const synced = {
          party: po.vendorName,
          partyType: "Vendor",
          type: "Payable",
          amount: poGrandTotal(po),
          date: po.date,
          reference: po.poNumber,
          poDetails: (po.items || []).filter((i) => i.description).map((i) => `${i.description} \u00D7 ${i.qty || 0} ${i.unit || ""}`.trim()).join("; "),
        };
        const idx = next.findIndex((p) => p.poId === po.id);
        if (idx < 0) {
          next.push({ id: uid(), ...synced, status: "Pending", orderRef: po.projectId || "", dueDate: "", installments: [], poId: po.id });
          changed = true;
        } else if (Object.keys(synced).some((k) => String(next[idx][k] ?? "") !== String(synced[k] ?? ""))) {
          next[idx] = { ...next[idx], ...synced };
          changed = true;
        }
        // A project chosen on the PO flows to Vendor Payments (it is never blanked out from here).
        if (idx >= 0 && po.projectId && next[idx].orderRef !== po.projectId) {
          next[idx] = { ...next[idx], orderRef: po.projectId, nonProject: false, purpose: "" };
          changed = true;
        }
      });
      return changed ? next : prev;
    });
  }, [purchaseOrders, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.whatsappRecipients, whatsappRecipients);
  }, [whatsappRecipients, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.quotations, quotations);
  }, [quotations, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.quotationMachines, quotationMachines);
  }, [quotationMachines, loading]);
  useEffect(() => {
    if (!loading) saveList(KEYS.quotationTimelineTags, timelineTags);
  }, [timelineTags, loading]);
  useEffect(() => {
    if (!loading) saveObj(KEYS.company, company);
  }, [company, loading]);
  useEffect(() => {
    if (!loading) saveObj(KEYS.employeeMasters, employeeMasters);
  }, [employeeMasters, loading]);
  useEffect(() => {
    if (!loading) saveObj(KEYS.inventoryMasters, inventoryMasters);
  }, [inventoryMasters, loading]);
  useEffect(() => {
    if (!loading) saveObj(KEYS.hrPolicies, { list: hrPolicies });
  }, [hrPolicies, loading]);
  useEffect(() => {
    if (!loading) saveObj(KEYS.directorDesk, directorDesk);
  }, [directorDesk, loading]);

  const tabs = ALL_TABS;
  const openPurchaseRequests = materialRequests.filter((r) => r.status === "Pending").length; // shown as a badge on the Inventory tab

  // Admins see every tab plus the admin-only Access Control panel; everyone
  // else sees only whatever's in their allowed_tabs list.
  const visibleTabs = isAdmin
    ? [...tabs, { id: "access", label: "Access Control", icon: Lock }]
    : tabs.filter((t) => allowedTabIds.includes(t.id));

  // If the currently-selected tab isn't visible to this user (first load,
  // permissions changed, or they were on a tab they've since lost access to),
  // fall back to the first tab they're actually allowed to see.
  useEffect(() => {
    if (!loading && visibleTabs.length > 0 && !visibleTabs.some((t) => t.id === tab)) {
      setTab(visibleTabs[0].id);
    }
  }, [loading, permissions]);

  if (loading) {
    return (
      <div className="flex items-center justify-center h-96 text-neutral-400 gap-2">
        <Loader2 className="animate-spin" size={18} /> Loading dashboard&#x2026;
      </div>
    );
  }

  return (
    <div className="min-h-screen font-sans bg-neutral-50 relative">
      <div className="fixed inset-0 z-0 overflow-hidden pointer-events-none">
        <div
          style={{
            position: "absolute",
            width: 460,
            height: 460,
            borderRadius: "9999px",
            background: "#fbdede",
            filter: "blur(85px)",
            top: -140,
            left: -120,
            opacity: 0.75,
          }}
        />
        <div
          style={{
            position: "absolute",
            width: 420,
            height: 420,
            borderRadius: "9999px",
            background: "#dbe8fb",
            filter: "blur(85px)",
            bottom: -120,
            right: -100,
            opacity: 0.75,
          }}
        />
      </div>
      <div className="relative z-10 max-w-7xl mx-auto px-4 py-6 flex gap-6 items-start">
        <aside className="w-64 shrink-0 sticky top-6">
          <div className="mb-5 px-1">
            <div className="text-xs font-bold tracking-widest text-red-600 uppercase">
              NOVA
            </div>
            <h1 className="text-xl font-bold text-neutral-900">
              Operations Dashboard
            </h1>
          </div>
          <div className="mb-3 px-1 flex items-center justify-between gap-2">
            <div className="min-w-0">
              <div className="text-xs font-semibold text-neutral-700 truncate">{session?.user?.email}</div>
              <div className="text-[11px] text-neutral-400">{isAdmin ? "Admin" : "Restricted access"}</div>
            </div>
            <button
              onClick={signOut}
              title="Sign out"
              className="shrink-0 text-neutral-400 hover:text-red-600 transition p-1.5 rounded-lg hover:bg-neutral-100"
            >
              <LogOut size={16} />
            </button>
          </div>
          <nav className="flex flex-col gap-1 bg-white border border-neutral-200 rounded-2xl p-2">
            {visibleTabs.map((t) => {
              const Icon = t.icon;
              const active = tab === t.id;
              return (
                <button
                  key={t.id}
                  onClick={() => setTab(t.id)}
                  className={`flex items-center gap-2 text-sm font-semibold px-3 py-2.5 rounded-xl transition text-left ${
                    active
                      ? "bg-red-600 text-white shadow-sm"
                      : "text-neutral-500 hover:text-neutral-900 hover:bg-neutral-100"
                  }`}
                >
                  <Icon size={16} /> {t.label}
                  {t.id === "inventory" && openPurchaseRequests > 0 && (
                    <span title="Purchase requests waiting for Inventory" className={`ml-auto text-[11px] font-bold rounded-full px-1.5 min-w-[18px] text-center ${active ? "bg-white text-red-600" : "bg-red-600 text-white"}`}>
                      {openPurchaseRequests}
                    </span>
                  )}
                </button>
              );
            })}
          </nav>
        </aside>

        <main className="flex-1 min-w-0">
        {visibleTabs.length === 0 && (
          <div className="bg-white border border-neutral-200 rounded-2xl p-8 text-center">
            <p className="text-sm text-neutral-500">
              Your account doesn't have access to any tabs yet. Ask your admin to grant access in Access Control.
            </p>
          </div>
        )}
        {tab === "access" && isAdmin && <AccessControlTab currentEmail={session?.user?.email} />}
        {tab === "overview" && (
          <Overview
            inventory={inventory}
            attendance={attendance}
            employees={employees}
            finance={finance}
            orders={orders}
            payments={payments}
          />
        )}
        {tab === "inventory" && (
          <InventoryTab
            items={inventory}
            setItems={setInventory}
            entries={finance}
            setEntries={setFinance}
            materialRequests={materialRequests}
            setMaterialRequests={setMaterialRequests}
            masters={inventoryMasters}
            setMasters={setInventoryMasters}
            orders={orders}
            partyRegistrations={partyRegistrations}
            company={company}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
          />
        )}
        {tab === "assets" && (
          <AssetsTab
            assets={assets}
            setAssets={setAssets}
            company={company}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
            masters={inventoryMasters}
            setMasters={setInventoryMasters}
          />
        )}
        {tab === "attendance" && (
          <AttendanceTab
            records={attendance}
            setRecords={setAttendance}
            employees={employees}
            company={company}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
            whatsappRecipients={whatsappRecipients}
            setWhatsappRecipients={setWhatsappRecipients}
            hrPolicies={hrPolicies}
            setHrPolicies={setHrPolicies}
          />
        )}
        {tab === "directorDesk" && <DirectorsDeskTab desk={directorDesk} setDesk={setDirectorDesk} />}
        {tab === "employerMaster" && <EmployerMasterTab company={company} setCompany={setCompany} />}
        {tab === "employees" && (
          <EmployeesTab
            employees={employees}
            setEmployees={setEmployees}
            masters={employeeMasters}
            setMasters={setEmployeeMasters}
            company={company}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
          />
        )}
        {tab === "capex" && (
          <FinanceTab
            entries={finance}
            setEntries={setFinance}
            type="CapEx"
            assets={assets}
            setAssets={setAssets}
            company={company}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
          />
        )}
        {tab === "opex" && (
          <FinanceTab
            entries={finance}
            setEntries={setFinance}
            type="OpEx"
            assets={assets}
            setAssets={setAssets}
            company={company}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
          />
        )}
        {tab === "quotation" && (
          <QuotationTab
            quotations={quotations}
            setQuotations={setQuotations}
            inventory={inventory}
            machines={quotationMachines}
            setMachines={setQuotationMachines}
            timelineTags={timelineTags}
            setTimelineTags={setTimelineTags}
            orders={orders}
            employees={employees}
            company={company}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
          />
        )}
        {tab === "orders" && (
          <OrdersTab
            orders={orders}
            setOrders={setOrders}
            company={company}
            partyRegistrations={partyRegistrations}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
          />
        )}
        {tab === "trackSheet" && (
          <ProjectTrackSheetTab
            orders={orders}
            setOrders={setOrders}
            inventory={inventory}
            setInventory={setInventory}
            employees={employees}
            machines={quotationMachines}
            timelineTags={timelineTags}
            setTimelineTags={setTimelineTags}
            materialRequests={materialRequests}
            setMaterialRequests={setMaterialRequests}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
            company={company}
            partyRegistrations={partyRegistrations}
          />
        )}
        {tab === "purchaseOrders" && (
          <PurchaseOrderTab
            purchaseOrders={purchaseOrders}
            setPurchaseOrders={setPurchaseOrders}
            payments={payments}
            setPayments={setPayments}
            orders={orders}
            company={company}
            partyRegistrations={partyRegistrations}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
          />
        )}
        {tab === "clientPayments" && (
          <PaymentsTab
            payments={payments}
            setPayments={setPayments}
            partyType="Client"
            partyRegistrations={partyRegistrations}
            orders={orders}
            company={company}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
          />
        )}
        {tab === "vendorPayments" && (
          <PaymentsTab
            payments={payments}
            setPayments={setPayments}
            partyType="Vendor"
            purchaseOrders={purchaseOrders}
            masters={inventoryMasters}
            setMasters={setInventoryMasters}
            partyRegistrations={partyRegistrations}
            orders={orders}
            company={company}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
          />
        )}
        {tab === "payroll" && (
          <PayrollTab
            slips={payrollSlips}
            setSlips={setPayrollSlips}
            employees={employees}
            attendance={attendance}
            company={company}
            isAdmin={isAdmin}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
          />
        )}
        {tab === "delivery" && (
          <DeliveryDocsTab
            docs={deliveryDocs}
            setDocs={setDeliveryDocs}
            company={company}
            setCompany={setCompany}
            orders={orders}
            partyRegistrations={partyRegistrations}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
          />
        )}
        {tab === "partyReg" && (
          <PartyRegistrationTab
            registrations={partyRegistrations}
            setRegistrations={setPartyRegistrations}
            company={company}
            setPrintContent={setPrintContent}
            setPrintTitle={setPrintTitle}
          />
        )}
        {tab === "legal" && (
          <LegalDocsTab
            docs={legalDocs}
            setDocs={setLegalDocs}
            customCategories={legalDocCategories}
            setCustomCategories={setLegalDocCategories}
          />
        )}
        </main>
      </div>

      <style>{`#global-print-area { display: none; }`}</style>
      <div id="global-print-area">{printContent}</div>
    </div>
  );
}

// ---------- OVERVIEW ----------
function VendorDueAlertInline({ payments }) {
  const rows = vendorDueSoon(payments, 5);
  return rows.length ? <VendorDueAlert rows={rows} /> : null;
}

function VendorDueAlert({ rows }) {
  return (
    <div className="bg-white border border-red-300 rounded-xl p-4 nova-blink-red">
      <style>{BLINK_CSS}</style>
      <div className="flex items-center gap-2 text-red-600 font-semibold text-sm mb-2">
        <AlertTriangle size={16} /> Vendor bills due within 5 days
      </div>
      <ul className="text-sm text-neutral-700 space-y-1">
        {rows.slice(0, 8).map((p) => (
          <li key={p.id} className="flex justify-between gap-3">
            <span>{p.party}{p.poId ? ` \u2014 ${p.reference}` : p.reference ? ` \u2014 ${p.reference}` : ""}</span>
            <span className={p.daysLeft < 0 ? "text-red-600 font-semibold" : "text-neutral-500"}>
              {p.daysLeft < 0 ? `Overdue by ${Math.abs(p.daysLeft)}d` : p.daysLeft === 0 ? "Due today" : `Due in ${p.daysLeft}d`} &#xB7; {fmt(p.amount)}
            </span>
          </li>
        ))}
      </ul>
    </div>
  );
}

function Overview({ inventory, attendance, employees, finance, orders, payments }) {
  const stockValue = inventory.reduce(
    (s, i) => s + Number(i.quantity) * Number(i.unitCost || 0),
    0
  );
  const lowStock = inventory.filter(
    (i) => Number(i.quantity) <= Number(i.reorderLevel || 0)
  );
  const today = todayISO();
  const presentToday = attendance.filter(
    (a) => a.date === today && a.status === "Present"
  ).length;
  const mKey = thisMonthKey();
  const capexTotal = finance
    .filter((f) => f.type === "CapEx")
    .reduce((s, f) => s + Number(f.amount), 0);
  const opexMonth = finance
    .filter((f) => f.type === "OpEx" && monthKey(f.date) === mKey)
    .reduce((s, f) => s + Number(f.amount), 0);
  const activeOrders = orders.filter(
    (o) => o.status !== "Delivered" && o.status !== "Cancelled"
  ).length;
  const pendingPayable = payments
    .filter((p) => p.type === "Payable" && p.status !== "Paid")
    .reduce((s, p) => s + Number(p.amount || 0), 0);
  const vendorDue = vendorDueSoon(payments, 5);
  const pendingReceivable = payments
    .filter((p) => p.type === "Receivable" && clientPaymentStatus(p) !== "Paid")
    .reduce((s, p) => s + (Number(p.amount || 0) - paymentReceived(p)), 0);

  // Invoice closing date reminders: unpaid/partially-paid client invoices due within
  // 5 days, plus anything already past its closing date, so nothing quietly slips by.
  const dueSoonInvoices = payments
    .filter((p) => p.type === "Receivable" && p.dueDate)
    .map((p) => ({
      ...p,
      liveStatus: clientPaymentStatus(p),
      balance: Number(p.amount || 0) - paymentReceived(p),
      daysLeft: Math.ceil((new Date(p.dueDate) - new Date(today)) / (1000 * 60 * 60 * 24)),
    }))
    .filter((p) => p.liveStatus !== "Paid" && p.daysLeft <= 5)
    .sort((a, b) => a.daysLeft - b.daysLeft);

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
        <Card icon={Layers} accent="purple" label="Stock value" value={fmt(stockValue)} sub={`${inventory.length} SKUs`} />
        <Card
          icon={AlertTriangle}
          accent="red"
          label="Low stock alerts"
          value={lowStock.length}
          tone={lowStock.length ? "danger" : "good"}
          sub={lowStock.length ? "Needs reorder" : "All healthy"}
        />
        <Card icon={Users} accent="amber" label="Employees" value={employees.length} sub={`${presentToday} present today`} />
        <Card icon={Boxes} accent="blue" label="Active orders" value={activeOrders} sub={`${orders.length} total`} />
        <Card icon={Settings} accent="blue" label="Total CapEx" value={fmt(capexTotal)} sub="Machinery, equipment, land etc." />
        <Card icon={Coins} accent="purple" label="OpEx this month" value={fmt(opexMonth)} />
        <Card icon={Wallet} accent="red" label="Payable pending" value={fmt(pendingPayable)} tone={pendingPayable ? "danger" : "good"} />
        <Card icon={CreditCard} accent="green" label="Receivable pending" value={fmt(pendingReceivable)} tone="good" sub="Balance outstanding" />
        <Card
          icon={CalendarDays}
          accent="red"
          label="Vendor bills due soon"
          value={vendorDue.length}
          tone={vendorDue.length ? "danger" : "good"}
          blink={vendorDue.length > 0}
          sub={vendorDue.length ? `${vendorDue.filter((p) => p.daysLeft < 0).length} overdue \u00B7 ${vendorDue.filter((p) => p.daysLeft >= 0).length} due within 5 days` : "None due soon"}
        />
        <Card
          icon={Receipt}
          accent="green"
          label="Invoices due soon"
          value={dueSoonInvoices.length}
          tone={dueSoonInvoices.length ? "danger" : "good"}
          sub={dueSoonInvoices.length ? "Within 5 days or overdue" : "None due soon"}
        />
      </div>

      {dueSoonInvoices.length > 0 && (
        <div className="bg-white border border-amber-200 rounded-xl p-4">
          <div className="flex items-center gap-2 text-amber-600 font-semibold text-sm mb-2">
            <AlertTriangle size={16} /> Invoices due within 5 days
          </div>
          <ul className="text-sm text-neutral-700 space-y-1">
            {dueSoonInvoices.slice(0, 6).map((p) => (
              <li key={p.id} className="flex justify-between">
                <span>{p.party}{p.orderRef ? ` \u2014 ${p.orderRef}` : ""} {p.liveStatus === "Partially Paid" && <span className="text-blue-600">(partial)</span>}</span>
                <span className={p.daysLeft < 0 ? "text-red-600 font-semibold" : "text-neutral-400"}>
                  {p.daysLeft < 0 ? `Overdue by ${Math.abs(p.daysLeft)}d` : p.daysLeft === 0 ? "Due today" : `Due in ${p.daysLeft}d`} &#xB7; {fmt(p.balance)} due
                </span>
              </li>
            ))}
          </ul>
        </div>
      )}

      {vendorDue.length > 0 && <VendorDueAlert rows={vendorDue} />}

      {lowStock.length > 0 && (
        <div className="bg-white border border-red-200 rounded-xl p-4">
          <div className="flex items-center gap-2 text-red-600 font-semibold text-sm mb-2">
            <AlertTriangle size={16} /> Items at or below reorder level
          </div>
          <ul className="text-sm text-neutral-700 space-y-1">
            {lowStock.slice(0, 6).map((i) => (
              <li key={i.id} className="flex justify-between">
                <span>{i.name}</span>
                <span className="text-neutral-400">
                  {i.quantity} {i.unit} left (reorder at {i.reorderLevel})
                </span>
              </li>
            ))}
          </ul>
        </div>
      )}
    </div>
  );
}

// ---------- INVENTORY ----------
// Items now carry a few extra, ledger-style fields alongside the original
// item-master fields: lastTxnDate/lastTxnType record the most recent import
// row's Date + Purchase/Issue movement, and vendor/projectId trace where the
// stock came from or went to. Running "quantity" is still the live stock
// level - a Purchase adds to it, an Issue subtracts from it.
// Dropdown lists behind the "Manage" buttons in the Add inventory item window.
// Categories/units already used by existing items are offered automatically too.
const DEFAULT_INVENTORY_MASTERS = {
  categories: [],
  units: ["pcs", "Kgs", "Litres", "Meters", "Box", "Set"],
  // Vendor Payments: purposes for purchases that aren't tied to a project (consumables, office items-)
  assetCategories: ["Computers", "Electrical Equipments & Fittings", "Furniture & Fixtures", "Office Equipment", "Safety Equipment", "Plant & Machinery"],
  purposes: ["Consumables", "Office Supplies", "Maintenance & Repairs", "Housekeeping", "Utilities", "Other"],
};

const BLANK_ITEM = {
  name: "", sku: "", category: "", quantity: "", unit: "pcs", reorderLevel: "", unitCost: "",
  lastTxnDate: "", lastTxnType: "", vendor: "", projectId: "",
};

// ---- Inventory Excel import ----
// Recognised header names per portal field (normalised: lowercased, letters/
// digits only - so "Unit Cost", "unit_cost", "Purchase/Issue", "Project ID"
// all match). Any spreadsheet column that isn't in one of these lists is
// simply never read - it's never mapped to a portal field in the first place.
const INVENTORY_IMPORT_ALIASES = {
  material: ["material", "materialname", "itemname", "item", "product", "productname", "name", "description"],
  unit: ["unit", "uom", "units", "measure"],
  stockgroup: ["stockgroup", "stockgroupname", "group", "groupname", "category", "cat"],
  purchaseIssue: ["openingbalancepurchase", "purchaseopeningbalance", "purchaseissue", "transactiontype", "txntype", "movementtype", "inout", "type"],
  qty: ["qty", "quantity", "stock"],
  unitCost: ["unitcost", "cost", "price", "rate", "unitprice", "costperunit", "rateperunit"],
  totalValue: ["totalvalue", "total", "value", "amount"],
  vendor: ["vendor", "supplier", "partyname", "vendorname", "suppliername"],
  projectId: ["projectid", "project", "projectcode", "jobid", "job"],
  date: ["date", "txndate", "transactiondate", "entrydate"],
};
// Exact column order/labels the user's purchase team fills in - a stock-
// ledger row per transaction (a Purchase in, or an Issue out), not a static
// item master.
const INVENTORY_TEMPLATE_COLUMNS = [
  { label: "Date", key: "date" },
  { label: "Material", key: "material" },
  { label: "Unit", key: "unit" },
  { label: "Stockgroup", key: "stockgroup" },
  { label: "Opening Balance/Purchase", key: "purchaseIssue" },
  { label: "Qty", key: "qty" },
  { label: "Unit Cost", key: "unitCost" },
  { label: "Total Value", key: "totalValue" },
  { label: "Vendor", key: "vendor" },
];
const normalizeHeader = (h) => String(h ?? "").trim().toLowerCase().replace(/[^a-z0-9]/g, "");
function excelCellToNumber(v) {
  if (v === "" || v === null || v === undefined) return 0;
  const n = Number(String(v).replace(/,/g, "").replace(/[^0-9.\-]/g, ""));
  return Number.isFinite(n) ? n : 0;
}

// Converts almost anything an Excel "Date" cell might contain - a real JS
// Date (when the workbook is read with cellDates: true), a raw serial number
// like 46327 (what you get WITHOUT cellDates - this is what was leaking
// through as a nonsense date before), or a typed string in dd-mm-yyyy,
// dd/mm/yyyy or yyyy-mm-dd - into one clean ISO "YYYY-MM-DD" string. Storage
// stays ISO throughout the app so it keeps working with <input type="date">;
// formatDateDMY (below) is what converts ISO to dd-mm-yyyy for display.
function excelCellToISODate(v) {
  if (v === "" || v === null || v === undefined) return "";
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return "";
    // Local getters (not toISOString) - SheetJS builds Dates at local time,
    // so UTC conversion would shift the day back in timezones ahead of UTC (IST).
    const p = (n) => String(n).padStart(2, "0");
    return `${v.getFullYear()}-${p(v.getMonth() + 1)}-${p(v.getDate())}`;
  }
  if (typeof v === "number" && Number.isFinite(v)) {
    // Excel serial date: days since 1899-12-30 (UTC).
    const d = new Date(Math.round((v - 25569) * 86400 * 1000));
    return isNaN(d.getTime()) ? "" : d.toISOString().slice(0, 10);
  }
  const s = String(v).trim();
  if (!s) return "";
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/); // yyyy-mm-dd
  if (m) return `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
  m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/); // dd-mm-yyyy or dd/mm/yyyy
  if (m) return `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
  const d = new Date(s);
  return isNaN(d.getTime()) ? "" : d.toISOString().slice(0, 10);
}

// Displays a stored ISO "YYYY-MM-DD" date as "DD/MM/YYYY" everywhere in the
// UI/PDF - used only for display, never for storage.
function formatDateDMY(iso) {
  // Records imported earlier may hold a raw Excel serial (e.g. "46327") - convert on display.
  if (/^\d{5}$/.test(String(iso || "").trim())) iso = excelCellToISODate(Number(iso));
  const m = String(iso || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return iso ? String(iso) : "\u2014";
  return `${m[3]}/${m[2]}/${m[1]}`;
}

// Downloads a blank .xlsx with exactly the column headers the importer
// recognises, so a purchase manager filling it in gets the format right the
// first time instead of guessing at column names.
function downloadInventoryTemplate() {
  exportExcel([], INVENTORY_TEMPLATE_COLUMNS.map((c) => ({ label: c.label, value: () => "" })), "Nova-Inventory-Import-Template", "Inventory");
}

// A row's "Opening Balance/Purchase" cell is normalised to "Opening Balance",
// "Purchase" or (older sheets only) "Issue": anything starting with "o" is an
// opening balance, anything starting with "i" is an issue (stock out), and
// everything else (Purchase, blank, anything else) counts as a purchase.
// Opening Balance and Purchase both ADD to stock; only a legacy Issue subtracts.
function normalizePurchaseIssue(v) {
  const s = String(v || "").trim().toLowerCase();
  if (s.startsWith("o")) return "Opening Balance";
  return s.startsWith("i") ? "Issue" : "Purchase";
}

// Reads an uploaded workbook (.xlsx/.xls/.csv) and maps it onto the portal's
// inventory fields. Any column the portal doesn't recognise (e.g. "S.No") is
// dropped automatically since it's never looked up. Rows missing the one
// required portal field - Material - are omitted from the import rather than
// creating a blank/broken row.
//
// Each row is a stock-ledger transaction, not a snapshot of an item: a
// "Purchase" row adds its Qty to that material's running stock, an "Issue"
// row subtracts it. Existing items are matched by Material name + Stockgroup
// together (so the same material name in two different stock groups stays
// separate); a material/stockgroup combination not seen before is added as a
// new item, starting its running stock from that row's signed quantity.
async function parseInventoryExcelFile(file, existingItems) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array", cellDates: true });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });

  const getField = (normRow, field) => {
    for (const alias of INVENTORY_IMPORT_ALIASES[field]) {
      if (normRow[alias] !== undefined && String(normRow[alias]).trim() !== "") return normRow[alias];
    }
    return "";
  };

  const nextItems = [...existingItems];
  let added = 0, updated = 0, skipped = 0;

  rows.forEach((row) => {
    const normRow = {};
    Object.entries(row).forEach(([k, v]) => { normRow[normalizeHeader(k)] = v; });

    const material = String(getField(normRow, "material")).trim();
    if (!material) { skipped += 1; return; } // required portal field missing - omit this row

    const date = excelCellToISODate(getField(normRow, "date"));
    const stockgroup = String(getField(normRow, "stockgroup")).trim();
    const unit = String(getField(normRow, "unit")).trim() || "pcs";
    const purchaseIssue = normalizePurchaseIssue(getField(normRow, "purchaseIssue"));
    const qty = excelCellToNumber(getField(normRow, "qty"));
    const unitCost = excelCellToNumber(getField(normRow, "unitCost"));
    const vendor = String(getField(normRow, "vendor")).trim();
    const projectId = String(getField(normRow, "projectId")).trim();

    if (purchaseIssue === "Issue") {
      // Older sheets may still contain stock-out rows: take them from the oldest lots first.
      const lowerName = material.toLowerCase();
      const plan = fifoPlan(nextItems, (i) => (i.name || "").trim().toLowerCase() === lowerName, qty);
      if (plan.slices.length === 0) { skipped += 1; return; }
      plan.slices.forEach(({ lot, take }) => {
        const idx = nextItems.findIndex((i) => i.id === lot.id);
        nextItems[idx] = { ...nextItems[idx], quantity: String(roundQty(Number(nextItems[idx].quantity || 0) - take)) };
      });
      updated += 1;
      return;
    }

    // Opening Balance / Purchase: every row becomes its own lot (own date, qty and cost),
    // so FIFO can later use up the oldest purchase first.
    nextItems.push({
      id: uid(),
      name: material,
      sku: "",
      category: stockgroup,
      quantity: String(qty),
      unit,
      reorderLevel: "",
      unitCost: String(unitCost),
      lastTxnDate: date,
      lastTxnType: purchaseIssue,
      vendor,
      projectId,
    });
    added += 1;
  });

  return { nextItems, added, updated, skipped, totalRows: rows.length };
}

// Assigns each category a consistent color (same category always gets the
// same one), purely so the product catalogue table has some visual variety
// per row - mirrors the colored icon tiles in the reference design.
// Units offered in the Material Request "Unit" dropdown - add more here
// any time (e.g. "Sheets", "Rolls") as new material types come up.
const UNIT_OPTIONS = ["Pcs", "Kg", "Litres", "Grams", "ML", "Meters", "Box", "Set"];

const CATEGORY_COLOR_CLASSES = [
  { bg: "bg-blue-50", text: "text-blue-600" },
  { bg: "bg-amber-50", text: "text-amber-600" },
  { bg: "bg-emerald-50", text: "text-emerald-600" },
  { bg: "bg-violet-50", text: "text-violet-600" },
  { bg: "bg-rose-50", text: "text-rose-600" },
  { bg: "bg-cyan-50", text: "text-cyan-600" },
];
function categoryColor(category) {
  if (!category) return CATEGORY_COLOR_CLASSES[0];
  let hash = 0;
  for (let i = 0; i < category.length; i++) hash = (hash * 31 + category.charCodeAt(i)) % CATEGORY_COLOR_CLASSES.length;
  return CATEGORY_COLOR_CLASSES[Math.abs(hash) % CATEGORY_COLOR_CLASSES.length];
}
// ---- FIFO (first in, first out) ----
// Every Purchase / Opening Balance row in Inventory is its own "lot" with its own date,
// remaining quantity and unit cost. When material is issued to a project, the OLDEST
// lots (by purchase date, then by the order they were added) are used up first.
// Two lots are "the same material" when their SKU matches (or, if there is no SKU,
// when name + unit match).
const materialKey = (i) => {
  const sku = String(i.sku || "").trim().toLowerCase();
  return sku ? `sku:${sku}` : `name:${String(i.name || "").trim().toLowerCase()}|${String(i.unit || "").trim().toLowerCase()}`;
};
const roundQty = (n) => Math.round(n * 1e6) / 1e6;
const fifoLots = (inventory, match) =>
  inventory
    .map((it, idx) => ({ it, idx }))
    .filter(({ it }) => match(it) && Number(it.quantity || 0) > 0)
    .sort((a, b) => String(a.it.lastTxnDate || "").localeCompare(String(b.it.lastTxnDate || "")) || a.idx - b.idx)
    .map((x) => x.it);
// Which lots (and how much of each) would be used to issue `qty`, oldest first.
const fifoPlan = (inventory, match, qty) => {
  let remaining = Number(qty || 0);
  const slices = [];
  for (const lot of fifoLots(inventory, match)) {
    if (remaining <= 1e-9) break;
    const take = Math.min(Number(lot.quantity || 0), remaining);
    slices.push({ lot, take: roundQty(take) });
    remaining = roundQty(remaining - take);
  }
  return { slices, shortfall: Math.max(0, remaining) };
};

function stockStatus(item) {
  const qty = Number(item.quantity || 0);
  const reorder = Number(item.reorderLevel || 0);
  if (qty <= 0) return { label: "Out of stock", tone: "red", filterValue: "out" };
  if (qty <= reorder) return { label: "Low stock", tone: "amber", filterValue: "low" };
  return { label: "In stock", tone: "green", filterValue: "in" };
}

function InventoryTab({ items, setItems, entries, setEntries, materialRequests, setMaterialRequests, masters, setMasters, orders = [], partyRegistrations = [], company, setPrintContent, setPrintTitle }) {
  const [open, setOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [activeId, setActiveId] = useState(null);
  const [form, setForm] = useState(BLANK_ITEM);
  const [query, setQuery] = useState("");
  const [categoryFilter, setCategoryFilter] = useState("all");
  const [stockFilter, setStockFilter] = useState("all");
  const [sortKey, setSortKey] = useState("name");
  const [sortDir, setSortDir] = useState("asc");
  // Scroll plumbing: a thin horizontal scrollbar strip sits ABOVE the table and
  // stays in sync with the table's own scroll area, whose vertical scrollbar
  // sits on the LEFT (direction:rtl on the scroller, dir="ltr" on the table
  // itself). Because the scroller is rtl, its scrollLeft runs from -max (left
  // edge) to 0 (right edge), so the two are mapped explicitly below.
  const topScrollRef = useRef(null);
  const tableScrollRef = useRef(null);
  const tableRef = useRef(null);
  const topSpacerRef = useRef(null);
  const syncingRef = useRef(false);
  const maxScrollX = () => {
    const el = tableScrollRef.current;
    return el ? Math.max(0, el.scrollWidth - el.clientWidth) : 0;
  };
  // No "syncing" flag: browsers fire scroll events a frame AFTER scrollLeft is set,
  // so a flag that is cleared immediately never blocks the echo and the two bars
  // fight each other. Instead each handler only writes when the other bar is
  // genuinely out of position (tolerance for fractional pixels on zoomed screens).
  const onTopScroll = () => {
    const main = tableScrollRef.current, top = topScrollRef.current;
    if (!main || !top) return;
    const target = top.scrollLeft - maxScrollX();
    if (Math.abs(main.scrollLeft - target) > 1) main.scrollLeft = target;
  };
  const onTableScroll = () => {
    const main = tableScrollRef.current, top = topScrollRef.current;
    if (!main || !top) return;
    const target = main.scrollLeft + maxScrollX();
    if (Math.abs(top.scrollLeft - target) > 1) top.scrollLeft = target;
  };
  useLayoutEffect(() => {
    const main = tableScrollRef.current, top = topScrollRef.current, tbl = tableRef.current, spacer = topSpacerRef.current;
    if (!main || !top || !tbl || !spacer) return undefined;
    // Make the top bar exactly as wide as the table's visible area: the table's own
    // vertical scrollbar (on the left) eats some width, so indent the top bar by the
    // same amount and give its content the table's full width. Both bars then have
    // identical track length and scroll range, so thumbs move 1:1.
    const layout = () => {
      top.style.marginLeft = `${Math.max(0, main.offsetWidth - main.clientWidth)}px`;
      spacer.style.width = `${tbl.offsetWidth}px`;
      top.scrollLeft = main.scrollLeft + maxScrollX(); // re-align after any size change
    };
    layout();
    // Start at the left edge so Date / Material are the first columns seen.
    main.scrollLeft = -maxScrollX();
    top.scrollLeft = 0;
    let ro;
    if (typeof ResizeObserver !== "undefined") {
      ro = new ResizeObserver(layout);
      ro.observe(main);
      ro.observe(tbl);
    }
    window.addEventListener("resize", layout);
    return () => {
      if (ro) ro.disconnect();
      window.removeEventListener("resize", layout);
    };
  }, []);
  const [fulfillingRequestId, setFulfillingRequestId] = useState(null);
  const [manage, setManage] = useState(null); // "categories" | "units" while a Manage window is open
  const [invView, setInvView] = useState("purchase"); // "purchase" | "issue"
  const [issueQuery, setIssueQuery] = useState("");
  const [issueProject, setIssueProject] = useState("all");
  const m = { ...DEFAULT_INVENTORY_MASTERS, ...(masters || {}) };
  const setList = (key) => (list) => setMasters({ ...m, [key]: list });
  const withExisting = (list, field) =>
    [...list, ...items.map((i) => i[field]).filter((v) => v && String(v).trim())].filter((v, i, a) => a.indexOf(v) === i);
  const vendorNames = partyRegistrations.filter((r) => r.partyType === "Vendor").map((r) => r.name).filter(Boolean)
    .filter((v, i, a) => a.indexOf(v) === i).sort((a, b) => a.localeCompare(b));
  const projectNames = orders.map((o) => o.name).filter(Boolean);
  const projectLabel = (name) => {
    const o = orders.find((x) => x.name === name);
    return o && o.client ? `${name} \u2014 ${o.client}` : name;
  };
  const withCurrent = (list, cur) => (cur && !list.includes(cur) ? [cur, ...list] : list); // keep a value whose source was since renamed/deleted
  const [importResult, setImportResult] = useState(null); // { added, updated, skipped, totalRows } | { error }
  const [importing, setImporting] = useState(false);

  const handleImportFile = async (e) => {
    const file = e.target.files?.[0];
    e.target.value = ""; // reset so re-selecting the same file re-triggers onChange
    if (!file) return;
    setImporting(true);
    setImportResult(null);
    try {
      const { nextItems, added, updated, skipped, totalRows } = await parseInventoryExcelFile(file, items);
      setItems(nextItems);
      setImportResult({ added, updated, skipped, totalRows });
    } catch (err) {
      setImportResult({ error: "Couldn't read that file. Use the Download Template button for the expected format, or make sure it's a valid .xlsx/.xls/.csv file." });
    }
    setImporting(false);
  };

  const toggleSort = (key) => {
    if (sortKey === key) setSortDir((d) => (d === "asc" ? "desc" : "asc"));
    else { setSortKey(key); setSortDir("asc"); }
  };

  const openAdd = () => { setForm(BLANK_ITEM); setEditingId(null); setActiveId(uid()); setFulfillingRequestId(null); setOpen(true); };
  const openEdit = (row) => { setForm({ ...BLANK_ITEM, ...row }); setEditingId(row.id); setActiveId(row.id); setFulfillingRequestId(null); setOpen(true); };

  // Pending Material Requests from Project Track Sheet: pre-fill the Add Item
  // form with what's being requested, so the Purchase Manager just fills in
  // cost/category rather than retyping the material name from scratch.
  const pendingRequests = materialRequests.filter((r) => r.status === "Pending" || r.status === "Ordered");
  const fulfillRequest = (request) => {
    setForm({ ...BLANK_ITEM, name: request.itemName, unit: request.unit || "pcs", quantity: request.qty });
    setEditingId(null);
    setActiveId(uid());
    setFulfillingRequestId(request.id);
    setOpen(true);
  };
  const markRequestOrdered = (id) => {
    setMaterialRequests((prev) => prev.map((r) => (r.id === id ? { ...r, status: "Ordered", orderedDate: todayISO() } : r)));
  };
  const dismissRequest = (id) => {
    setMaterialRequests((prev) => prev.filter((r) => r.id !== id));
  };

  const save = () => {
    if (!form.name) return;
    if (editingId) {
      setItems(items.map((i) => (i.id === editingId ? { ...i, ...form, id: editingId } : i)));
      // If this item was already sent to OpEx, keep that OpEx entry's cost/qty/name
      // in sync - otherwise correcting quantity or unit cost here leaves the OpEx
      // entry frozen at the old, un-updated total.
      setEntries((prev) =>
        prev.map((e) =>
          e.inventoryItemId === editingId
            ? {
                ...e,
                category: form.category,
                description: form.name,
                unitPrice: form.unitCost,
                units: form.quantity,
                unit: form.unit,
                amount: Number(form.unitCost || 0) * Number(form.quantity || 0),
              }
            : e
        )
      );
    } else {
      setItems([...items, { id: activeId, ...form }]);
      // If this Add was triggered from a pending Material Request, mark that
      // request fulfilled and link it to the item that was just created.
      if (fulfillingRequestId) {
        setMaterialRequests((prev) =>
          prev.map((r) =>
            r.id === fulfillingRequestId ? { ...r, status: "Purchased", linkedInventoryItemId: activeId } : r
          )
        );
      }
    }
    setForm(BLANK_ITEM);
    setEditingId(null);
    setFulfillingRequestId(null);
    setOpen(false);
  };

  const sendToOpex = (item) => {
    // Idempotency guard: check both the item's own flag AND whether an OpEx entry
    // already exists for it, so a stale click or race never creates a duplicate.
    if (item.sentToOpex || entries.some((e) => e.inventoryItemId === item.id)) return;
    const newEntry = {
      id: uid(),
      type: "OpEx",
      category: item.category,
      description: item.name,
      unitPrice: item.unitCost,
      units: item.quantity,
      unit: item.unit,
      amount: Number(item.unitCost || 0) * Number(item.quantity || 0),
      date: todayISO(),
      allocations: [],
      fromInventory: true,
      inventoryItemId: item.id,
    };
    setEntries([...entries, newEntry]);
    setItems(items.map((i) => (i.id === item.id ? { ...i, sentToOpex: true } : i)));
  };

  const q = query.trim().toLowerCase();
  const searchedItems = q
    ? items.filter(
        (i) =>
          (i.name || "").toLowerCase().includes(q) ||
          (i.category || "").toLowerCase().includes(q) ||
          (i.sku || "").toLowerCase().includes(q) ||
          (i.vendor || "").toLowerCase().includes(q)
      )
    : items;

  const categories = Array.from(new Set(items.map((i) => i.category).filter(Boolean))).sort();
  const categoryFiltered = categoryFilter === "all" ? searchedItems : searchedItems.filter((i) => i.category === categoryFilter);
  const filteredItems = stockFilter === "all" ? categoryFiltered : categoryFiltered.filter((i) => stockStatus(i).filterValue === stockFilter);

  const sortedItems = [...filteredItems].sort((a, b) => {
    let av, bv;
    if (sortKey === "quantity" || sortKey === "unitCost") {
      av = Number(a[sortKey] || 0);
      bv = Number(b[sortKey] || 0);
    } else if (sortKey === "totalValue") {
      av = Number(a.quantity || 0) * Number(a.unitCost || 0);
      bv = Number(b.quantity || 0) * Number(b.unitCost || 0);
    } else if (sortKey === "status") {
      av = stockStatus(a).label;
      bv = stockStatus(b).label;
    } else {
      av = (a[sortKey] || "").toString().toLowerCase();
      bv = (b[sortKey] || "").toString().toLowerCase();
    }
    if (av < bv) return sortDir === "asc" ? -1 : 1;
    if (av > bv) return sortDir === "asc" ? 1 : -1;
    return 0;
  });

  // Issue window: every material taken from stock for a project in Project Track Sheet.
  // Read straight from the projects, so it can never drift out of step with them.
  const issueRows = orders
    .flatMap((o) => (o.productAllocations || []).map((e) => ({ ...e, projectId: o.name || "", client: o.client || "" })))
    .sort((a, b) => String(b.date || "").localeCompare(String(a.date || "")));
  const issueProjects = [...new Set(issueRows.map((r) => r.projectId).filter(Boolean))];
  const issueFiltered = issueRows.filter((r) => {
    if (issueProject !== "all" && r.projectId !== issueProject) return false;
    const q = issueQuery.trim().toLowerCase();
    return !q || [r.itemName, r.sku, r.projectId].some((v) => String(v || "").toLowerCase().includes(q));
  });
  const issueTotal = issueFiltered.reduce((sum, r) => sum + Number(r.cost || 0), 0);
  const ISSUE_COLUMNS = [
    { label: "Date", value: (r) => formatDateDMY(r.date) },
    { label: "Material", value: (r) => r.itemName || "" },
    { label: "SKU", value: (r) => r.sku || "" },
    { label: "Unit", value: (r) => r.unit || "" },
    { label: "Qty", value: (r) => Number(r.qty || 0) },
    { label: "Unit Cost", value: (r) => Number(r.unitCost || 0) },
    { label: "Total Value", value: (r) => Number(r.cost || 0) },
    { label: "From purchase of", value: (r) => (r.lotDate ? formatDateDMY(r.lotDate) : "") },
    { label: "Project ID", value: (r) => r.projectId || "" },
  ];

  const totalInventoryValue = items.reduce((s, i) => s + Number(i.quantity || 0) * Number(i.unitCost || 0), 0);
  const lowStockCount = items.filter((i) => Number(i.quantity) <= Number(i.reorderLevel || 0)).length;

  const SortHeader = ({ label, sortField, align = "left" }) => (
    <th
      onClick={() => toggleSort(sortField)}
      className={`px-4 py-2.5 cursor-pointer select-none whitespace-nowrap text-${align}`}
    >
      <span className={`inline-flex items-center gap-1 ${align === "right" ? "flex-row-reverse" : ""}`}>
        {label}
        <ArrowUpDown size={11} className={sortKey === sortField ? "text-red-600" : "text-red-200"} />
      </span>
    </th>
  );

  return (
    <div className="space-y-4">
      <div className="flex gap-2 border-b border-neutral-200 pb-3">
        {[["purchase", "Purchase"], ["issue", "Issue"]].map(([id, label]) => (
          <button key={id} onClick={() => setInvView(id)}
            className={`px-4 py-1.5 rounded-full text-sm font-semibold transition ${invView === id ? "bg-red-600 text-white" : "bg-neutral-100 text-neutral-600 hover:bg-neutral-200"}`}>
            {label}
          </button>
        ))}
      </div>

      {invView === "purchase" && (<>
      <div className="flex justify-between items-end flex-wrap gap-3">
        <div>
          <div className="text-[11px] font-semibold text-neutral-400 uppercase tracking-wide mb-0.5">Catalogue</div>
          <h2 className="font-serif font-bold text-2xl text-neutral-900">Inventory / Stock</h2>
        </div>
        <div className="flex items-center gap-2">
          <button
            onClick={() => {
              setPrintTitle("Inventory-Register");
              setPrintContent(<InventoryPrintLayout items={filteredItems} company={company} />);
            }}
            className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-full transition"
          >
            <Printer size={16} /> Download PDF
          </button>
          <button
            onClick={downloadInventoryTemplate}
            className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-full transition"
          >
            <Download size={16} /> Template
          </button>
          <label className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-full transition cursor-pointer">
            {importing ? <Loader2 size={16} className="animate-spin" /> : <Upload size={16} />}
            {importing ? "Importing\u2026" : "Import Excel"}
            <input type="file" accept=".xlsx,.xls,.csv" className="hidden" disabled={importing} onChange={handleImportFile} />
          </label>
          <button
            onClick={openAdd}
            className="inline-flex items-center gap-1.5 bg-red-600 hover:bg-red-700 text-white text-sm font-semibold pl-3 pr-4 py-2 rounded-full transition"
          >
            <Plus size={16} /> Add item
          </button>
        </div>
      </div>

      {importResult && (
        importResult.error ? (
          <div className="flex items-start justify-between gap-3 bg-red-50 border border-red-200 rounded-xl p-3 text-sm text-red-700">
            <div className="flex items-start gap-2">
              <AlertTriangle size={16} className="mt-0.5 shrink-0" />
              <span>{importResult.error}</span>
            </div>
            <button onClick={() => setImportResult(null)} className="text-red-300 hover:text-red-600 shrink-0"><X size={14} /></button>
          </div>
        ) : (
          <div className="flex items-start justify-between gap-3 bg-emerald-50 border border-emerald-200 rounded-xl p-3 text-sm text-emerald-700">
            <div className="flex items-start gap-2">
              <CheckCircle2 size={16} className="mt-0.5 shrink-0" />
              <span>
                Import complete &#x2014; {importResult.added} item{importResult.added === 1 ? "" : "s"} added, {importResult.updated} stock movement{importResult.updated === 1 ? "" : "s"} applied to existing items (matched by Material + Stockgroup)
                {importResult.skipped > 0 && `, ${importResult.skipped} row${importResult.skipped === 1 ? "" : "s"} skipped (no material name)`}
                {" "}out of {importResult.totalRows} row{importResult.totalRows === 1 ? "" : "s"} in the file.
              </span>
            </div>
            <button onClick={() => setImportResult(null)} className="text-emerald-300 hover:text-emerald-600 shrink-0"><X size={14} /></button>
          </div>
        )
      )}

      <div className="grid grid-cols-2 gap-4">
        <Card label="Inventory Value" value={fmt(totalInventoryValue)} sub={`${items.length} SKUs tracked`} />
        <Card
          label="Low Stock Alerts"
          value={lowStockCount}
          tone={lowStockCount ? "danger" : "good"}
          sub={lowStockCount ? "Items at or below reorder level" : "All items healthy"}
        />
      </div>

      {pendingRequests.length > 0 && (
        <div className="bg-amber-50 border border-amber-200 rounded-xl p-4">
          <div className="flex items-center gap-2 text-amber-700 font-semibold text-sm mb-1">
            <AlertTriangle size={16} /> Purchase requests from projects ({pendingRequests.length})
          </div>
          <p className="text-[11px] text-amber-700/80 mb-2">Mark a request Ordered once the purchase is placed, then use Add to Inventory when the material arrives &#x2014; the project is linked automatically.</p>
          <div className="space-y-1.5">
            {pendingRequests.map((r) => (
              <div key={r.id} className="flex items-center justify-between gap-3 flex-wrap bg-white border border-amber-100 rounded-lg px-3 py-2 text-sm">
                <div>
                  <span className="font-semibold text-neutral-800">{r.itemName}</span>
                  <span className="text-neutral-400"> &#xB7; {r.qty}{r.unit ? ` ${r.unit}` : ""} needed</span>
                  <span className="text-neutral-400"> &#xB7; for {r.orderName}</span>
                  {r.type && <span className="ml-2 text-[10px] font-semibold bg-neutral-100 text-neutral-600 rounded-full px-2 py-0.5">{r.type}</span>}
                  {r.priority === "Urgent" && <span className="ml-1 text-[10px] font-bold text-red-600">URGENT</span>}
                  {r.status === "Ordered" && <span className="ml-1 text-[10px] font-semibold bg-sky-100 text-sky-700 rounded-full px-2 py-0.5">Ordered{r.orderedDate ? ` ${formatDateDMY(r.orderedDate)}` : ""}</span>}
                  {r.neededBy && <span className="text-neutral-400"> &#xB7; needed by {formatDateDMY(r.neededBy)}</span>}
                  {r.requestedBy && <span className="text-neutral-400"> &#xB7; requested by {r.requestedBy}</span>}
                  {r.note && <span className="text-neutral-400"> &#xB7; "{r.note}"</span>}
                </div>
                <div className="flex items-center gap-3 shrink-0">
                  {r.status === "Pending" && (
                    <button onClick={() => markRequestOrdered(r.id)} className="text-xs font-semibold text-sky-700 hover:text-sky-800">
                      Mark Ordered
                    </button>
                  )}
                  <button onClick={() => fulfillRequest(r)} className="text-xs font-semibold text-red-600 hover:text-red-700">
                    Add to Inventory
                  </button>
                  <button onClick={() => dismissRequest(r.id)} className="text-neutral-300 hover:text-red-600" title="Dismiss request">
                    <X size={14} />
                  </button>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      <p className="text-xs text-neutral-400">
        Tick "Send to OpEx" on any item to log it as an operating expense &#x2014; its cost stays linked, so quantity or unit-cost corrections here update the OpEx entry too.
      </p>

      <div className="flex flex-wrap gap-2">
        <div className="relative flex-1 min-w-[200px]">
          <Search size={15} className="absolute left-3 top-1/2 -translate-y-1/2 text-neutral-400" />
          <input
            className={`${inputCls} rounded-full pl-9 w-full`}
            placeholder="Search material, vendor, project ID&#x2026;"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
        </div>
        <select className={`${inputCls} rounded-full`} value={categoryFilter} onChange={(e) => setCategoryFilter(e.target.value)}>
          <option value="all">All stockgroups</option>
          {categories.map((c) => (
            <option key={c} value={c}>{c}</option>
          ))}
        </select>
        <select className={`${inputCls} rounded-full`} value={stockFilter} onChange={(e) => setStockFilter(e.target.value)}>
          <option value="all">All stock levels</option>
          <option value="in">In stock</option>
          <option value="low">Low stock</option>
          <option value="out">Out of stock</option>
        </select>
      </div>

      <style>{`
        .nova-inv-scroll::-webkit-scrollbar { width: 12px; height: 12px; }
        .nova-inv-scroll::-webkit-scrollbar-track { background: #fef2f2; }
        .nova-inv-scroll::-webkit-scrollbar-thumb { background: #f87171; border-radius: 6px; }
        .nova-inv-scroll { scrollbar-color: #f87171 #fef2f2; }
      `}</style>
      <div className="bg-white border border-neutral-200 rounded-2xl overflow-hidden">
        {/* Horizontal scrollbar on TOP, synced with the table below */}
        <div ref={topScrollRef} onScroll={onTopScroll} className="nova-inv-scroll" style={{ overflowX: "auto", overflowY: "hidden", height: 18 }}>
          <div ref={topSpacerRef} style={{ height: 1 }} />
        </div>
        {/* Vertical scrollbar on the LEFT; header row stays frozen while rows scroll */}
        <div ref={tableScrollRef} onScroll={onTableScroll} className="nova-inv-scroll" style={{ maxHeight: 960, minHeight: 520, overflow: "auto", direction: "rtl" }}>
        <table ref={tableRef} dir="ltr" className="w-full text-sm min-w-[1220px]">
          <thead className="bg-red-50 text-red-700 text-xs font-semibold uppercase tracking-wide sticky top-0 z-10">
            <tr>
              <th className="px-4 py-2.5 text-left whitespace-nowrap">S.No.</th>
              <SortHeader label="Date" sortField="lastTxnDate" />
              <SortHeader label="Material" sortField="name" />
              <SortHeader label="Unit" sortField="unit" />
              <SortHeader label="Stockgroup" sortField="category" />
              <SortHeader label="Opening Balance/Purchase" sortField="lastTxnType" />
              <SortHeader label="Qty" sortField="quantity" align="right" />
              <SortHeader label="Unit Cost" sortField="unitCost" align="right" />
              <SortHeader label="Total Value" sortField="totalValue" align="right" />
              <SortHeader label="Vendor" sortField="vendor" />
              <SortHeader label="Status" sortField="status" />
              <th className="px-4 py-2.5 text-right">Actions</th>
            </tr>
          </thead>
          <tbody>
            {sortedItems.length === 0 && (
              <tr>
                <td colSpan={13} className="px-4 py-10 text-center text-sm text-neutral-400">
                  {q || categoryFilter !== "all" || stockFilter !== "all"
                    ? "No items match your filters."
                    : "No inventory items yet. Add your first material to start tracking stock."}
                </td>
              </tr>
            )}
            {sortedItems.map((item, rowNo) => {
              const cc = categoryColor(item.category);
              const status = stockStatus(item);
              const alreadySentToOpex = item.sentToOpex || entries.some((e) => e.inventoryItemId === item.id);
              return (
                <tr key={item.id} className="border-t border-neutral-100 hover:bg-neutral-50/60 transition">
                  <td className="px-4 py-3 text-neutral-500 whitespace-nowrap">{rowNo + 1}</td>
                  <td className="px-4 py-3 text-neutral-500 whitespace-nowrap">{formatDateDMY(item.lastTxnDate)}</td>
                  <td className="px-4 py-3">
                    <div className="flex items-center gap-3">
                      <div className={`w-9 h-9 rounded-lg flex items-center justify-center shrink-0 ${cc.bg}`}>
                        <Package size={16} className={cc.text} />
                      </div>
                      <div>
                        <div className="font-semibold text-neutral-800 whitespace-nowrap">{item.name}</div>
                        {item.sku && <div className="text-xs text-neutral-400 font-mono">{item.sku}</div>}
                      </div>
                    </div>
                  </td>
                  <td className="px-4 py-3 text-neutral-600 whitespace-nowrap">{item.unit || "\u2014"}</td>
                  <td className="px-4 py-3 text-neutral-600 whitespace-nowrap">{item.category || "\u2014"}</td>
                  <td className="px-4 py-3 whitespace-nowrap">
                    {item.lastTxnType ? (
                      <Pill tone={item.lastTxnType === "Issue" ? "red" : item.lastTxnType === "Opening Balance" ? "blue" : "green"}>{item.lastTxnType}</Pill>
                    ) : (
                      <span className="text-neutral-300">&#x2014;</span>
                    )}
                  </td>
                  <td className="px-4 py-3 text-right whitespace-nowrap">
                    <span className={status.filterValue !== "in" ? "text-red-600 font-semibold" : "text-neutral-800 font-semibold"}>
                      {item.quantity}
                    </span>
                  </td>
                  <td className="px-4 py-3 text-right text-neutral-700 whitespace-nowrap">{fmt(item.unitCost)}</td>
                  <td className="px-4 py-3 text-right font-semibold text-neutral-800 whitespace-nowrap">
                    {fmt(Number(item.quantity || 0) * Number(item.unitCost || 0))}
                  </td>
                  <td className="px-4 py-3 text-neutral-600 whitespace-nowrap">{item.vendor || "\u2014"}</td>
                  <td className="px-4 py-3 whitespace-nowrap">
                    <Pill tone={status.tone}>{status.label}</Pill>
                  </td>
                  <td className="px-4 py-3">
                    <div className="flex items-center justify-end gap-3 whitespace-nowrap">
                      {status.filterValue !== "in" && (
                        <button onClick={() => openEdit(item)} className="text-xs font-semibold text-blue-600 hover:text-blue-700">
                          Restock
                        </button>
                      )}
                      <button onClick={() => openEdit(item)} className="text-xs font-semibold text-neutral-500 hover:text-neutral-800">
                        Edit
                      </button>
                      <button
                        onClick={() => {
                          if (!window.confirm(`Delete "${item.name}" from inventory? This can't be undone.`)) return;
                          setItems(items.filter((i) => i.id !== item.id));
                          setEntries((prev) =>
                            prev.map((e) => (e.inventoryItemId === item.id ? { ...e, fromInventory: false, inventoryItemId: null } : e))
                          );
                        }}
                        className="text-xs font-semibold text-red-600 hover:text-red-700"
                      >
                        Delete
                      </button>
                      {alreadySentToOpex ? (
                        <span className="text-[11px] text-emerald-600 font-semibold">&#x2713; OpEx</span>
                      ) : (
                        <button onClick={() => sendToOpex(item)} className="text-[11px] font-semibold text-neutral-400 hover:text-red-600">
                          + OpEx
                        </button>
                      )}
                    </div>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
        </div>
      </div>

      </>)}

      {invView === "issue" && (
        <div className="space-y-4">
          <div className="flex justify-between items-end flex-wrap gap-3">
            <div>
              <div className="text-[11px] font-semibold text-neutral-400 uppercase tracking-wide mb-0.5">Stock out</div>
              <h2 className="font-serif font-bold text-2xl text-neutral-900">Material Issued to Projects</h2>
              <p className="text-xs text-neutral-400 mt-1">
                Filled automatically when material is added to a project in Project Track Sheet. Oldest purchases are used first (FIFO).
              </p>
            </div>
            <button
              onClick={() => exportExcel(issueFiltered, ISSUE_COLUMNS, "Nova-Inventory-Issue", "Issue")}
              disabled={issueFiltered.length === 0}
              className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 disabled:opacity-40 text-sm font-semibold px-4 py-2 rounded-lg transition"
            >
              <Download size={16} /> Download Excel
            </button>
          </div>

          <div className="flex items-center gap-3 flex-wrap">
            <input className={`${inputCls} w-64`} placeholder="Search material, SKU or project" value={issueQuery} onChange={(e) => setIssueQuery(e.target.value)} />
            <select className={`${inputCls} w-56`} value={issueProject} onChange={(e) => setIssueProject(e.target.value)}>
              <option value="all">All projects</option>
              {issueProjects.map((pj) => (<option key={pj} value={pj}>{pj}</option>))}
            </select>
            <span className="text-sm text-neutral-500 ml-auto">Total issued value: <span className="font-bold text-neutral-900">{fmt(issueTotal)}</span></span>
          </div>

          <div className="bg-white border border-neutral-200 rounded-2xl overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-sm min-w-[1000px]">
                <thead className="bg-red-50 text-red-700 text-xs font-semibold uppercase tracking-wide">
                  <tr>
                    <th className="px-4 py-2.5 whitespace-nowrap text-left">S.No.</th>
                    {["Date", "Material", "Unit", "Qty", "Unit Cost", "Total Value", "From purchase of", "Project ID"].map((h, i) => (
                      <th key={h} className={`px-4 py-2.5 whitespace-nowrap ${i >= 3 && i <= 5 ? "text-right" : "text-left"}`}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {issueFiltered.length === 0 && (
                    <tr><td colSpan={9} className="px-4 py-10 text-center text-sm text-neutral-400">
                      {issueRows.length === 0 ? "Nothing issued yet \u2014 add material to a project in Project Track Sheet and it will appear here." : "No issued material matches your search."}
                    </td></tr>
                  )}
                  {issueFiltered.map((r, rowNo) => (
                    <tr key={r.id} className="border-t border-neutral-100">
                      <td className="px-4 py-2 whitespace-nowrap text-neutral-500">{rowNo + 1}</td>
                      <td className="px-4 py-2 whitespace-nowrap">{formatDateDMY(r.date)}</td>
                      <td className="px-4 py-2">{r.itemName}{r.sku ? <span className="text-[11px] text-neutral-400"> &#xB7; {r.sku}</span> : null}</td>
                      <td className="px-4 py-2">{r.unit}</td>
                      <td className="px-4 py-2 text-right">{r.qty}</td>
                      <td className="px-4 py-2 text-right">{fmt(r.unitCost)}</td>
                      <td className="px-4 py-2 text-right font-semibold">{fmt(r.cost)}</td>
                      <td className="px-4 py-2 whitespace-nowrap text-neutral-500">{r.lotDate ? formatDateDMY(r.lotDate) : "\u2014"}</td>
                      <td className="px-4 py-2"><Pill tone="red">{r.projectId || "\u2014"}</Pill></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {open && (
        <Modal
          title={editingId ? "Edit inventory item" : fulfillingRequestId ? "Add inventory item \u2014 fulfilling material request" : "Add inventory item"}
          onClose={() => setOpen(false)}
        >
          <div className="grid grid-cols-2 gap-3">
            <Field label="Item name">
              <input className={inputCls} value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} />
            </Field>
            <Field label="SKU">
              <input className={inputCls} value={form.sku} onChange={(e) => setForm({ ...form, sku: e.target.value })} placeholder="e.g. BEV-001" />
            </Field>
            <MasterSelect label="Category" value={form.category} onChange={(v) => setForm({ ...form, category: v })} options={withExisting(m.categories, "category")} onManage={() => setManage("categories")} />
            <Field label="Quantity">
              <input type="number" className={inputCls} value={form.quantity} onChange={(e) => setForm({ ...form, quantity: e.target.value })} />
            </Field>
            <MasterSelect label="Unit" value={form.unit} onChange={(v) => setForm({ ...form, unit: v })} options={withExisting(m.units, "unit")} onManage={() => setManage("units")} />
            <Field label="Reorder level">
              <input type="number" className={inputCls} value={form.reorderLevel} onChange={(e) => setForm({ ...form, reorderLevel: e.target.value })} />
            </Field>
            <Field label="Unit cost (&#x20B9;)">
              <input type="number" className={inputCls} value={form.unitCost} onChange={(e) => setForm({ ...form, unitCost: e.target.value })} />
            </Field>
            <Field label="Date">
              <DateInput className={inputCls} value={form.lastTxnDate} onChange={(e) => setForm({ ...form, lastTxnDate: e.target.value })} />
            </Field>
            <Field label="Opening Balance / Purchase">
              <select className={inputCls} value={form.lastTxnType || "Purchase"} onChange={(e) => setForm({ ...form, lastTxnType: e.target.value })}>
                <option value="Opening Balance">Opening Balance</option>
                <option value="Purchase">Purchase</option>
                {form.lastTxnType === "Issue" && <option value="Issue">Issue (older entry)</option>}
              </select>
            </Field>
            <Field label="Vendor">
              <select className={inputCls} value={form.vendor || ""} onChange={(e) => setForm({ ...form, vendor: e.target.value })}>
                <option value="">&#x2014; select vendor &#x2014;</option>
                {withCurrent(vendorNames, form.vendor).map((v) => (<option key={v} value={v}>{v}</option>))}
              </select>
              {vendorNames.length === 0 && <span className="text-[11px] text-neutral-400">No vendors yet &#x2014; add them in Client / Vendor Registration.</span>}
            </Field>
          </div>
          {activeId && <AttachmentsField recordId={activeId} label="Purchase bills" />}
          <div className="mt-4 flex justify-end">
            <AddButton onClick={save} text={editingId ? "Update item" : "Save item"} />
          </div>
        </Modal>
      )}

      {manage && (
        <ManageListModal
          title={manage === "categories" ? "Manage Categories" : "Manage Units"}
          items={withExisting(m[manage], manage === "categories" ? "category" : "unit")}
          onChange={(list, close) => { if (close) setManage(null); else setList(manage)(list); }}
        />
      )}
    </div>
  );
}

// ---------- ASSET MANAGEMENT ----------
const ASSET_CATEGORIES = DEFAULT_INVENTORY_MASTERS.assetCategories; // defaults; the live list is managed in Asset Management -> Category -> Manage
const BLANK_ASSET = { name: "", category: ASSET_CATEGORIES[0], assetId: "", value: "", purchaseDate: "", expiryDate: "" };

const ASSET_EXPORT_COLUMNS = [
  { label: "Asset ID", value: (a) => a.assetId || "" },
  { label: "Description", value: (a) => a.name || "" },
  { label: "Category", value: (a) => a.category || "" },
  { label: "Purchase Date", value: (a) => (a.purchaseDate ? formatDateDMY(a.purchaseDate) : "") },
  { label: "Expiry Date", value: (a) => (a.expiryDate ? formatDateDMY(a.expiryDate) : "") },
  { label: "Value", value: (a) => Number(a.value || 0) },
  { label: "Residual (5%)", value: (a) => Number(a.value || 0) * 0.05 },
  { label: "Source", value: (a) => (a.fromCapex ? "CAPEX" : "Manual") },
];

function AssetsTab({ assets, setAssets, company, setPrintContent, setPrintTitle, masters, setMasters = () => {} }) {
  const [manageCats, setManageCats] = useState(false);
  const categoryList = (masters && masters.assetCategories) || ASSET_CATEGORIES;
  const [open, setOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [activeId, setActiveId] = useState(null);
  const [form, setForm] = useState(BLANK_ASSET);
  const [idError, setIdError] = useState("");
  const [categoryFilter, setCategoryFilter] = useState("All");

  const openAdd = () => { setForm(BLANK_ASSET); setEditingId(null); setActiveId(uid()); setIdError(""); setOpen(true); };
  const openEdit = (row) => { setForm({ ...BLANK_ASSET, ...row }); setEditingId(row.id); setActiveId(row.id); setIdError(""); setOpen(true); };

  const save = () => {
    if (!form.name) return;
    const trimmedId = (form.assetId || "").trim();
    if (trimmedId) {
      const clash = assets.some(
        (a) => a.id !== editingId && (a.assetId || "").trim().toLowerCase() === trimmedId.toLowerCase()
      );
      if (clash) {
        setIdError(`Asset ID "${trimmedId}" is already assigned to another asset \u2014 use a different one.`);
        return;
      }
    }
    setIdError("");
    if (editingId) {
      setAssets(assets.map((a) => (a.id === editingId ? { ...a, ...form, id: editingId } : a)));
    } else {
      setAssets([...assets, { id: activeId, ...form }]);
    }
    setForm(BLANK_ASSET);
    setEditingId(null);
    setOpen(false);
  };

  const totalValue = assets.reduce((s, a) => s + Number(a.value || 0), 0);
  const RESIDUAL_RATE = 0.05;
  const residualValue = totalValue * RESIDUAL_RATE;
  const netValue = totalValue - residualValue;

  const filteredAssets = categoryFilter === "All" ? assets : assets.filter((a) => a.category === categoryFilter);

  return (
    <div className="space-y-4">
      <div className="flex justify-between items-center flex-wrap gap-3">
        <h2 className="font-bold text-lg text-neutral-900">Asset Management</h2>
        <div className="flex gap-2 items-center flex-wrap">
          <select
            className={inputCls}
            value={categoryFilter}
            onChange={(e) => setCategoryFilter(e.target.value)}
          >
            <option value="All">All Categories</option>
            {[...categoryList, ...assets.map((a) => a.category).filter((c) => c && !categoryList.includes(c))].filter((c, i, arr) => arr.indexOf(c) === i).map((c) => (
              <option key={c} value={c}>{c}</option>
            ))}
          </select>
          <button
            onClick={() => {
              setPrintTitle(categoryFilter === "All" ? "Asset-Register" : `Asset-Register-${categoryFilter}`);
              setPrintContent(<AssetPrintLayout assets={filteredAssets} company={company} totalValue={totalValue} residualValue={residualValue} netValue={netValue} residualRate={RESIDUAL_RATE} />);
            }}
            className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-lg transition"
          >
            <Printer size={16} /> Download PDF
          </button>
          <button
            onClick={() =>
              exportExcel(
                filteredAssets,
                ASSET_EXPORT_COLUMNS,
                categoryFilter === "All" ? "Asset-Register" : `Asset-Register-${categoryFilter}`,
                "Assets"
              )
            }
            className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-lg transition"
          >
            <FileSpreadsheet size={16} /> Excel
          </button>
          <AddButton onClick={openAdd} text="Add asset" />
        </div>
      </div>
      <div className="grid grid-cols-2 gap-4">
        <Card label="Total Asset Value" value={fmt(totalValue)} sub="Sum of all recorded assets" />
        <Card label="Asset Net Value (After Residual)" value={fmt(netValue)} sub="Total value less 5% residual, for audit purposes" />
      </div>
      <Table
        emptyMsg={categoryFilter === "All" ? "No assets added yet." : `No assets in "${categoryFilter}" yet.`}
        columns={[
          { key: "assetId", label: "Asset ID", render: (r) => r.assetId || <span className="text-neutral-300">Not set</span> },
          { key: "name", label: "Asset Description" },
          { key: "category", label: "Category" },
          { key: "purchaseDate", label: "Purchase Date" },
          {
            key: "expiryDate",
            label: "Expiry Date",
            render: (r) => {
              const info = expiryTone(r.expiryDate);
              return r.expiryDate ? (
                <span>{formatDateDMY(r.expiryDate)} {info && <Pill tone={info.tone}>{info.text}</Pill>}</span>
              ) : (
                <span className="text-neutral-300">&#x2014;</span>
              );
            },
          },
          { key: "value", label: "Asset Value", render: (r) => fmt(r.value) },
          { key: "residual", label: "Residual (5%)", render: (r) => fmt(Number(r.value || 0) * RESIDUAL_RATE) },
          {
            key: "source",
            label: "Source",
            render: (r) => r.fromCapex ? <Pill tone="blue">CAPEX</Pill> : <Pill tone="gray">Manual</Pill>,
          },
        ]}
        rows={filteredAssets}
        onDelete={(id) => setAssets(assets.filter((a) => a.id !== id))}
        onEdit={openEdit}
      />
      {manageCats && (
        <ManageListModal
          title="Manage asset categories"
          items={categoryList}
          onChange={(list, close) => { if (close) setManageCats(false); else setMasters({ ...(masters || DEFAULT_INVENTORY_MASTERS), assetCategories: list }); }}
        />
      )}
      {open && (
        <Modal title={editingId ? "Edit asset" : "Add asset"} onClose={() => setOpen(false)}>
          <div className="grid grid-cols-2 gap-3">
            <div className="col-span-2">
              <Field label="Asset List (name)">
                <input className={inputCls} value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} placeholder="e.g. Dell Latitude Laptop" />
              </Field>
            </div>
            <MasterSelect
              label="Category"
              value={form.category}
              onChange={(v) => setForm({ ...form, category: v })}
              options={categoryList}
              onManage={() => setManageCats(true)}
            />
            <Field label="Asset ID">
              <input
                className={inputCls}
                value={form.assetId}
                onChange={(e) => { setForm({ ...form, assetId: e.target.value }); setIdError(""); }}
                placeholder="e.g. NOVA-AST-001"
              />
              {idError && <span className="text-xs text-red-600">{idError}</span>}
            </Field>
            <Field label="Asset Value (&#x20B9;)">
              <input type="number" className={inputCls} value={form.value} onChange={(e) => setForm({ ...form, value: e.target.value })} />
            </Field>
            <Field label="Purchase Date">
              <DateInput className={inputCls} value={form.purchaseDate} onChange={(e) => setForm({ ...form, purchaseDate: e.target.value })} />
            </Field>
            <Field label="Expiry Date (warranty/AMC, if any)">
              <DateInput className={inputCls} value={form.expiryDate} onChange={(e) => setForm({ ...form, expiryDate: e.target.value })} />
            </Field>
          </div>
          {activeId && <AttachmentsField recordId={activeId} label="Asset bills / purchase proof" />}
          <div className="mt-4 flex justify-end">
            <AddButton onClick={save} text={editingId ? "Update asset" : "Save asset"} />
          </div>
        </Modal>
      )}
    </div>
  );
}

// ---------- ATTENDANCE ----------
// Two separate permission slot systems, both shown in the same dropdown (grouped):
// 9 one-hour slots covering the full work day, and 18 half-hour slots covering the
// same day at finer granularity. Shown only in the dropdown below - not spelled
// out in the HR policy text.
const PERMISSION_SLOTS_HOURLY = [
  "09:00 AM - 10:00 AM", "10:00 AM - 11:00 AM", "11:00 AM - 12:00 PM", "12:00 PM - 01:00 PM",
  "01:00 PM - 02:00 PM", "02:00 PM - 03:00 PM", "03:00 PM - 04:00 PM", "04:00 PM - 05:00 PM",
  "05:00 PM - 06:00 PM",
]; // 9 slots
const PERMISSION_SLOTS_HALF_HOURLY = [
  "09:00 AM - 09:30 AM", "09:30 AM - 10:00 AM", "10:00 AM - 10:30 AM", "10:30 AM - 11:00 AM",
  "11:00 AM - 11:30 AM", "11:30 AM - 12:00 PM", "12:00 PM - 12:30 PM", "12:30 PM - 01:00 PM",
  "01:00 PM - 01:30 PM", "01:30 PM - 02:00 PM", "02:00 PM - 02:30 PM", "02:30 PM - 03:00 PM",
  "03:00 PM - 03:30 PM", "03:30 PM - 04:00 PM", "04:00 PM - 04:30 PM", "04:30 PM - 05:00 PM",
  "05:00 PM - 05:30 PM", "05:30 PM - 06:00 PM",
]; // 18 slots
const PERMISSION_SLOTS = [...PERMISSION_SLOTS_HOURLY, ...PERMISSION_SLOTS_HALF_HOURLY];
// Renders both groups as <optgroup>s inside a <select>, so either granularity can
// be picked from the one dropdown.
function PermissionSlotOptions() {
  return (
    <>
      <optgroup label="1-hour slots">
        {PERMISSION_SLOTS_HOURLY.map((slot) => (
          <option key={slot} value={slot}>{slot}</option>
        ))}
      </optgroup>
      <optgroup label="30-min slots">
        {PERMISSION_SLOTS_HALF_HOURLY.map((slot) => (
          <option key={slot} value={slot}>{slot}</option>
        ))}
      </optgroup>
    </>
  );
}
// HR policy: 12 CL + 12 ML per calendar year (no carryover to next year),
// 4 Permissions per calendar month (no carryover to next month).
const LEAVE_LIMITS = { CL: 12, ML: 12, Permission: 4 };
const SHORT_CODE = { Present: "P", "Half-day": "HD", CL: "CL", "Half CL": "HCL", ML: "ML", Permission: "PM" };
function isSunday(dateStr) {
  return new Date(`${dateStr}T00:00:00`).getDay() === 0;
}
function daysInMonth(monthStr) {
  const [y, m] = monthStr.split("-").map(Number);
  return new Date(y, m, 0).getDate();
}
// Resolves the display code for a given employee/date: real record > Sunday holiday (H) > blank.
// Permission is independent of the day's primary status, so it's appended rather than replacing it.
function codeForDate(records, employeeName, dateStr) {
  const rec = records.find((r) => r.employeeName === employeeName && r.date === dateStr);
  if (rec) {
    const base = SHORT_CODE[rec.status] || rec.status || "";
    return rec.hasPermission ? `${base}+PM` : base;
  }
  if (isSunday(dateStr)) return "H";
  return "-";
}
function toneForCode(code) {
  if (code && code.includes("+PM")) return "bg-amber-50 text-amber-700";
  return CODE_TONE_BG[code] || "text-neutral-500";
}
const CODE_TONE_BG = {
  P: "bg-emerald-50 text-emerald-700",
  HD: "bg-amber-50 text-amber-700",
  CL: "bg-blue-50 text-blue-700",
  HCL: "bg-sky-50 text-sky-600",
  ML: "bg-neutral-200 text-neutral-700",
  PM: "bg-amber-50 text-amber-700",
  H: "bg-neutral-100 text-neutral-400",
  "-": "text-neutral-300",
};

// Shows "2" instead of "2.0", but "2.5" when there's a genuine half-CL in the mix.
function formatLeaveCount(n) {
  return Number.isInteger(n) ? String(n) : n.toFixed(1);
}

// HR policy notes shown (and managed) on Attendance -> HR Policies. These are reference notes; the leave
// counters on that page use LEAVE_LIMITS above.
const DEFAULT_HR_POLICIES = [
  { id: "hp-cl", title: "Casual Leave (CL)", text: "12 Casual Leave (CL) per year \u2014 no carryover to next year. 2 \u00D7 Half CL = 1 CL, counted against the same 12/year quota." },
  { id: "hp-ml", title: "Medical Leave (ML)", text: "12 Medical Leave (ML) per year \u2014 no carryover to next year." },
  { id: "hp-perm", title: "Permission", text: "4 Permissions per month \u2014 no carryover to next month." },
  { id: "hp-sun", title: "Weekly Holiday", text: "Sundays count as a weekly holiday (H) automatically." },
];

function AttendanceTab({ records, setRecords, employees, company, setPrintContent, setPrintTitle, whatsappRecipients, setWhatsappRecipients, hrPolicies = DEFAULT_HR_POLICIES, setHrPolicies = () => {} }) {
  const [sub, setSub] = useState("tracker");
  const [policyForm, setPolicyForm] = useState(null); // { id?, title, text }
  const [date, setDate] = useState(todayISO());
  const [draft, setDraft] = useState({});
  const [draftSlot, setDraftSlot] = useState({});
  const [draftPermission, setDraftPermission] = useState({});
  const [editRow, setEditRow] = useState(null);

  const [historyMode, setHistoryMode] = useState("day");
  const [historyDay, setHistoryDay] = useState(todayISO());
  const [rangeFrom, setRangeFrom] = useState(todayISO());
  const [rangeTo, setRangeTo] = useState(todayISO());
  const [historyMonth, setHistoryMonth] = useState(thisMonthKey());

  const dayRecords = records.filter((r) => r.date === date);
  const statusFor = (name) => {
    const found = dayRecords.find((r) => r.employeeName === name);
    return draft[name] ?? found?.status ?? "";
  };
  const permissionFor = (name) => {
    const found = dayRecords.find((r) => r.employeeName === name);
    return draftPermission[name] ?? found?.hasPermission ?? false;
  };
  const slotFor = (name) => {
    const found = dayRecords.find((r) => r.employeeName === name);
    return draftSlot[name] ?? found?.permissionSlot ?? PERMISSION_SLOTS[0];
  };

  const mark = (name, status) => setDraft({ ...draft, [name]: status });
  const markSlot = (name, slot) => setDraftSlot({ ...draftSlot, [name]: slot });
  const togglePermission = (name) => setDraftPermission({ ...draftPermission, [name]: !permissionFor(name) });

  const save = () => {
    if (date > todayISO()) return; // guard: never persist attendance for a future date
    const others = records.filter((r) => r.date !== date);
    const newDay = employees
      .map((e) => {
        const status = draft[e.name] ?? dayRecords.find((r) => r.employeeName === e.name)?.status ?? "Not marked";
        const hasPermission = permissionFor(e.name);
        return {
          id: uid(),
          date,
          employeeName: e.name,
          status,
          hasPermission,
          permissionSlot: hasPermission ? slotFor(e.name) : undefined,
        };
      })
      .filter((r) => r.status !== "Not marked" || r.hasPermission);
    setRecords([...others, ...newDay]);
    setDraft({});
    setDraftSlot({});
    setDraftPermission({});
  };

  const statusOptions = ["Present", "Half-day", "CL", "Half CL", "ML"];
  const toneOf = (s) =>
    s === "Present" ? "green" : s === "Half-day" ? "amber" : s === "CL" ? "blue" : s === "Half CL" ? "blue" : s === "ML" ? "gray" : "gray";

  // ---- WhatsApp: plain-text daily summary, one-click via wa.me ----
  const [newRecipientName, setNewRecipientName] = useState("");
  const [newRecipientPhone, setNewRecipientPhone] = useState("");

  const todaysRecords = records.filter((r) => r.date === date);
  const byStatus = (s) => todaysRecords.filter((r) => r.status === s).map((r) => r.employeeName);
  const clNames = [...byStatus("CL"), ...byStatus("Half CL")];
  const mlNames = byStatus("ML");
  const halfDayNames = byStatus("Half-day");
  const permissionRecords = todaysRecords.filter((r) => r.hasPermission);
  const presentCount = byStatus("Present").length;
  const totalEmployees = employees.length;
  const markedNames = new Set(todaysRecords.map((r) => r.employeeName));
  const notMarkedNames = employees.filter((e) => !markedNames.has(e.name)).map((e) => e.name);
  // "Absent" here means everyone not marked Present - CL/Half CL, ML, Half-day,
  // and anyone not marked at all - matching how the Director/MD think of it.
  const absentCount = totalEmployees - presentCount;

  const buildWhatsAppMessage = () => {
    const lines = [
      `*${company.name} \u2014 Daily Attendance*`,
      `Date: ${formatDateDMY(date)}`,
      "",
      `Total No. of Employees: ${totalEmployees}`,
      `Present: ${presentCount}`,
      `Absent: ${absentCount}`,
      "",
      "*Absentees:*",
    ];
    if (clNames.length) lines.push(`CL: ${clNames.join(", ")}`);
    if (mlNames.length) lines.push(`ML: ${mlNames.join(", ")}`);
    if (halfDayNames.length) lines.push(`Half-day: ${halfDayNames.join(", ")}`);
    if (notMarkedNames.length) lines.push(`Not marked: ${notMarkedNames.join(", ")}`);
    if (!clNames.length && !mlNames.length && !halfDayNames.length && !notMarkedNames.length) {
      lines.push("None \u2014 full attendance today.");
    }
    if (permissionRecords.length) {
      lines.push("", "*Permission:*");
      permissionRecords.forEach((r) => {
        lines.push(`${r.employeeName}${r.permissionSlot ? ` (${r.permissionSlot})` : ""}`);
      });
    }
    lines.push("", "\u2014 Sent from Nova Attendance");
    return lines.join("\n");
  };

  const addRecipient = () => {
    let phone = formatPhone10(newRecipientPhone);
    // Guard: if someone pastes a number with the country code already on it
    // (e.g. "919876543210", 12 digits), formatPhone10 alone would keep the
    // wrong leading digits - strip a leading "91" first when that happens.
    const rawDigits = newRecipientPhone.replace(/\D/g, "");
    if (rawDigits.length === 12 && rawDigits.startsWith("91")) phone = rawDigits.slice(2);
    if (!newRecipientName.trim()) return;
    if (phone.length !== 10) {
      alert("Enter a valid 10-digit WhatsApp number (without the country code).");
      return;
    }
    if (whatsappRecipients.some((r) => r.phone === phone)) {
      alert("That number is already saved as a recipient.");
      return;
    }
    setWhatsappRecipients([...whatsappRecipients, { id: uid(), name: newRecipientName.trim(), phone }]);
    setNewRecipientName("");
    setNewRecipientPhone("");
  };
  const removeRecipient = (id, name) => {
    if (!window.confirm(`Remove ${name} from WhatsApp recipients?`)) return;
    setWhatsappRecipients(whatsappRecipients.filter((r) => r.id !== id));
  };

  // Real anchor link (not window.open in a click handler) - some browsers and
  // sandboxed previews block script-triggered popups, but a genuine <a> the
  // user clicks directly is treated as normal navigation and is never blocked.
  const waLink = (phone) => `https://wa.me/91${phone}?text=${encodeURIComponent(buildWhatsAppMessage())}`;

  // HR usage: CL/ML tracked per calendar year, Permission tracked per calendar month.
  const usageYear = date.slice(0, 4);
  const usageMonth = monthKey(date);
  const monthlyUsage = employees.map((e) => {
    const yearRows = records.filter((r) => r.employeeName === e.name && r.date.slice(0, 4) === usageYear);
    const monthRows = records.filter((r) => r.employeeName === e.name && monthKey(r.date) === usageMonth);
    const fullCL = yearRows.filter((r) => r.status === "CL").length;
    const halfCL = yearRows.filter((r) => r.status === "Half CL").length;
    return {
      name: e.name,
      cl: fullCL + halfCL * 0.5, // 2 - Half CL counts as 1 CL against the 12/year quota
      halfCL,
      ml: yearRows.filter((r) => r.status === "ML").length,
      permission: monthRows.filter((r) => r.hasPermission).length,
    };
  });

  const filteredHistory = records
    .filter((r) => {
      if (historyMode === "day") return r.date === historyDay;
      if (historyMode === "range") return r.date >= rangeFrom && r.date <= rangeTo;
      if (historyMode === "month") return monthKey(r.date) === historyMonth;
      return true;
    })
    .sort((a, b) => (a.date < b.date ? 1 : -1));

  const periodLabel =
    historyMode === "day" ? historyDay :
    historyMode === "range" ? `${rangeFrom} to ${rangeTo}` :
    historyMonth;

  const downloadHistory = () => {
    setPrintTitle(`Attendance-${periodLabel}`);
    if (historyMode === "month") {
      setPrintContent(
        <AttendanceGridPrintLayout employees={employees} records={records} monthStr={historyMonth} company={company} />
      );
    } else {
      setPrintContent(
        <AttendancePrintLayout records={filteredHistory} employees={employees} company={company} periodLabel={periodLabel} />
      );
    }
  };

  const isFutureDate = date > todayISO();

  return (
    <div className="space-y-4">
      <div className="flex justify-between items-center flex-wrap gap-3">
        <h2 className="font-bold text-lg text-neutral-900">Attendance</h2>
        {sub === "tracker" && <div className="flex items-center gap-2">
          <DateInput
           
            className={inputCls}
            value={date}
            max={todayISO()}
            onChange={(e) => setDate(e.target.value)}
          />
          <AddButton onClick={save} text="Save day" disabled={isFutureDate} />
        </div>}
      </div>

      <div className="flex gap-2 border-b border-neutral-200 pb-3 flex-wrap">
        {[["tracker", "Attendance Tracker"], ["history", "History Sheet"], ["policies", "HR Policies"]].map(([id, label]) => (
          <button key={id} onClick={() => { setSub(id); setPolicyForm(null); }}
            className={`px-4 py-1.5 rounded-full text-sm font-semibold transition ${sub === id ? "bg-red-600 text-white" : "bg-neutral-100 text-neutral-600 hover:bg-neutral-200"}`}>
            {label}
          </button>
        ))}
      </div>

      {sub === "tracker" && (<>
      {isFutureDate && (
        <div className="bg-red-50 border border-red-200 rounded-xl px-4 py-2 text-xs text-red-700 flex items-center gap-2">
          <AlertTriangle size={14} className="shrink-0" />
          <span><strong>{formatDateDMY(date)}</strong> is a future date. Attendance can only be recorded for today or an earlier date &#x2014; this entry will not be saved.</span>
        </div>
      )}

      <div className="bg-white border border-neutral-200 rounded-xl p-4">
        <div className="flex items-center justify-between flex-wrap gap-2 mb-2">
          <div className="text-sm font-semibold text-neutral-800 flex items-center gap-1.5">
            <MessageCircle size={15} className="text-emerald-600" /> Send today's summary via WhatsApp
          </div>
          <span className="text-xs text-neutral-400">Total {totalEmployees} &#xB7; Present {presentCount} &#xB7; Absent {absentCount}</span>
        </div>
        {whatsappRecipients.length === 0 ? (
          <p className="text-xs text-neutral-400 mb-2">No recipients added yet &#x2014; add the Director/MD's WhatsApp number below.</p>
        ) : (
          <div className="flex flex-wrap gap-2 mb-3">
            {whatsappRecipients.map((r) => (
              <div key={r.id} className="flex items-center gap-1.5 bg-emerald-50 border border-emerald-200 rounded-full pl-3 pr-1.5 py-1">
                <a
                  href={waLink(r.phone)}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="flex items-center gap-1.5 text-xs font-semibold text-emerald-700 hover:text-emerald-800"
                >
                  <MessageCircle size={13} /> {r.name}
                </a>
                <button onClick={() => removeRecipient(r.id, r.name)} className="text-emerald-400 hover:text-red-600 ml-1">
                  <X size={12} />
                </button>
              </div>
            ))}
          </div>
        )}
        <div className="flex items-center gap-2 flex-wrap">
          <input
            className={`${inputCls} w-36`}
            placeholder="Name (e.g. Director)"
            value={newRecipientName}
            onChange={(e) => setNewRecipientName(e.target.value)}
          />
          <input
            className={`${inputCls} w-40`}
            placeholder="10-digit WhatsApp no."
            value={newRecipientPhone}
            onChange={(e) => setNewRecipientPhone(e.target.value.replace(/\D/g, ""))}
          />
          <button
            onClick={addRecipient}
            className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700"
          >
            <Plus size={13} /> Add recipient
          </button>
        </div>
      </div>

      {isSunday(date) && (
        <div className="bg-neutral-100 border border-neutral-200 rounded-xl px-4 py-2 text-xs text-neutral-600">
          <strong>Sunday &#x2014; Weekly Holiday (H).</strong> Marked automatically in history/reports &#x2014; no action needed unless someone actually worked, in which case mark them below.
        </div>
      )}

      {employees.length === 0 ? (
        <div className="text-center text-neutral-400 text-sm py-14 border border-dashed border-neutral-200 rounded-xl">
          Add employees first (Employee Master Data tab) to start marking attendance.
        </div>
      ) : (
        <div className="border border-neutral-200 rounded-xl divide-y divide-neutral-100 bg-white">
          {employees.map((e) => (
            <div key={e.id} className="flex items-center justify-between px-4 py-3 flex-wrap gap-2">
              <div>
                <div className="font-medium text-neutral-800 text-sm">{e.name}</div>
                <div className="text-xs text-neutral-400">
                  {e.role}{e.department ? ` \u00B7 ${e.department}` : ""}{e.employeeId ? ` \u00B7 ID: ${e.employeeId}` : ""}
                </div>
              </div>
              <div className="flex items-center gap-1.5 flex-wrap">
                {statusOptions.map((s) => (
                  <button
                    key={s}
                    onClick={() => mark(e.name, s)}
                    className={`text-xs font-semibold px-2.5 py-1 rounded-full border transition ${
                      statusFor(e.name) === s
                        ? {
                            Present: "bg-emerald-600 text-white border-emerald-600",
                            "Half-day": "bg-amber-500 text-white border-amber-500",
                            CL: "bg-blue-600 text-white border-blue-600",
                            "Half CL": "bg-sky-400 text-white border-sky-400",
                            ML: "bg-neutral-600 text-white border-neutral-600",
                          }[s]
                        : "text-neutral-500 border-neutral-200 hover:bg-neutral-50"
                    }`}
                  >
                    {s}
                  </button>
                ))}
                <span className="w-px h-4 bg-neutral-200 mx-0.5" />
                <button
                  onClick={() => togglePermission(e.name)}
                  className={`text-xs font-semibold px-2.5 py-1 rounded-full border transition ${
                    permissionFor(e.name)
                      ? "bg-amber-400 text-white border-amber-400"
                      : "text-neutral-500 border-neutral-200 hover:bg-neutral-50"
                  }`}
                  title="Permission is independent of the day's main status &#x2014; both can be active together"
                >
                  Permission
                </button>
                {permissionFor(e.name) && (
                  <select
                    className="border border-neutral-300 rounded-lg px-2 py-1 text-xs focus:outline-none focus:ring-2 focus:ring-red-500"
                    value={slotFor(e.name)}
                    onChange={(ev) => markSlot(e.name, ev.target.value)}
                  >
                    <PermissionSlotOptions />
                  </select>
                )}
              </div>
            </div>
          ))}
        </div>
      )}

      </>)}

      {sub === "policies" && (<>
      <div className="bg-white border border-neutral-200 rounded-xl p-4">
        <div className="text-sm font-semibold text-neutral-800 mb-3">HR Policies</div>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
          {hrPolicies.map((hp) => (
            <div key={hp.id} className="border border-neutral-200 rounded-xl p-3 bg-neutral-50 group">
              <div className="flex justify-between items-start gap-2">
                <div className="font-semibold text-sm text-neutral-800">{hp.title}</div>
                <div className="flex gap-1.5 text-neutral-400">
                  <button aria-label="Edit policy" className="hover:text-red-600" onClick={() => setPolicyForm({ ...hp })}><Pencil size={14} /></button>
                  <button aria-label="Delete policy" className="hover:text-red-600" onClick={() => { if (window.confirm(`Delete policy "${hp.title}"?`)) setHrPolicies(hrPolicies.filter((x) => x.id !== hp.id)); }}><Trash2 size={14} /></button>
                </div>
              </div>
              <p className="text-xs text-neutral-500 mt-1 whitespace-pre-line">{hp.text}</p>
            </div>
          ))}
          <button
            onClick={() => setPolicyForm({ title: "", text: "" })}
            className="border-2 border-dashed border-neutral-300 hover:border-red-400 hover:text-red-600 text-neutral-400 rounded-xl p-3 min-h-[72px] flex items-center justify-center gap-1.5 text-sm font-semibold transition"
          >
            <Plus size={18} /> Add HR policy
          </button>
        </div>
      </div>

      <div className="bg-white border border-neutral-200 rounded-xl p-4">
        <div className="text-sm font-semibold text-neutral-800 mb-2">
          Leave usage &#x2014; CL/ML for {usageYear}, Permission for {usageMonth}
        </div>
        <div className="grid grid-cols-2 md:grid-cols-3 gap-2">
          {monthlyUsage.map((u) => {
            const over = u.cl > LEAVE_LIMITS.CL || u.ml > LEAVE_LIMITS.ML || u.permission > LEAVE_LIMITS.Permission;
            return (
              <div key={u.name} className={`text-xs rounded-lg border px-3 py-2 ${over ? "border-red-200 bg-red-50" : "border-neutral-200 bg-neutral-50"}`}>
                <div className="font-semibold text-neutral-800">{u.name}</div>
                <div className={u.cl > LEAVE_LIMITS.CL ? "text-red-600 font-semibold" : "text-neutral-500"}>
                  CL (year): {formatLeaveCount(u.cl)}/{LEAVE_LIMITS.CL}{u.halfCL > 0 ? ` (incl. ${u.halfCL} Half CL)` : ""}
                </div>
                <div className={u.ml > LEAVE_LIMITS.ML ? "text-red-600 font-semibold" : "text-neutral-500"}>ML (year): {u.ml}/{LEAVE_LIMITS.ML}</div>
                <div className={u.permission > LEAVE_LIMITS.Permission ? "text-red-600 font-semibold" : "text-neutral-500"}>Permission (month): {u.permission}/{LEAVE_LIMITS.Permission}</div>
              </div>
            );
          })}
        </div>
      </div>

      </>)}

      {sub === "history" && (
      <div>
        <div className="flex justify-between items-center flex-wrap gap-3 mb-2">
          <h3 className="font-semibold text-sm text-neutral-600">History Sheet</h3>
          <div className="flex items-center gap-2 flex-wrap">
            <select className={inputCls} value={historyMode} onChange={(e) => setHistoryMode(e.target.value)}>
              <option value="day">Single day</option>
              <option value="range">Date range</option>
              <option value="month">Month</option>
            </select>
            {historyMode === "day" && (
              <DateInput className={inputCls} value={historyDay} onChange={(e) => setHistoryDay(e.target.value)} />
            )}
            {historyMode === "range" && (
              <>
                <DateInput className={inputCls} value={rangeFrom} onChange={(e) => setRangeFrom(e.target.value)} />
                <span className="text-xs text-neutral-400">to</span>
                <DateInput className={inputCls} value={rangeTo} onChange={(e) => setRangeTo(e.target.value)} />
              </>
            )}
            {historyMode === "month" && (
              <input type="month" className={inputCls} value={historyMonth} onChange={(e) => setHistoryMonth(e.target.value)} />
            )}
            <button
              onClick={downloadHistory}
              className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-3 py-2 rounded-lg transition"
            >
              <Printer size={15} /> Download PDF
            </button>
          </div>
        </div>
        {historyMode === "month" ? (
          <MonthlyAttendanceGrid employees={employees} records={records} monthStr={historyMonth} />
        ) : (
          <Table
            emptyMsg="No attendance records for this period."
            columns={[
              { key: "date", label: "Date" },
              { key: "employeeName", label: "Employee" },
              { key: "status", label: "Status", render: (r) => (
                <Pill tone={toneOf(r.status)}>
                  {r.status}{r.hasPermission ? ` + Permission${r.permissionSlot ? ` (${r.permissionSlot})` : ""}` : ""}
                </Pill>
              ) },
            ]}
            rows={filteredHistory}
            onDelete={(id) => setRecords(records.filter((r) => r.id !== id))}
            onEdit={(row) => setEditRow({ ...row })}
          />
        )}
      </div>
      )}

      {policyForm && (
        <Modal title={policyForm.id ? "Edit HR policy" : "Add HR policy"} onClose={() => setPolicyForm(null)}>
          <div className="space-y-3">
            <Field label="Policy title">
              <input className={inputCls} value={policyForm.title} onChange={(e) => setPolicyForm({ ...policyForm, title: e.target.value })} placeholder="e.g. Late arrival" />
            </Field>
            <Field label="Policy details">
              <textarea className={inputCls} rows={5} value={policyForm.text} onChange={(e) => setPolicyForm({ ...policyForm, text: e.target.value })} />
            </Field>
          </div>
          <div className="mt-4 flex justify-end">
            <AddButton
              text={policyForm.id ? "Update policy" : "Add policy"}
              onClick={() => {
                const title = policyForm.title.trim();
                if (!title) return;
                if (policyForm.id) setHrPolicies(hrPolicies.map((x) => (x.id === policyForm.id ? { ...x, title, text: policyForm.text } : x)));
                else setHrPolicies([...hrPolicies, { id: uid(), title, text: policyForm.text }]);
                setPolicyForm(null);
              }}
            />
          </div>
        </Modal>
      )}

      {editRow && (
        <Modal title="Edit attendance record" onClose={() => setEditRow(null)}>
          <div className="grid grid-cols-2 gap-3">
            <Field label="Date">
              <DateInput className={inputCls} value={editRow.date} onChange={(e) => setEditRow({ ...editRow, date: e.target.value })} />
            </Field>
            <Field label="Status">
              <select className={inputCls} value={editRow.status} onChange={(e) => setEditRow({ ...editRow, status: e.target.value })}>
                {statusOptions.map((s) => (
                  <option key={s}>{s}</option>
                ))}
              </select>
            </Field>
            <Field label="Permission">
              <label className="flex items-center gap-2 text-sm text-neutral-600 mt-1.5">
                <input
                  type="checkbox"
                  checked={!!editRow.hasPermission}
                  onChange={(e) => setEditRow({ ...editRow, hasPermission: e.target.checked })}
                  className="w-4 h-4 accent-amber-500"
                />
                Also took permission this day
              </label>
            </Field>
            {editRow.hasPermission && (
              <Field label="Permission slot">
                <select className={inputCls} value={editRow.permissionSlot || PERMISSION_SLOTS[0]} onChange={(e) => setEditRow({ ...editRow, permissionSlot: e.target.value })}>
                  <PermissionSlotOptions />
                </select>
              </Field>
            )}
          </div>
          <div className="mt-4 flex justify-end">
            <AddButton
              onClick={() => {
                setRecords(records.map((r) => (r.id === editRow.id ? editRow : r)));
                setEditRow(null);
              }}
              text="Update record"
            />
          </div>
        </Modal>
      )}
    </div>
  );
}

// ---------- EMPLOYEE MASTER DATA ----------
const INDIAN_STATES = [
  "Andhra Pradesh", "Arunachal Pradesh", "Assam", "Bihar", "Chhattisgarh", "Goa", "Gujarat", "Haryana",
  "Himachal Pradesh", "Jharkhand", "Karnataka", "Kerala", "Madhya Pradesh", "Maharashtra", "Manipur",
  "Meghalaya", "Mizoram", "Nagaland", "Odisha", "Punjab", "Rajasthan", "Sikkim", "Tamil Nadu", "Telangana",
  "Tripura", "Uttar Pradesh", "Uttarakhand", "West Bengal",
  "Andaman and Nicobar Islands", "Chandigarh", "Dadra and Nagar Haveli and Daman and Diu", "Delhi",
  "Jammu and Kashmir", "Ladakh", "Lakshadweep", "Puducherry",
];
// Dropdown lists the "Manage" buttons edit. Stored under one key so new lists can be added later.
const DEFAULT_EMPLOYEE_MASTERS = {
  roles: [],
  departments: [],
  workStatuses: ["Active", "On Leave", "Resigned"],
  bloodGroups: ["A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"],
  uploadTypes: [
    { id: "up-aadhaar", name: "Aadhaar Card" },
    { id: "up-pan", name: "PAN Card" },
    { id: "up-passbook", name: "Bank Passbook" },
  ],
};
const PROTECTED_WORK_STATUS = "Active"; // payroll & dropdowns elsewhere rely on this exact value
const isEmail = (v) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);

function ManageListModal({ title, items, onChange, protectedItem, nameOf = (x) => x, make = (name) => name }) {
  const [text, setText] = useState("");
  const add = () => {
    const name = text.trim();
    if (!name) return;
    if (items.some((x) => nameOf(x).toLowerCase() === name.toLowerCase())) { setText(""); return; }
    onChange([...items, make(name)]);
    setText("");
  };
  return (
    <Modal title={title} onClose={() => onChange(items, true)}>
      <div className="space-y-2">
        {items.length === 0 && <p className="text-xs text-neutral-400">Nothing added yet &#x2014; add your first entry below.</p>}
        {items.map((x, i) => (
          <div key={i} className="flex items-center justify-between bg-neutral-50 border border-neutral-200 rounded-lg px-3 py-2 text-sm">
            <span>{nameOf(x)}</span>
            {nameOf(x) === protectedItem ? (
              <span className="text-[10px] text-neutral-400">default</span>
            ) : (
              <button
                onClick={() => { if (window.confirm(`Remove "${nameOf(x)}" from the list? Employees already using it keep their value.`)) onChange(items.filter((_, j) => j !== i)); }}
                className="text-neutral-300 hover:text-red-600"
              >
                <Trash2 size={14} />
              </button>
            )}
          </div>
        ))}
        <div className="flex gap-2 border-t border-neutral-100 pt-3">
          <input
            className={`${inputCls} flex-1`}
            placeholder="Add new entry"
            value={text}
            onChange={(e) => setText(e.target.value)}
            onKeyDown={(e) => { if (e.key === "Enter") add(); }}
          />
          <AddButton onClick={add} text="Add" />
        </div>
      </div>
    </Modal>
  );
}

function MasterSelect({ label, value, onChange, options, onManage }) {
  const list = value && !options.includes(value) ? [value, ...options] : options;
  return (
    <Field label={label}>
      <div className="flex gap-2">
        <select className={`${inputCls} flex-1`} value={value} onChange={(e) => onChange(e.target.value)}>
          <option value="">&#x2014; select &#x2014;</option>
          {list.map((o) => <option key={o} value={o}>{o}</option>)}
        </select>
        <button type="button" onClick={onManage} className="text-xs font-semibold text-red-600 hover:text-red-700 border border-red-200 rounded-lg px-2.5 whitespace-nowrap">
          Manage
        </button>
      </div>
    </Field>
  );
}

function EmpSection({ n, title, children }) {
  return (
    <div className="col-span-2 border-t border-neutral-100 pt-4 mt-1">
      <div className="flex items-center gap-2 mb-3">
        <span className="w-6 h-6 rounded-full bg-red-600 text-white text-xs font-bold flex items-center justify-center">{n}</span>
        <span className="text-sm font-bold text-neutral-800">{title}</span>
      </div>
      <div className="grid grid-cols-2 gap-3">{children}</div>
    </div>
  );
}

// ---------- EMPLOYEES ----------
const BLANK_EMPLOYEE = {
  name: "", employeeId: "", role: "", department: "", contact: "", altContact: "", email: "", workStatus: "Active", joiningDate: "", dob: "", bloodGroup: "", salary: "",
  addressLine1: "", addressLine2: "", town: "", pincode: "", city: "", state: "",
  fatherName: "", motherName: "", maritalStatus: "", emergencyName: "", emergencyContact: "",
  bankName: "", accountName: "", accountNumber: "", ifsc: "",
  pfNumber: "", pfContribution: "", esiNumber: "", esiContribution: "",
  pan: "", aadhaar: "",
};

function EmployeesTab({ employees, setEmployees, masters, setMasters, company, setPrintContent, setPrintTitle }) {
  const [open, setOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [form, setForm] = useState(BLANK_EMPLOYEE);
  const [idError, setIdError] = useState("");
  const [formError, setFormError] = useState("");
  const [draftId, setDraftId] = useState(uid());
  const [manage, setManage] = useState(null); // which master list is being edited

  const m = { ...DEFAULT_EMPLOYEE_MASTERS, ...(masters || {}) };
  const setList = (key) => (items) => setMasters({ ...m, [key]: items });
  // Roles / departments already typed on existing employees are offered in the dropdown too.
  const withExisting = (list, field) => [...list, ...employees.map((e) => e[field]).filter((v) => v && !list.includes(v))]
    .filter((v, i, a) => a.indexOf(v) === i);

  const openAdd = () => { setForm(BLANK_EMPLOYEE); setEditingId(null); setIdError(""); setFormError(""); setDraftId(uid()); setOpen(true); };
  const openEdit = (row) => { setForm({ ...BLANK_EMPLOYEE, ...row }); setEditingId(row.id); setIdError(""); setFormError(""); setOpen(true); };

  const save = () => {
    if (!form.name) return;
    const trimmedId = form.employeeId.trim();
    if (trimmedId) {
      const clash = employees.some(
        (e) => e.id !== editingId && e.employeeId.trim().toLowerCase() === trimmedId.toLowerCase()
      );
      if (clash) {
        setIdError(`Employee ID "${trimmedId}" is already assigned to another employee \u2014 use a different one.`);
        return;
      }
    }
    setIdError("");
    if (form.email && !isEmail(form.email.trim())) { setFormError("Please enter a valid Mail ID (e.g. name@company.com)."); return; }
    if (form.pincode && form.pincode.length !== 6) { setFormError("Pincode must be exactly 6 digits."); return; }
    setFormError("");
    if (editingId) {
      setEmployees(employees.map((e) => (e.id === editingId ? { ...e, ...form, id: editingId } : e)));
    } else {
      setEmployees([...employees, { id: draftId, ...form }]);
    }
    setForm(BLANK_EMPLOYEE);
    setEditingId(null);
    setOpen(false);
  };

  const totalSalary = employees.reduce((s, e) => s + Number(e.salary || 0), 0);
  const totalPF = employees.reduce((s, e) => s + Number(e.pfContribution || 0), 0);
  const totalESI = employees.reduce((s, e) => s + Number(e.esiContribution || 0), 0);
  const sortedEmployees = [...employees].sort((a, b) =>
    (a.employeeId || "").localeCompare(b.employeeId || "", undefined, { numeric: true, sensitivity: "base" })
  );

  return (
    <div className="space-y-4">
      <div className="flex justify-between items-center">
        <div>
          <h2 className="font-bold text-lg text-neutral-900">Employee Master Data</h2>
          <p className="text-xs text-neutral-400 mt-0.5">
            Monthly payroll: {fmt(totalSalary)} &#xB7; PF: {fmt(totalPF)} &#xB7; ESI: {fmt(totalESI)}
          </p>
        </div>
        <div className="flex gap-2">
          <button
            onClick={() => { setPrintTitle("Employee-Register"); setPrintContent(<EmployeeListPrintLayout employees={sortedEmployees} company={company} />); }}
            className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-lg transition"
          >
            <Printer size={16} /> Download PDF
          </button>
          <AddButton onClick={openAdd} text="Add employee" />
        </div>
      </div>
      <Table
        emptyMsg="No employees added yet."
        columns={[
          { key: "employeeId", label: "Emp ID" },
          { key: "name", label: "Name" },
          { key: "role", label: "Role" },
          { key: "department", label: "Department" },
          { key: "workStatus", label: "Status", render: (r) => <Pill tone={r.workStatus === "Active" ? "green" : r.workStatus === "Resigned" ? "red" : "amber"}>{r.workStatus}</Pill> },
          { key: "contact", label: "Contact" },
          { key: "email", label: "Mail ID" },
          { key: "joiningDate", label: "Joined" },
          { key: "salary", label: "Monthly salary", render: (r) => fmt(r.salary) },
          { key: "pfNumber", label: "PF no." },
          { key: "esiNumber", label: "ESI no." },
        ]}
        rows={sortedEmployees}
        onDelete={(id) => setEmployees(employees.filter((e) => e.id !== id))}
        onEdit={openEdit}
      />
      {open && (
        <Modal title={editingId ? "Edit employee" : "Add employee"} onClose={() => setOpen(false)} wide>
          <div className="grid grid-cols-2 gap-3">
            <EmpSection n="1" title="Employee Official Details">
              <Field label="Employee name">
                <input className={inputCls} value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} />
              </Field>
              <Field label="Employee ID">
                <input className={inputCls} value={form.employeeId} onChange={(e) => { setForm({ ...form, employeeId: e.target.value }); setIdError(""); }} />
                {idError && <span className="text-xs text-red-600">{idError}</span>}
              </Field>
              <MasterSelect label="Role / designation" value={form.role} onChange={(v) => setForm({ ...form, role: v })} options={withExisting(m.roles, "role")} onManage={() => setManage("roles")} />
              <MasterSelect label="Department" value={form.department} onChange={(v) => setForm({ ...form, department: v })} options={withExisting(m.departments, "department")} onManage={() => setManage("departments")} />
              <MasterSelect label="Work status" value={form.workStatus} onChange={(v) => setForm({ ...form, workStatus: v })} options={m.workStatuses} onManage={() => setManage("workStatuses")} />
              <Field label="Primary contact">
                <input className={inputCls} value={form.contact} maxLength={10} placeholder="10-digit mobile number"
                  onChange={(e) => setForm({ ...form, contact: formatPhone10(e.target.value) })} />
                {form.contact && form.contact.length !== 10 && <span className="text-[11px] text-red-600">Contact number must be exactly 10 digits.</span>}
              </Field>
              <Field label="Alternate contact">
                <input className={inputCls} value={form.altContact} maxLength={10} placeholder="10-digit mobile number"
                  onChange={(e) => setForm({ ...form, altContact: formatPhone10(e.target.value) })} />
                {form.altContact && form.altContact.length !== 10 && <span className="text-[11px] text-red-600">Contact number must be exactly 10 digits.</span>}
              </Field>
              <Field label="Mail ID">
                <input type="email" className={inputCls} value={form.email} placeholder="name@company.com"
                  onChange={(e) => setForm({ ...form, email: e.target.value.trim() })} />
                {form.email && !isEmail(form.email) && <span className="text-[11px] text-red-600">Enter a valid email address.</span>}
              </Field>
              <Field label="Joining date">
                <DateInput className={inputCls} min="1980-01-01" max="2099-12-31" value={form.joiningDate}
                  onChange={(e) => setForm({ ...form, joiningDate: sanitizeDateInput(e.target.value, form.joiningDate) })} />
              </Field>
              <Field label="Date of birth">
                <DateInput className={inputCls} min="1940-01-01" max={todayISO()} value={form.dob}
                  onChange={(e) => setForm({ ...form, dob: sanitizeDateInput(e.target.value, form.dob) })} />
              </Field>
              <MasterSelect label="Blood group" value={form.bloodGroup} onChange={(v) => setForm({ ...form, bloodGroup: v })} options={m.bloodGroups} onManage={() => setManage("bloodGroups")} />
              <Field label="Monthly salary (&#x20B9;)">
                <input type="text" inputMode="numeric" className={inputCls} value={form.salary} placeholder="Up to 6 digits, e.g. 50000"
                  onChange={(e) => setForm({ ...form, salary: formatSalary(e.target.value) })} />
              </Field>
            </EmpSection>

            <EmpSection n="2" title="Employee Personal Details">
              <div className="col-span-2 text-xs font-semibold text-neutral-500 -mb-1">Residential address</div>
              <div className="col-span-2">
                <Field label="Address line 1">
                  <input className={inputCls} value={form.addressLine1} onChange={(e) => setForm({ ...form, addressLine1: e.target.value })} />
                </Field>
              </div>
              <div className="col-span-2">
                <Field label="Address line 2">
                  <input className={inputCls} value={form.addressLine2} onChange={(e) => setForm({ ...form, addressLine2: e.target.value })} />
                </Field>
              </div>
              <Field label="Town">
                <input className={inputCls} value={form.town} onChange={(e) => setForm({ ...form, town: e.target.value })} />
              </Field>
              <Field label="Pincode">
                <input className={inputCls} inputMode="numeric" maxLength={6} placeholder="6-digit pincode" value={form.pincode}
                  onChange={(e) => setForm({ ...form, pincode: e.target.value.replace(/\D/g, "").slice(0, 6) })} />
                {form.pincode && form.pincode.length !== 6 && <span className="text-[11px] text-red-600">Pincode must be exactly 6 digits.</span>}
              </Field>
              <Field label="City">
                <input className={inputCls} value={form.city} onChange={(e) => setForm({ ...form, city: e.target.value })} />
              </Field>
              <Field label="State">
                <select className={inputCls} value={form.state} onChange={(e) => setForm({ ...form, state: e.target.value })}>
                  <option value="">&#x2014; select state &#x2014;</option>
                  {INDIAN_STATES.map((st) => <option key={st} value={st}>{st}</option>)}
                </select>
              </Field>
              <Field label="Father's name">
                <input className={inputCls} value={form.fatherName} onChange={(e) => setForm({ ...form, fatherName: e.target.value })} />
              </Field>
              <Field label="Mother's name">
                <input className={inputCls} value={form.motherName} onChange={(e) => setForm({ ...form, motherName: e.target.value })} />
              </Field>
              <Field label="Marital status">
                <select className={inputCls} value={form.maritalStatus} onChange={(e) => setForm({ ...form, maritalStatus: e.target.value })}>
                  <option value="">&#x2014; select &#x2014;</option>
                  <option>Single</option>
                  <option>Married</option>
                </select>
              </Field>
              <div />
              <Field label="Emergency contact name">
                <input className={inputCls} value={form.emergencyName} onChange={(e) => setForm({ ...form, emergencyName: e.target.value })} />
              </Field>
              <Field label="Emergency contact number">
                <input className={inputCls} value={form.emergencyContact} maxLength={10} placeholder="10-digit mobile number"
                  onChange={(e) => setForm({ ...form, emergencyContact: formatPhone10(e.target.value) })} />
                {form.emergencyContact && form.emergencyContact.length !== 10 && <span className="text-[11px] text-red-600">Contact number must be exactly 10 digits.</span>}
              </Field>
            </EmpSection>

            <EmpSection n="3" title="Employee Bank Details">
              <Field label="Bank name">
                <input className={inputCls} value={form.bankName} onChange={(e) => setForm({ ...form, bankName: e.target.value })} />
              </Field>
              <Field label="Account name">
                <input className={inputCls} value={form.accountName} onChange={(e) => setForm({ ...form, accountName: e.target.value })} />
              </Field>
              <Field label="Account number">
                <input className={inputCls} inputMode="numeric" value={form.accountNumber}
                  onChange={(e) => setForm({ ...form, accountNumber: formatAccountNumber(e.target.value) })} />
                <span className="text-[11px] text-neutral-400">Numbers only.</span>
              </Field>
              <Field label="IFSC code">
                <input className={inputCls} maxLength={11} value={form.ifsc}
                  onChange={(e) => setForm({ ...form, ifsc: e.target.value.toUpperCase().replace(/[^A-Z0-9]/g, "").slice(0, 11) })} />
              </Field>
            </EmpSection>

            <EmpSection n="4" title="Employee Statutory Details">
              <Field label="PF No.">
                <input className={inputCls} value={form.pfNumber} onChange={(e) => setForm({ ...form, pfNumber: e.target.value })} />
              </Field>
              <Field label="PF contribution (&#x20B9;/month)">
                <input type="number" className={inputCls} value={form.pfContribution} onChange={(e) => setForm({ ...form, pfContribution: e.target.value })} />
              </Field>
              <Field label="ESI No.">
                <input className={inputCls} value={form.esiNumber} onChange={(e) => setForm({ ...form, esiNumber: e.target.value })} />
              </Field>
              <Field label="ESI contribution (&#x20B9;/month)">
                <input type="number" className={inputCls} value={form.esiContribution} onChange={(e) => setForm({ ...form, esiContribution: e.target.value })} />
              </Field>
              <Field label="PAN No.">
                <input className={inputCls} value={form.pan} maxLength={10} placeholder="ABCDE1234F"
                  onChange={(e) => setForm({ ...form, pan: formatPanStrict(e.target.value) })} />
                <span className="text-[11px] text-neutral-400">Format: 5 letters + 4 digits + 1 letter (e.g. ABCDE1234F).</span>
                {form.pan && form.pan.length < 10 && <span className="text-xs text-amber-600">PAN must be exactly 10 characters &#x2014; {10 - form.pan.length} more needed.</span>}
              </Field>
              <Field label="Aadhaar No.">
                <input className={inputCls} value={form.aadhaar} maxLength={14} placeholder="1234-5678-9012"
                  onChange={(e) => setForm({ ...form, aadhaar: formatAadhaar(e.target.value) })} />
                <span className="text-[11px] text-neutral-400">12 digits, shown as ****-****-****.</span>
              </Field>

              <div className="col-span-2 flex items-center justify-between mt-1">
                <div className="text-xs font-semibold text-neutral-500">Document uploads</div>
                <button type="button" onClick={() => setManage("uploadTypes")} className="text-xs font-semibold text-red-600 hover:text-red-700 border border-red-200 rounded-lg px-2.5 py-1">
                  Manage Upload
                </button>
              </div>
              {m.uploadTypes.map((u) => (
                <div key={u.id} className="col-span-2">
                  <AttachmentsField
                    recordId={`emp-${editingId || draftId}-${u.id}`}
                    label={u.name}
                    emptyText={`No ${u.name} attached yet.`}
                  />
                </div>
              ))}
            </EmpSection>
          </div>
          {formError && <p className="text-xs text-red-600 mt-3">{formError}</p>}
          <div className="mt-4 flex justify-end">
            <AddButton onClick={save} text={editingId ? "Update employee" : "Save employee"} />
          </div>
        </Modal>
      )}

      {manage && manage !== "uploadTypes" && (
        <ManageListModal
          title={{ roles: "Manage Roles / Designations", departments: "Manage Departments", workStatuses: "Manage Work Status", bloodGroups: "Manage Blood Groups" }[manage]}
          items={manage === "roles" ? withExisting(m.roles, "role") : manage === "departments" ? withExisting(m.departments, "department") : m[manage]}
          protectedItem={manage === "workStatuses" ? PROTECTED_WORK_STATUS : undefined}
          onChange={(items, close) => { if (close) setManage(null); else setList(manage)(items); }}
        />
      )}
      {manage === "uploadTypes" && (
        <ManageListModal
          title="Manage Upload Types"
          items={m.uploadTypes}
          nameOf={(x) => x.name}
          make={(name) => ({ id: uid(), name })}
          onChange={(items, close) => { if (close) setManage(null); else setList("uploadTypes")(items); }}
        />
      )}
    </div>
  );
}

function PartyRegistrationPrintLayout({ reg, company }) {
  const labelCell = { border: "1px solid #ddd", padding: "6px", fontSize: "12px", background: "#f8f8f8", fontWeight: "bold", width: "28%" };
  const cell = { border: "1px solid #ddd", padding: "6px", fontSize: "12px" };
  return (
    <div style={{ fontFamily: "Arial, sans-serif", color: "#111", padding: "24px", maxWidth: "800px", margin: "0 auto" }}>
      <div style={{ borderBottom: "2px solid #dc2626", paddingBottom: "10px", marginBottom: "16px" }}>
        <div style={{ fontSize: "20px", fontWeight: "bold" }}>{company.name}</div>
        <div style={{ fontSize: "12px", color: "#555" }}>{company.address}</div>
      </div>
      <div style={{ textAlign: "center", fontSize: "16px", fontWeight: "bold", letterSpacing: "1px", margin: "10px 0 4px" }}>
        {reg.partyType === "Vendor" ? "VENDOR" : "CLIENT"} PROFILE
      </div>
      <div style={{ textAlign: "center", fontSize: "12px", color: "#555", marginBottom: "16px" }}>
        Company on record with {company.name}
      </div>

      <table style={{ width: "100%", borderCollapse: "collapse", marginBottom: "14px" }}>
        <tbody>
          <tr><td style={labelCell}>{reg.partyType} Name</td><td style={cell} colSpan={3}>{reg.name}</td></tr>
          <tr><td style={labelCell}>Registered Office Address</td><td style={cell} colSpan={3}>{reg.address || "\u2014"}</td></tr>
          <tr><td style={labelCell}>GSTIN No.</td><td style={cell}>{reg.gstin || "\u2014"}</td><td style={labelCell}>MSME Status</td><td style={cell}>{reg.msmeStatus}</td></tr>
        </tbody>
      </table>

      <div style={{ fontSize: "13px", fontWeight: "bold", margin: "12px 0 6px" }}>Bank Details</div>
      <table style={{ width: "100%", borderCollapse: "collapse", marginBottom: "14px" }}>
        <tbody>
          <tr><td style={labelCell}>Beneficiary Name</td><td style={cell} colSpan={3}>{reg.beneficiaryName || "\u2014"}</td></tr>
          <tr><td style={labelCell}>Bank Name</td><td style={cell}>{reg.bankName || "\u2014"}</td><td style={labelCell}>Account Number</td><td style={cell}>{reg.accountNumber || "\u2014"}</td></tr>
          <tr><td style={labelCell}>IFSC Code</td><td style={cell} colSpan={3}>{reg.ifsc || "\u2014"}</td></tr>
        </tbody>
      </table>

      <div style={{ fontSize: "13px", fontWeight: "bold", margin: "12px 0 6px" }}>Authorized Contacts</div>
      <table style={{ width: "100%", borderCollapse: "collapse" }}>
        <thead>
          <tr style={{ background: "#f3f3f3" }}>
            <th style={cell}>Authority</th>
            <th style={cell}>Name</th>
            <th style={cell}>Contact No.</th>
            <th style={cell}>Email ID</th>
          </tr>
        </thead>
        <tbody>
          <tr>
            <td style={cell}>Primary</td>
            <td style={cell}>{reg.authority1Name || "\u2014"}</td>
            <td style={cell}>{reg.authority1Contact || "\u2014"}</td>
            <td style={cell}>{reg.authority1Email || "\u2014"}</td>
          </tr>
          {(reg.authority2Name || reg.authority2Contact || reg.authority2Email) && (
            <tr>
              <td style={cell}>Secondary</td>
              <td style={cell}>{reg.authority2Name || "\u2014"}</td>
              <td style={cell}>{reg.authority2Contact || "\u2014"}</td>
              <td style={cell}>{reg.authority2Email || "\u2014"}</td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  );
}

function OrdersPrintLayout({ orders, company }) {
  const cell = { border: "1px solid #ddd", padding: "6px", fontSize: "11px" };
  const totalValue = orders.reduce((s, o) => s + Number(o.value || 0), 0);
  return (
    <div style={{ fontFamily: "Arial, sans-serif", color: "#111", padding: "24px", maxWidth: "1000px", margin: "0 auto" }}>
      <div style={{ borderBottom: "2px solid #dc2626", paddingBottom: "10px", marginBottom: "16px" }}>
        <div style={{ fontSize: "20px", fontWeight: "bold" }}>{company.name}</div>
        <div style={{ fontSize: "12px", color: "#555" }}>{company.address}</div>
      </div>
      <div style={{ textAlign: "center", fontSize: "16px", fontWeight: "bold", letterSpacing: "1px", margin: "10px 0 16px" }}>
        ORDERS / PROJECTS REGISTER
      </div>
      <table style={{ width: "100%", borderCollapse: "collapse" }}>
        <thead>
          <tr style={{ background: "#f3f3f3" }}>
            <th style={cell}>Order / Project</th>
            <th style={cell}>Client</th>
            <th style={cell}>Status</th>
            <th style={cell}>Start</th>
            <th style={cell}>Deadline</th>
            <th style={{ ...cell, textAlign: "right" }}>Value</th>
          </tr>
        </thead>
        <tbody>
          {orders.map((o, idx) => (
            <tr key={o.id || idx}>
              <td style={cell}>{o.name}</td>
              <td style={cell}>{o.client}</td>
              <td style={cell}>{o.status}</td>
              <td style={cell}>{formatDateDMY(o.startDate)}</td>
              <td style={cell}>{o.deadline}</td>
              <td style={{ ...cell, textAlign: "right" }}>{fmt(o.value)}</td>
            </tr>
          ))}
          <tr style={{ fontWeight: "bold" }}>
            <td style={cell} colSpan={5}>Total Value</td>
            <td style={{ ...cell, textAlign: "right" }}>{fmt(totalValue)}</td>
          </tr>
        </tbody>
      </table>
    </div>
  );
}

function InventoryPrintLayout({ items, company }) {
  const cell = { border: "1px solid #ddd", padding: "6px", fontSize: "11px" };
  const totalValue = items.reduce((s, i) => s + Number(i.quantity || 0) * Number(i.unitCost || 0), 0);
  return (
    <div style={{ fontFamily: "Arial, sans-serif", color: "#111", padding: "24px", maxWidth: "1000px", margin: "0 auto" }}>
      <div style={{ borderBottom: "2px solid #dc2626", paddingBottom: "10px", marginBottom: "16px" }}>
        <div style={{ fontSize: "20px", fontWeight: "bold" }}>{company.name}</div>
        <div style={{ fontSize: "12px", color: "#555" }}>{company.address}</div>
      </div>
      <div style={{ textAlign: "center", fontSize: "16px", fontWeight: "bold", letterSpacing: "1px", margin: "10px 0 16px" }}>
        INVENTORY REGISTER
      </div>
      <table style={{ width: "100%", borderCollapse: "collapse" }}>
        <thead>
          <tr style={{ background: "#f3f3f3" }}>
            <th style={cell}>S.No.</th>
            <th style={cell}>Material</th>
            <th style={cell}>Stockgroup</th>
            <th style={cell}>Vendor</th>
            <th style={{ ...cell, textAlign: "right" }}>Qty</th>
            <th style={{ ...cell, textAlign: "right" }}>Unit Cost</th>
            <th style={{ ...cell, textAlign: "right" }}>Total Value</th>
          </tr>
        </thead>
        <tbody>
          {items.map((i, idx) => (
            <tr key={i.id || idx}>
              <td style={cell}>{idx + 1}</td>
              <td style={cell}>{i.name}</td>
              <td style={cell}>{i.category}</td>
              <td style={cell}>{i.vendor || "\u2014"}</td>
              <td style={{ ...cell, textAlign: "right" }}>{i.quantity} {i.unit}</td>
              <td style={{ ...cell, textAlign: "right" }}>{fmt(i.unitCost)}</td>
              <td style={{ ...cell, textAlign: "right" }}>{fmt(Number(i.quantity || 0) * Number(i.unitCost || 0))}</td>
            </tr>
          ))}
          <tr style={{ fontWeight: "bold" }}>
            <td style={cell} colSpan={6}>Total Stock Value</td>
            <td style={{ ...cell, textAlign: "right" }}>{fmt(totalValue)}</td>
          </tr>
        </tbody>
      </table>
    </div>
  );
}

function AssetPrintLayout({ assets, company, totalValue, residualValue, netValue, residualRate }) {
  const cell = { border: "1px solid #ddd", padding: "6px", fontSize: "11px" };
  return (
    <div style={{ fontFamily: "Arial, sans-serif", color: "#111", padding: "24px", maxWidth: "1000px", margin: "0 auto" }}>
      <div style={{ borderBottom: "2px solid #dc2626", paddingBottom: "10px", marginBottom: "16px" }}>
        <div style={{ fontSize: "20px", fontWeight: "bold" }}>{company.name}</div>
        <div style={{ fontSize: "12px", color: "#555" }}>{company.address}</div>
      </div>
      <div style={{ textAlign: "center", fontSize: "16px", fontWeight: "bold", letterSpacing: "1px", margin: "10px 0 4px" }}>
        ASSET REGISTER
      </div>
      <div style={{ textAlign: "center", fontSize: "11px", color: "#555", marginBottom: "16px" }}>
        Total Asset Value: {fmt(totalValue)} &nbsp;&#xB7;&nbsp; Residual ({Math.round(residualRate * 100)}%): {fmt(residualValue)} &nbsp;&#xB7;&nbsp; Net Value: {fmt(netValue)}
      </div>
      <table style={{ width: "100%", borderCollapse: "collapse" }}>
        <thead>
          <tr style={{ background: "#f3f3f3" }}>
            <th style={cell}>Asset ID</th>
            <th style={cell}>Description</th>
            <th style={cell}>Category</th>
            <th style={cell}>Purchase Date</th>
            <th style={cell}>Expiry Date</th>
            <th style={{ ...cell, textAlign: "right" }}>Value</th>
            <th style={{ ...cell, textAlign: "right" }}>Residual</th>
          </tr>
        </thead>
        <tbody>
          {assets.map((a, idx) => (
            <tr key={a.id || idx}>
              <td style={cell}>{a.assetId || "\u2014"}</td>
              <td style={cell}>{a.name}</td>
              <td style={cell}>{a.category}</td>
              <td style={cell}>{formatDateDMY(a.purchaseDate)}</td>
              <td style={cell}>{formatDateDMY(a.expiryDate)}</td>
              <td style={{ ...cell, textAlign: "right" }}>{fmt(a.value)}</td>
              <td style={{ ...cell, textAlign: "right" }}>{fmt(Number(a.value || 0) * residualRate)}</td>
            </tr>
          ))}
          <tr style={{ fontWeight: "bold" }}>
            <td style={cell} colSpan={5}>Total</td>
            <td style={{ ...cell, textAlign: "right" }}>{fmt(totalValue)}</td>
            <td style={{ ...cell, textAlign: "right" }}>{fmt(residualValue)}</td>
          </tr>
        </tbody>
      </table>
    </div>
  );
}

function EmployeeListPrintLayout({ employees, company }) {
  return (
    <div style={{ fontFamily: "Arial, sans-serif", color: "#111", padding: "24px", maxWidth: "1000px", margin: "0 auto" }}>
      <div style={{ borderBottom: "2px solid #dc2626", paddingBottom: "10px", marginBottom: "16px" }}>
        <div style={{ fontSize: "20px", fontWeight: "bold" }}>{company.name}</div>
        <div style={{ fontSize: "12px", color: "#555" }}>{company.address}</div>
      </div>
      <div style={{ textAlign: "center", fontSize: "16px", fontWeight: "bold", letterSpacing: "1px", margin: "10px 0 16px" }}>
        EMPLOYEE REGISTER
      </div>
      <table style={{ width: "100%", fontSize: "11px", borderCollapse: "collapse" }}>
        <thead>
          <tr style={{ background: "#f3f3f3" }}>
            {["Emp ID", "Name", "Role", "Department", "Status", "Joined", "Salary (\u20B9)", "PF No.", "ESI No.", "Contact"].map((h) => (
              <th key={h} style={{ border: "1px solid #ddd", padding: "5px", textAlign: "left" }}>{h}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {employees.map((e) => (
            <tr key={e.id}>
              <td style={{ border: "1px solid #ddd", padding: "5px" }}>{e.employeeId}</td>
              <td style={{ border: "1px solid #ddd", padding: "5px" }}>{e.name}</td>
              <td style={{ border: "1px solid #ddd", padding: "5px" }}>{e.role}</td>
              <td style={{ border: "1px solid #ddd", padding: "5px" }}>{e.department}</td>
              <td style={{ border: "1px solid #ddd", padding: "5px" }}>{e.workStatus}</td>
              <td style={{ border: "1px solid #ddd", padding: "5px" }}>{formatDateDMY(e.joiningDate)}</td>
              <td style={{ border: "1px solid #ddd", padding: "5px", textAlign: "right" }}>{fmt(e.salary)}</td>
              <td style={{ border: "1px solid #ddd", padding: "5px" }}>{e.pfNumber}</td>
              <td style={{ border: "1px solid #ddd", padding: "5px" }}>{e.esiNumber}</td>
              <td style={{ border: "1px solid #ddd", padding: "5px" }}>{e.contact}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function FinanceListPrintLayout({ entries, type, total, company, isCapex }) {
  const cell = { border: "1px solid #ddd", padding: "6px", fontSize: "11px" };
  return (
    <div style={{ fontFamily: "Arial, sans-serif", color: "#111", padding: "24px", maxWidth: "900px", margin: "0 auto" }}>
      <div style={{ borderBottom: "2px solid #dc2626", paddingBottom: "10px", marginBottom: "16px" }}>
        <div style={{ fontSize: "20px", fontWeight: "bold" }}>{company.name}</div>
        <div style={{ fontSize: "12px", color: "#555" }}>{company.address}</div>
      </div>
      <div style={{ textAlign: "center", fontSize: "16px", fontWeight: "bold", letterSpacing: "1px", margin: "10px 0 16px" }}>
        {type.toUpperCase()} REGISTER
      </div>
      <table style={{ width: "100%", borderCollapse: "collapse" }}>
        <thead>
          <tr style={{ background: "#f3f3f3" }}>
            <th style={cell}>Date</th>
            <th style={cell}>Category</th>
            <th style={cell}>Description</th>
            {isCapex && <th style={{ ...cell, textAlign: "right" }}>Unit Price</th>}
            {isCapex && <th style={{ ...cell, textAlign: "right" }}>No. of Units</th>}
            <th style={{ ...cell, textAlign: "right" }}>{isCapex ? "Total Price" : "Amount"}</th>
          </tr>
        </thead>
        <tbody>
          {entries.map((e, i) => (
            <tr key={e.id || i}>
              <td style={cell}>{formatDateDMY(e.date)}</td>
              <td style={cell}>{e.category}</td>
              <td style={cell}>{e.description}</td>
              {isCapex && <td style={{ ...cell, textAlign: "right" }}>{fmt(e.unitPrice)}</td>}
              {isCapex && <td style={{ ...cell, textAlign: "right" }}>{e.units}</td>}
              <td style={{ ...cell, textAlign: "right" }}>{fmt(e.amount)}</td>
            </tr>
          ))}
          <tr style={{ fontWeight: "bold" }}>
            <td style={cell} colSpan={isCapex ? 5 : 3}>Total {type}</td>
            <td style={{ ...cell, textAlign: "right" }}>{fmt(total)}</td>
          </tr>
        </tbody>
      </table>
    </div>
  );
}

function MonthlyAttendanceGrid({ employees, records, monthStr }) {
  const numDays = daysInMonth(monthStr);
  const days = Array.from({ length: numDays }, (_, i) => i + 1);
  const dateFor = (d) => `${monthStr}-${String(d).padStart(2, "0")}`;

  if (employees.length === 0) {
    return (
      <div className="text-center text-neutral-400 text-sm py-14 border border-dashed border-neutral-200 rounded-xl">
        Add employees first to see the monthly grid.
      </div>
    );
  }

  return (
    <div className="border border-neutral-200 rounded-xl bg-white overflow-hidden">
      <div className="px-3 py-2 text-xs text-neutral-400 border-b border-neutral-100">
        P=Present &#xB7; HD=Half-day &#xB7; CL=Casual Leave &#xB7; HCL=Half CL &#xB7; ML=Medical Leave &#xB7; PM=Permission &#xB7; H=Sunday Holiday &#xB7; -=No record
      </div>
      <div className="overflow-x-auto">
        <table className="text-xs w-full">
          <thead>
            <tr className="bg-neutral-50 text-neutral-500">
              <th className="px-2 py-2 text-left whitespace-nowrap">Emp ID</th>
              <th className="px-2 py-2 text-left whitespace-nowrap">Name</th>
              {days.map((d) => <th key={d} className="px-1 py-2 text-center">{d}</th>)}
              <th className="px-2 py-2 text-center">CL</th>
              <th className="px-2 py-2 text-center">ML</th>
              <th className="px-2 py-2 text-center">PM</th>
            </tr>
          </thead>
          <tbody>
            {employees.map((e) => {
              const codes = days.map((d) => codeForDate(records, e.name, dateFor(d)));
              const cl = codes.filter((c) => c === "CL").length;
              const ml = codes.filter((c) => c === "ML").length;
              const pm = codes.filter((c) => c === "PM").length;
              return (
                <tr key={e.id} className="border-t border-neutral-100">
                  <td className="px-2 py-1.5 whitespace-nowrap text-neutral-600">{e.employeeId}</td>
                  <td className="px-2 py-1.5 whitespace-nowrap font-medium text-neutral-800">{e.name}</td>
                  {codes.map((code, i) => (
                    <td key={i} className={`px-1 py-1.5 text-center ${toneForCode(code)}`}>{code}</td>
                  ))}
                  <td className="px-2 py-1.5 text-center font-semibold text-neutral-800">{cl}</td>
                  <td className="px-2 py-1.5 text-center font-semibold text-neutral-800">{ml}</td>
                  <td className="px-2 py-1.5 text-center font-semibold text-neutral-800">{pm}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function AttendanceGridPrintLayout({ employees, records, monthStr, company }) {
  const numDays = daysInMonth(monthStr);
  const days = Array.from({ length: numDays }, (_, i) => i + 1);
  const dateFor = (d) => `${monthStr}-${String(d).padStart(2, "0")}`;
  const cell = { border: "1px solid #ddd", padding: "3px", fontSize: "9px", textAlign: "center" };
  const nameCell = { border: "1px solid #ddd", padding: "3px", fontSize: "9px", textAlign: "left", whiteSpace: "nowrap" };

  return (
    <div style={{ fontFamily: "Arial, sans-serif", color: "#111", padding: "18px" }}>
      <div style={{ borderBottom: "2px solid #dc2626", paddingBottom: "8px", marginBottom: "12px" }}>
        <div style={{ fontSize: "18px", fontWeight: "bold" }}>{company.name}</div>
        <div style={{ fontSize: "11px", color: "#555" }}>{company.address}</div>
      </div>
      <div style={{ textAlign: "center", fontSize: "14px", fontWeight: "bold", letterSpacing: "1px", margin: "8px 0 4px" }}>
        MONTHLY ATTENDANCE &#x2014; {monthStr}
      </div>
      <div style={{ textAlign: "center", fontSize: "10px", color: "#555", marginBottom: "10px" }}>
        P=Present &#xB7; HD=Half-day &#xB7; CL=Casual Leave &#xB7; HCL=Half CL &#xB7; ML=Medical Leave &#xB7; PM=Permission &#xB7; H=Sunday Holiday &#xB7; -=No record
      </div>
      <table style={{ width: "100%", borderCollapse: "collapse" }}>
        <thead>
          <tr style={{ background: "#f3f3f3" }}>
            <th style={nameCell}>Emp ID</th>
            <th style={nameCell}>Name</th>
            {days.map((d) => <th key={d} style={cell}>{d}</th>)}
            <th style={cell}>CL</th>
            <th style={cell}>ML</th>
            <th style={cell}>PM</th>
          </tr>
        </thead>
        <tbody>
          {employees.map((e) => {
            const codes = days.map((d) => codeForDate(records, e.name, dateFor(d)));
            const cl = codes.filter((c) => c === "CL").length;
            const ml = codes.filter((c) => c === "ML").length;
            const pm = codes.filter((c) => c === "PM").length;
            return (
              <tr key={e.id}>
                <td style={nameCell}>{e.employeeId}</td>
                <td style={nameCell}>{e.name}</td>
                {codes.map((code, i) => <td key={i} style={cell}>{code}</td>)}
                <td style={{ ...cell, fontWeight: "bold" }}>{cl}</td>
                <td style={{ ...cell, fontWeight: "bold" }}>{ml}</td>
                <td style={{ ...cell, fontWeight: "bold" }}>{pm}</td>
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}

function AttendancePrintLayout({ records, employees, company, periodLabel }) {
  const summary = employees.map((e) => {
    const rows = records.filter((r) => r.employeeName === e.name);
    return {
      name: e.name,
      present: rows.filter((r) => r.status === "Present").length,
      halfDay: rows.filter((r) => r.status === "Half-day").length,
      cl: rows.filter((r) => r.status === "CL").length,
      ml: rows.filter((r) => r.status === "ML").length,
      permission: rows.filter((r) => r.hasPermission).length,
    };
  });
  const cell = { border: "1px solid #ddd", padding: "5px", fontSize: "11px" };

  return (
    <div style={{ fontFamily: "Arial, sans-serif", color: "#111", padding: "24px", maxWidth: "1000px", margin: "0 auto" }}>
      <div style={{ borderBottom: "2px solid #dc2626", paddingBottom: "10px", marginBottom: "16px" }}>
        <div style={{ fontSize: "20px", fontWeight: "bold" }}>{company.name}</div>
        <div style={{ fontSize: "12px", color: "#555" }}>{company.address}</div>
      </div>
      <div style={{ textAlign: "center", fontSize: "16px", fontWeight: "bold", letterSpacing: "1px", margin: "10px 0 4px" }}>
        ATTENDANCE REPORT
      </div>
      <div style={{ textAlign: "center", fontSize: "12px", marginBottom: "16px" }}>
        Period: <strong>{periodLabel}</strong>
      </div>

      <div style={{ fontSize: "13px", fontWeight: "bold", margin: "12px 0 6px" }}>Summary</div>
      <table style={{ width: "100%", borderCollapse: "collapse", marginBottom: "16px" }}>
        <thead>
          <tr style={{ background: "#f3f3f3" }}>
            <th style={cell}>Employee</th>
            <th style={{ ...cell, textAlign: "right" }}>Present</th>
            <th style={{ ...cell, textAlign: "right" }}>Half-day</th>
            <th style={{ ...cell, textAlign: "right" }}>CL</th>
            <th style={{ ...cell, textAlign: "right" }}>ML</th>
            <th style={{ ...cell, textAlign: "right" }}>Permission</th>
          </tr>
        </thead>
        <tbody>
          {summary.map((s) => (
            <tr key={s.name}>
              <td style={cell}>{s.name}</td>
              <td style={{ ...cell, textAlign: "right" }}>{s.present}</td>
              <td style={{ ...cell, textAlign: "right" }}>{s.halfDay}</td>
              <td style={{ ...cell, textAlign: "right" }}>{s.cl}</td>
              <td style={{ ...cell, textAlign: "right" }}>{s.ml}</td>
              <td style={{ ...cell, textAlign: "right" }}>{s.permission}</td>
            </tr>
          ))}
        </tbody>
      </table>

      <div style={{ fontSize: "13px", fontWeight: "bold", margin: "12px 0 6px" }}>Daily Records</div>
      <table style={{ width: "100%", borderCollapse: "collapse" }}>
        <thead>
          <tr style={{ background: "#f3f3f3" }}>
            <th style={cell}>Date</th>
            <th style={cell}>Employee</th>
            <th style={cell}>Status</th>
            <th style={cell}>Permission Slot</th>
          </tr>
        </thead>
        <tbody>
          {records.map((r, i) => (
            <tr key={r.id || i}>
              <td style={cell}>{formatDateDMY(r.date)}</td>
              <td style={cell}>{r.employeeName}</td>
              <td style={cell}>{r.status}</td>
              <td style={cell}>{r.hasPermission ? r.permissionSlot || "" : ""}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

// ---------- FINANCE (CapEx / OpEx) ----------
// Indian Financial Year (Apr-Mar) options for the CapEx year filter - fixed to
// always start at FY2025-26 and run 25 years forward, regardless of what
// today's date happens to be (so the range stays predictable over time).
function generateFYOptions() {
  const baseStartYear = 2025;
  const options = [];
  for (let i = 24; i >= 0; i--) {
    const startYear = baseStartYear + i;
    options.push({
      value: String(startYear),
      label: `FY ${startYear}-${String(startYear + 1).slice(-2)}`,
      start: `${startYear}-04-01`,
      end: `${startYear + 1}-03-31`,
    });
  }
  return options;
}

// "2026-08-14" -> "2026-08" - used to group OpEx entries by calendar month
// regardless of which exact day they fall on.
function monthKeyFromDate(dateStr) {
  return dateStr ? dateStr.slice(0, 7) : "";
}
// "2026-08" -> "Aug 2026"
function formatMonthLabel(key) {
  const [y, m] = key.split("-");
  if (!y || !m) return key;
  return new Date(Number(y), Number(m) - 1, 1).toLocaleString("en-US", { month: "short", year: "numeric" });
}
const MONTH_PICKER_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const MONTH_PICKER_START_YEAR = 2026;
const MONTH_PICKER_END_YEAR = 2050;

// Calendar-style month picker: pick a year, then click a month - instead of a
// single flat dropdown listing all 300 months (25 years - 12) at once.
function MonthRangePicker({ value, onChange }) {
  const [open, setOpen] = useState(false);
  const [pickerYear, setPickerYear] = useState(
    value !== "all" ? Number(value.split("-")[0]) : new Date().getFullYear()
  );

  return (
    <div className="relative">
      <button
        onClick={() => setOpen((v) => !v)}
        className={`${inputCls} flex items-center gap-1.5`}
      >
        <CalendarCheck size={14} className="text-neutral-400" />
        {value === "all" ? "All months" : formatMonthLabel(value)}
      </button>
      {open && (
        <>
          <div className="fixed inset-0 z-10" onClick={() => setOpen(false)} />
          <div className="absolute z-20 mt-1.5 bg-white border border-neutral-200 rounded-xl shadow-lg p-3 w-64">
            <div className="flex items-center justify-between mb-2">
              <button
                onClick={() => setPickerYear((y) => Math.max(MONTH_PICKER_START_YEAR, y - 1))}
                disabled={pickerYear <= MONTH_PICKER_START_YEAR}
                className="text-neutral-400 hover:text-red-600 disabled:opacity-30 disabled:cursor-not-allowed p-1"
              >
                <ArrowLeft size={15} />
              </button>
              <span className="text-sm font-semibold text-neutral-800">{pickerYear}</span>
              <button
                onClick={() => setPickerYear((y) => Math.min(MONTH_PICKER_END_YEAR, y + 1))}
                disabled={pickerYear >= MONTH_PICKER_END_YEAR}
                className="text-neutral-400 hover:text-red-600 disabled:opacity-30 disabled:cursor-not-allowed p-1"
              >
                <ArrowRight size={15} />
              </button>
            </div>
            <div className="grid grid-cols-4 gap-1.5">
              {MONTH_PICKER_NAMES.map((name, idx) => {
                const key = `${pickerYear}-${String(idx + 1).padStart(2, "0")}`;
                const active = value === key;
                return (
                  <button
                    key={name}
                    onClick={() => { onChange(key); setOpen(false); }}
                    className={`text-xs font-semibold py-1.5 rounded-lg transition ${
                      active ? "bg-red-600 text-white" : "text-neutral-600 hover:bg-neutral-100"
                    }`}
                  >
                    {name}
                  </button>
                );
              })}
            </div>
            <button
              onClick={() => { onChange("all"); setOpen(false); }}
              className="mt-2 w-full text-xs font-semibold text-neutral-400 hover:text-red-600 py-1"
            >
              Clear &#x2014; show all months
            </button>
          </div>
        </>
      )}
    </div>
  );
}

function FinanceTab({ entries, setEntries, type, assets, setAssets, company, setPrintContent, setPrintTitle }) {
  const isCapex = type === "CapEx";
  const blank = { type, category: "", description: "", unitPrice: "", units: "1", amount: "", date: todayISO() };
  const [open, setOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [activeId, setActiveId] = useState(null);
  const [form, setForm] = useState(blank);
  const [query, setQuery] = useState("");
  const [fyFilter, setFyFilter] = useState("all");
  const [monthFilter, setMonthFilter] = useState("all");

  const filtered = entries.filter((e) => e.type === type);
  const q = query.trim().toLowerCase();
  const searchedEntries = q ? filtered.filter((e) => (e.category || "").toLowerCase().includes(q)) : filtered;

  // CapEx: sort/filter by Financial Year (Apr-Mar). OpEx: sort/filter by
  // calendar month - via the MonthRangePicker below (2026-2050), not a flat list.
  const fyOptions = generateFYOptions();
  const fyRange = fyOptions.find((f) => f.value === fyFilter);

  const viewEntries = isCapex
    ? fyFilter === "all"
      ? searchedEntries
      : searchedEntries.filter((e) => e.date >= fyRange.start && e.date <= fyRange.end)
    : monthFilter === "all"
      ? searchedEntries
      : searchedEntries.filter((e) => monthKeyFromDate(e.date) === monthFilter);

  const openAdd = () => { setForm(blank); setEditingId(null); setActiveId(uid()); setOpen(true); };
  const openEdit = (row) => { setForm({ ...blank, ...row }); setEditingId(row.id); setActiveId(row.id); setOpen(true); };

  const computedTotal = isCapex ? Number(form.unitPrice || 0) * Number(form.units || 0) : Number(form.amount || 0);

  const save = () => {
    const finalAmount = isCapex ? computedTotal : Number(form.amount || 0);
    if (!form.description || !finalAmount) return;
    const payload = { ...form, amount: finalAmount, type };
    if (editingId) {
      setEntries(entries.map((e) => (e.id === editingId ? { ...e, ...payload, id: editingId } : e)));
      // If this CapEx row was already sent to Asset Management, keep that asset's
      // value/name/date in sync - otherwise editing unit price or no. of units here
      // (e.g. correcting units from 1 to 2) leaves the Asset record frozen at the
      // old, un-updated total.
      if (isCapex) {
        setAssets((prev) =>
          prev.map((a) =>
            a.capexEntryId === editingId
              ? { ...a, name: payload.description, value: finalAmount, purchaseDate: payload.date }
              : a
          )
        );
      }
    } else {
      setEntries([...entries, { id: activeId, ...payload }]);
    }
    setForm(blank);
    setEditingId(null);
    setOpen(false);
  };

  const sendToAssets = (entry) => {
    // Idempotency guard: check both the entry's own flag AND whether an asset
    // already exists for this CapEx entry, so a stale click or race never
    // creates a second linked asset for the same CapEx row.
    if (entry.sentToAssets || assets.some((a) => a.capexEntryId === entry.id)) return;
    const matchedCategory =
      ASSET_CATEGORIES.find((c) => c.toLowerCase() === (entry.category || "").toLowerCase()) || "Plant & Machinery";
    const newAsset = {
      id: uid(),
      name: entry.description,
      category: matchedCategory,
      assetId: "",
      value: entry.amount,
      purchaseDate: entry.date,
      expiryDate: "",
      fromCapex: true,
      capexEntryId: entry.id,
    };
    setAssets([...assets, newAsset]);
    setEntries(entries.map((e) => (e.id === entry.id ? { ...e, sentToAssets: true } : e)));
  };

  const total = viewEntries.reduce((s, e) => s + Number(e.amount), 0);
  const sub = isCapex
    ? fyFilter === "all" ? "Machinery, equipment, land etc. \u00B7 all years" : `Machinery, equipment, land etc. \u00B7 ${fyRange?.label}`
    : monthFilter === "all" ? "Rent, utilities, materials etc. \u00B7 all months" : `Rent, utilities, materials etc. \u00B7 ${formatMonthLabel(monthFilter)}`;

  return (
    <div className="space-y-4">
      <div className="flex justify-between items-center flex-wrap gap-3">
        <h2 className="font-bold text-lg text-neutral-900">{type}</h2>
        <div className="flex gap-2 items-center flex-wrap">
          {isCapex ? (
            <select className={inputCls} value={fyFilter} onChange={(e) => setFyFilter(e.target.value)}>
              <option value="all">All years</option>
              {fyOptions.map((f) => (
                <option key={f.value} value={f.value}>{f.label}</option>
              ))}
            </select>
          ) : (
            <MonthRangePicker value={monthFilter} onChange={setMonthFilter} />
          )}
          <div className="relative">
            <Search size={15} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-neutral-400" />
            <input
              className={`${inputCls} pl-8 w-48`}
              placeholder="Search category&#x2026;"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
            />
          </div>
          <button
            onClick={() => {
              setPrintTitle(`${type}-Register`);
              setPrintContent(
                <FinanceListPrintLayout entries={[...viewEntries].sort((a, b) => (a.date < b.date ? 1 : -1))} type={type} total={total} company={company} isCapex={isCapex} />
              );
            }}
            className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-lg transition"
          >
            <Printer size={16} /> Download PDF
          </button>
          <AddButton onClick={openAdd} text="Add entry" />
        </div>
      </div>
      <Card label={`Total ${type}`} value={fmt(total)} sub={sub} />
      {isCapex && (
        <p className="text-xs text-neutral-400 -mt-2">
          Tick "Add to Assets" on any row to send its details straight into Asset Management (Asset ID and expiry stay editable there).
        </p>
      )}
      <Table
        emptyMsg={
          q
            ? `No ${type} entries match "${query}".`
            : isCapex && fyFilter !== "all"
              ? `No ${type} entries in ${fyRange?.label}.`
              : !isCapex && monthFilter !== "all"
                ? `No ${type} entries in ${formatMonthLabel(monthFilter)}.`
                : `No ${type} entries yet.`
        }
        columns={
          isCapex
            ? [
                { key: "date", label: "Date" },
                { key: "category", label: "Category" },
                { key: "description", label: "Description" },
                { key: "unitPrice", label: "Unit Price", render: (r) => fmt(r.unitPrice) },
                { key: "units", label: "No. of Units" },
                { key: "amount", label: "Total Price", render: (r) => fmt(r.amount) },
                {
                  key: "sendToAssets",
                  label: "Add to Assets",
                  render: (r) =>
                    r.sentToAssets ? (
                      <span className="text-xs text-emerald-600 font-semibold whitespace-nowrap">&#x2713; In Assets</span>
                    ) : (
                      <input
                        type="checkbox"
                        checked={false}
                        onChange={(e) => { e.target.disabled = true; sendToAssets(r); }}
                        className="w-4 h-4 accent-red-600 cursor-pointer"
                        title="Send this entry to Asset Management"
                      />
                    ),
                },
              ]
            : [
                { key: "date", label: "Date" },
                { key: "category", label: "Category" },
                { key: "description", label: "Description" },
                { key: "amount", label: "Amount", render: (r) => fmt(r.amount) },
              ]
        }
        rows={[...viewEntries].sort((a, b) => (a.date < b.date ? 1 : -1))}
        onDelete={(id) => {
          setEntries(entries.filter((e) => e.id !== id));
          // Don't leave a linked Asset pointing at a deleted CapEx row - unlink it
          // (keep the asset itself, just mark it Manual) instead of a dangling reference.
          if (isCapex) {
            setAssets((prev) =>
              prev.map((a) => (a.capexEntryId === id ? { ...a, fromCapex: false, capexEntryId: null } : a))
            );
          }
        }}
        onEdit={openEdit}
      />
      {open && (
        <Modal title={editingId ? `Edit ${type} entry` : `Add ${type} entry`} onClose={() => setOpen(false)}>
          <div className="grid grid-cols-2 gap-3">
            <Field label="Category">
              <input className={inputCls} value={form.category} onChange={(e) => setForm({ ...form, category: e.target.value })} placeholder={type === "CapEx" ? "e.g. Machinery, Equipment" : "e.g. Rent, Raw material"} />
            </Field>
            <Field label="Date">
              <DateInput className={inputCls} value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} />
            </Field>
            {isCapex ? (
              <>
                <Field label="Unit Price (&#x20B9;)">
                  <input type="number" className={inputCls} value={form.unitPrice} onChange={(e) => setForm({ ...form, unitPrice: e.target.value })} />
                </Field>
                <Field label="No. of Units">
                  <input type="number" className={inputCls} value={form.units} onChange={(e) => setForm({ ...form, units: e.target.value })} />
                </Field>
                <div className="col-span-2 text-right text-sm font-semibold text-neutral-800">
                  Total Price: {fmt(computedTotal)}
                </div>
              </>
            ) : (
              <Field label="Amount (&#x20B9;)">
                <input type="number" className={inputCls} value={form.amount} onChange={(e) => setForm({ ...form, amount: e.target.value })} />
              </Field>
            )}
            <div className="col-span-2">
              <Field label="Description">
                <input className={inputCls} value={form.description} onChange={(e) => setForm({ ...form, description: e.target.value })} />
              </Field>
            </div>
          </div>
          <div className="mt-4 flex justify-end">
            <AddButton onClick={save} text={editingId ? "Update entry" : "Save entry"} />
          </div>
        </Modal>
      )}
    </div>
  );
}

// ---------- ORDERS / PROJECTS ----------
function OrdersTab({ orders, setOrders, company, partyRegistrations, setPrintContent, setPrintTitle }) {
  const blank = { name: "", projectName: "", client: "", status: "In progress", startDate: todayISO(), deadline: "", value: "" };
  const clientRecords = partyRegistrations.filter((r) => r.partyType === "Client");
  const [open, setOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [activeId, setActiveId] = useState(null);
  const [form, setForm] = useState(blank);
  const [query, setQuery] = useState("");
  const [idError, setIdError] = useState("");

  const openAdd = () => { setForm(blank); setEditingId(null); setActiveId(uid()); setIdError(""); setOpen(true); };
  const openEdit = (row) => { setForm({ ...blank, ...row }); setEditingId(row.id); setActiveId(row.id); setIdError(""); setOpen(true); };

  const save = () => {
    if (!form.name) return;
    const trimmedName = form.name.trim();
    const clash = orders.some(
      (o) => o.id !== editingId && (o.name || "").trim().toLowerCase() === trimmedName.toLowerCase()
    );
    if (clash) {
      setIdError(`Order/Project ID "${trimmedName}" is already assigned to another project \u2014 use a different one.`);
      return;
    }
    setIdError("");
    if (editingId) {
      setOrders(orders.map((o) => (o.id === editingId ? { ...o, ...form, id: editingId } : o)));
    } else {
      setOrders([...orders, { id: activeId, ...form }]);
    }
    setForm(blank);
    setEditingId(null);
    setOpen(false);
  };

  const statusTone = { "Not started": "gray", "In progress": "blue", Delivered: "green", Delayed: "red", Cancelled: "gray" };
  const STATUS_ORDER = { "Not started": 0, "In progress": 1, Delayed: 2, Delivered: 3, Cancelled: 4 };

  const q = query.trim().toLowerCase();
  const filteredOrders = q
    ? orders.filter(
        (o) =>
          (o.name || "").toLowerCase().includes(q) ||
          (o.projectName || "").toLowerCase().includes(q) ||
          (o.client || "").toLowerCase().includes(q)
      )
    : orders;
  const sortedOrders = [...filteredOrders].sort((a, b) => {
    const so = (STATUS_ORDER[a.status] ?? 5) - (STATUS_ORDER[b.status] ?? 5);
    if (so !== 0) return so;
    return (a.deadline || "").localeCompare(b.deadline || "");
  });

  return (
    <div className="space-y-4">
      <div className="flex justify-between items-center flex-wrap gap-3">
        <h2 className="font-bold text-lg text-neutral-900">Monthly Orders / Projects</h2>
        <div className="flex items-center gap-2 flex-wrap">
          <div className="relative">
            <Search size={15} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-neutral-400" />
            <input
              className={`${inputCls} pl-8 w-56`}
              placeholder="Search project or client&#x2026;"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
            />
          </div>
          <button
            onClick={() => {
              setPrintTitle("Orders-Projects-Register");
              setPrintContent(<OrdersPrintLayout orders={sortedOrders} company={company} />);
            }}
            className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-lg transition"
          >
            <Printer size={16} /> Download PDF
          </button>
          <AddButton onClick={openAdd} text="Add order" />
        </div>
      </div>
      <Table
        emptyMsg={q ? `No orders/projects match "${query}".` : "No orders or projects tracked yet."}
        columns={[
          { key: "name", label: "Order / Project ID" },
          { key: "projectName", label: "Project Name" },
          { key: "client", label: "Client" },
          { key: "status", label: "Status", render: (r) => <Pill tone={statusTone[r.status] || "gray"}>{r.status}</Pill> },
          { key: "startDate", label: "Start" },
          { key: "deadline", label: "Deadline" },
          { key: "value", label: "Value", render: (r) => fmt(r.value) },
        ]}
        rows={sortedOrders}
        onDelete={(id) => setOrders(orders.filter((o) => o.id !== id))}
        onEdit={openEdit}
      />
      {open && (
        <Modal title={editingId ? "Edit order / project" : "Add order / project"} onClose={() => setOpen(false)}>
          <div className="grid grid-cols-2 gap-3">
            <Field label="Order / Project ID (must be unique)">
              <input
                className={inputCls}
                value={form.name}
                onChange={(e) => { setForm({ ...form, name: e.target.value }); setIdError(""); }}
                placeholder="e.g. NOVA-ORD-001"
              />
              {idError && <span className="text-xs text-red-600">{idError}</span>}
            </Field>
            <Field label="Project Name">
              <input
                className={inputCls}
                value={form.projectName || ""}
                onChange={(e) => setForm({ ...form, projectName: e.target.value })}
                placeholder="e.g. Door trim moulds"
              />
            </Field>
            <PartyPicker
              key={editingId || activeId}
              label="Client"
              value={form.client}
              onChange={(v) => setForm({ ...form, client: v })}
              records={clientRecords}
            />
            <Field label="Status">
              <select className={inputCls} value={form.status} onChange={(e) => setForm({ ...form, status: e.target.value })}>
                <option>Not started</option>
                <option>In progress</option>
                <option>Delayed</option>
                <option>Delivered</option>
                <option>Cancelled</option>
              </select>
            </Field>
            <Field label="Order value (&#x20B9;)">
              <input type="number" className={inputCls} value={form.value} onChange={(e) => setForm({ ...form, value: e.target.value })} />
            </Field>
            <Field label="Start date">
              <DateInput className={inputCls} value={form.startDate} onChange={(e) => setForm({ ...form, startDate: e.target.value })} />
            </Field>
            <Field label="Deadline">
              <DateInput className={inputCls} value={form.deadline} onChange={(e) => setForm({ ...form, deadline: e.target.value })} />
            </Field>
          </div>
          {activeId && <AttachmentsField recordId={activeId} label="Quotation Files" />}
          <div className="mt-4 flex justify-end">
            <AddButton onClick={save} text={editingId ? "Update order" : "Save order"} />
          </div>
        </Modal>
      )}
    </div>
  );
}

// ---------- PROJECT TRACK SHEET ----------
// Per-project cost sheet as its own tab: pulls the project itself from
// Orders/Projects, lets you log product consumption straight from Inventory,
// and worker hours straight from Employee Master Data - then computes Total
// Project Cost, GST, and Net Profit live. GST is calculated on the project's
// Gross Worth (its order value) at 18% total - split as 9% CGST + 9% SGST for
// an intra-state client, or shown as a single 18% IGST line for inter-state.
// Both modes total the same 18%; only the split shown differs.
// ---------- PROJECT TRACK SHEET: Flow of Work ----------
const FLOW_STATUSES = ["Pending", "In Progress", "Approved"];
const PART_STATUSES = ["Pending", "In Progress", "Done"];
const FLOW_STAGES = [
  { key: "cad", letter: "A", title: "CAD Design" },
  { key: "machining", letter: "B", title: "Machining" },
  { key: "materials", letter: "C", title: "Materials" },
  { key: "assembly", letter: "D", title: "Assembly" },
  { key: "painting", letter: "E", title: "Painting" },
  { key: "qc", letter: "F", title: "Quality Control" },
  { key: "finalApproval", letter: "G", title: "Final Approval" },
  { key: "delivery", letter: "", title: "Delivery" },
];
const hoursRateCost = (hours, rate) => {
  if (!hours && !rate) return "";
  return String(Math.round(Number(hours || 0) * Number(rate || 0) * 100) / 100);
};

function FlowCard({ number, letter, title, subtitle, children }) {
  return (
    <div className="border border-neutral-200 rounded-xl p-4 bg-white space-y-4">
      <div className="flex items-center gap-2">
        <span className="min-w-6 h-6 px-1.5 rounded-full bg-red-600 text-white text-xs font-bold flex items-center justify-center">{number || letter}</span>
        <div>
          <div className="font-bold text-neutral-900 text-sm">{title}</div>
          {subtitle && <div className="text-[11px] text-neutral-400">{subtitle}</div>}
        </div>
      </div>
      {children}
    </div>
  );
}

// Owner = the employee responsible for the stage; Approved stamps today's date.
function StageApproval({ stage = {}, employees, onChange }) {
  const owner = employees.find((e) => e.id === stage.ownerId);
  return (
    <div className="border-t border-neutral-100 pt-3">
      <div className="text-xs font-semibold text-neutral-500 mb-2">Approval &amp; ownership</div>
      <div className="grid grid-cols-1 md:grid-cols-3 gap-3 items-end">
        <label className="text-xs text-neutral-500 md:col-span-1">Owner (responsible)
          <select className={`${inputCls} w-full`} value={stage.ownerId || ""} onChange={(e) => onChange({ ownerId: e.target.value })}>
            <option value="">&#x2014; select employee &#x2014;</option>
            {employees.filter((e) => e.workStatus === "Active" || e.id === stage.ownerId).map((e) => (
              <option key={e.id} value={e.id}>{e.name}{e.role ? ` \u00B7 ${e.role}` : ""}</option>
            ))}
          </select>
        </label>
        <label className="text-xs text-neutral-500">Status
          <select className={`${inputCls} w-full`} value={stage.status || "Pending"}
            onChange={(e) => onChange({ status: e.target.value, approvedOn: e.target.value === "Approved" ? todayISO() : "" })}>
            {FLOW_STATUSES.map((st) => (<option key={st}>{st}</option>))}
          </select>
        </label>
        <div className="text-xs text-neutral-500 pb-2">
          {owner && <div>Designation: <span className="font-semibold text-neutral-700">{owner.role || "\u2014"}</span></div>}
          {stage.status === "Approved" && stage.approvedOn && <div className="text-emerald-700 font-semibold">Approved on {formatDateDMY(stage.approvedOn)}</div>}
        </div>
      </div>
    </div>
  );
}

// Timeline rows (stage tag + From / To + inclusive day count). Tags are shared with the
// Quotation tab; "Manage Timeline" adds or removes them.
function TimelineBlock({ rows = [], onChange, tags, setTags }) {
  const [pick, setPick] = useState({ tagId: "", from: "", to: "" });
  const [manage, setManage] = useState(false);
  const bad = pick.from && pick.to && pick.to < pick.from;
  const add = () => {
    const tag = tags.find((t) => t.id === pick.tagId);
    if (!tag || !pick.from || !pick.to || bad) return;
    onChange([...rows, { id: uid(), tagId: tag.id, tag: tag.name, from: pick.from, to: pick.to }]);
    setPick({ tagId: "", from: "", to: "" });
  };
  return (
    <div className="border-t border-neutral-100 pt-3 space-y-2">
      <div className="flex justify-between items-center">
        <div className="text-xs font-semibold text-neutral-500">Timeline</div>
        <button onClick={() => setManage(true)} className="text-xs font-semibold text-red-600 hover:text-red-700">Manage Timeline</button>
      </div>
      {rows.length > 0 && (
        <div className="border border-neutral-200 rounded-lg overflow-hidden">
          <table className="w-full text-sm">
            <thead className="bg-neutral-50 text-xs text-neutral-500 uppercase">
              <tr>
                <th className="px-3 py-2 text-left">Stage</th>
                <th className="px-3 py-2 text-left">From</th>
                <th className="px-3 py-2 text-left">To</th>
                <th className="px-3 py-2 text-right">No. of Days</th>
                <th className="w-8"></th>
              </tr>
            </thead>
            <tbody>
              {rows.map((t) => (
                <tr key={t.id} className="border-t border-neutral-100">
                  <td className="px-3 py-2 font-medium">{t.tag}</td>
                  <td className="px-3 py-2">{formatDateDMY(t.from)}</td>
                  <td className="px-3 py-2">{formatDateDMY(t.to)}</td>
                  <td className="px-3 py-2 text-right font-semibold">{dayLabel(daysInclusive(t.from, t.to))}</td>
                  <td className="px-2 text-right">
                    <button onClick={() => onChange(rows.filter((x) => x.id !== t.id))} className="text-neutral-300 hover:text-red-600" title="Remove"><Trash2 size={14} /></button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      <div className="grid grid-cols-12 gap-2 items-end bg-neutral-50 border border-neutral-200 rounded-lg p-2">
        <div className="col-span-4">
          <select className={`${inputCls} w-full`} value={pick.tagId} onChange={(e) => setPick({ ...pick, tagId: e.target.value })}>
            <option value="">&#x2014; select stage &#x2014;</option>
            {tags.map((t) => (<option key={t.id} value={t.id}>{t.name}</option>))}
          </select>
        </div>
        <div className="col-span-3">
          <span className="text-[11px] text-neutral-500">From</span>
          <DateInput className={`${inputCls} w-full`} value={pick.from} onChange={(e) => setPick({ ...pick, from: e.target.value })} />
        </div>
        <div className="col-span-3">
          <span className="text-[11px] text-neutral-500">To</span>
          <DateInput className={`${inputCls} w-full`} min={pick.from || undefined} value={pick.to} onChange={(e) => setPick({ ...pick, to: e.target.value })} />
        </div>
        <button onClick={add} disabled={!pick.tagId || !pick.from || !pick.to || bad} className="col-span-2 text-red-600 hover:text-red-700 disabled:opacity-30 flex justify-center pb-2" title="Add timeline stage">
          <Plus size={18} />
        </button>
      </div>
      {bad && <p className="text-xs text-red-600">The &#x201C;To&#x201D; date can&#x2019;t be before the &#x201C;From&#x201D; date.</p>}
      {pick.from && pick.to && !bad && <p className="text-xs text-neutral-600">Duration: <span className="font-bold">{dayLabel(daysInclusive(pick.from, pick.to))}</span></p>}
      {manage && (
        <ManageListModal
          title="Manage Timeline"
          items={tags}
          nameOf={(x) => x.name}
          make={(name) => ({ id: uid(), name })}
          onChange={(list, close) => { if (close) setManage(false); else setTags(list); }}
        />
      )}
    </div>
  );
}

// Part IDs come from A. CAD Design; each later stage tracks its own status per part.
function StageParts({ parts, stage = {}, onChange }) {
  const valid = parts.filter((x) => String(x.partId || "").trim());
  if (valid.length === 0) {
    return <p className="text-xs text-neutral-400">No Part IDs yet &#x2014; add them in A. CAD Design and they will appear here.</p>;
  }
  const statusOf = (id) => (stage.partStatus || {})[id] || "Pending";
  return (
    <div className="border border-neutral-200 rounded-lg overflow-hidden">
      <table className="w-full text-sm">
        <thead className="bg-neutral-50 text-xs text-neutral-500 uppercase">
          <tr><th className="px-3 py-2 text-left">Part ID</th><th className="px-3 py-2 text-left w-48">Status</th></tr>
        </thead>
        <tbody>
          {valid.map((x) => (
            <tr key={x.id} className="border-t border-neutral-100">
              <td className="px-3 py-1.5 font-medium">{x.partId}</td>
              <td className="px-3 py-1.5">
                <select className={`${inputCls} w-full text-xs py-1`} value={statusOf(x.id)}
                  onChange={(e) => onChange({ partStatus: { ...(stage.partStatus || {}), [x.id]: e.target.value } })}>
                  {PART_STATUSES.map((st) => (<option key={st}>{st}</option>))}
                </select>
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

// ===========================================================================
// TAX INVOICE (Project Track Sheet) - one-page invoice similar to an Indian GST tax invoice
// ===========================================================================
const money2 = (n) => Number(n || 0).toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

// Indian-style amount in words (lakh / crore): "INR Four Thousand and Fifty Paise Only"
function inrWords(amount) {
  const ones = ["", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"];
  const tens = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"];
  const two = (n) => (n < 20 ? ones[n] : tens[Math.floor(n / 10)] + (n % 10 ? " " + ones[n % 10] : ""));
  const three = (n) => (n >= 100 ? ones[Math.floor(n / 100)] + " Hundred" + (n % 100 ? " " + two(n % 100) : "") : two(n));
  const words = (n) => {
    if (n === 0) return "Zero";
    const parts = [];
    const crore = Math.floor(n / 10000000); n %= 10000000;
    const lakh = Math.floor(n / 100000); n %= 100000;
    const thousand = Math.floor(n / 1000); n %= 1000;
    if (crore) parts.push(three(crore) + " Crore");
    if (lakh) parts.push(two(lakh) + " Lakh");
    if (thousand) parts.push(two(thousand) + " Thousand");
    if (n) parts.push(three(n));
    return parts.join(" ");
  };
  const abs = Math.abs(Number(amount) || 0);
  let rupees = Math.floor(abs + 1e-9);
  let paise = Math.round((abs - rupees) * 100);
  if (paise === 100) { rupees += 1; paise = 0; }
  let out = "INR " + words(rupees);
  if (paise) out += " and " + words(paise) + " Paise";
  return out + " Only";
}

const blankInvoice = (order, parties = []) => {
  const reg = (parties || []).find((p) => p.partyType === "Client" && p.name === order?.client);
  return {
    invoiceNo: "",
    date: todayISO(),
    buyer: { name: order?.client || "", address: reg?.address || "", gstin: reg?.gstin || "", state: "Tamil Nadu", stateCode: "33" },
    sameAsBuyer: true,
    consignee: { name: "", address: "", gstin: "", state: "", stateCode: "" },
    buyerOrderNo: "",
    buyerOrderDate: "",
    eWayBillNo: "", deliveryNote: "", paymentTerms: "", referenceNo: "", otherReferences: "",
    dispatchDocNo: "", deliveryNoteDate: "", dispatchedThrough: "", destination: "",
    lrNo: "", vehicleNo: "", deliveryTerms: "",
    items: [],
    gstType: "cgst_sgst",
    cgstRate: 9, sgstRate: 9, igstRate: 18,
    declaration: "We declare that this invoice shows the actual price of the goods described and that all particulars are true and correct.",
  };
};

function invoiceTotals(inv) {
  const r2 = (x) => Math.round((Number(x) || 0) * 100) / 100;
  const items = (inv.items || []).map((it) => ({ ...it, amount: r2(Number(it.qty || 0) * Number(it.rate || 0)) }));
  const taxable = r2(items.reduce((s, i) => s + i.amount, 0));
  const type = inv.gstType || "cgst_sgst";
  const rate = (k) => (type === "none" ? 0 : Number(inv[k] || 0));
  const cr = type === "cgst_sgst" ? rate("cgstRate") : 0;
  const sr = type === "cgst_sgst" ? rate("sgstRate") : 0;
  const ir = type === "igst" ? rate("igstRate") : 0;
  const cgst = r2((taxable * cr) / 100);
  const sgst = r2((taxable * sr) / 100);
  const igst = r2((taxable * ir) / 100);
  const tax = r2(cgst + sgst + igst);
  const qty = items.reduce((s, i) => s + Number(i.qty || 0), 0);
  // HSN summary: one line per HSN/SAC
  const map = new Map();
  items.forEach((i) => {
    const k = (i.hsn || "").trim() || "\u2014";
    const row = map.get(k) || { hsn: k, taxable: 0 };
    row.taxable = r2(row.taxable + i.amount);
    map.set(k, row);
  });
  const hsn = [...map.values()].map((h) => {
    const c = r2((h.taxable * cr) / 100), s = r2((h.taxable * sr) / 100), g = r2((h.taxable * ir) / 100);
    return { ...h, cgst: c, sgst: s, igst: g, tax: r2(c + s + g) };
  });
  return { items, taxable, type, cr, sr, ir, cgst, sgst, igst, tax, total: r2(taxable + tax), qty, hsn };
}

function InvoicePrintLayout({ order, inv, company, totals }) {
  const t = totals;
  const cons = inv.sameAsBuyer ? inv.buyer : inv.consignee;
  const lines = [company?.address1 ?? company?.address ?? "", company?.address2 || "", company?.address3 || ""].filter((x) => String(x).trim());
  const B = "1px solid #000";
  const cell = { border: B, padding: "2px 4px", verticalAlign: "top" };
  const num = { ...cell, textAlign: "right" };
  const lbl = { fontSize: 8, color: "#333" };
  const partyBox = (title, p, last) => (
    <div style={{ padding: "3px 5px", borderBottom: last ? "none" : B, minHeight: 62 }}>
      <div style={lbl}>{title}</div>
      <div style={{ fontWeight: 700 }}>{p.name || "\u2014"}</div>
      <div style={{ whiteSpace: "pre-line" }}>{p.address}</div>
      {p.gstin ? <div>GSTIN/UIN : {p.gstin}</div> : null}
      {p.state ? <div>State Name : {p.state}{p.stateCode ? `, Code : ${p.stateCode}` : ""}</div> : null}
    </div>
  );
  const ref = (a, av, b, bv) => (
    <tr>
      <td style={{ ...cell, width: "50%", borderTop: "none", borderLeft: "none" }}><div style={lbl}>{a}</div><div style={{ fontWeight: 600, minHeight: 12 }}>{av}</div></td>
      <td style={{ ...cell, width: "50%", borderTop: "none", borderLeft: "none", borderRight: "none" }}><div style={lbl}>{b}</div><div style={{ fontWeight: 600, minHeight: 12 }}>{bv}</div></td>
    </tr>
  );
  const taxRows = [];
  if (t.type === "cgst_sgst") {
    taxRows.push(["Output CGST", t.cr, t.cgst], ["Output SGST", t.sr, t.sgst]);
  } else if (t.type === "igst") {
    taxRows.push(["Output IGST", t.ir, t.igst]);
  }
  const showCS = t.type === "cgst_sgst";
  const showI = t.type === "igst";
  return (
    <div style={{ fontFamily: "Arial, Helvetica, sans-serif", fontSize: 10, color: "#000", width: "100%" }}>
      <div style={{ textAlign: "center", fontWeight: 700, fontSize: 15, marginBottom: 3 }}>Tax Invoice</div>
      <div style={{ border: B }}>
        <table style={{ width: "100%", borderCollapse: "collapse", tableLayout: "fixed" }}>
          <tbody>
            <tr>
              <td style={{ width: "50%", verticalAlign: "top", padding: 0, borderRight: B }}>
                <div style={{ padding: "3px 5px", borderBottom: B, minHeight: 66 }}>
                  <div style={{ fontWeight: 700, fontSize: 12 }}>{company?.name || "Company"}</div>
                  {lines.map((l, i) => <div key={i}>{l}</div>)}
                  {company?.gstin ? <div>GSTIN/UIN : {company.gstin}</div> : null}
                  {company?.state ? <div>State Name : {company.state}{company.stateCode ? `, Code : ${company.stateCode}` : ""}</div> : null}
                  {company?.email ? <div>E-Mail : {company.email}</div> : null}
                </div>
                {partyBox("Consignee (Ship to)", cons, false)}
                <div style={{ borderTop: B }}>{partyBox("Buyer (Bill to)", inv.buyer, true)}</div>
              </td>
              <td style={{ width: "50%", verticalAlign: "top", padding: 0 }}>
                <table style={{ width: "100%", borderCollapse: "collapse", tableLayout: "fixed" }}>
                  <tbody>
                    {ref("Invoice No.", inv.invoiceNo, "Dated", formatDateDMY(inv.date))}
                    {ref("Delivery Note", inv.deliveryNote, "Mode/Terms of Payment", inv.paymentTerms)}
                    {ref("Reference No. & Date", inv.referenceNo, "Other References", inv.otherReferences)}
                    {ref("Buyer's Order No.", inv.buyerOrderNo, "Dated", inv.buyerOrderDate ? formatDateDMY(inv.buyerOrderDate) : "")}
                    {ref("Dispatch Doc No.", inv.dispatchDocNo, "Delivery Note Date", inv.deliveryNoteDate ? formatDateDMY(inv.deliveryNoteDate) : "")}
                    {ref("Dispatched through", inv.dispatchedThrough, "Destination", inv.destination)}
                    {ref("Bill of Lading/LR-RR No.", inv.lrNo, "Motor Vehicle No.", inv.vehicleNo)}
                    {ref("e-Way Bill No.", inv.eWayBillNo, "Project ID", order?.name || "")}
                    <tr>
                      <td colSpan={2} style={{ ...cell, borderLeft: "none", borderRight: "none", borderBottom: "none", height: 40 }}>
                        <div style={lbl}>Terms of Delivery</div>
                        <div style={{ whiteSpace: "pre-line" }}>{inv.deliveryTerms}</div>
                      </td>
                    </tr>
                  </tbody>
                </table>
              </td>
            </tr>
          </tbody>
        </table>

        <table style={{ width: "100%", borderCollapse: "collapse", tableLayout: "fixed" }}>
          <thead>
            <tr style={{ textAlign: "center" }}>
              <th style={{ ...cell, width: "5%", borderLeft: "none" }}>Sl No.</th>
              <th style={{ ...cell, width: "41%" }}>Description of Goods</th>
              <th style={{ ...cell, width: "11%" }}>HSN/SAC</th>
              <th style={{ ...cell, width: "10%" }}>Quantity</th>
              <th style={{ ...cell, width: "11%" }}>Rate</th>
              <th style={{ ...cell, width: "6%" }}>per</th>
              <th style={{ ...cell, width: "16%", borderRight: "none" }}>Amount</th>
            </tr>
          </thead>
          <tbody>
            {t.items.map((it, i) => (
              <tr key={it.id || i}>
                <td style={{ ...cell, textAlign: "center", borderLeft: "none", borderTop: "none", borderBottom: "none" }}>{i + 1}</td>
                <td style={{ ...cell, fontWeight: 700, borderTop: "none", borderBottom: "none", whiteSpace: "pre-line" }}>{it.description}</td>
                <td style={{ ...cell, textAlign: "center", borderTop: "none", borderBottom: "none" }}>{it.hsn}</td>
                <td style={{ ...num, fontWeight: 700, borderTop: "none", borderBottom: "none" }}>{it.qty} {it.unit}</td>
                <td style={{ ...num, borderTop: "none", borderBottom: "none" }}>{money2(it.rate)}</td>
                <td style={{ ...cell, textAlign: "center", borderTop: "none", borderBottom: "none" }}>{it.unit}</td>
                <td style={{ ...num, fontWeight: 700, borderTop: "none", borderBottom: "none", borderRight: "none" }}>{money2(it.amount)}</td>
              </tr>
            ))}
            {taxRows.map(([name, rate, amt]) => (
              <tr key={name}>
                <td style={{ ...cell, borderLeft: "none", borderTop: "none", borderBottom: "none" }}></td>
                <td style={{ ...cell, textAlign: "right", fontWeight: 700, fontStyle: "italic", borderTop: "none", borderBottom: "none" }}>{name}</td>
                <td style={{ ...cell, borderTop: "none", borderBottom: "none" }}></td>
                <td style={{ ...cell, borderTop: "none", borderBottom: "none" }}></td>
                <td style={{ ...num, borderTop: "none", borderBottom: "none" }}>{rate}</td>
                <td style={{ ...cell, textAlign: "center", borderTop: "none", borderBottom: "none" }}>%</td>
                <td style={{ ...num, fontWeight: 700, borderTop: "none", borderBottom: "none", borderRight: "none" }}>{money2(amt)}</td>
              </tr>
            ))}
            <tr style={{ height: Math.max(8, 70 - (t.items.length + taxRows.length) * 12) }}>
              <td style={{ ...cell, borderLeft: "none", borderTop: "none", borderBottom: "none" }}></td>
              <td style={{ ...cell, borderTop: "none", borderBottom: "none" }}></td>
              <td style={{ ...cell, borderTop: "none", borderBottom: "none" }}></td>
              <td style={{ ...cell, borderTop: "none", borderBottom: "none" }}></td>
              <td style={{ ...cell, borderTop: "none", borderBottom: "none" }}></td>
              <td style={{ ...cell, borderTop: "none", borderBottom: "none" }}></td>
              <td style={{ ...cell, borderTop: "none", borderBottom: "none", borderRight: "none" }}></td>
            </tr>
            <tr style={{ fontWeight: 700 }}>
              <td style={{ ...cell, borderLeft: "none" }}></td>
              <td style={{ ...cell, textAlign: "right" }}>Total</td>
              <td style={cell}></td>
              <td style={num}>{t.qty}</td>
              <td style={cell}></td>
              <td style={cell}></td>
              <td style={{ ...num, borderRight: "none", fontSize: 11 }}>&#x20B9; {money2(t.total)}</td>
            </tr>
          </tbody>
        </table>

        <div style={{ padding: "3px 5px", borderTop: "none" }}>
          <div style={lbl}>Amount Chargeable (in words)</div>
          <div style={{ fontWeight: 700 }}>{inrWords(t.total)}</div>
        </div>

        <table style={{ width: "100%", borderCollapse: "collapse", tableLayout: "fixed" }}>
          <thead>
            <tr style={{ textAlign: "center" }}>
              <th rowSpan={2} style={{ ...cell, borderLeft: "none", width: showCS ? "24%" : "36%" }}>HSN/SAC</th>
              <th rowSpan={2} style={cell}>Taxable Value</th>
              {showCS && <th colSpan={2} style={cell}>Central Tax</th>}
              {showCS && <th colSpan={2} style={cell}>State Tax</th>}
              {showI && <th colSpan={2} style={cell}>Integrated Tax</th>}
              <th rowSpan={2} style={{ ...cell, borderRight: "none" }}>Total Tax Amount</th>
            </tr>
            <tr style={{ textAlign: "center" }}>
              {showCS && <><th style={cell}>Rate</th><th style={cell}>Amount</th><th style={cell}>Rate</th><th style={cell}>Amount</th></>}
              {showI && <><th style={cell}>Rate</th><th style={cell}>Amount</th></>}
            </tr>
          </thead>
          <tbody>
            {t.hsn.map((h) => (
              <tr key={h.hsn}>
                <td style={{ ...cell, borderLeft: "none" }}>{h.hsn}</td>
                <td style={num}>{money2(h.taxable)}</td>
                {showCS && <><td style={num}>{t.cr}%</td><td style={num}>{money2(h.cgst)}</td><td style={num}>{t.sr}%</td><td style={num}>{money2(h.sgst)}</td></>}
                {showI && <><td style={num}>{t.ir}%</td><td style={num}>{money2(h.igst)}</td></>}
                <td style={{ ...num, borderRight: "none" }}>{money2(h.tax)}</td>
              </tr>
            ))}
            <tr style={{ fontWeight: 700 }}>
              <td style={{ ...cell, borderLeft: "none", textAlign: "right" }}>Total</td>
              <td style={num}>{money2(t.taxable)}</td>
              {showCS && <><td style={cell}></td><td style={num}>{money2(t.cgst)}</td><td style={cell}></td><td style={num}>{money2(t.sgst)}</td></>}
              {showI && <><td style={cell}></td><td style={num}>{money2(t.igst)}</td></>}
              <td style={{ ...num, borderRight: "none" }}>{money2(t.tax)}</td>
            </tr>
          </tbody>
        </table>

        <div style={{ padding: "3px 5px", borderBottom: B }}>
          <span style={lbl}>Tax Amount (in words) : </span>
          <span style={{ fontWeight: 700 }}>{inrWords(t.tax)}</span>
        </div>

        <table style={{ width: "100%", borderCollapse: "collapse", tableLayout: "fixed" }}>
          <tbody>
            <tr>
              <td style={{ width: "50%", verticalAlign: "top", padding: "3px 5px", borderRight: B }}>
                <div style={{ fontWeight: 700, textDecoration: "underline" }}>Declaration</div>
                <div style={{ whiteSpace: "pre-line", minHeight: 40 }}>{inv.declaration}</div>
              </td>
              <td style={{ width: "50%", verticalAlign: "top", padding: "3px 5px" }}>
                <div style={{ fontWeight: 700 }}>Company's Bank Details</div>
                <div>Bank Name : <b>{company?.bankName || ""}</b></div>
                <div>A/c No. : <b>{company?.bankAccount || ""}</b></div>
                <div>Branch & IFS Code : <b>{company?.bankBranchIfsc || ""}</b></div>
              </td>
            </tr>
            <tr>
              <td style={{ borderTop: B, borderRight: B, padding: "3px 5px", height: 54, verticalAlign: "bottom" }}>
                <div style={lbl}>Customer's Seal and Signature</div>
              </td>
              <td style={{ borderTop: B, padding: "3px 5px", textAlign: "right", verticalAlign: "top" }}>
                <div style={{ fontWeight: 700 }}>for {company?.name || "Company"}</div>
                <div style={{ height: 34 }}></div>
                <div>Authorised Signatory</div>
              </td>
            </tr>
          </tbody>
        </table>
      </div>
      <div style={{ textAlign: "center", fontSize: 9, marginTop: 4 }}>This is a Computer Generated Invoice</div>
    </div>
  );
}

function InvoiceSection({ order, updateOrder, company, partyRegistrations = [], cadParts = [], setPrintContent, setPrintTitle }) {
  const clients = (partyRegistrations || []).filter((p) => p.partyType === "Client" && p.name);
  const inv = { ...blankInvoice(order, partyRegistrations), ...(order.invoice || {}) };
  inv.buyer = { ...blankInvoice(order, partyRegistrations).buyer, ...(order.invoice?.buyer || {}) };
  inv.consignee = { ...blankInvoice(order).consignee, ...(order.invoice?.consignee || {}) };
  const patch = (p) => updateOrder({ invoice: { ...(order.invoice || {}), ...p } });
  const patchParty = (key, p) => patch({ [key]: { ...inv[key], ...p } });
  const totals = invoiceTotals(inv);
  const setItems = (items) => patch({ items });
  const updItem = (id, p) => setItems(inv.items.map((i) => (i.id === id ? { ...i, ...p } : i)));
  const addItem = (extra = {}) => setItems([...(inv.items || []), { id: uid(), description: "", hsn: "", qty: 1, unit: "Nos", rate: "", ...extra }]);
  const small = `${inputCls} w-full mt-1`;
  const dateField = (label, key) => (
    <label className="text-xs text-neutral-500 block">{label}
      <DateInput className={small} value={inv[key] || ""} onChange={(e) => patch({ [key]: e.target.value })} />
    </label>
  );
  const textField = (label, key, ph) => (
    <label className="text-xs text-neutral-500 block">{label}
      <input className={small} value={inv[key] || ""} placeholder={ph || ""} onChange={(e) => patch({ [key]: e.target.value })} />
    </label>
  );
  const partyForm = (title, key, pickable) => {
    const p = inv[key];
    return (
      <div className="border border-neutral-200 rounded-lg p-3 space-y-2">
        <div className="text-xs font-semibold text-neutral-700">{title}</div>
        {pickable && (
          <select
            className={`${inputCls} w-full`}
            value=""
            onChange={(e) => {
              const r = clients.find((c) => c.name === e.target.value);
              if (r) patchParty(key, { name: r.name, address: r.address || "", gstin: r.gstin || "" });
            }}
          >
            <option value="">&#x2014; pick from Client Registration &#x2014;</option>
            {clients.map((c) => <option key={c.id || c.name} value={c.name}>{c.name}</option>)}
          </select>
        )}
        <input className={`${inputCls} w-full`} placeholder="Name" value={p.name} onChange={(e) => patchParty(key, { name: e.target.value })} />
        <textarea className={`${inputCls} w-full`} rows={3} placeholder="Address" value={p.address} onChange={(e) => patchParty(key, { address: e.target.value })} />
        <input className={`${inputCls} w-full`} placeholder="GSTIN/UIN" maxLength={15} value={p.gstin} onChange={(e) => patchParty(key, { gstin: formatGSTINStrict(e.target.value) })} />
        <div className="grid grid-cols-3 gap-2">
          <select className={`${inputCls} col-span-2`} value={p.state} onChange={(e) => patchParty(key, { state: e.target.value })}>
            <option value="">&#x2014; State &#x2014;</option>
            {INDIAN_STATES.map((s) => <option key={s} value={s}>{s}</option>)}
          </select>
          <input className={inputCls} placeholder="Code" maxLength={2} value={p.stateCode} onChange={(e) => patchParty(key, { stateCode: e.target.value.replace(/\D/g, "") })} />
        </div>
      </div>
    );
  };

  return (
    <div className="bg-white border border-neutral-200 rounded-xl p-4 space-y-4">
      <div className="flex justify-between items-center flex-wrap gap-2">
        <div>
          <div className="text-sm font-semibold text-neutral-700">Invoice</div>
          <p className="text-[11px] text-neutral-400">Tax invoice for this project &#x2014; prints on one A4 page.</p>
        </div>
        <button
          onClick={() => {
            setPrintTitle(`${order.name}-Invoice${inv.invoiceNo ? "-" + inv.invoiceNo.replace(/[^\w-]+/g, "_") : ""}`);
            setPrintContent(<InvoicePrintLayout order={order} inv={inv} company={company} totals={totals} />);
          }}
          className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-lg transition"
        >
          <Printer size={16} /> Download Invoice PDF
        </button>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
        {textField("Invoice No.", "invoiceNo", `e.g. INV/${order.name || "001"}`)}
        {dateField("Invoice Date", "date")}
        {textField("e-Way Bill No.", "eWayBillNo")}
        {textField("Buyer's Order No.", "buyerOrderNo")}
        {dateField("Buyer's Order Date", "buyerOrderDate")}
        {textField("Mode/Terms of Payment", "paymentTerms", "e.g. 30 days")}
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
        {partyForm("Buyer (Bill to)", "buyer", true)}
        <div className="space-y-2">
          <label className="flex items-center gap-2 text-xs text-neutral-600">
            <input type="checkbox" checked={!!inv.sameAsBuyer} onChange={(e) => patch({ sameAsBuyer: e.target.checked })} />
            Ship to (Consignee) is the same as Buyer
          </label>
          {!inv.sameAsBuyer && partyForm("Consignee (Ship to)", "consignee", true)}
        </div>
      </div>

      <details className="border border-neutral-200 rounded-lg p-3">
        <summary className="text-xs font-semibold text-neutral-700 cursor-pointer">Dispatch details (optional)</summary>
        <div className="grid grid-cols-1 md:grid-cols-3 gap-3 mt-3">
          {textField("Delivery Note", "deliveryNote")}
          {dateField("Delivery Note Date", "deliveryNoteDate")}
          {textField("Reference No. & Date", "referenceNo")}
          {textField("Other References", "otherReferences")}
          {textField("Dispatch Doc No.", "dispatchDocNo")}
          {textField("Dispatched through", "dispatchedThrough")}
          {textField("Destination", "destination")}
          {textField("Bill of Lading/LR-RR No.", "lrNo")}
          {textField("Motor Vehicle No.", "vehicleNo")}
          <label className="text-xs text-neutral-500 block md:col-span-3">Terms of Delivery
            <textarea className={small} rows={2} value={inv.deliveryTerms || ""} onChange={(e) => patch({ deliveryTerms: e.target.value })} />
          </label>
        </div>
      </details>

      <div>
        <div className="flex justify-between items-center mb-1.5 flex-wrap gap-2">
          <div className="text-xs font-semibold text-neutral-700">Items</div>
          <div className="flex gap-2 text-xs">
            <button className="text-red-600 hover:underline" onClick={() => addItem({ description: order.projectName || order.name, rate: order.value || "" })}>Fill from project</button>
            {cadParts.length > 0 && (
              <button className="text-red-600 hover:underline" onClick={() => setItems([...(inv.items || []), ...cadParts.filter((p) => p.partId).map((p) => ({ id: uid(), description: p.partId, hsn: "", qty: 1, unit: "Nos", rate: "" }))])}>Fill from CAD parts</button>
            )}
            <button className="text-red-600 hover:underline" onClick={() => addItem()}>+ Add item</button>
          </div>
        </div>
        {(inv.items || []).length === 0 ? (
          <p className="text-[11px] text-neutral-400">No items yet &#x2014; use &#x201C;Fill from project&#x201D; or &#x201C;+ Add item&#x201D;.</p>
        ) : (
          <div className="border border-neutral-200 rounded-lg overflow-x-auto">
            <table className="w-full text-xs">
              <thead className="bg-neutral-50 text-neutral-500">
                <tr>
                  <th className="px-2 py-1.5 text-left">Description of Goods</th>
                  <th className="px-2 py-1.5 text-left w-24">HSN/SAC</th>
                  <th className="px-2 py-1.5 text-right w-20">Qty</th>
                  <th className="px-2 py-1.5 text-left w-16">Unit</th>
                  <th className="px-2 py-1.5 text-right w-28">Rate (&#x20B9;)</th>
                  <th className="px-2 py-1.5 text-right w-28">Amount</th>
                  <th className="w-8"></th>
                </tr>
              </thead>
              <tbody>
                {totals.items.map((it) => (
                  <tr key={it.id} className="border-t border-neutral-100">
                    <td className="px-1.5 py-1"><input className={`${inputCls} w-full px-2`} value={it.description} onChange={(e) => updItem(it.id, { description: e.target.value })} /></td>
                    <td className="px-1.5 py-1"><input className={`${inputCls} w-full px-2`} value={it.hsn || ""} onChange={(e) => updItem(it.id, { hsn: e.target.value })} /></td>
                    <td className="px-1.5 py-1"><input type="number" className={`${inputCls} w-full px-2 text-right`} value={it.qty} onChange={(e) => updItem(it.id, { qty: e.target.value })} /></td>
                    <td className="px-1.5 py-1"><input className={`${inputCls} w-full px-2`} value={it.unit || ""} onChange={(e) => updItem(it.id, { unit: e.target.value })} /></td>
                    <td className="px-1.5 py-1"><input type="number" className={`${inputCls} w-full px-2 text-right`} value={it.rate} onChange={(e) => updItem(it.id, { rate: e.target.value })} /></td>
                    <td className="px-2 py-1 text-right font-medium">{money2(it.amount)}</td>
                    <td className="px-1"><button className="text-neutral-400 hover:text-red-600" onClick={() => setItems(inv.items.filter((x) => x.id !== it.id))}><Trash2 size={13} /></button></td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        <div className="space-y-2">
          <label className="text-xs text-neutral-500 block">GST type
            <select className={small} value={inv.gstType} onChange={(e) => patch({ gstType: e.target.value })}>
              <option value="cgst_sgst">CGST + SGST</option>
              <option value="igst">IGST</option>
              <option value="none">No GST</option>
            </select>
          </label>
          {inv.gstType === "cgst_sgst" && (
            <div className="grid grid-cols-2 gap-2">
              <label className="text-xs text-neutral-500 block">CGST %<input type="number" className={small} value={inv.cgstRate} onChange={(e) => patch({ cgstRate: e.target.value })} /></label>
              <label className="text-xs text-neutral-500 block">SGST %<input type="number" className={small} value={inv.sgstRate} onChange={(e) => patch({ sgstRate: e.target.value })} /></label>
            </div>
          )}
          {inv.gstType === "igst" && (
            <label className="text-xs text-neutral-500 block">IGST %<input type="number" className={small} value={inv.igstRate} onChange={(e) => patch({ igstRate: e.target.value })} /></label>
          )}
          <label className="text-xs text-neutral-500 block">Declaration
            <textarea className={small} rows={3} value={inv.declaration} onChange={(e) => patch({ declaration: e.target.value })} />
          </label>
        </div>
        <div className="bg-neutral-50 border border-neutral-200 rounded-lg p-3 text-xs space-y-1 self-start">
          <div className="flex justify-between"><span className="text-neutral-500">Taxable value</span><span>{money2(totals.taxable)}</span></div>
          {totals.type === "cgst_sgst" && <div className="flex justify-between"><span className="text-neutral-500">CGST {totals.cr}%</span><span>{money2(totals.cgst)}</span></div>}
          {totals.type === "cgst_sgst" && <div className="flex justify-between"><span className="text-neutral-500">SGST {totals.sr}%</span><span>{money2(totals.sgst)}</span></div>}
          {totals.type === "igst" && <div className="flex justify-between"><span className="text-neutral-500">IGST {totals.ir}%</span><span>{money2(totals.igst)}</span></div>}
          <div className="flex justify-between font-bold text-sm border-t border-neutral-200 pt-1"><span>Invoice total</span><span>&#x20B9; {money2(totals.total)}</span></div>
          <div className="text-[11px] text-neutral-500 pt-1">{inrWords(totals.total)}</div>
        </div>
      </div>
      <p className="text-[11px] text-neutral-400">Bank details, State name &amp; code are taken from Company Details in Employer Master Data.</p>
    </div>
  );
}

function ProjectTrackSheetTab({ orders, setOrders, inventory, setInventory, employees, machines = [], timelineTags = [], setTimelineTags = () => {}, materialRequests = [], setMaterialRequests = () => {}, setPrintContent, setPrintTitle, company, partyRegistrations = [] }) {
  const [selectedId, setSelectedId] = useState(orders[0]?.id || null);
  const [invoiceOpen, setInvoiceOpen] = useState(false);
  const selected = orders.find((o) => o.id === selectedId) || null;

  const updateOrder = (patch) => {
    setOrders((prev) => prev.map((o) => (o.id === selectedId ? { ...o, ...patch } : o)));
  };

  const flow = selected?.flow || {};
  const stageOf = (key) => flow[key] || {};
  const updateStage = (key, patch) => updateOrder({ flow: { ...flow, [key]: { ...(flow[key] || {}), ...patch } } });
  const cadParts = stageOf("cad").parts || [];
  const dupCad = duplicatePartIds(cadParts);
  const machineRows = stageOf("machining").machines || [];
  const cadTotal = cadParts.reduce((sum, x) => sum + Number(x.cost || 0), 0);
  const machineTotal = machineRows.reduce((sum, x) => sum + Number(x.cost || 0), 0);
  const [machPick, setMachPick] = useState({ machineId: "", hours: "", rate: "" });

  // ----- Purchase requests to Inventory (low stock / new purchase for this project) -----
  const BLANK_REQ = { type: "Low stock", name: "", qty: "", unit: "", priority: "Normal", neededBy: "", note: "" };
  const [reqForm, setReqForm] = useState(BLANK_REQ);
  const reqLots = inventory.filter((i) => (i.name || "").trim().toLowerCase() === reqForm.name.trim().toLowerCase() && reqForm.name.trim());
  const reqStock = reqLots.reduce((sum, i) => sum + Number(i.quantity || 0), 0);
  const reqReorder = reqLots.reduce((m, i) => Math.max(m, Number(i.reorderLevel || 0)), 0);
  const reqLow = reqLots.length > 0 && (reqStock <= 0 || (reqReorder > 0 && reqStock <= reqReorder));
  const projectRequests = (materialRequests || []).filter((r) => r.orderId === selectedId).sort((a, b) => String(b.requestedDate || "").localeCompare(String(a.requestedDate || "")));
  const raiseRequest = () => {
    if (!reqForm.name.trim() || !(Number(reqForm.qty) > 0)) return;
    const owner = employees.find((e) => e.id === (flow.materials || {}).ownerId);
    setMaterialRequests((prev) => [
      ...prev,
      {
        id: uid(),
        orderId: selected.id,
        orderName: selected.name,
        itemName: reqForm.name.trim(),
        qty: reqForm.qty,
        unit: reqForm.unit || reqLots[0]?.unit || "",
        type: reqForm.type,
        priority: reqForm.priority,
        neededBy: reqForm.neededBy,
        note: reqForm.note.trim(),
        requestedBy: owner ? owner.name : "",
        status: "Pending",
        requestedDate: todayISO(),
      },
    ]);
    setReqForm(BLANK_REQ);
  };

  const [prodForm, setProdForm] = useState({ itemId: "", qty: "" });
  const [empForm, setEmpForm] = useState({ employeeId: "", hours: "", shiftType: "GS", cost: "", date: todayISO() });

  // Materials offered in the dropdown: one line per material (SKU, or name + unit) with its
  // total stock across all purchase lots. Issuing uses the oldest lots first (FIFO).
  const materialOptions = (() => {
    const map = new Map();
    inventory.forEach((i) => {
      const q = Number(i.quantity || 0);
      if (q <= 0) return;
      const k = materialKey(i);
      const e = map.get(k) || { key: k, name: i.name, unit: i.unit, total: 0, lots: 0 };
      e.total = roundQty(e.total + q);
      e.lots += 1;
      map.set(k, e);
    });
    return [...map.values()].sort((a, b) => String(a.name).localeCompare(String(b.name)));
  })();
  const prodPlan = prodForm.itemId && Number(prodForm.qty) > 0
    ? fifoPlan(inventory, (i) => materialKey(i) === prodForm.itemId, prodForm.qty)
    : null;
  const prodPlanCost = prodPlan ? prodPlan.slices.reduce((sum, { lot, take }) => sum + take * Number(lot.unitCost || 0), 0) : 0;

  const addProduct = () => {
    if (!prodForm.itemId || !(Number(prodForm.qty) > 0)) return;
    const plan = fifoPlan(inventory, (i) => materialKey(i) === prodForm.itemId, prodForm.qty);
    if (plan.slices.length === 0 || plan.shortfall > 0) return; // not enough stock - the warning under the form explains why
    // One allocation line per lot used, so each keeps that lot's own unit cost and purchase date.
    const entries = plan.slices.map(({ lot, take }) => ({
      id: uid(),
      itemId: lot.id,
      itemName: lot.name,
      sku: lot.sku || "",
      qty: String(take),
      unit: lot.unit,
      unitCost: lot.unitCost,
      cost: take * Number(lot.unitCost || 0),
      date: todayISO(),
      lotDate: lot.lastTxnDate || "",
    }));
    updateOrder({ productAllocations: [...(selected.productAllocations || []), ...entries] });
    // Deduct from the lots so stock on hand stays accurate. These lines also appear in
    // Inventory - Issue (with this project's ID) straight away.
    setInventory((prev) =>
      prev.map((i) => {
        const hit = plan.slices.find((x) => x.lot.id === i.id);
        return hit ? { ...i, quantity: String(roundQty(Number(i.quantity || 0) - hit.take)) } : i;
      })
    );
    setProdForm({ itemId: "", qty: "" });
  };
  const removeProduct = (id) => {
    const entry = productAllocations.find((e) => e.id === id);
    updateOrder({ productAllocations: productAllocations.filter((e) => e.id !== id) });
    // Undoing a consumption should give the stock back, not leave it deducted.
    if (entry) {
      setInventory((prev) =>
        prev.map((i) => (i.id === entry.itemId ? { ...i, quantity: String(roundQty(Number(i.quantity || 0) + Number(entry.qty || 0))) } : i))
      );
    }
  };

  const addEmployeeEntry = () => {
    const emp = employees.find((e) => e.id === empForm.employeeId);
    if (!emp || !empForm.cost) return;
    const entry = {
      id: uid(),
      employeeId: emp.id,
      employeeName: emp.name,
      hours: empForm.hours,
      shiftType: empForm.shiftType,
      cost: empForm.cost,
      date: empForm.date,
    };
    updateOrder({ employeeEntries: [...(selected.employeeEntries || []), entry] });
    setEmpForm({ employeeId: "", hours: "", shiftType: "GS", cost: "", date: todayISO() });
  };
  const removeEmployeeEntry = (id) => {
    updateOrder({ employeeEntries: (selected.employeeEntries || []).filter((e) => e.id !== id) });
  };

  if (orders.length === 0) {
    return (
      <div className="space-y-4">
        <h2 className="font-bold text-lg text-neutral-900">Project Track Sheet</h2>
        <div className="bg-white border border-neutral-200 rounded-2xl p-8 text-center">
          <p className="text-sm text-neutral-500">No projects yet &#x2014; add one in Orders / Projects first, then come back here to track its costs.</p>
        </div>
      </div>
    );
  }

  const productAllocations = selected?.productAllocations || [];
  const employeeEntries = selected?.employeeEntries || [];
  const productCost = productAllocations.reduce((s, e) => s + Number(e.cost || 0), 0);
  const laborCost = employeeEntries.reduce((s, e) => s + Number(e.cost || 0), 0);
  // Legacy entries saved before OT/GS tracking existed default to General Shift,
  // so old data keeps totaling correctly with no migration needed.
  const gsEntries = employeeEntries.filter((e) => (e.shiftType || "GS") === "GS");
  const otEntries = employeeEntries.filter((e) => e.shiftType === "OT");
  const gsHours = gsEntries.reduce((s, e) => s + Number(e.hours || 0), 0);
  const gsCost = gsEntries.reduce((s, e) => s + Number(e.cost || 0), 0);
  const otHours = otEntries.reduce((s, e) => s + Number(e.hours || 0), 0);
  const otCost = otEntries.reduce((s, e) => s + Number(e.cost || 0), 0);
  const totalCost = productCost + laborCost;
  const grossWorth = Number(selected?.value || 0);
  const gstMode = selected?.gstMode || "CGST_SGST";
  const taxAmount = Math.round(grossWorth * 0.18);
  const cgst = Math.round(grossWorth * 0.09);
  const sgst = taxAmount - cgst;
  const netProfit = grossWorth - totalCost - taxAmount;
  const marginPct = grossWorth ? ((netProfit / grossWorth) * 100).toFixed(1) : "0.0";

  return (
    <div className="space-y-4">
      <div className="flex justify-between items-center flex-wrap gap-3">
        <h2 className="font-bold text-lg text-neutral-900">Project Track Sheet</h2>
        <div className="flex items-center gap-2">
          <button
            onClick={() => setInvoiceOpen(true)}
            className="inline-flex items-center gap-1.5 bg-red-600 hover:bg-red-700 text-white text-sm font-semibold px-4 py-2 rounded-lg transition"
          >
            <FileText size={16} /> Generate Invoice
          </button>
          <button
            onClick={() => {
              setPrintTitle(`${selected.name}-Track-Sheet`);
              setPrintContent(
                <ProjectTrackSheetPrintLayout
                  order={selected}
                  productAllocations={productAllocations}
                  employeeEntries={employeeEntries}
                  productCost={productCost}
                  laborCost={laborCost}
                  totalCost={totalCost}
                  grossWorth={grossWorth}
                  gstMode={gstMode}
                  taxAmount={taxAmount}
                  cgst={cgst}
                  sgst={sgst}
                  netProfit={netProfit}
                  marginPct={marginPct}
                  flow={flow}
                  employees={employees}
                  company={company}
                />
              );
            }}
            className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-lg transition"
          >
            <Printer size={16} /> Download PDF
          </button>
        </div>
      </div>

      {/* 1 - Project ID (project list comes from Orders / Projects) */}
      <FlowCard number="1" title="Project ID" subtitle="Pick the project from Orders / Projects &#x2014; Project Name and Client fill in automatically.">
        <label className="text-xs text-neutral-500 block">Project ID
          <select className={`${inputCls} w-full mt-1`} value={selectedId || ""} onChange={(e) => setSelectedId(e.target.value)}>
            {orders.map((o) => (
              <option key={o.id} value={o.id}>{o.name}{o.client ? ` \u00B7 ${o.client}` : ""}</option>
            ))}
          </select>
        </label>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
          <label className="text-xs text-neutral-500 block">Project Name
            <div className={`${inputCls} w-full mt-1 bg-neutral-50 text-neutral-800`}>{selected.projectName || <span className="text-neutral-400">&#x2014; not set in Orders / Projects &#x2014;</span>}</div>
          </label>
          <label className="text-xs text-neutral-500 block">Client
            <div className={`${inputCls} w-full mt-1 bg-neutral-50 text-neutral-800`}>{selected.client || <span className="text-neutral-400">&#x2014;</span>}</div>
          </label>
        </div>
      </FlowCard>

      <div className="grid grid-cols-2 md:grid-cols-3 gap-3">
        <Card label="Gross Worth" value={fmt(grossWorth)} sub="Project order value" />
        <Card label="Material Cost" value={fmt(productCost)} tone={productCost ? "danger" : "good"} sub={`${productAllocations.length} product(s) used`} />
        <Card label="Labor Cost" value={fmt(laborCost)} tone={laborCost ? "danger" : "good"} sub={`${employeeEntries.length} entr${employeeEntries.length === 1 ? "y" : "ies"}`} />
        <Card label="Total Project Cost" value={fmt(totalCost)} tone={totalCost ? "danger" : "good"} sub="Material + Labor" />
        <Card label="Tax (18%)" value={fmt(taxAmount)} sub={gstMode === "CGST_SGST" ? `CGST ${fmt(cgst)} + SGST ${fmt(sgst)}` : `IGST ${fmt(taxAmount)}`} />
        <Card label="Net Profit" value={fmt(netProfit)} tone={netProfit >= 0 ? "good" : "danger"} sub={`Margin ${marginPct}% of gross worth`} />
      </div>

      <div className="bg-white border border-neutral-200 rounded-xl p-3 flex items-center gap-3">
        <span className="text-xs font-semibold text-neutral-500">GST type for this project:</span>
        <select
          className={`${inputCls} text-xs py-1.5 w-auto`}
          value={gstMode}
          onChange={(e) => updateOrder({ gstMode: e.target.value })}
        >
          <option value="CGST_SGST">CGST 9% + SGST 9% (Intra-state)</option>
          <option value="IGST">IGST 18% (Inter-state)</option>
        </select>
      </div>

      {/* 2 - Project Work flow */}
      <div className="flex items-center gap-2 pt-2">
        <span className="w-6 h-6 rounded-full bg-red-600 text-white text-xs font-bold flex items-center justify-center">2</span>
        <h3 className="font-bold text-neutral-900">Project Work flow</h3>
      </div>

      {/* A - CAD Design */}
      <FlowCard letter="A" title="CAD Design" subtitle="Part IDs with design hours and rate. Later stages pick these Part IDs up automatically.">
        <div className="space-y-2">
          <div className="grid grid-cols-12 gap-2 text-[11px] font-semibold text-neutral-400 uppercase px-1">
            <span className="col-span-4">Part ID</span><span className="col-span-2">Hrs</span><span className="col-span-2">Rate / Hr (&#x20B9;)</span><span className="col-span-3">Design Cost (&#x20B9;)</span><span className="col-span-1"></span>
          </div>
          {cadParts.map((x) => {
            const dup = dupCad.has(partKey(x.partId));
            return (
              <div key={x.id} className="grid grid-cols-12 gap-2 items-center">
                <div className="col-span-4">
                  <input className={`${inputCls} w-full ${dup ? "border-red-400 bg-red-50" : ""}`} placeholder="e.g. PA-001" value={x.partId || ""}
                    onChange={(e) => updateStage("cad", { parts: cadParts.map((r) => (r.id === x.id ? { ...r, partId: e.target.value } : r)) })} />
                  {dup && <span className="text-[10px] text-red-600">Duplicate Part ID</span>}
                </div>
                <input className={`${inputCls} col-span-2`} type="number" min="0" step="0.01" placeholder="Hrs" value={x.hours || ""}
                  onChange={(e) => updateStage("cad", { parts: cadParts.map((r) => (r.id === x.id ? { ...r, hours: e.target.value, cost: hoursRateCost(e.target.value, r.rate) } : r)) })} />
                <input className={`${inputCls} col-span-2`} type="number" min="0" step="0.01" placeholder="&#x20B9; / hr" value={x.rate || ""}
                  onChange={(e) => updateStage("cad", { parts: cadParts.map((r) => (r.id === x.id ? { ...r, rate: e.target.value, cost: hoursRateCost(r.hours, e.target.value) } : r)) })} />
                <div className={`${inputCls} col-span-3 bg-neutral-50 font-semibold text-neutral-800 flex items-center`}>{fmt(x.cost)}</div>
                <button onClick={() => updateStage("cad", { parts: cadParts.filter((r) => r.id !== x.id) })} className="col-span-1 text-neutral-300 hover:text-red-600 flex justify-center" title="Remove part"><Trash2 size={15} /></button>
              </div>
            );
          })}
          <div className="flex justify-between items-center">
            <button onClick={() => updateStage("cad", { parts: [...cadParts, { id: uid(), partId: "", hours: "", rate: "", cost: "" }] })} className="text-red-600 hover:text-red-700 text-xs font-semibold inline-flex items-center gap-1"><Plus size={14} /> Add part</button>
            <span className="text-sm">CAD design cost: <span className="font-bold">{fmt(cadTotal)}</span></span>
          </div>
        </div>
        <TimelineBlock rows={stageOf("cad").timeline} onChange={(rows) => updateStage("cad", { timeline: rows })} tags={timelineTags} setTags={setTimelineTags} />
        <StageApproval stage={stageOf("cad")} employees={employees} onChange={(patch) => updateStage("cad", patch)} />
      </FlowCard>

      {/* B - Machining */}
      <FlowCard letter="B" title="Machining" subtitle="Machines come from the machine list set up in the Quotation tab &#x2014; add or edit machines and rates there.">
        <div className="space-y-2">
          {machineRows.length > 0 && (
            <div className="border border-neutral-200 rounded-lg overflow-hidden">
              <table className="w-full text-sm">
                <thead className="bg-neutral-50 text-xs text-neutral-500 uppercase">
                  <tr><th className="px-3 py-2 text-left">Machine</th><th className="px-3 py-2 text-right">Hrs</th><th className="px-3 py-2 text-right">Rate / Hr</th><th className="px-3 py-2 text-right">Cost</th><th className="w-8"></th></tr>
                </thead>
                <tbody>
                  {machineRows.map((x) => (
                    <tr key={x.id} className="border-t border-neutral-100">
                      <td className="px-3 py-2 font-medium">{x.name}</td>
                      <td className="px-3 py-2 text-right">{x.hours}</td>
                      <td className="px-3 py-2 text-right">{fmt(x.rate)}</td>
                      <td className="px-3 py-2 text-right font-semibold">{fmt(x.cost)}</td>
                      <td className="px-2 text-right"><button onClick={() => updateStage("machining", { machines: machineRows.filter((r) => r.id !== x.id) })} className="text-neutral-300 hover:text-red-600"><Trash2 size={14} /></button></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          <div className="grid grid-cols-12 gap-2 items-end bg-neutral-50 border border-neutral-200 rounded-lg p-2">
            <select className={`${inputCls} col-span-5`} value={machPick.machineId}
              onChange={(e) => { const m = machines.find((x) => x.id === e.target.value); setMachPick({ ...machPick, machineId: e.target.value, rate: m && m.rate ? m.rate : machPick.rate }); }}>
              <option value="">&#x2014; select machine &#x2014;</option>
              {machines.map((m) => (<option key={m.id} value={m.id}>{m.name}</option>))}
            </select>
            <input className={`${inputCls} col-span-2`} type="number" min="0" step="0.01" placeholder="Hrs" value={machPick.hours} onChange={(e) => setMachPick({ ...machPick, hours: e.target.value })} />
            <input className={`${inputCls} col-span-2`} type="number" min="0" step="0.01" placeholder="&#x20B9; / hr" value={machPick.rate} onChange={(e) => setMachPick({ ...machPick, rate: e.target.value })} />
            <span className="col-span-2 text-xs text-neutral-500 pb-2">{machPick.hours && machPick.rate ? fmt(Number(machPick.hours) * Number(machPick.rate)) : "\u2014"}</span>
            <button
              disabled={!machPick.machineId || !(Number(machPick.hours) > 0)}
              onClick={() => {
                const m = machines.find((x) => x.id === machPick.machineId);
                if (!m) return;
                updateStage("machining", { machines: [...machineRows, { id: uid(), machineId: m.id, name: m.name, hours: machPick.hours, rate: machPick.rate, cost: hoursRateCost(machPick.hours, machPick.rate) }] });
                setMachPick({ machineId: "", hours: "", rate: "" });
              }}
              className="col-span-1 text-red-600 hover:text-red-700 disabled:opacity-30 flex justify-center pb-2" title="Add machine"><Plus size={18} /></button>
          </div>
          <div className="text-right text-sm">Machining cost: <span className="font-bold">{fmt(machineTotal)}</span></div>
        </div>
        <TimelineBlock rows={stageOf("machining").timeline} onChange={(rows) => updateStage("machining", { timeline: rows })} tags={timelineTags} setTags={setTimelineTags} />
        <StageApproval stage={stageOf("machining")} employees={employees} onChange={(patch) => updateStage("machining", patch)} />
      </FlowCard>

      {/* C - Materials (from Inventory, FIFO) */}
      <FlowCard letter="C" title="Materials" subtitle="Material list comes from Inventory; oldest stock is used first (FIFO).">
      <div className="bg-white border border-neutral-200 rounded-xl p-4">
        <div className="text-sm font-semibold text-neutral-700 mb-2">Products consumed (from Inventory)</div>
        {productAllocations.length > 0 && (
          <div className="border border-neutral-200 rounded-lg overflow-hidden mb-3">
            <table className="w-full text-xs">
              <thead className="bg-neutral-50 text-neutral-500">
                <tr>
                  <th className="text-left px-3 py-2">Product</th>
                  <th className="text-right px-3 py-2">Qty</th>
                  <th className="text-right px-3 py-2">Unit cost</th>
                  <th className="text-right px-3 py-2">Cost</th>
                  <th className="text-left px-3 py-2">Date</th>
                  <th className="text-left px-3 py-2">From purchase of</th>
                  <th className="px-3 py-2"></th>
                </tr>
              </thead>
              <tbody>
                {productAllocations.map((e) => (
                  <tr key={e.id} className="border-t border-neutral-100">
                    <td className="px-3 py-1.5">{e.itemName}</td>
                    <td className="px-3 py-1.5 text-right">{e.qty}{e.unit ? ` ${e.unit}` : ""}</td>
                    <td className="px-3 py-1.5 text-right">{fmt(e.unitCost)}</td>
                    <td className="px-3 py-1.5 text-right">{fmt(e.cost)}</td>
                    <td className="px-3 py-1.5">{formatDateDMY(e.date)}</td>
                    <td className="px-3 py-1.5">{e.lotDate ? formatDateDMY(e.lotDate) : "\u2014"}</td>
                    <td className="px-3 py-1.5 text-right">
                      <button onClick={() => { if (window.confirm("Remove this item allocation?")) removeProduct(e.id); }} className="text-neutral-400 hover:text-red-600">
                        <Trash2 size={13} />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
        <div className="grid grid-cols-12 gap-1.5 items-center bg-neutral-50 border border-neutral-200 rounded-lg p-2">
          <select
            className={`${inputCls} col-span-6 px-2`}
            value={prodForm.itemId}
            onChange={(e) => setProdForm({ ...prodForm, itemId: e.target.value })}
          >
            <option value="">&#x2014; select material from Inventory &#x2014;</option>
            {materialOptions.map((m) => (
              <option key={m.key} value={m.key}>{m.name} &#xB7; {m.total} {m.unit || "unit"} in stock{m.lots > 1 ? ` (${m.lots} purchases)` : ""}</option>
            ))}
          </select>
          <input
            className={`${inputCls} col-span-3 px-2`}
            type="number"
            placeholder="Qty used"
            value={prodForm.qty}
            onChange={(e) => setProdForm({ ...prodForm, qty: e.target.value })}
          />
          <div className="col-span-2 text-xs text-neutral-500 px-1">
            {prodPlan && prodPlan.shortfall === 0 ? fmt(prodPlanCost) : "\u2014"}
          </div>
          <button onClick={addProduct} className="col-span-1 text-red-600 hover:text-red-700 flex justify-center">
            <Plus size={16} />
          </button>
        </div>
        {prodPlan && prodPlan.shortfall > 0 && (
          <p className="text-[11px] text-red-600 mt-1.5 font-semibold">
            &#x26A0; Only {roundQty(Number(prodForm.qty) - prodPlan.shortfall)} in stock &#x2014; reduce the quantity or add the purchase in Inventory first.
          </p>
        )}
        {prodPlan && prodPlan.shortfall === 0 && prodPlan.slices.length > 0 && (
          <p className="text-[11px] text-neutral-500 mt-1.5">
            FIFO &#x2014; oldest stock first:{" "}
            {prodPlan.slices.map(({ lot, take }, i) => (
              <span key={lot.id}>{i > 0 ? " \u2192 " : ""}{take} {lot.unit || ""} from {lot.lastTxnDate ? formatDateDMY(lot.lastTxnDate) : "undated stock"} @ {fmt(lot.unitCost)}</span>
            ))}
          </p>
        )}
        {inventory.length === 0 && (
          <p className="text-[11px] text-neutral-400 mt-1.5">No inventory items yet &#x2014; add some in the Inventory tab first.</p>
        )}
      </div>


        {/* Purchase requests to Inventory */}
        <div className="bg-white border border-neutral-200 rounded-xl p-4 space-y-3">
          <div>
            <div className="text-sm font-semibold text-neutral-700">Purchase request to Inventory</div>
            <div className="text-[11px] text-neutral-400">Stock running low, or a new purchase is needed for this project? Raise it here &#x2014; the Inventory incharge sees it in the Inventory tab (red count on the tab) and tracks it through to purchase.</div>
          </div>
          <div className="grid grid-cols-12 gap-2 items-end">
            <label className="col-span-12 md:col-span-3 text-[11px] text-neutral-500">Reason
              <select className={`${inputCls} w-full`} value={reqForm.type} onChange={(e) => setReqForm({ ...reqForm, type: e.target.value })}>
                <option>Low stock</option>
                <option>New purchase</option>
              </select>
            </label>
            <label className="col-span-12 md:col-span-5 text-[11px] text-neutral-500">Material
              <input className={`${inputCls} w-full`} list="req-materials" placeholder="Pick from Inventory or type a new material" value={reqForm.name} onChange={(e) => setReqForm({ ...reqForm, name: e.target.value })} />
              <datalist id="req-materials">
                {[...new Set(inventory.map((i) => i.name).filter(Boolean))].map((n) => (<option key={n} value={n} />))}
              </datalist>
            </label>
            <label className="col-span-6 md:col-span-2 text-[11px] text-neutral-500">Qty needed
              <input className={`${inputCls} w-full`} type="number" min="0" value={reqForm.qty} onChange={(e) => setReqForm({ ...reqForm, qty: e.target.value })} />
            </label>
            <label className="col-span-6 md:col-span-2 text-[11px] text-neutral-500">Unit
              <input className={`${inputCls} w-full`} placeholder={reqLots[0]?.unit || "e.g. Kgs"} value={reqForm.unit} onChange={(e) => setReqForm({ ...reqForm, unit: e.target.value })} />
            </label>
            <label className="col-span-6 md:col-span-3 text-[11px] text-neutral-500">Priority
              <select className={`${inputCls} w-full`} value={reqForm.priority} onChange={(e) => setReqForm({ ...reqForm, priority: e.target.value })}>
                <option>Normal</option>
                <option>Urgent</option>
              </select>
            </label>
            <label className="col-span-6 md:col-span-3 text-[11px] text-neutral-500">Needed by
              <DateInput className={`${inputCls} w-full`} value={reqForm.neededBy} onChange={(e) => setReqForm({ ...reqForm, neededBy: e.target.value })} />
            </label>
            <label className="col-span-12 md:col-span-6 text-[11px] text-neutral-500">Note for Inventory
              <input className={`${inputCls} w-full`} placeholder="Optional &#x2014; grade, brand, vendor preference&#x2026;" value={reqForm.note} onChange={(e) => setReqForm({ ...reqForm, note: e.target.value })} />
            </label>
          </div>
          {reqLots.length > 0 && (
            <p className={`text-[11px] font-semibold ${reqLow ? "text-red-600" : "text-neutral-500"}`}>
              Current stock of {reqForm.name.trim()}: {roundQty(reqStock)} {reqLots[0].unit || ""}{reqLow ? " \u2014 LOW" : ""}{reqReorder > 0 ? ` (reorder level ${reqReorder})` : ""}
            </p>
          )}
          <div className="flex justify-end">
            <button onClick={raiseRequest} disabled={!reqForm.name.trim() || !(Number(reqForm.qty) > 0)}
              className="inline-flex items-center gap-1.5 bg-red-600 hover:bg-red-700 disabled:bg-neutral-300 text-white text-xs font-semibold px-3 py-2 rounded-lg">
              <Plus size={14} /> Send request to Inventory
            </button>
          </div>

          {projectRequests.length > 0 && (
            <div className="border border-neutral-200 rounded-lg overflow-hidden">
              <table className="w-full text-xs">
                <thead className="bg-neutral-50 text-neutral-500">
                  <tr>
                    <th className="text-left px-3 py-2">Material</th>
                    <th className="text-right px-3 py-2">Qty</th>
                    <th className="text-left px-3 py-2">Reason</th>
                    <th className="text-left px-3 py-2">Needed by</th>
                    <th className="text-left px-3 py-2">Requested</th>
                    <th className="text-left px-3 py-2">Status</th>
                    <th className="px-3 py-2"></th>
                  </tr>
                </thead>
                <tbody>
                  {projectRequests.map((r) => (
                    <tr key={r.id} className="border-t border-neutral-100">
                      <td className="px-3 py-1.5">{r.itemName}{r.priority === "Urgent" && <span className="ml-1 text-[10px] font-bold text-red-600">URGENT</span>}{r.note ? <div className="text-[10px] text-neutral-400">{r.note}</div> : null}</td>
                      <td className="px-3 py-1.5 text-right">{r.qty}{r.unit ? ` ${r.unit}` : ""}</td>
                      <td className="px-3 py-1.5">{r.type || "\u2014"}</td>
                      <td className="px-3 py-1.5">{r.neededBy ? formatDateDMY(r.neededBy) : "\u2014"}</td>
                      <td className="px-3 py-1.5">{r.requestedDate ? formatDateDMY(r.requestedDate) : "\u2014"}{r.requestedBy ? <div className="text-[10px] text-neutral-400">by {r.requestedBy}</div> : null}</td>
                      <td className="px-3 py-1.5">
                        <span className={`inline-block px-2 py-0.5 rounded-full font-semibold ${r.status === "Purchased" ? "bg-emerald-100 text-emerald-700" : r.status === "Ordered" ? "bg-sky-100 text-sky-700" : "bg-amber-100 text-amber-700"}`}>
                          {r.status === "Purchased" ? "Purchased \u2014 in stock" : r.status === "Ordered" ? "Ordered" : "Waiting for Inventory"}
                        </span>
                        {r.status === "Ordered" && r.orderedDate && <div className="text-[10px] text-neutral-400">on {formatDateDMY(r.orderedDate)}</div>}
                      </td>
                      <td className="px-3 py-1.5 text-right">
                        {r.status === "Pending" && (
                          <button onClick={() => { if (window.confirm("Cancel this purchase request?")) setMaterialRequests((prev) => prev.filter((x) => x.id !== r.id)); }} className="text-neutral-400 hover:text-red-600" title="Cancel request"><Trash2 size={13} /></button>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
        <StageApproval stage={stageOf("materials")} employees={employees} onChange={(patch) => updateStage("materials", patch)} />
      </FlowCard>

      {/* D - Assembly */}
      <FlowCard letter="D" title="Assembly" subtitle="Part IDs are taken from A. CAD Design.">
        <StageParts parts={cadParts} stage={stageOf("assembly")} onChange={(patch) => updateStage("assembly", patch)} />
        <TimelineBlock rows={stageOf("assembly").timeline} onChange={(rows) => updateStage("assembly", { timeline: rows })} tags={timelineTags} setTags={setTimelineTags} />
        <StageApproval stage={stageOf("assembly")} employees={employees} onChange={(patch) => updateStage("assembly", patch)} />
      </FlowCard>

      {/* E - Painting */}
      <FlowCard letter="E" title="Painting" subtitle="Part IDs are taken from A. CAD Design.">
        <StageParts parts={cadParts} stage={stageOf("painting")} onChange={(patch) => updateStage("painting", patch)} />
        <TimelineBlock rows={stageOf("painting").timeline} onChange={(rows) => updateStage("painting", { timeline: rows })} tags={timelineTags} setTags={setTimelineTags} />
        <StageApproval stage={stageOf("painting")} employees={employees} onChange={(patch) => updateStage("painting", patch)} />
      </FlowCard>

      {/* F - Quality Control */}
      <FlowCard letter="F" title="Quality Control" subtitle="Part IDs are taken from A. CAD Design.">
        <StageParts parts={cadParts} stage={stageOf("qc")} onChange={(patch) => updateStage("qc", patch)} />
        <TimelineBlock rows={stageOf("qc").timeline} onChange={(rows) => updateStage("qc", { timeline: rows })} tags={timelineTags} setTags={setTimelineTags} />
        <StageApproval stage={stageOf("qc")} employees={employees} onChange={(patch) => updateStage("qc", patch)} />
      </FlowCard>

      {/* G - Final Approval */}
      <FlowCard letter="G" title="Final Approval" subtitle="Part IDs are taken from A. CAD Design.">
        <StageParts parts={cadParts} stage={stageOf("finalApproval")} onChange={(patch) => updateStage("finalApproval", patch)} />
        <TimelineBlock rows={stageOf("finalApproval").timeline} onChange={(rows) => updateStage("finalApproval", { timeline: rows })} tags={timelineTags} setTags={setTimelineTags} />
        <StageApproval stage={stageOf("finalApproval")} employees={employees} onChange={(patch) => updateStage("finalApproval", patch)} />
      </FlowCard>

      {/* 3 - Delivery */}
      <FlowCard number="3" title="Delivery" subtitle="Part IDs are taken from A. CAD Design.">
        <StageParts parts={cadParts} stage={stageOf("delivery")} onChange={(patch) => updateStage("delivery", patch)} />
        <TimelineBlock rows={stageOf("delivery").timeline} onChange={(rows) => updateStage("delivery", { timeline: rows })} tags={timelineTags} setTags={setTimelineTags} />
        <StageApproval stage={stageOf("delivery")} employees={employees} onChange={(patch) => updateStage("delivery", patch)} />
      </FlowCard>

      {/* ---- Worker hours, from Employee Master Data ---- */}
      <div className="bg-white border border-neutral-200 rounded-xl p-4">
        <div className="text-sm font-semibold text-neutral-700 mb-2">Worker hours (from Employee Master Data)</div>

        {/* Overview: OT vs General Shift hours & cost, split apart so overtime
            spend is easy to spot rather than buried inside one labor total. */}
        <div className="grid grid-cols-2 md:grid-cols-4 gap-2 mb-3">
          <div className="bg-neutral-50 border border-neutral-200 rounded-lg p-2.5">
            <div className="text-[10px] font-semibold text-neutral-400 uppercase tracking-wide">GS Hours</div>
            <div className="text-sm font-bold text-neutral-800">{gsHours || 0}</div>
          </div>
          <div className="bg-neutral-50 border border-neutral-200 rounded-lg p-2.5">
            <div className="text-[10px] font-semibold text-neutral-400 uppercase tracking-wide">GS Cost</div>
            <div className="text-sm font-bold text-neutral-800">{fmt(gsCost)}</div>
          </div>
          <div className="bg-amber-50 border border-amber-200 rounded-lg p-2.5">
            <div className="text-[10px] font-semibold text-amber-600 uppercase tracking-wide">OT Hours</div>
            <div className="text-sm font-bold text-amber-700">{otHours || 0}</div>
          </div>
          <div className="bg-amber-50 border border-amber-200 rounded-lg p-2.5">
            <div className="text-[10px] font-semibold text-amber-600 uppercase tracking-wide">OT Cost</div>
            <div className="text-sm font-bold text-amber-700">{fmt(otCost)}</div>
          </div>
        </div>

        {employeeEntries.length > 0 && (
          <div className="border border-neutral-200 rounded-lg overflow-hidden mb-3">
            <table className="w-full text-xs">
              <thead className="bg-neutral-50 text-neutral-500">
                <tr>
                  <th className="text-left px-3 py-2">Employee</th>
                  <th className="text-right px-3 py-2">Hours</th>
                  <th className="text-left px-3 py-2">Type</th>
                  <th className="text-right px-3 py-2">Cost</th>
                  <th className="text-left px-3 py-2">Date</th>
                  <th className="px-3 py-2"></th>
                </tr>
              </thead>
              <tbody>
                {employeeEntries.map((e) => (
                  <tr key={e.id} className="border-t border-neutral-100">
                    <td className="px-3 py-1.5">{e.employeeName}</td>
                    <td className="px-3 py-1.5 text-right">{e.hours || "\u2014"}</td>
                    <td className="px-3 py-1.5">
                      <Pill tone={e.shiftType === "OT" ? "amber" : "gray"}>{e.shiftType === "OT" ? "OT" : "GS"}</Pill>
                    </td>
                    <td className="px-3 py-1.5 text-right">{fmt(e.cost)}</td>
                    <td className="px-3 py-1.5">{formatDateDMY(e.date)}</td>
                    <td className="px-3 py-1.5 text-right">
                      <button onClick={() => { if (window.confirm("Remove this employee entry?")) removeEmployeeEntry(e.id); }} className="text-neutral-400 hover:text-red-600">
                        <Trash2 size={13} />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
        <div className="grid grid-cols-12 gap-1.5 items-center bg-neutral-50 border border-neutral-200 rounded-lg p-2">
          <select
            className={`${inputCls} col-span-3 px-2`}
            value={empForm.employeeId}
            onChange={(e) => setEmpForm({ ...empForm, employeeId: e.target.value })}
          >
            <option value="">&#x2014; select employee &#x2014;</option>
            {employees.map((e) => (
              <option key={e.id} value={e.id}>{e.name}{e.role ? ` \u00B7 ${e.role}` : ""}</option>
            ))}
          </select>
          <input
            className={`${inputCls} col-span-2 px-2`}
            type="number"
            placeholder="Hours"
            value={empForm.hours}
            onChange={(e) => setEmpForm({ ...empForm, hours: e.target.value })}
          />
          <select
            className={`${inputCls} col-span-2 px-2`}
            value={empForm.shiftType}
            onChange={(e) => setEmpForm({ ...empForm, shiftType: e.target.value })}
          >
            <option value="GS">GS (General Shift)</option>
            <option value="OT">OT (Overtime)</option>
          </select>
          <input
            className={`${inputCls} col-span-2 px-2`}
            type="number"
            placeholder="&#x20B9; Cost"
            value={empForm.cost}
            onChange={(e) => setEmpForm({ ...empForm, cost: e.target.value })}
          />
          <DateInput
            className={`${inputCls} col-span-2 px-2`}
           
            value={empForm.date}
            onChange={(e) => setEmpForm({ ...empForm, date: e.target.value })}
          />
          <button onClick={addEmployeeEntry} className="col-span-1 text-red-600 hover:text-red-700 flex justify-center">
            <Plus size={16} />
          </button>
        </div>
        {employees.length === 0 && (
          <p className="text-[11px] text-neutral-400 mt-1.5">No employees added yet &#x2014; add some in Employee Master Data first.</p>
        )}
        <p className="text-[11px] text-neutral-400 mt-1.5">Cost is entered manually per employee for this project &#x2014; enter whatever portion of their pay applies here.</p>
      </div>

      {/* ---- Invoice (opens in a window to keep this page short) ---- */}
      {invoiceOpen && (
        <Modal title={`Tax Invoice \u2014 ${selected.name}`} onClose={() => setInvoiceOpen(false)} xl>
          <InvoiceSection order={selected} updateOrder={updateOrder} company={company} partyRegistrations={partyRegistrations} cadParts={cadParts} setPrintContent={setPrintContent} setPrintTitle={setPrintTitle} />
        </Modal>
      )}

    </div>
  );
}

function ProjectTrackSheetPrintLayout({ order, productAllocations, employeeEntries, productCost, laborCost, totalCost, grossWorth, gstMode, taxAmount, cgst, sgst, netProfit, marginPct, flow = {}, employees = [], company }) {
  const ownerName = (id) => employees.find((e) => e.id === id)?.name || "\u2014";
  const tlText = (rows) => (rows || []).map((t) => `${t.tag}: ${formatDateDMY(t.from)} \u2192 ${formatDateDMY(t.to)} (${dayLabel(daysInclusive(t.from, t.to))})`).join("  |  ") || "\u2014";
  return (
    <div style={{ fontFamily: "Arial, sans-serif", padding: 24 }}>
      <h1 style={{ fontSize: 20, marginBottom: 2 }}>{company?.name || "Company"}</h1>
      <p style={{ fontSize: 12, color: "#666", marginTop: 0 }}>{company?.address}</p>
      <h2 style={{ fontSize: 16, marginTop: 20 }}>Project Track Sheet &#x2014; {order.name}</h2>
      <p style={{ fontSize: 12, color: "#666" }}>
        {order.projectName ? `Project Name: ${order.projectName}` : ""}{order.projectName && order.client ? "  \u00B7  " : ""}{order.client ? `Client: ${order.client}` : ""}
      </p>

      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12, marginTop: 16 }}>
        <tbody>
          <tr><td style={{ padding: "4px 0" }}>Gross Worth</td><td style={{ textAlign: "right" }}>{fmt(grossWorth)}</td></tr>
          <tr><td style={{ padding: "4px 0" }}>Material Cost</td><td style={{ textAlign: "right" }}>{fmt(productCost)}</td></tr>
          <tr><td style={{ padding: "4px 0" }}>Labor Cost</td><td style={{ textAlign: "right" }}>{fmt(laborCost)}</td></tr>
          <tr><td style={{ padding: "4px 0", fontWeight: "bold" }}>Total Project Cost</td><td style={{ textAlign: "right", fontWeight: "bold" }}>{fmt(totalCost)}</td></tr>
          <tr>
            <td style={{ padding: "4px 0" }}>{gstMode === "CGST_SGST" ? "Tax (CGST 9% + SGST 9%)" : "Tax (IGST 18%)"}</td>
            <td style={{ textAlign: "right" }}>{fmt(taxAmount)}</td>
          </tr>
          <tr><td style={{ padding: "4px 0", fontWeight: "bold" }}>Net Profit</td><td style={{ textAlign: "right", fontWeight: "bold" }}>{fmt(netProfit)} ({marginPct}%)</td></tr>
        </tbody>
      </table>

      <h3 style={{ fontSize: 14, marginTop: 24 }}>Project Work flow</h3>
      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11 }}>
        <thead>
          <tr style={{ borderBottom: "1px solid #ccc" }}>
            <th style={{ textAlign: "left", padding: 4 }}>Stage</th>
            <th style={{ textAlign: "left", padding: 4 }}>Owner</th>
            <th style={{ textAlign: "left", padding: 4 }}>Status</th>
            <th style={{ textAlign: "left", padding: 4 }}>Timeline</th>
          </tr>
        </thead>
        <tbody>
          {FLOW_STAGES.map((st) => {
            const f = flow[st.key] || {};
            return (
              <tr key={st.key} style={{ borderBottom: "1px solid #eee", verticalAlign: "top" }}>
                <td style={{ padding: 4, fontWeight: "bold" }}>{st.letter ? `${st.letter}. ` : ""}{st.title}</td>
                <td style={{ padding: 4 }}>{ownerName(f.ownerId)}</td>
                <td style={{ padding: 4 }}>{f.status || "Pending"}{f.status === "Approved" && f.approvedOn ? ` (${formatDateDMY(f.approvedOn)})` : ""}</td>
                <td style={{ padding: 4 }}>{st.key === "materials" ? "\u2014" : tlText(f.timeline)}</td>
              </tr>
            );
          })}
        </tbody>
      </table>

      {(flow.cad?.parts || []).length > 0 && (<>
        <h3 style={{ fontSize: 14, marginTop: 24 }}>CAD Design</h3>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11 }}>
          <thead><tr style={{ borderBottom: "1px solid #ccc" }}><th style={{ textAlign: "left", padding: 4 }}>Part ID</th><th style={{ textAlign: "right", padding: 4 }}>Hrs</th><th style={{ textAlign: "right", padding: 4 }}>Rate / Hr</th><th style={{ textAlign: "right", padding: 4 }}>Design Cost</th></tr></thead>
          <tbody>
            {flow.cad.parts.map((x) => (<tr key={x.id} style={{ borderBottom: "1px solid #eee" }}><td style={{ padding: 4 }}>{x.partId || "\u2014"}</td><td style={{ padding: 4, textAlign: "right" }}>{x.hours || "\u2014"}</td><td style={{ padding: 4, textAlign: "right" }}>{x.rate ? fmt(x.rate) : "\u2014"}</td><td style={{ padding: 4, textAlign: "right" }}>{fmt(x.cost)}</td></tr>))}
          </tbody>
        </table>
      </>)}

      {(flow.machining?.machines || []).length > 0 && (<>
        <h3 style={{ fontSize: 14, marginTop: 24 }}>Machining</h3>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11 }}>
          <thead><tr style={{ borderBottom: "1px solid #ccc" }}><th style={{ textAlign: "left", padding: 4 }}>Machine</th><th style={{ textAlign: "right", padding: 4 }}>Hrs</th><th style={{ textAlign: "right", padding: 4 }}>Rate / Hr</th><th style={{ textAlign: "right", padding: 4 }}>Cost</th></tr></thead>
          <tbody>
            {flow.machining.machines.map((x) => (<tr key={x.id} style={{ borderBottom: "1px solid #eee" }}><td style={{ padding: 4 }}>{x.name}</td><td style={{ padding: 4, textAlign: "right" }}>{x.hours}</td><td style={{ padding: 4, textAlign: "right" }}>{fmt(x.rate)}</td><td style={{ padding: 4, textAlign: "right" }}>{fmt(x.cost)}</td></tr>))}
          </tbody>
        </table>
      </>)}

      <h3 style={{ fontSize: 14, marginTop: 24 }}>Products consumed</h3>
      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11 }}>
        <thead>
          <tr style={{ borderBottom: "1px solid #ccc" }}>
            <th style={{ textAlign: "left", padding: 4 }}>Product</th>
            <th style={{ textAlign: "right", padding: 4 }}>Qty</th>
            <th style={{ textAlign: "right", padding: 4 }}>Unit cost</th>
            <th style={{ textAlign: "right", padding: 4 }}>Cost</th>
            <th style={{ textAlign: "left", padding: 4 }}>Date</th>
          </tr>
        </thead>
        <tbody>
          {productAllocations.map((e) => (
            <tr key={e.id} style={{ borderBottom: "1px solid #eee" }}>
              <td style={{ padding: 4 }}>{e.itemName}</td>
              <td style={{ padding: 4, textAlign: "right" }}>{e.qty}{e.unit ? ` ${e.unit}` : ""}</td>
              <td style={{ padding: 4, textAlign: "right" }}>{fmt(e.unitCost)}</td>
              <td style={{ padding: 4, textAlign: "right" }}>{fmt(e.cost)}</td>
              <td style={{ padding: 4 }}>{formatDateDMY(e.date)}</td>
            </tr>
          ))}
        </tbody>
      </table>

      <h3 style={{ fontSize: 14, marginTop: 24 }}>Worker hours</h3>
      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11 }}>
        <thead>
          <tr style={{ borderBottom: "1px solid #ccc" }}>
            <th style={{ textAlign: "left", padding: 4 }}>Employee</th>
            <th style={{ textAlign: "right", padding: 4 }}>Hours</th>
            <th style={{ textAlign: "left", padding: 4 }}>Type</th>
            <th style={{ textAlign: "right", padding: 4 }}>Cost</th>
            <th style={{ textAlign: "left", padding: 4 }}>Date</th>
          </tr>
        </thead>
        <tbody>
          {employeeEntries.map((e) => (
            <tr key={e.id} style={{ borderBottom: "1px solid #eee" }}>
              <td style={{ padding: 4 }}>{e.employeeName}</td>
              <td style={{ padding: 4, textAlign: "right" }}>{e.hours || "\u2014"}</td>
              <td style={{ padding: 4 }}>{e.shiftType === "OT" ? "OT" : "GS"}</td>
              <td style={{ padding: 4, textAlign: "right" }}>{fmt(e.cost)}</td>
              <td style={{ padding: 4 }}>{formatDateDMY(e.date)}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

// ---------- VENDOR & CLIENT PAYMENTS ----------
// Indian financial year: April 1 - March 31
function currentFYRange() {
  const now = new Date();
  const y = now.getFullYear();
  const m = now.getMonth(); // 0 = Jan, 3 = Apr
  const startYear = m >= 3 ? y : y - 1;
  return {
    start: `${startYear}-04-01`,
    end: `${startYear + 1}-03-31`,
    label: `FY ${startYear}-${String(startYear + 1).slice(-2)} (Apr ${startYear} - Mar ${startYear + 1})`,
  };
}

// Reads a payment's installments, with a safe fallback for legacy records saved
// before installment tracking existed: a manually-marked "Paid" row is treated as
// one full installment already received, so old data keeps working with no migration.
function paymentInstallments(p) {
  if (Array.isArray(p.installments) && p.installments.length > 0) return p.installments;
  if (p.status === "Paid") {
    return [{ id: "legacy", amount: p.amount, status: "Received" }];
  }
  return [];
}
function paymentReceived(p) {
  return paymentInstallments(p)
    .filter((i) => i.status === "Received")
    .reduce((s, i) => s + Number(i.amount || 0), 0);
}
// Live status for a client invoice, derived from its installments + closing date -
// computed on every render (not stored) so it never goes stale, e.g. it flips to
// "Overdue" automatically once the closing date passes, even with no edits.
// Vendor payment status shown everywhere: an unpaid bill whose due date has passed counts as Overdue,
// even if its stored status is still "Pending". Paid always wins.
function vendorStatus(p) {
  if (p.status === "Paid") return "Paid";
  if (p.dueDate && p.dueDate < todayISO()) return "Overdue";
  return p.status;
}

// Vendor bills (payables) that are unpaid and due within `days` days, or already past due.
function vendorDueSoon(payments, days = 5) {
  const today = todayISO();
  return (payments || [])
    .filter((p) => p.partyType === "Vendor" && p.type !== "Receivable" && p.dueDate && p.status !== "Paid")
    .map((p) => ({ ...p, daysLeft: Math.ceil((new Date(p.dueDate) - new Date(today)) / 86400000) }))
    .filter((p) => p.daysLeft <= days)
    .sort((a, b) => a.daysLeft - b.daysLeft);
}

function clientPaymentStatus(p) {
  const total = Number(p.amount || 0);
  const received = paymentReceived(p);
  const isPastDue = p.dueDate && p.dueDate < todayISO();
  if (total > 0 && received >= total) return "Paid";
  if (received > 0) return isPastDue ? "Overdue" : "Partially Paid";
  return isPastDue ? "Overdue" : "Pending";
}

function PaymentsTab({ payments, setPayments, partyType, partyRegistrations, orders, company, setPrintContent, setPrintTitle, purchaseOrders = [], masters, setMasters = () => {} }) {
  const defaultType = partyType === "Vendor" ? "Payable" : "Receivable";
  const blank = { party: "", partyType, type: defaultType, poId: "", nonProject: false, purpose: "", amount: "", date: todayISO(), status: "Pending", reference: "", orderRef: "", dueDate: "", installments: [] };
  const partyRecords = partyRegistrations.filter((r) => r.partyType === partyType);
  const isClient = partyType === "Client";
  const [open, setOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [activeId, setActiveId] = useState(null);
  const [form, setForm] = useState(blank);
  const [query, setQuery] = useState("");
  const [managePurposes, setManagePurposes] = useState(false);
  const purposeList = (masters && masters.purposes) || DEFAULT_INVENTORY_MASTERS.purposes;
  // Purchase orders that don't have a payment record yet (or belong to the record being edited).
  const poChoices = purchaseOrders.filter((po) => !payments.some((p) => p.poId === po.id && p.id !== editingId));
  const pickPO = (poId) => {
    const po = purchaseOrders.find((x) => x.id === poId);
    if (!po) { setForm((f) => ({ ...f, poId: "" })); return; }
    setForm((f) => ({
      ...f,
      poId: po.id,
      party: po.vendorName || f.party,
      amount: poGrandTotal(po),
      date: po.date || f.date,
      reference: po.poNumber,
      ...(po.projectId ? { orderRef: po.projectId, nonProject: false, purpose: "" } : {}),
      poDetails: (po.items || []).filter((i) => i.description).map((i) => `${i.description} \u00D7 ${i.qty || 0} ${i.unit || ""}`.trim()).join("; "),
    }));
  };

  // Status shown/aggregated for a row: live-computed from installments for Client
  // Payments, or the plain manual field for Vendor Payments (unchanged behaviour).
  const displayStatus = (p) => (isClient ? clientPaymentStatus(p) : vendorStatus(p));

  const addInstallment = () => {
    setForm((f) => ({
      ...f,
      installments: [...(f.installments || []), { id: uid(), percent: "", amount: "", date: todayISO(), status: "Pending", reference: "" }],
    }));
  };
  const removeInstallment = (idx) => {
    setForm((f) => ({ ...f, installments: (f.installments || []).filter((_, i) => i !== idx) }));
  };
  const updateInstallment = (idx, field, value) => {
    setForm((f) => {
      const installments = [...(f.installments || [])];
      const inst = { ...installments[idx], [field]: value };
      const total = Number(f.amount || 0);
      // Keep % and - in sync with each other and with the invoice total, whichever
      // side the user is actually typing into.
      if (field === "percent" && total) {
        inst.amount = String(Math.round((Number(value || 0) / 100) * total));
      } else if (field === "amount" && total) {
        inst.percent = ((Number(value || 0) / total) * 100).toFixed(1);
      }
      installments[idx] = inst;
      return { ...f, installments };
    });
  };

  const formInstallments = form.installments || [];
  const formReceived = formInstallments.filter((i) => i.status === "Received").reduce((s, i) => s + Number(i.amount || 0), 0);
  const formAllocated = formInstallments.reduce((s, i) => s + Number(i.amount || 0), 0);
  const formBalance = Number(form.amount || 0) - formReceived;
  const formProgressPct = form.amount ? Math.min(100, Math.round((formReceived / Number(form.amount)) * 100)) : 0;
  const formOverAllocated = Number(form.amount || 0) > 0 && formAllocated > Number(form.amount) + 0.5;
  const formLiveStatus = clientPaymentStatus({ ...form, installments: formInstallments });

  // Client Payments: only show projects belonging to the client currently
  // selected (matches order.client). Vendor Payments has no such link in the
  // data - a vendor bill can relate to any project - so show every project,
  // letting the person pick whichever one this bill is actually for.
  const relevantOrders = isClient
    ? orders.filter((o) => !form.party || (o.client || "").trim().toLowerCase() === form.party.trim().toLowerCase())
    : orders;

  const filtered = payments.filter((p) => p.partyType === partyType);
  const q = query.trim().toLowerCase();
  const searchedPayments = q ? filtered.filter((p) => (p.party || "").toLowerCase().includes(q)) : filtered;

  const openAdd = () => { setForm(blank); setEditingId(null); setActiveId(uid()); setOpen(true); };
  const openEdit = (row) => { setForm({ ...blank, ...row }); setEditingId(row.id); setActiveId(row.id); setOpen(true); };

  const save = () => {
    if (!form.party || !form.amount) return;
    if (editingId) {
      setPayments(payments.map((p) => {
        if (p.id !== editingId) return p;
        const merged = { ...p, ...form, partyType, id: editingId };
        // Purchase-Order-owned fields can't be changed from here.
        if (p.poId && p.poId === form.poId) { merged.party = p.party; merged.amount = p.amount; merged.date = p.date; merged.reference = p.reference; }
        return merged;
      }));
    } else {
      setPayments([...payments, { id: activeId, ...form, partyType }]);
    }
    setForm(blank);
    setEditingId(null);
    setOpen(false);
  };

  const statusTone = { Paid: "green", Pending: "amber", Overdue: "red", "Partially Paid": "blue" };
  const label = partyType === "Vendor" ? "Vendor Payments" : "Client Payments";

  const fy = currentFYRange();
  const fyPayments = filtered.filter((p) => p.date >= fy.start && p.date <= fy.end);
  const fyTotal = fyPayments.reduce((s, p) => s + Number(p.amount || 0), 0);
  const fyOverdue = isClient
    ? fyPayments.filter((p) => displayStatus(p) === "Overdue").reduce((s, p) => s + (Number(p.amount || 0) - paymentReceived(p)), 0)
    : fyPayments.filter((p) => displayStatus(p) === "Overdue").reduce((s, p) => s + Number(p.amount), 0);
  const fyPending = isClient
    ? fyPayments.filter((p) => displayStatus(p) === "Pending").reduce((s, p) => s + Number(p.amount || 0), 0)
    : fyPayments.filter((p) => displayStatus(p) === "Pending").reduce((s, p) => s + Number(p.amount), 0);
  const fyPartial = isClient
    ? fyPayments.filter((p) => displayStatus(p) === "Partially Paid").reduce((s, p) => s + (Number(p.amount || 0) - paymentReceived(p)), 0)
    : 0;
  const fyPaid = isClient
    ? fyPayments.filter((p) => displayStatus(p) === "Paid").reduce((s, p) => s + paymentReceived(p), 0)
    : fyPayments.filter((p) => p.status === "Paid").reduce((s, p) => s + Number(p.amount), 0);

  const STATUS_ORDER = { Overdue: 0, "Partially Paid": 1, Pending: 2, Paid: 3 };
  const sortedPayments = [...searchedPayments].sort((a, b) => {
    const so = (STATUS_ORDER[displayStatus(a)] ?? 4) - (STATUS_ORDER[displayStatus(b)] ?? 4);
    if (so !== 0) return so;
    return a.date < b.date ? 1 : -1;
  });

  return (
    <div className="space-y-4">
      <div className="flex justify-between items-center flex-wrap gap-3">
        <h2 className="font-bold text-lg text-neutral-900">{label}</h2>
        <div className="flex gap-2 items-center flex-wrap">
          <div className="relative">
            <Search size={15} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-neutral-400" />
            <input
              className={`${inputCls} pl-8 w-48`}
              placeholder={`Search ${partyType.toLowerCase()} name\u2026`}
              value={query}
              onChange={(e) => setQuery(e.target.value)}
            />
          </div>
          <button
            onClick={() => {
              setPrintTitle(`${partyType}-Payments-Register`);
              setPrintContent(
                <PaymentsPrintLayout
                  rows={sortedPayments}
                  partyType={partyType}
                  isClient={isClient}
                  displayStatus={displayStatus}
                  company={company}
                />
              );
            }}
            className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-lg transition"
          >
            <Printer size={16} /> Download PDF
          </button>
          <AddButton onClick={openAdd} text="Add payment" />
        </div>
      </div>
      {!isClient && <VendorDueAlertInline payments={payments} />}
      <div className={`grid grid-cols-2 gap-4 ${isClient ? "md:grid-cols-5" : "md:grid-cols-4"}`}>
        <Card label={fy.label} value={fmt(fyTotal)} sub={`Total ${partyType.toLowerCase()} this FY`} />
        <Card label="Overdue" value={fmt(fyOverdue)} tone={fyOverdue ? "danger" : "good"} sub={`${fyPayments.filter((p) => displayStatus(p) === "Overdue").length} record(s)`} />
        {isClient && (
          <Card label="Partially Paid" value={fmt(fyPartial)} tone={fyPartial ? "default" : "good"} sub={`${fyPayments.filter((p) => displayStatus(p) === "Partially Paid").length} record(s) \u00B7 balance due`} />
        )}
        <Card label="Pending" value={fmt(fyPending)} sub={`${fyPayments.filter((p) => displayStatus(p) === "Pending").length} record(s)`} />
        <Card label="Paid" value={fmt(fyPaid)} tone="good" sub={`${fyPayments.filter((p) => displayStatus(p) === "Paid").length} record(s)${isClient ? " \u00B7 amount received" : ""}`} />
      </div>
      <Table
        emptyMsg={q ? `No ${partyType.toLowerCase()} records match "${query}".` : `No ${partyType.toLowerCase()} payment records yet.`}
        columns={[
          { key: "party", label: "Party" },
          ...(!isClient ? [{ key: "poNo", label: "PO No.", render: (r) => (r.poId ? <span className="font-semibold text-neutral-800">{r.reference}</span> : "\u2014") }] : []),
          { key: "orderRef", label: "Project", render: (r) => r.orderRef || (r.purpose ? <span className="text-neutral-500">{r.purpose} <span className="text-[10px]">(non-project)</span></span> : "\u2014") },
          { key: "type", label: "Payable / Receivable" },
          { key: "amount", label: "Invoice Amount", render: (r) => fmt(r.amount) },
          ...(isClient
            ? [
                { key: "received", label: "Received", render: (r) => fmt(paymentReceived(r)) },
                { key: "balance", label: "Balance", render: (r) => fmt(Number(r.amount || 0) - paymentReceived(r)) },
              ]
            : []),
          { key: "date", label: "Date" },
          { key: "dueDate", label: "Invoice due", render: (r) => formatDateDMY(r.dueDate) },
          { key: "status", label: "Status", render: (r) => <Pill tone={statusTone[displayStatus(r)]}>{displayStatus(r)}</Pill> },
          { key: "reference", label: "Reference" },
          ...(!isClient ? [{ key: "poDetails", label: "PO details", render: (r) => (r.poDetails ? <span className="text-xs text-neutral-500 line-clamp-2" title={r.poDetails}>{r.poDetails}</span> : "\u2014") }] : []),
        ]}
        rows={sortedPayments}
        onDelete={(id) => {
          const row = payments.find((p) => p.id === id);
          if (row?.poId) { window.alert("This record comes from a Purchase Order. Delete the Purchase Order to remove it."); return; }
          setPayments(payments.filter((p) => p.id !== id));
        }}
        onEdit={openEdit}
      />
      {managePurposes && (
        <ManageListModal
          title="Manage purchase purposes"
          items={purposeList}
          onChange={(list, close) => { if (close) setManagePurposes(false); else setMasters({ ...(masters || DEFAULT_INVENTORY_MASTERS), purposes: list }); }}
        />
      )}
      {open && (
        <Modal title={editingId ? "Edit payment record" : "Add payment record"} onClose={() => setOpen(false)}>
          <div className="grid grid-cols-2 gap-3">
            {!isClient && (
              <div className="col-span-2">
                <Field label="PO No.">
                  <select className={inputCls} value={form.poId || ""} onChange={(e) => pickPO(e.target.value)}>
                    <option value="">&#x2014; Not linked to a Purchase Order (enter manually) &#x2014;</option>
                    {poChoices.map((po) => (
                      <option key={po.id} value={po.id}>PO No: {po.poNumber} &#xB7; {po.vendorName || "no vendor"} &#xB7; {fmt(poGrandTotal(po))}</option>
                    ))}
                  </select>
                  {form.poId ? (
                    <span className="text-[11px] text-neutral-400">Vendor, amount, date and reference follow the Purchase Order &#x2014; edit them in Purchase Orders.</span>
                  ) : poChoices.length === 0 ? (
                    <span className="text-[11px] text-neutral-400">Every Purchase Order is already listed in Vendor Payments automatically. Use manual entry for anything else.</span>
                  ) : null}
                </Field>
              </div>
            )}
            {!isClient && form.poId ? (
              <Field label="Vendor name">
                <div className={`${inputCls} bg-neutral-50 text-neutral-800`}>{form.party || "\u2014"}</div>
              </Field>
            ) : (
              <PartyPicker
                key={(editingId || activeId) + String(!!form.poId)}
                label={`${partyType} name`}
                value={form.party}
                onChange={(v) => setForm({ ...form, party: v })}
                records={partyRecords}
                registry={isClient ? "Client Registration" : "Vendor Registration"}
              />
            )}
            {isClient && (
              <Field label="Payable / Receivable">
                <select className={inputCls} value={form.type} onChange={(e) => setForm({ ...form, type: e.target.value })}>
                  <option>Payable</option>
                  <option>Receivable</option>
                </select>
              </Field>
            )}
            <Field label="Project / Order">
              <select
                className={inputCls}
                value={form.nonProject ? "__np__" : form.orderRef}
                onChange={(e) => {
                  const val = e.target.value;
                  if (val === "__np__") { setForm((f) => ({ ...f, nonProject: true, orderRef: "" })); return; }
                  const matched = orders.find((o) => o.name === val);
                  setForm((f) => ({
                    ...f,
                    nonProject: false,
                    purpose: "",
                    orderRef: val,
                    // Only auto-fill the amount for Client Payments - a project's
                    // order value is what the client owes you, which has no
                    // bearing on what you separately owe a vendor for it.
                    amount: isClient && matched ? matched.value : f.amount,
                  }));
                }}
              >
                <option value="">&#x2014; none / manual amount &#x2014;</option>
                {!isClient && <option value="__np__">Not linked to a project (consumables, office&#x2026;)</option>}
                {relevantOrders.map((o) => (
                  <option key={o.id} value={o.name}>{o.name} &#xB7; {fmt(o.value)}</option>
                ))}
              </select>
              {isClient && relevantOrders.length === 0 && (
                <span className="text-[11px] text-neutral-400">
                  No projects found for this client in Orders/Projects yet.
                </span>
              )}
            </Field>
            {!isClient && form.nonProject && (
              <MasterSelect
                label="Purchase purpose (non-project)"
                value={form.purpose || ""}
                onChange={(v) => setForm({ ...form, purpose: v })}
                options={purposeList}
                onManage={() => setManagePurposes(true)}
              />
            )}
            <Field label="Invoice Amount (&#x20B9;)">
              <input type="number" className={inputCls} value={form.amount} disabled={!!form.poId} onChange={(e) => setForm({ ...form, amount: e.target.value })} />
              {isClient && form.orderRef && (
                <span className="text-[11px] text-neutral-400">Auto-filled from {form.orderRef} &#x2014; edit if the actual invoice differs.</span>
              )}
            </Field>
            <Field label="Date">
              <DateInput className={inputCls} value={form.date} disabled={!!form.poId} onChange={(e) => setForm({ ...form, date: e.target.value })} />
            </Field>
            <Field label="Invoice closing date (due)">
              <DateInput
               
                className={inputCls}
                value={form.dueDate}
                onChange={(e) => setForm({ ...form, dueDate: e.target.value })}
              />
            </Field>
            {!isClient && (
              <Field label="Status">
                <select className={inputCls} value={form.status} onChange={(e) => setForm({ ...form, status: e.target.value })}>
                  <option>Pending</option>
                  <option>Paid</option>
                  <option>Overdue</option>
                </select>
              </Field>
            )}
            <div className="col-span-2">
              <Field label="Reference / invoice no.">
                <input className={inputCls} value={form.reference} disabled={!!form.poId} onChange={(e) => setForm({ ...form, reference: e.target.value })} />
              </Field>
            </div>
          </div>

          {isClient && (
            <div className="border-t border-neutral-100 pt-3 mt-3">
              <div className="flex items-center justify-between mb-1">
                <div className="text-sm font-semibold text-neutral-700">Payment installments / tranches</div>
                <button onClick={addInstallment} className="text-xs font-semibold text-red-600 hover:text-red-700 inline-flex items-center gap-1">
                  <Plus size={13} /> Add installment
                </button>
              </div>
              <p className="text-xs text-neutral-400 mb-2">
                Split this invoice however that client's terms work &#x2014; e.g. 20% advance + 50% mid + 30% on delivery. Enter each tranche as a % or a fixed &#x20B9; amount; the other side fills in automatically.
              </p>
              <div className="space-y-2">
                {formInstallments.map((inst, idx) => (
                  <div key={inst.id} className="grid grid-cols-12 gap-1.5 items-center bg-neutral-50 border border-neutral-200 rounded-lg p-2">
                    <input
                      className={`${inputCls} col-span-2 px-2`}
                      type="number"
                      placeholder="%"
                      value={inst.percent}
                      onChange={(e) => updateInstallment(idx, "percent", e.target.value)}
                    />
                    <input
                      className={`${inputCls} col-span-3 px-2`}
                      type="number"
                      placeholder="&#x20B9; amount"
                      value={inst.amount}
                      onChange={(e) => updateInstallment(idx, "amount", e.target.value)}
                    />
                    <DateInput
                      className={`${inputCls} col-span-2 px-2`}
                     
                      value={inst.date}
                      onChange={(e) => updateInstallment(idx, "date", e.target.value)}
                    />
                    <select
                      className={`${inputCls} col-span-2 px-2`}
                      value={inst.status}
                      onChange={(e) => updateInstallment(idx, "status", e.target.value)}
                    >
                      <option>Pending</option>
                      <option>Received</option>
                    </select>
                    <input
                      className={`${inputCls} col-span-2 px-2`}
                      placeholder="Ref / UTR"
                      value={inst.reference}
                      onChange={(e) => updateInstallment(idx, "reference", e.target.value)}
                    />
                    <button onClick={() => removeInstallment(idx)} className="col-span-1 text-neutral-400 hover:text-red-600 flex justify-center">
                      <Trash2 size={14} />
                    </button>
                  </div>
                ))}
                {formInstallments.length === 0 && (
                  <div className="text-center text-[11px] text-neutral-400 py-3 border border-dashed border-neutral-200 rounded-lg">
                    No installments added yet &#x2014; this invoice will show as Pending until you add one.
                  </div>
                )}
              </div>

              <div className="bg-white border border-neutral-200 rounded-lg p-3 mt-3">
                <div className="flex justify-between text-sm">
                  <span className="text-neutral-500">Received: <strong className="text-emerald-600">{fmt(formReceived)}</strong></span>
                  <span className="text-neutral-500">Balance: <strong className={formBalance > 0 ? "text-red-600" : "text-emerald-600"}>{fmt(formBalance)}</strong></span>
                </div>
                <div className="w-full bg-neutral-200 rounded-full h-2 mt-2 overflow-hidden">
                  <div className="bg-emerald-500 h-2" style={{ width: `${formProgressPct}%` }} />
                </div>
                <div className="text-xs text-neutral-500 mt-1.5 flex items-center justify-between flex-wrap gap-1">
                  <span>Status: <strong className="text-neutral-800">{formLiveStatus}</strong></span>
                  {formOverAllocated && (
                    <span className="text-red-600 font-semibold">&#x26A0; Installments add up to more than the invoice amount</span>
                  )}
                </div>
              </div>
            </div>
          )}

          {activeId && <AttachmentsField recordId={activeId} label="Invoice / proof of payment" />}
          <div className="mt-4 flex justify-end">
            <AddButton onClick={save} text={editingId ? "Update payment" : "Save payment"} />
          </div>
        </Modal>
      )}
    </div>
  );
}

function PaymentsPrintLayout({ rows, partyType, isClient, displayStatus, company }) {
  const total = rows.reduce((s, r) => s + Number(r.amount || 0), 0);
  return (
    <div style={{ fontFamily: "Arial, sans-serif", padding: 24 }}>
      <h1 style={{ fontSize: 20, marginBottom: 2 }}>{company?.name || "Company"}</h1>
      <p style={{ fontSize: 12, color: "#666", marginTop: 0 }}>{company?.address}</p>
      <h2 style={{ fontSize: 16, marginTop: 20 }}>{partyType} Payments Register</h2>
      <p style={{ fontSize: 12, color: "#666" }}>Total: {fmt(total)} &#xB7; {rows.length} record(s)</p>

      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11, marginTop: 12 }}>
        <thead>
          <tr style={{ borderBottom: "1px solid #ccc" }}>
            <th style={{ textAlign: "left", padding: 4 }}>Party</th>
            <th style={{ textAlign: "left", padding: 4 }}>Project</th>
            <th style={{ textAlign: "right", padding: 4 }}>Invoice Amount</th>
            {isClient && <th style={{ textAlign: "right", padding: 4 }}>Received</th>}
            {isClient && <th style={{ textAlign: "right", padding: 4 }}>Balance</th>}
            <th style={{ textAlign: "left", padding: 4 }}>Date</th>
            <th style={{ textAlign: "left", padding: 4 }}>Invoice due</th>
            <th style={{ textAlign: "left", padding: 4 }}>Status</th>
            <th style={{ textAlign: "left", padding: 4 }}>Reference</th>
          </tr>
        </thead>
        <tbody>
          {rows.map((r) => (
            <tr key={r.id} style={{ borderBottom: "1px solid #eee" }}>
              <td style={{ padding: 4 }}>{r.party}</td>
              <td style={{ padding: 4 }}>{r.orderRef || "\u2014"}</td>
              <td style={{ padding: 4, textAlign: "right" }}>{fmt(r.amount)}</td>
              {isClient && <td style={{ padding: 4, textAlign: "right" }}>{fmt(paymentReceived(r))}</td>}
              {isClient && <td style={{ padding: 4, textAlign: "right" }}>{fmt(Number(r.amount || 0) - paymentReceived(r))}</td>}
              <td style={{ padding: 4 }}>{formatDateDMY(r.date)}</td>
              <td style={{ padding: 4 }}>{formatDateDMY(r.dueDate) || "\u2014"}</td>
              <td style={{ padding: 4 }}>{displayStatus(r)}</td>
              <td style={{ padding: 4 }}>{r.reference || "\u2014"}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

// ---------- DELIVERY DOCUMENTS (Challan + E-Way Bill reference) ----------
const REASONS = ["Supply", "Job Work", "Sales Return", "Exhibition / Fair", "Own Use", "Others"];
const TRANSPORT_MODES = ["Road", "Rail", "Air", "Ship"];

const blankItemRow = () => ({ id: uid(), description: "", hsn: "", qty: "", unit: "pcs", rate: "" });

const blankChallan = () => ({
  challanNo: "",
  date: todayISO(),
  consigneeName: "",
  consigneeAddress: "",
  consigneeGstin: "",
  orderRef: "",
  reason: "Supply",
  transportMode: "Road",
  vehicleNo: "",
  transporterName: "",
  distanceKm: "",
  ewayBillNo: "",
  ewayBillDate: "",
  notes: "",
  refNote: "",
  placeOfSupply: "Tamil Nadu (33)",
  challanType: "Others",
  items: [blankItemRow()],
});

// ===========================================================================
// DIRECTOR'S DESK - daily / monthly reminders and activities with status tracking
// ===========================================================================
const DEFAULT_DESK_CATEGORIES = ["Meetings", "Finance", "Compliance", "Clients", "Team", "Personal", "Other"];
const DESK_PRIORITIES = ["High", "Medium", "Low"];
const DESK_STATUSES = ["Pending", "In Progress", "Completed"];
const DESK_REPEATS = ["One-time", "Daily", "Monthly"];

const addDaysISO = (iso, n) => {
  const d = new Date(`${iso}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
};
const addMonthsISO = (iso, n) => {
  const [y, m, d] = iso.split("-").map(Number);
  const target = new Date(Date.UTC(y, m - 1 + n, 1));
  const last = new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth() + 1, 0)).getUTCDate();
  target.setUTCDate(Math.min(d, last));
  return target.toISOString().slice(0, 10);
};

// "Overdue" is worked out, never stored: an unfinished reminder whose due date has passed.
const deskStatus = (r) => (r.status === "Completed" ? "Completed" : r.dueDate && r.dueDate < todayISO() ? "Overdue" : r.status);
const deskStatusTone = { Completed: "green", Overdue: "red", Pending: "amber", "In Progress": "blue" };
const deskPriorityTone = { High: "red", Medium: "amber", Low: "gray" };

const blankReminder = () => ({ title: "", category: "", priority: "Medium", assignedDate: todayISO(), dueDate: todayISO(), repeat: "One-time", status: "Pending", notes: "" });

function DirectorsDeskTab({ desk, setDesk }) {
  const reminders = desk.reminders || [];
  const categories = desk.categories || DEFAULT_DESK_CATEGORIES;
  const [view, setView] = useState("list");
  const [statusFilter, setStatusFilter] = useState("all");
  const [categoryFilter, setCategoryFilter] = useState("all");
  const [month, setMonth] = useState(thisMonthKey());
  const [form, setForm] = useState(null); // reminder being added / edited
  const [manageCats, setManageCats] = useState(false);

  const setReminders = (list) => setDesk({ ...desk, reminders: list });
  const monthOf = (r) => String(r.dueDate || r.assignedDate || "").slice(0, 7);

  const counts = {
    total: reminders.length,
    overdue: reminders.filter((r) => deskStatus(r) === "Overdue").length,
    pending: reminders.filter((r) => ["Pending", "In Progress"].includes(deskStatus(r))).length,
    done: reminders.filter((r) => r.status === "Completed").length,
  };
  const pad = (n) => String(n).padStart(2, "0");

  const visible = reminders
    .filter((r) => statusFilter === "all" || deskStatus(r) === statusFilter)
    .filter((r) => categoryFilter === "all" || r.category === categoryFilter)
    .filter((r) => !month || monthOf(r) === month)
    .sort((a, b) => String(a.dueDate).localeCompare(String(b.dueDate)) || DESK_PRIORITIES.indexOf(a.priority) - DESK_PRIORITIES.indexOf(b.priority));

  // Marking a Daily / Monthly reminder as Completed schedules the next one automatically.
  const changeStatus = (r, status) => {
    let list = reminders.map((x) => (x.id === r.id ? { ...x, status } : x));
    if (status === "Completed" && r.status !== "Completed" && (r.repeat === "Daily" || r.repeat === "Monthly")) {
      const step = (iso) => (r.repeat === "Daily" ? addDaysISO(iso, 1) : addMonthsISO(iso, 1));
      const base = r.dueDate || r.assignedDate || todayISO();
      list = [...list, { ...r, id: uid(), status: "Pending", assignedDate: step(r.assignedDate || base), dueDate: step(base) }];
    }
    setReminders(list);
  };

  const save = () => {
    if (!form.title.trim()) return;
    const clean = { ...form, title: form.title.trim() };
    if (form.id) setReminders(reminders.map((x) => (x.id === form.id ? clean : x)));
    else setReminders([...reminders, { ...clean, id: uid() }]);
    setForm(null);
  };
  const remove = (r) => {
    if (window.confirm(`Delete "${r.title}"?`)) setReminders(reminders.filter((x) => x.id !== r.id));
  };
  const clearCompleted = () => {
    const n = reminders.filter((r) => r.status === "Completed").length;
    if (n && window.confirm(`Delete all ${n} completed reminder${n === 1 ? "" : "s"}?`)) setReminders(reminders.filter((r) => r.status !== "Completed"));
  };

  const SummaryCard = ({ icon: Icon, value, label, tint, text }) => (
    <div className={`rounded-2xl border p-4 flex items-center gap-4 ${tint.card}`}>
      <div className={`w-12 h-12 rounded-xl flex items-center justify-center ${tint.icon}`}><Icon size={22} className={text} /></div>
      <div>
        <div className={`text-3xl font-bold leading-none ${text}`}>{pad(value)}</div>
        <div className="text-sm text-neutral-600 mt-1">{label}</div>
      </div>
    </div>
  );

  // ---- month calendar (reminders appear on their due date) ----
  const calMonth = month || thisMonthKey();
  const [cy, cm] = calMonth.split("-").map(Number);
  const firstDow = (new Date(Date.UTC(cy, cm - 1, 1)).getUTCDay() + 6) % 7; // Monday first
  const daysInCal = new Date(Date.UTC(cy, cm, 0)).getUTCDate();
  const cells = [...Array(firstDow).fill(null), ...Array.from({ length: daysInCal }, (_, i) => i + 1)];
  while (cells.length % 7) cells.push(null);

  return (
    <div className="space-y-4">
      <div className="flex justify-between items-center flex-wrap gap-3">
        <h2 className="font-bold text-lg text-neutral-900 flex items-center gap-2"><CalendarDays size={20} className="text-red-600" /> Director's Desk</h2>
        <AddButton onClick={() => setForm(blankReminder())} text="Add reminder" />
      </div>

      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        <SummaryCard icon={CalendarDays} value={counts.total} label="Total Reminders" text="text-neutral-900" tint={{ card: "bg-white border-neutral-200", icon: "bg-violet-100" }} />
        <SummaryCard icon={AlertTriangle} value={counts.overdue} label="Overdue" text="text-red-700" tint={{ card: "bg-red-50 border-red-200", icon: "bg-red-100" }} />
        <SummaryCard icon={Clock} value={counts.pending} label="Pending" text="text-amber-700" tint={{ card: "bg-amber-50 border-amber-200", icon: "bg-amber-100" }} />
        <SummaryCard icon={CheckCircle2} value={counts.done} label="Completed" text="text-emerald-700" tint={{ card: "bg-emerald-50 border-emerald-200", icon: "bg-emerald-100" }} />
      </div>

      <div className="bg-white border border-neutral-200 rounded-2xl p-4 space-y-3">
        <div className="flex justify-between items-center flex-wrap gap-3">
          <h3 className="font-bold text-neutral-900 flex items-center gap-2"><ClipboardList size={18} className="text-red-600" /> Reminders List</h3>
          <div className="flex items-center gap-2 flex-wrap">
            <select className={inputCls} value={statusFilter} onChange={(e) => setStatusFilter(e.target.value)}>
              <option value="all">All Status</option>
              <option>Overdue</option>
              {DESK_STATUSES.map((s) => <option key={s}>{s}</option>)}
            </select>
            <select className={inputCls} value={categoryFilter} onChange={(e) => setCategoryFilter(e.target.value)}>
              <option value="all">All Categories</option>
              {categories.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
            <input type="month" className={inputCls} value={month} onChange={(e) => setMonth(e.target.value)} title="Month (clear to show all)" />
            <div className="flex rounded-lg overflow-hidden border border-neutral-200">
              <button aria-label="Calendar view" onClick={() => setView("calendar")} className={`px-2.5 py-2 ${view === "calendar" ? "bg-red-600 text-white" : "bg-white text-neutral-500 hover:bg-neutral-50"}`}><CalendarDays size={16} /></button>
              <button aria-label="List view" onClick={() => setView("list")} className={`px-2.5 py-2 ${view === "list" ? "bg-red-600 text-white" : "bg-white text-neutral-500 hover:bg-neutral-50"}`}><ClipboardList size={16} /></button>
            </div>
          </div>
        </div>

        {view === "list" ? (
          <>
            <div className="overflow-x-auto border border-neutral-200 rounded-xl">
              <table className="w-full text-sm min-w-[860px]">
                <thead className="bg-neutral-50 text-neutral-500 text-xs uppercase tracking-wide">
                  <tr>
                    <th className="px-3 py-2.5 text-left">S.No.</th>
                    <th className="px-3 py-2.5 text-left">Reminder / Activity</th>
                    <th className="px-3 py-2.5 text-left">Priority</th>
                    <th className="px-3 py-2.5 text-left">Assigned Date</th>
                    <th className="px-3 py-2.5 text-left">Due Date</th>
                    <th className="px-3 py-2.5 text-left">Repeat</th>
                    <th className="px-3 py-2.5 text-left">Status</th>
                    <th className="px-3 py-2.5 text-right">Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {visible.length === 0 && (
                    <tr><td colSpan={8} className="px-4 py-10 text-center text-neutral-400">{reminders.length ? "No reminders match these filters." : "No reminders yet \u2014 click \u201CAdd reminder\u201D."}</td></tr>
                  )}
                  {visible.map((r, i) => {
                    const st = deskStatus(r);
                    return (
                      <tr key={r.id} className={`border-t border-neutral-100 ${st === "Completed" ? "bg-neutral-50/60" : ""}`}>
                        <td className="px-3 py-3 text-neutral-500">{i + 1}</td>
                        <td className="px-3 py-3">
                          <div className={`font-semibold ${st === "Completed" ? "line-through text-neutral-400" : "text-neutral-800"}`}>{r.title}</div>
                          <div className="text-xs text-neutral-400">{[r.category, r.notes].filter(Boolean).join(" \u00B7 ")}</div>
                        </td>
                        <td className="px-3 py-3"><Pill tone={deskPriorityTone[r.priority]}>{r.priority}</Pill></td>
                        <td className="px-3 py-3 whitespace-nowrap text-neutral-600">{formatDateDMY(r.assignedDate)}</td>
                        <td className={`px-3 py-3 whitespace-nowrap ${st === "Overdue" ? "text-red-600 font-semibold" : "text-neutral-600"}`}>{formatDateDMY(r.dueDate)}</td>
                        <td className="px-3 py-3 text-neutral-500">{r.repeat}</td>
                        <td className="px-3 py-3">
                          <select
                            value={r.status}
                            onChange={(e) => changeStatus(r, e.target.value)}
                            className={`text-xs font-semibold rounded-full border px-2 py-1 ${st === "Overdue" ? "border-red-300 bg-red-50 text-red-700" : st === "Completed" ? "border-emerald-200 bg-emerald-50 text-emerald-700" : st === "In Progress" ? "border-blue-200 bg-blue-50 text-blue-700" : "border-amber-200 bg-amber-50 text-amber-700"}`}
                          >
                            {DESK_STATUSES.map((s) => <option key={s} value={s}>{s === r.status && st === "Overdue" ? `${s} (Overdue)` : s}</option>)}
                          </select>
                        </td>
                        <td className="px-3 py-3">
                          <div className="flex justify-end gap-3 text-neutral-400">
                            <button aria-label="Edit" className="hover:text-red-600" onClick={() => setForm({ ...r })}><Pencil size={15} /></button>
                            <button aria-label="Delete" className="hover:text-red-600" onClick={() => remove(r)}><Trash2 size={15} /></button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
            {counts.done > 0 && (
              <div className="flex justify-end">
                <button onClick={clearCompleted} className="text-xs font-semibold text-red-600 hover:underline">Delete all completed ({counts.done})</button>
              </div>
            )}
          </>
        ) : (
          <div>
            <div className="grid grid-cols-7 text-xs font-semibold text-neutral-500 text-center mb-1">
              {["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"].map((d) => <div key={d} className="py-1">{d}</div>)}
            </div>
            <div className="grid grid-cols-7 gap-1">
              {cells.map((day, i) => {
                const iso = day ? `${calMonth}-${pad(day)}` : null;
                const items = day ? reminders.filter((r) => r.dueDate === iso && (statusFilter === "all" || deskStatus(r) === statusFilter) && (categoryFilter === "all" || r.category === categoryFilter)) : [];
                return (
                  <div key={i} className={`min-h-[84px] rounded-lg border p-1 ${day ? (iso === todayISO() ? "border-red-400 bg-red-50/40" : "border-neutral-200 bg-white") : "border-transparent"}`}>
                    {day && <div className="text-[11px] text-neutral-400 mb-0.5">{day}</div>}
                    {items.map((r) => (
                      <button key={r.id} onClick={() => setForm({ ...r })} title={r.title}
                        className={`block w-full text-left truncate text-[11px] font-semibold rounded px-1 py-0.5 mb-0.5 ${deskStatus(r) === "Completed" ? "bg-emerald-100 text-emerald-700 line-through" : deskStatus(r) === "Overdue" ? "bg-red-100 text-red-700" : "bg-amber-100 text-amber-700"}`}>
                        {r.title}
                      </button>
                    ))}
                  </div>
                );
              })}
            </div>
          </div>
        )}
      </div>

      {manageCats && (
        <ManageListModal
          title="Manage categories"
          items={categories}
          onChange={(list, close) => { if (close) setManageCats(false); else setDesk({ ...desk, categories: list }); }}
        />
      )}

      {form && (
        <Modal title={form.id ? "Edit reminder" : "Add reminder"} onClose={() => setForm(null)}>
          <div className="grid grid-cols-2 gap-3">
            <div className="col-span-2">
              <Field label="Reminder / Activity">
                <input className={inputCls} value={form.title} onChange={(e) => setForm({ ...form, title: e.target.value })} placeholder="e.g. Review monthly GST filing" />
              </Field>
            </div>
            <MasterSelect label="Category" value={form.category} onChange={(v) => setForm({ ...form, category: v })} options={categories} onManage={() => setManageCats(true)} />
            <Field label="Priority">
              <select className={inputCls} value={form.priority} onChange={(e) => setForm({ ...form, priority: e.target.value })}>
                {DESK_PRIORITIES.map((p) => <option key={p}>{p}</option>)}
              </select>
            </Field>
            <Field label="Assigned Date">
              <DateInput className={inputCls} value={form.assignedDate} onChange={(e) => setForm({ ...form, assignedDate: e.target.value })} />
            </Field>
            <Field label="Due Date">
              <DateInput className={inputCls} value={form.dueDate} onChange={(e) => setForm({ ...form, dueDate: e.target.value })} />
            </Field>
            <Field label="Repeat">
              <select className={inputCls} value={form.repeat} onChange={(e) => setForm({ ...form, repeat: e.target.value })}>
                {DESK_REPEATS.map((p) => <option key={p}>{p}</option>)}
              </select>
              {form.repeat !== "One-time" && <span className="text-[11px] text-neutral-400">When marked Completed, the next {form.repeat === "Daily" ? "day's" : "month's"} reminder is created automatically.</span>}
            </Field>
            <Field label="Status">
              <select className={inputCls} value={form.status} onChange={(e) => setForm({ ...form, status: e.target.value })}>
                {DESK_STATUSES.map((p) => <option key={p}>{p}</option>)}
              </select>
            </Field>
            <div className="col-span-2">
              <Field label="Notes (optional)">
                <input className={inputCls} value={form.notes} onChange={(e) => setForm({ ...form, notes: e.target.value })} />
              </Field>
            </div>
          </div>
          <div className="mt-4 flex justify-end">
            <AddButton onClick={save} text={form.id ? "Update reminder" : "Save reminder"} />
          </div>
        </Modal>
      )}
    </div>
  );
}

// ---------- EMPLOYER MASTER DATA ----------
// Company-level master data. Sub-tabs along the top (just "Company Details" for now) so more
// employer-side masters can be added later without another sidebar entry.
function EmployerMasterTab({ company, setCompany }) {
  const [sub, setSub] = useState("company");
  return (
    <div className="space-y-4">
      <h2 className="font-bold text-lg text-neutral-900">Employer Master Data</h2>
      <div className="flex gap-2 border-b border-neutral-200 pb-3">
        {[["company", "Company Details"]].map(([id, label]) => (
          <button key={id} onClick={() => setSub(id)}
            className={`px-4 py-1.5 rounded-full text-sm font-semibold transition ${sub === id ? "bg-red-600 text-white" : "bg-neutral-100 text-neutral-600 hover:bg-neutral-200"}`}>
            {label}
          </button>
        ))}
      </div>
      {sub === "company" && (
      <div className="bg-white border border-neutral-200 rounded-xl p-4 space-y-3">
        <div className="text-sm font-semibold text-neutral-800">Company details (shown on delivery challans, quotations, purchase orders and invoices)</div>
        <div className="grid grid-cols-2 gap-3">
          <Field label="Company name">
            <input className={inputCls} value={company.name} onChange={(e) => setCompany({ ...company, name: e.target.value })} />
          </Field>
          <Field label="GSTIN">
            <input className={inputCls} value={company.gstin} maxLength={15} onChange={(e) => setCompany({ ...company, gstin: formatGSTINStrict(e.target.value) })} />
          </Field>
          {[["address1", "Address line 1"], ["address2", "Address line 2"], ["address3", "Address line 3"]].map(([key, label]) => (
            <div className="col-span-2" key={key}>
              <Field label={label}>
                <input
                  className={inputCls}
                  value={key === "address1" ? (company.address1 ?? company.address ?? "") : (company[key] || "")}
                  onChange={(e) => {
                    const next = { ...company, address1: company.address1 ?? company.address ?? "", [key]: e.target.value };
                    // Printed documents read `address`, so keep it as the three lines joined together.
                    next.address = [next.address1, next.address2, next.address3].map((x) => String(x || "").trim()).filter(Boolean).join(", ");
                    setCompany(next);
                  }}
                />
              </Field>
            </div>
          ))}
          <Field label="State name">
            <input className={inputCls} value={company.state || ""} placeholder="Tamil Nadu" onChange={(e) => setCompany({ ...company, state: e.target.value })} />
          </Field>
          <Field label="State code">
            <input className={inputCls} value={company.stateCode || ""} maxLength={2} placeholder="33" onChange={(e) => setCompany({ ...company, stateCode: e.target.value.replace(/\D/g, "") })} />
          </Field>
          <Field label="Bank name">
            <input className={inputCls} value={company.bankName || ""} onChange={(e) => setCompany({ ...company, bankName: e.target.value })} />
          </Field>
          <Field label="A/c No.">
            <input className={inputCls} value={company.bankAccount || ""} onChange={(e) => setCompany({ ...company, bankAccount: e.target.value })} />
          </Field>
          <div className="col-span-2">
            <Field label="Branch & IFS Code">
              <input className={inputCls} value={company.bankBranchIfsc || ""} placeholder="e.g. Poonamallee & SBIN0001234" onChange={(e) => setCompany({ ...company, bankBranchIfsc: e.target.value })} />
            </Field>
          </div>
          <Field label="Phone">
            <input className={inputCls} value={company.phone || ""} onChange={(e) => setCompany({ ...company, phone: e.target.value })} />
          </Field>
          <Field label="Email">
            <input type="email" className={inputCls} value={company.email || ""} onChange={(e) => setCompany({ ...company, email: e.target.value })} />
          </Field>
        </div>
      </div>
      )}
    </div>
  );
}

function DeliveryDocsTab({ docs, setDocs, company, setCompany, orders, partyRegistrations, setPrintContent, setPrintTitle }) {
  const [open, setOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [form, setForm] = useState(blankChallan());
  const clientRecords = partyRegistrations.filter((r) => r.partyType === "Client");

  const [activeId, setActiveId] = useState(null);
  const openAdd = () => {
    setForm({ ...blankChallan(), challanNo: `DC-${Date.now().toString().slice(-6)}` });
    setEditingId(null);
    setActiveId(uid());
    setOpen(true);
  };
  const openEdit = (row) => {
    setForm({ ...blankChallan(), ...row, items: row.items?.length ? row.items : [blankItemRow()] });
    setEditingId(row.id);
    setActiveId(row.id);
    setOpen(true);
  };

  const updateItem = (idx, field, value) => {
    const items = [...form.items];
    items[idx] = { ...items[idx], [field]: value };
    setForm({ ...form, items });
  };
  const addItemRow = () => setForm({ ...form, items: [...form.items, blankItemRow()] });
  const removeItemRow = (idx) => setForm({ ...form, items: form.items.filter((_, i) => i !== idx) });

  const save = () => {
    if (!form.consigneeName || !form.items.some((i) => i.description)) return;
    if (editingId) {
      setDocs(docs.map((d) => (d.id === editingId ? { ...d, ...form, id: editingId } : d)));
    } else {
      setDocs([...docs, { id: uid(), ...form }]);
    }
    setForm(blankChallan());
    setEditingId(null);
    setOpen(false);
  };

  const total = (doc) =>
    (doc.items || []).reduce((s, i) => s + Number(i.qty || 0) * Number(i.rate || 0), 0);

  return (
    <div className="space-y-6">
      <div>
        <h2 className="font-bold text-lg text-neutral-900">Delivery Documents</h2>
        <p className="text-xs text-neutral-400 mt-0.5">
          Generate a delivery challan for goods leaving for a client site &#x2014; print it or save as PDF.
        </p>
      </div>

      <p className="text-xs text-neutral-400">Company name, address, GSTIN and bank details are now maintained in <b>Employer Master Data &rarr; Company Details</b>.</p>

      <div className="flex justify-between items-center">
        <h3 className="font-semibold text-neutral-800 text-sm">Challans</h3>
        <AddButton onClick={openAdd} text="New challan" />
      </div>

      <Table
        emptyMsg="No delivery challans yet."
        columns={[
          { key: "challanNo", label: "Challan no." },
          { key: "date", label: "Date" },
          { key: "consigneeName", label: "Client" },
          { key: "reason", label: "Reason" },
          { key: "value", label: "Value", render: (r) => fmt(total(r)) },
          {
            key: "print",
            label: "",
            render: (r) => (
              <button
                onClick={() => { setPrintTitle(`Delivery-Challan-${r.challanNo || r.id}`); setPrintContent(<ChallanTripleCopyLayout doc={r} company={company} />); }}
                className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700"
              >
                <Printer size={13} /> Print / PDF
              </button>
            ),
          },
        ]}
        rows={[...docs].sort((a, b) => (a.date < b.date ? 1 : -1))}
        onDelete={(id) => setDocs(docs.filter((d) => d.id !== id))}
        onEdit={openEdit}
      />

      {open && (
        <Modal title={editingId ? "Edit delivery challan" : "New delivery challan"} onClose={() => setOpen(false)}>
          <div className="space-y-4">
            <div className="grid grid-cols-2 gap-3">
              <Field label="Challan no.">
                <input className={inputCls} value={form.challanNo} onChange={(e) => setForm({ ...form, challanNo: e.target.value })} />
              </Field>
              <Field label="Date">
                <DateInput className={inputCls} value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} />
              </Field>
              <PartyPicker
                key={editingId || activeId}
                label="Client / consignee name"
                value={form.consigneeName}
                onChange={(v) => setForm({ ...form, consigneeName: v })}
                records={clientRecords}
                onPick={(rec) => {
                  if (rec) {
                    setForm((f) => ({
                      ...f,
                      consigneeName: rec.name,
                      consigneeGstin: rec.gstin || f.consigneeGstin,
                      consigneeAddress: rec.address || f.consigneeAddress,
                    }));
                  }
                }}
              />
              <Field label="Client GSTIN (if registered)">
                <input className={inputCls} value={form.consigneeGstin} maxLength={15} onChange={(e) => setForm({ ...form, consigneeGstin: formatGSTINStrict(e.target.value) })} />
              </Field>
              <div className="col-span-2">
                <Field label="Delivery address">
                  <input className={inputCls} value={form.consigneeAddress} onChange={(e) => setForm({ ...form, consigneeAddress: e.target.value })} />
                </Field>
              </div>
              <Field label="Link to order/project (optional)">
                <select className={inputCls} value={form.orderRef} onChange={(e) => setForm({ ...form, orderRef: e.target.value })}>
                  <option value="">&#x2014; none &#x2014;</option>
                  {orders.map((o) => (
                    <option key={o.id} value={o.name}>{o.name}</option>
                  ))}
                </select>
              </Field>
              <Field label="Reason for delivery">
                <select className={inputCls} value={form.reason} onChange={(e) => setForm({ ...form, reason: e.target.value })}>
                  {REASONS.map((r) => <option key={r}>{r}</option>)}
                </select>
              </Field>
              <Field label="Place of Supply">
                <input className={inputCls} value={form.placeOfSupply} onChange={(e) => setForm({ ...form, placeOfSupply: e.target.value })} placeholder="e.g. Tamil Nadu (33)" />
              </Field>
              <Field label="Challan Type">
                <input className={inputCls} value={form.challanType} onChange={(e) => setForm({ ...form, challanType: e.target.value })} placeholder="e.g. Others, Sales Return, Job Work" />
              </Field>
              <Field label="Ref# (e.g. RETURNABLE 90 DAYS)">
                <input className={inputCls} value={form.refNote} onChange={(e) => setForm({ ...form, refNote: e.target.value })} />
              </Field>
            </div>

            <div className="border-t border-neutral-100 pt-3">
              <div className="text-sm font-semibold text-neutral-700 mb-2">Transport details</div>
              <div className="grid grid-cols-2 gap-3">
                <Field label="Mode">
                  <select className={inputCls} value={form.transportMode} onChange={(e) => setForm({ ...form, transportMode: e.target.value })}>
                    {TRANSPORT_MODES.map((m) => <option key={m}>{m}</option>)}
                  </select>
                </Field>
                <Field label="Vehicle no.">
                  <input className={inputCls} value={form.vehicleNo} onChange={(e) => setForm({ ...form, vehicleNo: e.target.value })} />
                </Field>
                <Field label="Transporter name">
                  <input className={inputCls} value={form.transporterName} onChange={(e) => setForm({ ...form, transporterName: e.target.value })} />
                </Field>
                <Field label="Approx. distance (km)">
                  <input type="number" className={inputCls} value={form.distanceKm} onChange={(e) => setForm({ ...form, distanceKm: e.target.value })} />
                </Field>
              </div>
            </div>

            <div className="border-t border-neutral-100 pt-3">
              <div className="text-sm font-semibold text-neutral-700 mb-1">E-Way bill reference</div>
              <p className="text-xs text-neutral-400 mb-2">
                Generate the actual e-way bill on the GST portal first, then paste its number here so it prints on the challan.
              </p>
              <div className="grid grid-cols-2 gap-3">
                <Field label="E-Way bill no.">
                  <input className={inputCls} value={form.ewayBillNo} onChange={(e) => setForm({ ...form, ewayBillNo: e.target.value })} placeholder="e.g. 1234 5678 9012" />
                </Field>
                <Field label="Generated on">
                  <DateInput className={inputCls} value={form.ewayBillDate} onChange={(e) => setForm({ ...form, ewayBillDate: e.target.value })} />
                </Field>
              </div>
            </div>

            <div className="border-t border-neutral-100 pt-3">
              <div className="flex justify-between items-center mb-2">
                <div className="text-sm font-semibold text-neutral-700">Items</div>
                <button onClick={addItemRow} className="text-xs font-semibold text-red-600 hover:text-red-700 inline-flex items-center gap-1">
                  <Plus size={13} /> Add item
                </button>
              </div>
              <div className="space-y-2">
                {form.items.map((it, idx) => (
                  <div key={it.id} className="grid grid-cols-12 gap-2 items-center">
                    <input
                      className={`${inputCls} col-span-4`}
                      placeholder="Description"
                      value={it.description}
                      onChange={(e) => updateItem(idx, "description", e.target.value)}
                    />
                    <input
                      className={`${inputCls} col-span-2`}
                      placeholder="HSN"
                      value={it.hsn}
                      onChange={(e) => updateItem(idx, "hsn", e.target.value)}
                    />
                    <input
                      type="number"
                      className={`${inputCls} col-span-2`}
                      placeholder="Qty"
                      value={it.qty}
                      onChange={(e) => updateItem(idx, "qty", e.target.value)}
                    />
                    <input
                      className={`${inputCls} col-span-1`}
                      placeholder="Unit"
                      value={it.unit}
                      onChange={(e) => updateItem(idx, "unit", e.target.value)}
                    />
                    <input
                      type="number"
                      className={`${inputCls} col-span-2`}
                      placeholder="Rate &#x20B9;"
                      value={it.rate}
                      onChange={(e) => updateItem(idx, "rate", e.target.value)}
                    />
                    <button onClick={() => removeItemRow(idx)} className="col-span-1 text-neutral-300 hover:text-red-600">
                      <Trash2 size={15} />
                    </button>
                  </div>
                ))}
              </div>
              <div className="text-right text-sm font-semibold text-neutral-800 mt-2">
                Total: {fmt(form.items.reduce((s, i) => s + Number(i.qty || 0) * Number(i.rate || 0), 0))}
              </div>
            </div>

            <Field label="Notes (optional)">
              <input className={inputCls} value={form.notes} onChange={(e) => setForm({ ...form, notes: e.target.value })} />
            </Field>
          </div>
          <div className="mt-4 flex justify-end">
            <AddButton onClick={save} text={editingId ? "Update challan" : "Save challan"} />
          </div>
        </Modal>
      )}

    </div>
  );
}

function numberToWordsIndian(num) {
  num = Math.round(Number(num) || 0);
  if (num === 0) return "Zero";
  const ones = ["", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten",
    "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"];
  const tens = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"];
  const twoDigits = (n) => (n < 20 ? ones[n] : tens[Math.floor(n / 10)] + (n % 10 ? " " + ones[n % 10] : ""));
  const threeDigits = (n) => (n < 100 ? twoDigits(n) : ones[Math.floor(n / 100)] + " Hundred" + (n % 100 ? " " + twoDigits(n % 100) : ""));
  let result = "";
  const crore = Math.floor(num / 10000000); num %= 10000000;
  const lakh = Math.floor(num / 100000); num %= 100000;
  const thousand = Math.floor(num / 1000); num %= 1000;
  const hundred = num;
  if (crore) result += threeDigits(crore) + " Crore ";
  if (lakh) result += threeDigits(lakh) + " Lakh ";
  if (thousand) result += threeDigits(thousand) + " Thousand ";
  if (hundred) result += threeDigits(hundred);
  return result.trim();
}
function amountInWords(amount) {
  return `Indian Rupee ${numberToWordsIndian(amount)} Only`;
}
function isInterStateGST(companyGstin, clientGstin) {
  if (!companyGstin || !clientGstin || companyGstin.length < 2 || clientGstin.length < 2) return false;
  return companyGstin.slice(0, 2) !== clientGstin.slice(0, 2);
}
const moneyFmt = (n) => Number(n || 0).toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

function ChallanPrintLayout({ doc, company, copyLabel }) {
  const cell = { border: "1px solid #ddd", padding: "6px" };
  const items = (doc.items || []).filter((i) => i.description);
  const subTotal = items.reduce((s, i) => s + Number(i.qty || 0) * Number(i.rate || 0), 0);
  const interState = isInterStateGST(company.gstin, doc.consigneeGstin);
  const cgst = interState ? 0 : subTotal * 0.09;
  const sgst = interState ? 0 : subTotal * 0.09;
  const igst = interState ? subTotal * 0.18 : 0;
  const grandTotal = subTotal + cgst + sgst + igst;

  return (
    <div style={{ fontFamily: "Arial, sans-serif", color: "#222", padding: "28px", maxWidth: "820px", margin: "0 auto", position: "relative" }}>
      {/* Header: company left, DELIVERY CHALLAN + copy tag + challan# right */}
      <table style={{ width: "100%", marginBottom: "10px" }}>
        <tbody>
          <tr>
            <td style={{ verticalAlign: "top", width: "55%" }}>
              <div style={{ fontSize: "18px", fontWeight: "bold" }}>{company.name}</div>
              <div style={{ fontSize: "11px", color: "#555", marginTop: "4px", lineHeight: 1.5 }}>
                {company.address}<br />
                {company.gstin && <>GSTIN {company.gstin}<br /></>}
                {company.phone && <>{company.phone}<br /></>}
                {company.email && <>{company.email}</>}
              </div>
            </td>
            <td style={{ verticalAlign: "top", width: "45%", textAlign: "right" }}>
              <div style={{ display: "inline-block", border: "1px solid #999", borderRadius: "3px", padding: "2px 10px", fontSize: "9px", letterSpacing: "1px", color: "#555" }}>
                {copyLabel || "ORIGINAL"}
              </div>
              <div style={{ fontSize: "22px", fontWeight: "bold", letterSpacing: "1px", marginTop: "6px" }}>DELIVERY CHALLAN</div>
              <div style={{ fontSize: "12px", color: "#555", marginTop: "2px" }}>Delivery Challan# {doc.challanNo}</div>
            </td>
          </tr>
        </tbody>
      </table>

      {/* Deliver To + meta */}
      <table style={{ width: "100%", fontSize: "12px", marginTop: "16px", marginBottom: "10px" }}>
        <tbody>
          <tr>
            <td style={{ verticalAlign: "top", width: "55%" }}>
              <div style={{ color: "#888", fontSize: "11px" }}>Deliver To</div>
              <div style={{ fontWeight: "bold", marginTop: "2px" }}>{doc.consigneeName}</div>
              <div style={{ color: "#333", marginTop: "2px", lineHeight: 1.5 }}>
                {doc.consigneeAddress}<br />
                {doc.consigneeGstin && <>GSTIN {doc.consigneeGstin}</>}
              </div>
            </td>
            <td style={{ verticalAlign: "top", width: "45%" }}>
              <table style={{ width: "100%", fontSize: "12px" }}>
                <tbody>
                  <tr><td style={{ color: "#888", padding: "2px 0" }}>Challan Date :</td><td style={{ textAlign: "right", padding: "2px 0" }}>{formatDateDMY(doc.date)}</td></tr>
                  {doc.refNote && <tr><td style={{ color: "#888", padding: "2px 0" }}>Ref# :</td><td style={{ textAlign: "right", padding: "2px 0" }}>{doc.refNote}</td></tr>}
                  <tr><td style={{ color: "#888", padding: "2px 0" }}>Challan Type :</td><td style={{ textAlign: "right", padding: "2px 0" }}>{doc.challanType}</td></tr>
                </tbody>
              </table>
            </td>
          </tr>
        </tbody>
      </table>

      <div style={{ fontSize: "12px", color: "#333", marginBottom: "10px" }}>Place Of Supply: {doc.placeOfSupply}</div>

      {/* Items */}
      <table style={{ width: "100%", fontSize: "12px", borderCollapse: "collapse", marginBottom: "0" }}>
        <thead>
          <tr style={{ background: "#4a4a4a", color: "#fff" }}>
            <th style={{ padding: "7px 6px", textAlign: "left", fontWeight: "normal" }}>#</th>
            <th style={{ padding: "7px 6px", textAlign: "left", fontWeight: "normal" }}>Item &amp; Description</th>
            <th style={{ padding: "7px 6px", textAlign: "left", fontWeight: "normal" }}>HSN/SAC</th>
            <th style={{ padding: "7px 6px", textAlign: "right", fontWeight: "normal" }}>Qty</th>
            <th style={{ padding: "7px 6px", textAlign: "right", fontWeight: "normal" }}>Rate</th>
            <th style={{ padding: "7px 6px", textAlign: "right", fontWeight: "normal" }}>Amount</th>
          </tr>
        </thead>
        <tbody>
          {items.map((it, idx) => (
            <tr key={it.id || idx} style={{ borderBottom: "1px solid #eee" }}>
              <td style={{ padding: "7px 6px" }}>{idx + 1}</td>
              <td style={{ padding: "7px 6px" }}>{it.description}</td>
              <td style={{ padding: "7px 6px" }}>{it.hsn}</td>
              <td style={{ padding: "7px 6px", textAlign: "right" }}>{moneyFmt(it.qty)}</td>
              <td style={{ padding: "7px 6px", textAlign: "right" }}>{moneyFmt(it.rate)}</td>
              <td style={{ padding: "7px 6px", textAlign: "right" }}>{moneyFmt(Number(it.qty || 0) * Number(it.rate || 0))}</td>
            </tr>
          ))}
        </tbody>
      </table>

      {/* Totals */}
      <table style={{ width: "100%", fontSize: "12px", marginTop: "6px" }}>
        <tbody>
          <tr>
            <td></td>
            <td style={{ width: "180px", color: "#555", padding: "3px 6px", textAlign: "right" }}>Sub Total</td>
            <td style={{ width: "110px", textAlign: "right", padding: "3px 6px" }}>{moneyFmt(subTotal)}</td>
          </tr>
          {interState ? (
            <tr>
              <td></td>
              <td style={{ color: "#555", padding: "3px 6px", textAlign: "right" }}>IGST (18%)</td>
              <td style={{ textAlign: "right", padding: "3px 6px" }}>{moneyFmt(igst)}</td>
            </tr>
          ) : (
            <>
              <tr>
                <td></td>
                <td style={{ color: "#555", padding: "3px 6px", textAlign: "right" }}>CGST9 (9%)</td>
                <td style={{ textAlign: "right", padding: "3px 6px" }}>{moneyFmt(cgst)}</td>
              </tr>
              <tr>
                <td></td>
                <td style={{ color: "#555", padding: "3px 6px", textAlign: "right" }}>SGST9 (9%)</td>
                <td style={{ textAlign: "right", padding: "3px 6px" }}>{moneyFmt(sgst)}</td>
              </tr>
            </>
          )}
          <tr style={{ borderTop: "1px solid #ccc" }}>
            <td></td>
            <td style={{ fontWeight: "bold", padding: "6px", textAlign: "right" }}>Total</td>
            <td style={{ fontWeight: "bold", padding: "6px", textAlign: "right" }}>{fmt(grandTotal)}</td>
          </tr>
        </tbody>
      </table>

      <div style={{ fontSize: "11px", textAlign: "right", marginTop: "4px" }}>
        <span style={{ color: "#888" }}>Total In Words: </span>
        <strong style={{ fontStyle: "italic" }}>{amountInWords(grandTotal)}</strong>
      </div>

      {doc.notes && (
        <div style={{ fontSize: "12px", marginTop: "24px" }}>
          <div style={{ color: "#888", fontSize: "11px" }}>Notes</div>
          {doc.notes}
        </div>
      )}

      <table style={{ width: "100%", fontSize: "12px", marginTop: "40px" }}>
        <tbody>
          <tr>
            <td style={{ width: "60%", verticalAlign: "bottom" }}>Authorized Signature ____________________</td>
            <td style={{ width: "40%", textAlign: "center" }}>
              <div style={{
                width: "90px", height: "90px", borderRadius: "50%", border: "2px solid #556",
                display: "inline-flex", alignItems: "center", justifyContent: "center",
                fontSize: "9px", color: "#556", textAlign: "center", lineHeight: 1.3, margin: "0 auto",
              }}>
                {company.name}<br />SEAL
              </div>
            </td>
          </tr>
        </tbody>
      </table>
    </div>
  );
}

// Renders three copies of the same challan - ORIGINAL, DUPLICATE, TRIPLICATE -
// as one continuous printable document, each starting on its own page.
function ChallanTripleCopyLayout({ doc, company }) {
  const labels = ["ORIGINAL", "DUPLICATE", "TRIPLICATE"];
  return (
    <div>
      {labels.map((label, i) => (
        <div key={label} style={i < labels.length - 1 ? { pageBreakAfter: "always", breakAfter: "page" } : undefined}>
          <ChallanPrintLayout doc={doc} company={company} copyLabel={label} />
        </div>
      ))}
    </div>
  );
}

// ---------- PURCHASE ORDERS ----------
const blankPOItem = () => ({ id: uid(), description: "", hsn: "", qty: "", unit: "pcs", rate: "" });

// Generates the next Purchase Order ID - e.g. PO-0001, PO-0002... - always
// unique and continuous, based on whatever the highest number used so far is.
// Still editable by hand in the form, with a live duplicate check either way.
function nextPoNumber(purchaseOrders) {
  const nums = purchaseOrders.map((p) => {
    const m = /(\d+)\s*$/.exec(p.poNumber || "");
    return m ? parseInt(m[1], 10) : 0;
  });
  const max = nums.length ? Math.max(...nums) : 0;
  return `PO-${String(max + 1).padStart(4, "0")}`;
}

const blankPurchaseOrder = () => ({
  poNumber: "",
  date: todayISO(),
  vendorName: "",
  vendorAddress: "",
  vendorGstin: "",
  projectId: "", // Project ID from Orders/Projects; "" = not project related (utilities, consumables, office...)
  deliveryAddress: "",
  taxType: "CGST_SGST", // "CGST_SGST" | "IGST" | "None"
  notes: "",
  items: [blankPOItem()],
});

// Total for a saved purchase order, used in the list table.
function poGrandTotal(po) {
  const subtotal = (po.items || []).reduce((s, i) => s + Number(i.qty || 0) * Number(i.rate || 0), 0);
  const rate = po.taxType === "None" ? 0 : 0.18;
  return subtotal + Math.round(subtotal * rate);
}

function PurchaseOrderTab({ purchaseOrders, setPurchaseOrders, payments = [], setPayments = () => {}, orders = [], company, partyRegistrations, setPrintContent, setPrintTitle }) {
  const [open, setOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [activeId, setActiveId] = useState(null);
  const [form, setForm] = useState(blankPurchaseOrder());
  const [poNumberWarning, setPoNumberWarning] = useState("");
  const [projectFilter, setProjectFilter] = useState("all"); // "all" | "none" | a Project ID
  const [sortBy, setSortBy] = useState("project"); // "project" | "newest"

  const vendorRecords = partyRegistrations.filter((r) => r.partyType === "Vendor");

  // Project IDs available to pick (from Orders/Projects) plus any already used on a PO.
  const projectOptions = [...new Set([...(orders || []).map((o) => o.name), ...purchaseOrders.map((p) => p.projectId)].filter(Boolean))];
  const projectIdsUsed = [...new Set(purchaseOrders.map((p) => p.projectId).filter(Boolean))].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  // Newest PO first within a group. Project-wise sort groups POs by Project ID (A-Z, natural order) and puts
  // non-project purchases (utilities, consumables...) at the end.
  const visiblePOs = purchaseOrders
    .filter((po) => projectFilter === "all" || (projectFilter === "none" ? !po.projectId : po.projectId === projectFilter))
    .sort((a, b) => {
      if (sortBy === "project") {
        if (!!a.projectId !== !!b.projectId) return a.projectId ? -1 : 1;
        const c = (a.projectId || "").localeCompare(b.projectId || "", undefined, { numeric: true });
        if (c) return c;
      }
      return a.poNumber < b.poNumber ? 1 : -1;
    });

  const openAdd = () => {
    setForm({ ...blankPurchaseOrder(), poNumber: nextPoNumber(purchaseOrders) });
    setEditingId(null);
    setActiveId(uid());
    setOpen(true);
  };
  const openEdit = (row) => {
    setForm({ ...blankPurchaseOrder(), ...row, items: row.items?.length ? row.items : [blankPOItem()] });
    setEditingId(row.id);
    setActiveId(row.id);
    setOpen(true);
  };

  const updateItem = (idx, field, value) => {
    const items = [...form.items];
    items[idx] = { ...items[idx], [field]: value };
    setForm({ ...form, items });
  };
  const addItemRow = () => setForm({ ...form, items: [...form.items, blankPOItem()] });
  const removeItemRow = (idx) => setForm({ ...form, items: form.items.filter((_, i) => i !== idx) });

  // Live totals, recomputed on every keystroke.
  const subtotal = form.items.reduce((s, i) => s + Number(i.qty || 0) * Number(i.rate || 0), 0);
  const taxRate = form.taxType === "None" ? 0 : 0.18;
  const taxAmount = Math.round(subtotal * taxRate);
  const cgst = form.taxType === "CGST_SGST" ? Math.round(subtotal * 0.09) : 0;
  const sgst = form.taxType === "CGST_SGST" ? taxAmount - cgst : 0;
  const igst = form.taxType === "IGST" ? taxAmount : 0;
  const grandTotal = subtotal + taxAmount;

  // Live uniqueness check on the PO ID - catches manual edits that collide
  // with an existing one, not just the auto-generated default.
  useEffect(() => {
    if (!form.poNumber.trim()) {
      setPoNumberWarning("");
      return;
    }
    const dup = purchaseOrders.some(
      (p) => p.id !== editingId && p.poNumber.trim().toLowerCase() === form.poNumber.trim().toLowerCase()
    );
    setPoNumberWarning(dup ? "This Purchase Order ID is already in use \u2014 it must be unique." : "");
  }, [form.poNumber, purchaseOrders, editingId]);

  const save = () => {
    if (!form.poNumber.trim() || !form.vendorName || !form.items.some((i) => i.description)) return;
    if (poNumberWarning) return;
    if (editingId) {
      setPurchaseOrders(purchaseOrders.map((p) => (p.id === editingId ? { ...p, ...form, id: editingId } : p)));
    } else {
      setPurchaseOrders([...purchaseOrders, { id: activeId, ...form }]);
    }
    setForm(blankPurchaseOrder());
    setEditingId(null);
    setOpen(false);
  };

  return (
    <div className="space-y-4">
      <div>
        <h2 className="font-bold text-lg text-neutral-900">Purchase Orders</h2>
        <p className="text-xs text-neutral-400 mt-0.5">Raise a purchase order for a vendor &#x2014; print it or save as PDF.</p>
      </div>
      <div className="flex justify-between items-center flex-wrap gap-2">
        <div className="flex items-center gap-2 flex-wrap">
          <select className={`${inputCls} w-56`} value={projectFilter} onChange={(e) => setProjectFilter(e.target.value)}>
            <option value="all">All projects</option>
            {projectIdsUsed.map((pj) => <option key={pj} value={pj}>{pj}</option>)}
            <option value="none">Not project related</option>
          </select>
          <select className={`${inputCls} w-48`} value={sortBy} onChange={(e) => setSortBy(e.target.value)}>
            <option value="project">Sort: Project ID</option>
            <option value="newest">Sort: Newest first</option>
          </select>
          {projectFilter !== "all" && (
            <span className="text-sm text-neutral-500">
              {visiblePOs.length} PO{visiblePOs.length === 1 ? "" : "s"} &#xB7; <span className="font-semibold text-neutral-800">{fmt(visiblePOs.reduce((t, po) => t + poGrandTotal(po), 0))}</span>
            </span>
          )}
        </div>
        <AddButton onClick={openAdd} text="New purchase order" />
      </div>
      <Table
        emptyMsg="No purchase orders yet."
        columns={[
          { key: "poNumber", label: "PO No." },
          { key: "date", label: "Date" },
          { key: "projectId", label: "Project ID", render: (r) => (r.projectId ? <Pill tone="blue">{r.projectId}</Pill> : <span className="text-neutral-400">&#x2014;</span>) },
          { key: "vendorName", label: "Vendor" },
          {
            key: "taxType",
            label: "Tax",
            render: (r) => (r.taxType === "None" ? "None" : r.taxType === "IGST" ? "IGST" : "CGST+SGST"),
          },
          { key: "total", label: "Total", render: (r) => fmt(poGrandTotal(r)) },
          {
            key: "payStatus",
            label: "Payment",
            render: (r) => {
              const pay = payments.find((p) => p.poId === r.id);
              if (!pay) return <span className="text-neutral-400">&#x2014;</span>;
              const st = vendorStatus(pay);
              return <Pill tone={{ Paid: "green", Pending: "amber", Overdue: "red" }[st] || "gray"}>{st}</Pill>;
            },
          },
          {
            key: "download",
            label: "",
            render: (r) => (
              <button
                onClick={() => {
                  setPrintTitle(`Purchase-Order-${r.poNumber || r.id}`);
                  setPrintContent(<PurchaseOrderPrintLayout po={r} company={company} />);
                }}
                className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700 whitespace-nowrap"
              >
                <Printer size={13} /> Download PDF
              </button>
            ),
          },
        ]}
        rows={visiblePOs}
        onDelete={(id) => {
          setPurchaseOrders(purchaseOrders.filter((p) => p.id !== id));
          setPayments((prev) => prev.filter((p) => p.poId !== id)); // remove its Vendor Payments record too
        }}
        onEdit={openEdit}
      />

      {open && (
        <Modal title={editingId ? "Edit purchase order" : "New purchase order"} onClose={() => setOpen(false)} wide>
          <div className="grid grid-cols-2 gap-3">
            <Field label="Purchase Order ID">
              <input className={inputCls} value={form.poNumber} onChange={(e) => setForm({ ...form, poNumber: e.target.value })} />
              {poNumberWarning ? (
                <span className="text-xs text-red-600">{poNumberWarning}</span>
              ) : (
                <span className="text-[11px] text-neutral-400">Auto-generated, unique, and continuous &#x2014; edit only if you need a custom format.</span>
              )}
            </Field>
            <Field label="Date">
              <DateInput className={inputCls} value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} />
            </Field>

            <PartyPicker
              key={editingId || activeId}
              label="Vendor"
              value={form.vendorName}
              onChange={(v) => setForm({ ...form, vendorName: v })}
              records={vendorRecords}
              onPick={(rec) => {
                if (rec) {
                  setForm((f) => ({
                    ...f,
                    vendorName: rec.name,
                    vendorGstin: rec.gstin || f.vendorGstin,
                    vendorAddress: rec.address || f.vendorAddress,
                  }));
                }
              }}
            />
            <Field label="Vendor GSTIN">
              <input
                className={inputCls}
                maxLength={15}
                value={form.vendorGstin}
                onChange={(e) => setForm({ ...form, vendorGstin: formatGSTINStrict(e.target.value) })}
              />
            </Field>

            <div className="col-span-2">
              <Field label="Vendor address">
                <input className={inputCls} value={form.vendorAddress} onChange={(e) => setForm({ ...form, vendorAddress: e.target.value })} />
              </Field>
            </div>
            <div className="col-span-2">
              <Field label="Delivery address (where goods should be sent)">
                <input
                  className={inputCls}
                  value={form.deliveryAddress}
                  onChange={(e) => setForm({ ...form, deliveryAddress: e.target.value })}
                  placeholder={company?.address || ""}
                />
              </Field>
            </div>

            <Field label="Tax">
              <select className={inputCls} value={form.taxType} onChange={(e) => setForm({ ...form, taxType: e.target.value })}>
                <option value="CGST_SGST">CGST + SGST (Intra-state)</option>
                <option value="IGST">IGST (Inter-state)</option>
                <option value="None">None</option>
              </select>
            </Field>
            <Field label="Project ID">
              <select className={inputCls} value={form.projectId || ""} onChange={(e) => setForm({ ...form, projectId: e.target.value })}>
                <option value="">&#x2014; Not project related (utilities, consumables, office) &#x2014;</option>
                {projectOptions.map((pj) => <option key={pj} value={pj}>{pj}</option>)}
              </select>
            </Field>
          </div>

          <div className="border-t border-neutral-100 pt-3 mt-3">
            <div className="flex justify-between items-center mb-2">
              <div className="text-sm font-semibold text-neutral-700">Items</div>
              <button onClick={addItemRow} className="text-xs font-semibold text-red-600 hover:text-red-700 inline-flex items-center gap-1">
                <Plus size={13} /> Add item
              </button>
            </div>
            <div className="space-y-2">
              {form.items.map((it, idx) => (
                <div key={it.id} className="grid grid-cols-12 gap-2 items-center">
                  <input
                    className={`${inputCls} col-span-4`}
                    placeholder="Description"
                    value={it.description}
                    onChange={(e) => updateItem(idx, "description", e.target.value)}
                  />
                  <input
                    className={`${inputCls} col-span-2`}
                    placeholder="HSN"
                    value={it.hsn}
                    onChange={(e) => updateItem(idx, "hsn", e.target.value)}
                  />
                  <input
                    type="number"
                    className={`${inputCls} col-span-2`}
                    placeholder="Qty"
                    value={it.qty}
                    onChange={(e) => updateItem(idx, "qty", e.target.value)}
                  />
                  <input
                    className={`${inputCls} col-span-1`}
                    placeholder="Unit"
                    value={it.unit}
                    onChange={(e) => updateItem(idx, "unit", e.target.value)}
                  />
                  <input
                    type="number"
                    className={`${inputCls} col-span-2`}
                    placeholder="Rate &#x20B9;"
                    value={it.rate}
                    onChange={(e) => updateItem(idx, "rate", e.target.value)}
                  />
                  <button
                    onClick={() => {
                      if (window.confirm("Are you sure you want to remove this item?")) removeItemRow(idx);
                    }}
                    className="col-span-1 text-neutral-300 hover:text-red-600"
                  >
                    <Trash2 size={15} />
                  </button>
                </div>
              ))}
            </div>
          </div>

          <div className="border-t border-neutral-100 pt-3 mt-3 flex justify-end">
            <div className="w-64 text-sm space-y-1">
              <div className="flex justify-between text-neutral-500">
                <span>Subtotal</span>
                <span>{fmt(subtotal)}</span>
              </div>
              {form.taxType === "CGST_SGST" && (
                <>
                  <div className="flex justify-between text-neutral-500">
                    <span>CGST (9%)</span>
                    <span>{fmt(cgst)}</span>
                  </div>
                  <div className="flex justify-between text-neutral-500">
                    <span>SGST (9%)</span>
                    <span>{fmt(sgst)}</span>
                  </div>
                </>
              )}
              {form.taxType === "IGST" && (
                <div className="flex justify-between text-neutral-500">
                  <span>IGST (18%)</span>
                  <span>{fmt(igst)}</span>
                </div>
              )}
              {form.taxType === "None" && (
                <div className="flex justify-between text-neutral-500">
                  <span>Tax</span>
                  <span>None</span>
                </div>
              )}
              <div className="flex justify-between font-semibold text-neutral-800 border-t border-neutral-200 pt-1">
                <span>Grand Total</span>
                <span>{fmt(grandTotal)}</span>
              </div>
            </div>
          </div>

          <div className="border-t border-neutral-100 pt-3 mt-3">
            <Field label="Notes">
              <textarea
                className={`${inputCls} w-full`}
                rows={3}
                value={form.notes}
                onChange={(e) => setForm({ ...form, notes: e.target.value })}
                placeholder="Payment terms, special instructions, etc."
              />
            </Field>
          </div>

          {activeId && <AttachmentsField recordId={activeId} label="Attachments" />}
          <div className="mt-4 flex justify-end">
            <AddButton onClick={save} text={editingId ? "Update purchase order" : "Save purchase order"} />
          </div>
        </Modal>
      )}
    </div>
  );
}

function PurchaseOrderPrintLayout({ po, company }) {
  const subtotal = (po.items || []).reduce((s, i) => s + Number(i.qty || 0) * Number(i.rate || 0), 0);
  const taxRate = po.taxType === "None" ? 0 : 0.18;
  const taxAmount = Math.round(subtotal * taxRate);
  const cgst = po.taxType === "CGST_SGST" ? Math.round(subtotal * 0.09) : 0;
  const sgst = po.taxType === "CGST_SGST" ? taxAmount - cgst : 0;
  const igst = po.taxType === "IGST" ? taxAmount : 0;
  const grandTotal = subtotal + taxAmount;

  return (
    <div style={{ fontFamily: "Arial, sans-serif", padding: 24 }}>
      <div style={{ display: "flex", justifyContent: "space-between" }}>
        <div>
          <h1 style={{ fontSize: 20, marginBottom: 2 }}>{company?.name || "Company"}</h1>
          <p style={{ fontSize: 12, color: "#666", margin: 0 }}>{company?.address}</p>
          <p style={{ fontSize: 12, color: "#666", margin: 0 }}>GSTIN: {company?.gstin || "\u2014"}</p>
        </div>
        <div style={{ textAlign: "right" }}>
          <h2 style={{ fontSize: 18, margin: 0 }}>PURCHASE ORDER</h2>
          <p style={{ fontSize: 12, margin: 0 }}>PO No: <strong>{po.poNumber}</strong></p>
          <p style={{ fontSize: 12, margin: 0 }}>Date: {formatDateDMY(po.date)}</p>
          {po.projectId ? <p style={{ fontSize: 12, margin: 0 }}>Project ID: <strong>{po.projectId}</strong></p> : null}
        </div>
      </div>

      <div style={{ display: "flex", justifyContent: "space-between", marginTop: 24 }}>
        <div>
          <p style={{ fontSize: 12, fontWeight: "bold", marginBottom: 2 }}>Vendor</p>
          <p style={{ fontSize: 12, margin: 0 }}>{po.vendorName}</p>
          <p style={{ fontSize: 12, margin: 0, color: "#666" }}>{po.vendorAddress}</p>
          <p style={{ fontSize: 12, margin: 0, color: "#666" }}>GSTIN: {po.vendorGstin || "\u2014"}</p>
        </div>
        <div style={{ textAlign: "right" }}>
          <p style={{ fontSize: 12, fontWeight: "bold", marginBottom: 2 }}>Deliver to</p>
          <p style={{ fontSize: 12, margin: 0, color: "#666" }}>{po.deliveryAddress || company?.address || "\u2014"}</p>
        </div>
      </div>

      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11, marginTop: 24 }}>
        <thead>
          <tr style={{ borderBottom: "1px solid #333" }}>
            <th style={{ textAlign: "left", padding: 6 }}>Description</th>
            <th style={{ textAlign: "left", padding: 6 }}>HSN</th>
            <th style={{ textAlign: "right", padding: 6 }}>Qty</th>
            <th style={{ textAlign: "left", padding: 6 }}>Unit</th>
            <th style={{ textAlign: "right", padding: 6 }}>Rate</th>
            <th style={{ textAlign: "right", padding: 6 }}>Amount</th>
          </tr>
        </thead>
        <tbody>
          {(po.items || []).map((it) => (
            <tr key={it.id} style={{ borderBottom: "1px solid #eee" }}>
              <td style={{ padding: 6 }}>{it.description}</td>
              <td style={{ padding: 6 }}>{it.hsn || "\u2014"}</td>
              <td style={{ padding: 6, textAlign: "right" }}>{it.qty}</td>
              <td style={{ padding: 6 }}>{it.unit}</td>
              <td style={{ padding: 6, textAlign: "right" }}>{fmt(it.rate)}</td>
              <td style={{ padding: 6, textAlign: "right" }}>{fmt(Number(it.qty || 0) * Number(it.rate || 0))}</td>
            </tr>
          ))}
        </tbody>
      </table>

      <div style={{ display: "flex", justifyContent: "flex-end", marginTop: 12 }}>
        <table style={{ fontSize: 12, width: 260 }}>
          <tbody>
            <tr><td style={{ padding: 3 }}>Subtotal</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(subtotal)}</td></tr>
            {po.taxType === "CGST_SGST" && (
              <>
                <tr><td style={{ padding: 3 }}>CGST (9%)</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(cgst)}</td></tr>
                <tr><td style={{ padding: 3 }}>SGST (9%)</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(sgst)}</td></tr>
              </>
            )}
            {po.taxType === "IGST" && (
              <tr><td style={{ padding: 3 }}>IGST (18%)</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(igst)}</td></tr>
            )}
            {po.taxType === "None" && (
              <tr><td style={{ padding: 3 }}>Tax</td><td style={{ padding: 3, textAlign: "right" }}>None</td></tr>
            )}
            <tr style={{ borderTop: "1px solid #333", fontWeight: "bold" }}>
              <td style={{ padding: 3 }}>Grand Total</td><td style={{ padding: 3, textAlign: "right" }}>{fmt(grandTotal)}</td>
            </tr>
          </tbody>
        </table>
      </div>

      {po.notes && (
        <div style={{ marginTop: 24 }}>
          <p style={{ fontSize: 12, fontWeight: "bold", marginBottom: 4 }}>Notes</p>
          <p style={{ fontSize: 12, color: "#444", whiteSpace: "pre-wrap" }}>{po.notes}</p>
        </div>
      )}
    </div>
  );
}

// ---------- PAYROLL ----------
const EARNINGS_FIELDS = [
  { key: "basic", label: "Basic Salary" },
  { key: "hra", label: "HRA" },
  { key: "da", label: "DA" },
  { key: "conveyance", label: "Conveyance" },
  { key: "medical", label: "Medical" },
  { key: "specialAllowance", label: "Special Allowance" },
  { key: "travelAllowance", label: "Travel Allowance" },
  { key: "foodAllowance", label: "Food Allowance" },
  { key: "bonus", label: "Bonus" },
  { key: "incentive", label: "Incentive" },
  { key: "overtime", label: "Overtime" },
  { key: "arrears", label: "Arrears" },
  { key: "otherEarnings", label: "Other Earnings" },
];

const DEDUCTION_FIELDS = [
  { key: "pf", label: "PF" },
  { key: "esi", label: "ESI" },
  { key: "professionalTax", label: "Professional Tax" },
  { key: "tds", label: "TDS" },
  { key: "loanDeduction", label: "Loan Deduction" },
  { key: "advanceRecovery", label: "Advance Recovery" },
  { key: "leaveDeduction", label: "Leave Deduction" },
  { key: "insurance", label: "Insurance" },
  { key: "otherDeduction", label: "Other Deduction" },
];

const blankSlip = () => {
  const e = {}, d = {};
  EARNINGS_FIELDS.forEach((f) => (e[f.key] = ""));
  DEDUCTION_FIELDS.forEach((f) => (d[f.key] = ""));
  return {
    employeeRowId: "",
    month: thisMonthKey(),
    earnings: e,
    deductions: d,
    paymentMode: "Bank Transfer",
    transactionId: "",
    salaryStatus: "Pending",
    paymentDate: "",
  };
};

function attendanceSummary(attendance, employeeName, month) {
  const year = month.slice(0, 4);
  const rows = attendance.filter((a) => a.employeeName === employeeName && monthKey(a.date) === month);
  const yearRows = attendance.filter((a) => a.employeeName === employeeName && a.date.slice(0, 4) === year);
  return {
    present: rows.filter((r) => r.status === "Present").length,
    halfDay: rows.filter((r) => r.status === "Half-day").length,
    cl: rows.filter((r) => r.status === "CL").length,
    ml: rows.filter((r) => r.status === "ML").length,
    permission: rows.filter((r) => r.hasPermission).length,
    clYear: yearRows.filter((r) => r.status === "CL").length,
    mlYear: yearRows.filter((r) => r.status === "ML").length,
  };
}

// ---------- PAYROLL DASHBOARD ----------
const PAYSLIP_DUE_DAY = 2; // payslips are due on the 2nd of the following month
const prevMonthKey = () => {
  const [y, m] = thisMonthKey().split("-").map(Number);
  const d = new Date(y, m - 2, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
};
const monthTitle = (key) => {
  if (!key) return "";
  const [y, m] = key.split("-").map(Number);
  return new Date(y, m - 1, 1).toLocaleString("en-US", { month: "long", year: "numeric" });
};
const payslipDueDate = (key) => {
  const [y, m] = key.split("-").map(Number);
  const d = new Date(y, m, PAYSLIP_DUE_DAY); // month index m = following month
  return `${String(d.getDate()).padStart(2, "0")}/${String(d.getMonth() + 1).padStart(2, "0")}/${d.getFullYear()}`;
};

function DashCard({ children, tint }) {
  return (
    <div className={`rounded-2xl border border-neutral-200 shadow-sm p-5 ${tint ? "bg-gradient-to-br from-red-50 via-white to-white" : "bg-white"}`}>
      {children}
    </div>
  );
}
function IconTile({ icon: Icon, tone = "red" }) {
  const tones = { red: "bg-red-100 text-red-600", green: "bg-emerald-100 text-emerald-600", blue: "bg-sky-100 text-sky-600", amber: "bg-amber-100 text-amber-600", violet: "bg-violet-100 text-violet-600" };
  return <div className={`w-9 h-9 rounded-xl flex items-center justify-center ${tones[tone]}`}><Icon size={18} /></div>;
}
function Stat({ icon, tone, label, value, sub }) {
  return (
    <div className="flex items-center gap-3 min-w-0">
      <IconTile icon={icon} tone={tone} />
      <div className="min-w-0">
        <div className="text-[11px] text-neutral-500">{label}</div>
        <div className="text-base font-bold text-neutral-900 truncate">{value}</div>
        {sub && <div className="text-[10px] text-neutral-400">{sub}</div>}
      </div>
    </div>
  );
}

function PayrollDashboard({ rows, month, setMonth, slips, setSlips, company, isAdmin, setPrintContent, setPrintTitle }) {
  const [deliveryOpen, setDeliveryOpen] = useState(false);
  // One message for every employee. {name} {month} {net} {company} are filled in per person.
  // Remembered in this browser so it doesn't have to be retyped every month.
  const MAIL_KEY = "nova-payslip-mail-template";
  const DEFAULT_MAIL = {
    subject: "Payslip for {month} \u2013 {company}",
    body: "Dear {name},\n\nPlease find attached your payslip for {month}.\n\nRegards,\nHR \u2013 {company}",
  };
  const [mail, setMail] = useState(() => {
    try { const v = JSON.parse(localStorage.getItem(MAIL_KEY) || "null"); return v && v.subject !== undefined ? v : DEFAULT_MAIL; } catch { return DEFAULT_MAIL; }
  });
  const updateMail = (patch) => {
    const next = { ...mail, ...patch };
    setMail(next);
    try { localStorage.setItem(MAIL_KEY, JSON.stringify(next)); } catch { /* storage unavailable - message just isn't remembered */ }
  };
  const [downloading, setDownloading] = useState(false);

  const total = rows.length;
  const generatedRows = rows.filter((r) => r.generated);
  const generated = generatedRows.length;
  const gross = rows.reduce((s, r) => s + r.gross, 0);
  const deductions = rows.reduce((s, r) => s + r.deductions, 0);
  const net = rows.reduce((s, r) => s + r.net, 0);
  const genPct = total ? Math.round((generated / total) * 100) : 0; // "Payroll Generated" bar
  const paid = generatedRows.filter((r) => r.status === "Paid").length;
  const approvalPending = generated - paid;

  const emailOf = (r) => r.slip?.emailStatus || "Pending";
  const sent = generatedRows.filter((r) => emailOf(r) === "Sent").length;
  const failed = generatedRows.filter((r) => emailOf(r) === "Failed").length;
  const pendingMail = generated - sent - failed;

  // Overall progress = average of the five checklist steps, each counted by how many
  // employees have completed it - so 100% is reached only once every payslip is sent.
  const stepFractions = total
    ? [1, generated / total, paid / total, generated / total, sent / total]
    : [0, 0, 0, 0, 0];
  const pct = Math.round((stepFractions.reduce((a, b) => a + b, 0) / stepFractions.length) * 100);
  const complete = total > 0 && generated === total && paid === total && sent === total;
  const status = complete ? "Completed" : generated === 0 ? "Not Started" : "In-Progress";
  const statusTone = complete ? "bg-emerald-100 text-emerald-700" : generated === 0 ? "bg-neutral-100 text-neutral-600" : "bg-amber-100 text-amber-700";

  const [y, m] = month.split("-").map(Number);
  const dueDate = new Date(y, m, PAYSLIP_DUE_DAY);
  const overdue = new Date() > dueDate && generated < total;
  const health = complete ? { label: "Completed", cls: "bg-emerald-50 text-emerald-700" }
    : overdue ? { label: "Behind Schedule", cls: "bg-red-50 text-red-700" }
    : { label: "On Track", cls: "bg-emerald-50 text-emerald-700" };

  const checklist = [
    { label: "Attendance data fetched", done: total > 0 },
    { label: "Payroll calculated", done: generated > 0 },
    { label: "Payroll approved (all Paid)", done: total > 0 && paid === total },
    { label: "Payslips generated", done: total > 0 && generated === total },
    { label: "Payslips sent", done: total > 0 && sent === total },
  ];

  const setEmail = (slipId, value) => setSlips(slips.map((s) => (s.id === slipId ? { ...s, emailStatus: value } : s)));
  const markAllSent = () => {
    const ids = new Set(generatedRows.filter((r) => emailOf(r) === "Pending").map((r) => r.slip.id));
    setSlips(slips.map((s) => (ids.has(s.id) ? { ...s, emailStatus: "Sent" } : s)));
  };

  const R = 46, C = 2 * Math.PI * R;

  const fillTemplate = (text, r) =>
    String(text || "")
      .replace(/\{name\}/gi, r.emp.name || "")
      .replace(/\{month\}/gi, monthTitle(month))
      .replace(/\{net\}/gi, fmt(r.net))
      .replace(/\{company\}/gi, company?.name || "");
  // Opens a Gmail compose window in the browser with To / Subject / Message already filled in.
  // Gmail can't be given an attachment from a web page - the PDF is attached by hand before Send.
  const openGmail = (r) => {
    const url = `https://mail.google.com/mail/?view=cm&fs=1&to=${encodeURIComponent(r.emp.email)}&su=${encodeURIComponent(fillTemplate(mail.subject, r))}&body=${encodeURIComponent(fillTemplate(mail.body, r))}`;
    window.open(url, "_blank", "noopener,noreferrer");
  };
  const payslipFileName = (r) => `Payslip-${String(r.emp.name || "Employee").trim().replace(/\s+/g, "-")}-${month}`;
  const printPayslip = (r) => {
    setPrintTitle(payslipFileName(r));
    setPrintContent(<SalarySlipPrintLayout slip={r.slip} employee={r.emp} company={company} />);
  };
  // Saves one printable payslip file per employee, one after another (the app prepares one at a time).
  const downloadAll = async () => {
    setDownloading(true);
    for (const r of generatedRows) {
      printPayslip(r);
      await new Promise((res) => setTimeout(res, 1000));
    }
    setDownloading(false);
  };

  return (
    <div className="space-y-5">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <div className="flex items-center gap-3">
          <div className="w-1.5 h-12 rounded-full bg-red-600" />
          <div>
            <div className="text-2xl font-black tracking-wide text-neutral-900">NOVA</div>
            <div className="text-sm font-semibold text-neutral-700">Payroll Management</div>
            <div className="text-xs text-neutral-400">Monthly payroll processing and employee payslips</div>
          </div>
        </div>
        <div className="flex items-center gap-3">
          <input type="month" className={inputCls} value={month} onChange={(e) => e.target.value && setMonth(e.target.value)} />
          {isAdmin && <span className="px-3 py-1 rounded-full bg-red-50 text-red-700 border border-red-200 text-xs font-bold">Admin View</span>}
        </div>
      </div>

      <div className="grid lg:grid-cols-2 gap-4">
        {/* Payroll amount splitup */}
        <DashCard tint>
          <div className="flex items-center justify-between mb-4">
            <div className="font-bold text-neutral-900">{monthTitle(month)} Payroll &#x2013; Payroll Amount Splitup</div>
            <span className={`px-2.5 py-1 rounded-full text-[11px] font-bold ${statusTone}`}>{status}</span>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <Stat icon={Wallet} tone="red" label="Total Payout" value={fmt(net)} sub="Net across employees" />
            <Stat icon={Briefcase} tone="blue" label="Gross Salary" value={fmt(gross)} />
            <Stat icon={CreditCard} tone="amber" label="Total Deductions" value={fmt(deductions)} />
            <Stat icon={CheckCircle2} tone="green" label="Net Payable" value={fmt(net)} />
          </div>
        </DashCard>

        {/* Payroll summary */}
        <DashCard>
          <div className="font-bold text-neutral-900 mb-4">Payroll Summary</div>
          <div className="grid grid-cols-2 gap-4">
            <Stat icon={Users} tone="blue" label="Total Employees" value={total} />
            <Stat icon={FileText} tone="green" label="Payroll Generated" value={`${generated} / ${total}`} sub={`${approvalPending} not yet marked Paid`} />
          </div>
          <div className="mt-4 h-2 rounded-full bg-neutral-100 overflow-hidden">
            <div className="h-full bg-red-600 rounded-full transition-all" style={{ width: `${genPct}%` }} />
          </div>
        </DashCard>

        {/* Email delivery */}
        <DashCard>
          <div className="flex items-center justify-between mb-4">
            <div className="font-bold text-neutral-900">Email Delivery</div>
            <button
              onClick={() => setDeliveryOpen(true)}
              className="inline-flex items-center gap-1.5 bg-red-600 hover:bg-red-700 text-white text-xs font-semibold px-3 py-1.5 rounded-lg"
            >
              <Send size={13} /> Send Payslips
            </button>
          </div>
          <div className="grid grid-cols-2 gap-4">
            <Stat icon={CalendarDays} tone="violet" label="Next Due Date" value={payslipDueDate(month)} />
            <Stat icon={CheckCircle2} tone="green" label="Sent" value={sent} />
            <Stat icon={Clock} tone="amber" label="Pending" value={pendingMail} />
            <Stat icon={XCircle} tone="red" label="Failed" value={failed} />
          </div>
        </DashCard>

        {/* Insights */}
        <DashCard>
          <div className="font-bold text-neutral-900 mb-4">Payroll Insights</div>
          <div className="flex items-center gap-5 flex-wrap">
            <div className="relative w-28 h-28 shrink-0">
              <svg viewBox="0 0 110 110" className="w-28 h-28 -rotate-90">
                <circle cx="55" cy="55" r={R} fill="none" stroke="#f1f1f1" strokeWidth="10" />
                <circle cx="55" cy="55" r={R} fill="none" stroke="#dc2626" strokeWidth="10" strokeLinecap="round"
                  strokeDasharray={C} strokeDashoffset={C * (1 - pct / 100)} />
              </svg>
              <div className="absolute inset-0 flex flex-col items-center justify-center">
                <div className="text-xl font-black text-neutral-900">{pct}%</div>
                <div className="text-[10px] text-neutral-500">Completed</div>
              </div>
            </div>
            <ul className="space-y-1.5 text-xs flex-1 min-w-[160px]">
              {checklist.map((c) => (
                <li key={c.label} className="flex items-center gap-2">
                  {c.done ? <CheckCircle2 size={14} className="text-emerald-600" /> : <Clock size={14} className="text-neutral-300" />}
                  <span className={c.done ? "text-neutral-800" : "text-neutral-400"}>{c.label}</span>
                </li>
              ))}
            </ul>
            <div className={`flex items-center gap-1.5 px-3 py-2 rounded-xl text-xs font-bold ${health.cls}`}>
              <Trophy size={15} /> {health.label}
            </div>
          </div>
        </DashCard>
      </div>

      {deliveryOpen && (
        <Modal title={`Send payslips \u2013 ${monthTitle(month)}`} onClose={() => setDeliveryOpen(false)} wide>
          <div className="space-y-4">
            <div className="flex items-start gap-2 bg-sky-50 border border-sky-200 rounded-lg p-3 text-xs text-sky-800">
              <Info size={14} className="mt-0.5 shrink-0" />
              <span>
                1) Write the message once below. 2) For each employee: <b>PDF</b> to get the payslip file, then <b>Open Gmail</b> &#x2014; a draft opens with their Mail ID and your message, attach the payslip and press Send.
                3) Set the status to <b>Sent</b>. Gmail opens in the account you're signed in to in this browser.
              </span>
            </div>

            <div className="border border-neutral-200 rounded-xl p-3 space-y-2">
              <div className="text-sm font-bold text-neutral-800">Message (same for every employee)</div>
              <input className={`${inputCls} w-full`} placeholder="Subject" value={mail.subject} onChange={(e) => updateMail({ subject: e.target.value })} />
              <textarea className={`${inputCls} w-full`} rows={6} placeholder="Message" value={mail.body} onChange={(e) => updateMail({ body: e.target.value })} />
              <div className="flex items-center justify-between flex-wrap gap-2 text-[11px] text-neutral-400">
                <span>Fills in automatically: {"{name}"} {"{month}"} {"{net}"} {"{company}"}</span>
                <button type="button" onClick={() => updateMail(DEFAULT_MAIL)} className="font-semibold text-red-600 hover:text-red-700">Reset message</button>
              </div>
            </div>

            {generated === 0 ? (
              <div className="text-sm text-neutral-500 py-6 text-center">No payslips generated for this month yet.</div>
            ) : (
              <div className="border border-neutral-200 rounded-lg divide-y divide-neutral-100 max-h-72 overflow-auto">
                {generatedRows.map((r) => (
                  <div key={r.slip.id} className="flex items-center justify-between gap-3 px-3 py-2 text-sm flex-wrap">
                    <div className="min-w-0">
                      <div className="font-semibold text-neutral-800 truncate">{r.emp.name}</div>
                      <div className="text-[11px] text-neutral-400">
                        {r.emp.email ? r.emp.email : <span className="text-amber-600">Mail ID missing &#x2014; add it in Employee Master Data</span>} &#xB7; Net {fmt(r.net)}
                      </div>
                    </div>
                    <div className="flex items-center gap-3">
                      <button onClick={() => printPayslip(r)} className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700">
                        <Printer size={13} /> PDF
                      </button>
                      <button
                        onClick={() => openGmail(r)}
                        disabled={!r.emp.email}
                        className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700 disabled:text-neutral-300 disabled:cursor-not-allowed"
                      >
                        <Mail size={13} /> Open Gmail
                      </button>
                      <select className={inputCls + " !w-28"} value={emailOf(r)} onChange={(e) => setEmail(r.slip.id, e.target.value)}>
                        <option>Pending</option>
                        <option>Sent</option>
                        <option>Failed</option>
                      </select>
                    </div>
                  </div>
                ))}
              </div>
            )}
            <div className="flex justify-between items-center flex-wrap gap-2">
              <button onClick={downloadAll} disabled={generated === 0 || downloading}
                className="inline-flex items-center gap-1.5 border border-neutral-300 hover:border-red-400 hover:text-red-600 disabled:opacity-40 text-neutral-700 text-xs font-semibold px-3 py-2 rounded-lg">
                <Printer size={13} /> {downloading ? "Preparing\u2026" : "Download all payslips"}
              </button>
              <button onClick={markAllSent} disabled={pendingMail === 0}
                className="inline-flex items-center gap-1.5 bg-red-600 disabled:bg-neutral-300 hover:bg-red-700 text-white text-xs font-semibold px-3 py-2 rounded-lg">
                <Mail size={13} /> Mark all pending as Sent
              </button>
            </div>
            <p className="text-[11px] text-neutral-400">
              "Download all" saves one payslip file per employee (the same file the PDF button gives). Open each file and choose Save as PDF in the print window. Your browser may ask to allow multiple downloads.
            </p>
          </div>
        </Modal>
      )}
    </div>
  );
}

function PayrollTab({ slips, setSlips, employees, attendance, company, isAdmin, setPrintContent, setPrintTitle }) {
  const [open, setOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [form, setForm] = useState(blankSlip());
  const [overviewMonth, setOverviewMonth] = useState(thisMonthKey());
  const [payTab, setPayTab] = useState("dashboard");
  const [dashMonth, setDashMonth] = useState(prevMonthKey());

  const selectedEmployee = employees.find((e) => e.id === form.employeeRowId);
  const att = selectedEmployee ? attendanceSummary(attendance, selectedEmployee.name, form.month) : null;

  const openAdd = () => { setForm(blankSlip()); setEditingId(null); setOpen(true); };
  const openEdit = (row) => { setForm({ ...blankSlip(), ...row }); setEditingId(row.id); setOpen(true); };

  const generateForEmployee = (emp, month) => {
    const base = blankSlip();
    setForm({
      ...base,
      month,
      employeeRowId: emp.id,
      earnings: { ...base.earnings, basic: emp.salary || "" },
      deductions: { ...base.deductions, pf: emp.pfContribution || "", esi: emp.esiContribution || "" },
    });
    setEditingId(null);
    setOpen(true);
  };

  const onEmployeeChange = (id) => {
    const emp = employees.find((e) => e.id === id);
    setForm({
      ...form,
      employeeRowId: id,
      earnings: {
        ...form.earnings,
        basic: emp ? emp.salary : form.earnings.basic,
      },
      deductions: {
        ...form.deductions,
        pf: emp ? emp.pfContribution : form.deductions.pf,
        esi: emp ? emp.esiContribution : form.deductions.esi,
      },
    });
  };

  const suggestLeaveDeduction = () => {
    if (!selectedEmployee || !att) return;
    const perDay = Number(selectedEmployee.salary || 0) / 30;
    const excessDays = Math.max(0, att.clYear - LEAVE_LIMITS.CL) + Math.max(0, att.mlYear - LEAVE_LIMITS.ML);
    const suggested = Math.round(perDay * excessDays);
    setForm({ ...form, deductions: { ...form.deductions, leaveDeduction: suggested } });
  };

  const gross = EARNINGS_FIELDS.reduce((s, f) => s + Number(form.earnings[f.key] || 0), 0);
  const totalDeductions = DEDUCTION_FIELDS.reduce((s, f) => s + Number(form.deductions[f.key] || 0), 0);
  const net = gross - totalDeductions;

  const save = () => {
    if (!form.employeeRowId || !form.month) return;
    if (editingId) {
      setSlips(slips.map((s) => (s.id === editingId ? { ...s, ...form, id: editingId } : s)));
    } else {
      setSlips([...slips, { id: uid(), ...form }]);
    }
    setForm(blankSlip());
    setEditingId(null);
    setOpen(false);
  };

  const nameFor = (rowId) => employees.find((e) => e.id === rowId)?.name || "\u2014";
  const totalOf = (s) => {
    const g = EARNINGS_FIELDS.reduce((sum, f) => sum + Number(s.earnings?.[f.key] || 0), 0);
    const d = DEDUCTION_FIELDS.reduce((sum, f) => sum + Number(s.deductions?.[f.key] || 0), 0);
    return { g, d, net: g - d };
  };
  const statusTone = { Paid: "green", Pending: "amber", Hold: "red" };

  // Merged view: every current employee, for the selected month, combining
  // live Employee master data + live Attendance with any saved slip.
  const rowsFor = (month, list = employees) => list.map((emp) => {
    const savedSlip = slips.find((s) => s.employeeRowId === emp.id && s.month === month);
    const att = attendanceSummary(attendance, emp.name, month);
    if (savedSlip) {
      const t = totalOf(savedSlip);
      return { emp, att, slip: savedSlip, gross: t.g, deductions: t.d, net: t.net, status: savedSlip.salaryStatus, generated: true };
    }
    const gross = Number(emp.salary || 0);
    const deductions = Number(emp.pfContribution || 0) + Number(emp.esiContribution || 0);
    return { emp, att, slip: null, gross, deductions, net: gross - deductions, status: "Not generated", generated: false };
  });
  const overviewRows = rowsFor(overviewMonth);
  const dashEmployees = employees.filter((e) => e.workStatus === "Active" || slips.some((s) => s.employeeRowId === e.id && s.month === dashMonth));
  const dashRows = rowsFor(dashMonth, dashEmployees);

  return (
    <div className="space-y-4">
      <div className="flex gap-2 border-b border-neutral-200 pb-3">
        {[["dashboard", "Dashboard"], ["slips", "Salary Slips"]].map(([id, label]) => (
          <button key={id} onClick={() => setPayTab(id)}
            className={`px-4 py-1.5 rounded-full text-sm font-semibold transition ${payTab === id ? "bg-red-600 text-white" : "bg-neutral-100 text-neutral-600 hover:bg-neutral-200"}`}>
            {label}
          </button>
        ))}
      </div>

      {payTab === "dashboard" && (
        <PayrollDashboard rows={dashRows} month={dashMonth} setMonth={setDashMonth} slips={slips} setSlips={setSlips}
          company={company} isAdmin={isAdmin} setPrintContent={setPrintContent} setPrintTitle={setPrintTitle} />
      )}

      {payTab === "slips" && (<>
      <div className="flex justify-between items-center flex-wrap gap-3">
        <div>
          <h2 className="font-bold text-lg text-neutral-900">Payroll</h2>
          <p className="text-xs text-neutral-400 mt-0.5">
            Every current employee, merged live with Attendance &#x2014; pick a month to see who's generated and who isn't.
          </p>
        </div>
        <AddButton onClick={openAdd} text="New salary slip" />
      </div>

      <div className="flex items-center gap-2">
        <span className="text-xs font-semibold text-neutral-500">Month:</span>
        <input type="month" className={inputCls} value={overviewMonth} onChange={(e) => setOverviewMonth(e.target.value)} />
      </div>

      <Table
        emptyMsg="Add employees first (Employee Master Data tab) to see them here."
        columns={[
          { key: "empId", label: "Emp ID", render: (r) => r.emp.employeeId || "\u2014" },
          { key: "employee", label: "Employee", render: (r) => r.emp.name },
          { key: "gross", label: "Gross", render: (r) => fmt(r.gross) },
          { key: "deductions", label: "Deductions", render: (r) => fmt(r.deductions) },
          { key: "net", label: "Net payable", render: (r) => fmt(r.net) },
          {
            key: "status",
            label: "Status",
            render: (r) => r.generated ? <Pill tone={statusTone[r.status] || "gray"}>{r.status}</Pill> : <Pill tone="gray">Not generated</Pill>,
          },
          {
            key: "action",
            label: "",
            render: (r) =>
              r.generated ? (
                <button
                  onClick={() => { setPrintTitle(`Salary-Slip-${r.emp.name}-${overviewMonth}`); setPrintContent(<SalarySlipPrintLayout slip={r.slip} employee={r.emp} company={company} />); }}
                  className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700"
                >
                  <Printer size={13} /> Print / PDF
                </button>
              ) : (
                <button
                  onClick={() => generateForEmployee(r.emp, overviewMonth)}
                  className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700"
                >
                  <Plus size={13} /> Generate slip
                </button>
              ),
          },
        ]}
        rows={overviewRows}
        hideActions
      />

      <h3 className="font-semibold text-sm text-neutral-600 mt-6">Generated slips &#x2014; {monthTitle(overviewMonth)}</h3>
      <Table
        emptyMsg={`No salary slips generated for ${monthTitle(overviewMonth)} yet.`}
        columns={[
          { key: "employee", label: "Employee", render: (r) => nameFor(r.employeeRowId) },
          { key: "month", label: "Month" },
          { key: "gross", label: "Gross", render: (r) => fmt(totalOf(r).g) },
          { key: "deductions", label: "Deductions", render: (r) => fmt(totalOf(r).d) },
          { key: "net", label: "Net payable", render: (r) => fmt(totalOf(r).net) },
          { key: "salaryStatus", label: "Status", render: (r) => <Pill tone={statusTone[r.salaryStatus] || "gray"}>{r.salaryStatus}</Pill> },
          {
            key: "print",
            label: "",
            render: (r) => {
              const emp = employees.find((e) => e.id === r.employeeRowId);
              return (
                <button
                  onClick={() => { setPrintTitle(`Salary-Slip-${nameFor(r.employeeRowId)}-${r.month}`); setPrintContent(<SalarySlipPrintLayout slip={r} employee={emp} company={company} />); }}
                  className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700"
                >
                  <Printer size={13} /> Print / PDF
                </button>
              );
            },
          },
        ]}
        rows={slips.filter((sl) => sl.month === overviewMonth)}
        onDelete={(id) => setSlips(slips.filter((s) => s.id !== id))}
        onEdit={openEdit}
      />
      </>)}

      {open && (
        <Modal title={editingId ? "Edit salary slip" : "New salary slip"} onClose={() => setOpen(false)}>
          <div className="space-y-4">
            <div className="grid grid-cols-2 gap-3">
              <Field label="Employee">
                <select className={inputCls} value={form.employeeRowId} onChange={(e) => onEmployeeChange(e.target.value)}>
                  <option value="">&#x2014; select &#x2014;</option>
                  {employees.map((e) => (
                    <option key={e.id} value={e.id}>{e.name}</option>
                  ))}
                </select>
              </Field>
              <Field label="Payroll month">
                <input type="month" className={inputCls} value={form.month} onChange={(e) => setForm({ ...form, month: e.target.value })} />
              </Field>
            </div>

            {selectedEmployee && (
              <div className="bg-neutral-50 border border-neutral-200 rounded-lg p-3 text-xs text-neutral-600 grid grid-cols-2 gap-x-4 gap-y-1">
                <div><strong>Emp ID:</strong> {selectedEmployee.employeeId || "\u2014"}</div>
                <div><strong>Department:</strong> {selectedEmployee.department || "\u2014"}</div>
                <div><strong>Designation:</strong> {selectedEmployee.role || "\u2014"}</div>
                <div><strong>Work status:</strong> {selectedEmployee.workStatus || "\u2014"}</div>
                <div><strong>DOJ:</strong> {formatDateDMY(selectedEmployee.joiningDate) || "\u2014"}</div>
                <div><strong>Bank:</strong> {selectedEmployee.bankName || "\u2014"} {selectedEmployee.accountNumber ? `(${selectedEmployee.accountNumber})` : ""}</div>
                <div><strong>IFSC:</strong> {selectedEmployee.ifsc || "\u2014"}</div>
                <div><strong>UAN (PF):</strong> {selectedEmployee.pfNumber || "\u2014"}</div>
                <div><strong>ESI No.:</strong> {selectedEmployee.esiNumber || "\u2014"}</div>
                <div><strong>PAN:</strong> {selectedEmployee.pan || "\u2014"}</div>
                {att && (
                  <div className="col-span-2 pt-1 border-t border-neutral-200 mt-1">
                    <strong>Attendance this month:</strong> Present {att.present} &#xB7; Half-day {att.halfDay} &#xB7; CL (YTD) {att.clYear}/{LEAVE_LIMITS.CL} &#xB7; ML (YTD) {att.mlYear}/{LEAVE_LIMITS.ML} &#xB7; Permission (month) {att.permission}/{LEAVE_LIMITS.Permission}{" "}
                    <button onClick={suggestLeaveDeduction} className="ml-2 text-red-600 font-semibold hover:text-red-700">
                      Suggest leave deduction
                    </button>
                  </div>
                )}
              </div>
            )}

            <div className="border-t border-neutral-100 pt-3">
              <div className="text-sm font-semibold text-neutral-700 mb-2">Earnings</div>
              <div className="grid grid-cols-3 gap-3">
                {EARNINGS_FIELDS.map((f) => (
                  <Field key={f.key} label={f.label}>
                    <input
                      type="number"
                      className={inputCls}
                      value={form.earnings[f.key]}
                      onChange={(e) => setForm({ ...form, earnings: { ...form.earnings, [f.key]: e.target.value } })}
                    />
                  </Field>
                ))}
              </div>
            </div>

            <div className="border-t border-neutral-100 pt-3">
              <div className="text-sm font-semibold text-neutral-700 mb-2">Deductions</div>
              <div className="grid grid-cols-3 gap-3">
                {DEDUCTION_FIELDS.map((f) => (
                  <Field key={f.key} label={f.label}>
                    <input
                      type="number"
                      className={inputCls}
                      value={form.deductions[f.key]}
                      onChange={(e) => setForm({ ...form, deductions: { ...form.deductions, [f.key]: e.target.value } })}
                    />
                  </Field>
                ))}
              </div>
            </div>

            <div className="flex justify-end gap-6 text-sm font-semibold border-t border-neutral-100 pt-3">
              <div>Gross: <span className="text-neutral-900">{fmt(gross)}</span></div>
              <div>Deductions: <span className="text-neutral-900">{fmt(totalDeductions)}</span></div>
              <div>Net payable: <span className="text-red-600">{fmt(net)}</span></div>
            </div>

            <div className="border-t border-neutral-100 pt-3">
              <div className="text-sm font-semibold text-neutral-700 mb-2">Payment information</div>
              <div className="grid grid-cols-2 gap-3">
                <Field label="Payment mode">
                  <select className={inputCls} value={form.paymentMode} onChange={(e) => setForm({ ...form, paymentMode: e.target.value })}>
                    <option>Bank Transfer</option>
                    <option>Cash</option>
                    <option>UPI</option>
                    <option>Cheque</option>
                  </select>
                </Field>
                <Field label="Transaction ID / UTR">
                  <input className={inputCls} value={form.transactionId} onChange={(e) => setForm({ ...form, transactionId: e.target.value })} />
                </Field>
                <Field label="Salary status">
                  <select className={inputCls} value={form.salaryStatus} onChange={(e) => setForm({ ...form, salaryStatus: e.target.value })}>
                    <option>Pending</option>
                    <option>Paid</option>
                    <option>Hold</option>
                  </select>
                </Field>
                <Field label="Payment date">
                  <DateInput className={inputCls} value={form.paymentDate} onChange={(e) => setForm({ ...form, paymentDate: e.target.value })} />
                </Field>
              </div>
            </div>
          </div>
          <div className="mt-4 flex justify-end">
            <AddButton onClick={save} text={editingId ? "Update slip" : "Save slip"} />
          </div>
        </Modal>
      )}
    </div>
  );
}

function SalarySlipPrintLayout({ slip, employee, company }) {
  const gross = EARNINGS_FIELDS.reduce((s, f) => s + Number(slip.earnings?.[f.key] || 0), 0);
  const totalDeductions = DEDUCTION_FIELDS.reduce((s, f) => s + Number(slip.deductions?.[f.key] || 0), 0);
  const net = gross - totalDeductions;
  const [year, mo] = (slip.month || "").split("-");
  const monthName = mo ? new Date(Number(year), Number(mo) - 1, 1).toLocaleString("en-IN", { month: "long" }) : "";
  const cell = { border: "1px solid #ddd", padding: "6px", fontSize: "12px" };
  const labelCell = { ...cell, background: "#f8f8f8", fontWeight: "bold", width: "18%" };

  return (
    <div style={{ fontFamily: "Arial, sans-serif", color: "#111", padding: "24px", maxWidth: "800px", margin: "0 auto" }}>
      <div style={{ borderBottom: "2px solid #dc2626", paddingBottom: "10px", marginBottom: "16px" }}>
        <div style={{ fontSize: "20px", fontWeight: "bold" }}>{company.name}</div>
        <div style={{ fontSize: "12px", color: "#555" }}>{company.address}</div>
      </div>

      <div style={{ textAlign: "center", fontSize: "16px", fontWeight: "bold", letterSpacing: "1px", margin: "6px 0" }}>
        SALARY SLIP
      </div>
      <div style={{ textAlign: "center", fontSize: "12px", marginBottom: "14px" }}>
        Payroll Month: <strong>{monthName}</strong> &nbsp; Payroll Year: <strong>{year}</strong>
      </div>

      <table style={{ width: "100%", borderCollapse: "collapse", marginBottom: "12px" }}>
        <tbody>
          <tr><td style={labelCell}>Employee Name</td><td style={cell}>{employee?.name}</td><td style={labelCell}>Employee ID</td><td style={cell}>{employee?.employeeId}</td></tr>
          <tr><td style={labelCell}>Department</td><td style={cell}>{employee?.department}</td><td style={labelCell}>Designation</td><td style={cell}>{employee?.role}</td></tr>
          <tr><td style={labelCell}>Work Status</td><td style={cell}>{employee?.workStatus}</td><td style={labelCell}>Date of Joining</td><td style={cell}>{formatDateDMY(employee?.joiningDate)}</td></tr>
          <tr><td style={labelCell}>Bank Name</td><td style={cell}>{employee?.bankName}</td><td style={labelCell}>Account Number</td><td style={cell}>{employee?.accountNumber}</td></tr>
          <tr><td style={labelCell}>IFSC Code</td><td style={cell}>{employee?.ifsc}</td><td style={labelCell}>UAN (PF)</td><td style={cell}>{employee?.pfNumber}</td></tr>
          <tr><td style={labelCell}>ESI Number</td><td style={cell}>{employee?.esiNumber}</td><td style={labelCell}>PAN Number</td><td style={cell}>{employee?.pan}</td></tr>
          <tr><td style={labelCell}>Aadhaar Number</td><td style={cell}>{employee?.aadhaar}</td><td style={labelCell}>Payment Date</td><td style={cell}>{formatDateDMY(slip.paymentDate)}</td></tr>
        </tbody>
      </table>

      <div style={{ fontSize: "13px", fontWeight: "bold", margin: "12px 0 6px" }}>EARNINGS &amp; DEDUCTIONS</div>
      <table style={{ width: "100%", borderCollapse: "collapse", marginBottom: "12px" }}>
        <thead>
          <tr style={{ background: "#f3f3f3" }}>
            <th style={cell}>Earnings</th><th style={{ ...cell, textAlign: "right" }}>Amount (&#x20B9;)</th>
            <th style={cell}>Deductions</th><th style={{ ...cell, textAlign: "right" }}>Amount (&#x20B9;)</th>
          </tr>
        </thead>
        <tbody>
          {Array.from({ length: Math.max(EARNINGS_FIELDS.length, DEDUCTION_FIELDS.length) }).map((_, i) => {
            const e = EARNINGS_FIELDS[i];
            const d = DEDUCTION_FIELDS[i];
            return (
              <tr key={i}>
                <td style={cell}>{e ? e.label : ""}</td>
                <td style={{ ...cell, textAlign: "right" }}>{e ? fmt(slip.earnings[e.key] || 0) : ""}</td>
                <td style={cell}>{d ? d.label : ""}</td>
                <td style={{ ...cell, textAlign: "right" }}>{d ? fmt(slip.deductions[d.key] || 0) : ""}</td>
              </tr>
            );
          })}
          <tr style={{ fontWeight: "bold" }}>
            <td style={cell}>Gross Earnings</td>
            <td style={{ ...cell, textAlign: "right" }}>{fmt(gross)}</td>
            <td style={cell}>Total Deductions</td>
            <td style={{ ...cell, textAlign: "right" }}>{fmt(totalDeductions)}</td>
          </tr>
          <tr style={{ fontWeight: "bold", background: "#fef2f2" }}>
            <td style={cell} colSpan={3}>Net Salary Payable</td>
            <td style={{ ...cell, textAlign: "right" }}>{fmt(net)}</td>
          </tr>
        </tbody>
      </table>

      <div style={{ fontSize: "13px", fontWeight: "bold", margin: "12px 0 6px" }}>Payment Information</div>
      <table style={{ width: "100%", borderCollapse: "collapse", marginBottom: "16px" }}>
        <tbody>
          <tr><td style={labelCell}>Payment Mode</td><td style={cell}>{slip.paymentMode}</td><td style={labelCell}>Transaction ID / UTR</td><td style={cell}>{slip.transactionId}</td></tr>
          <tr><td style={labelCell}>Salary Status</td><td style={cell} colSpan={3}>{slip.salaryStatus}</td></tr>
        </tbody>
      </table>

      <div style={{ fontSize: "10px", color: "#777", marginBottom: "36px" }}>
        This is a computer-generated salary slip.
      </div>

      <table style={{ width: "100%", fontSize: "12px" }}>
        <tbody>
          <tr>
            <td style={{ width: "33%" }}>____________________<br />Employee Signature</td>
            <td style={{ width: "33%" }}>____________________<br />HR Manager</td>
            <td style={{ width: "33%" }}>____________________<br />Authorized Signatory</td>
          </tr>
        </tbody>
      </table>
    </div>
  );
}

// ---------- LEGAL DOCUMENTS ----------
const LEGAL_CATEGORIES = [
  "Incorporation Certificate", "GST Certificate", "PAN", "Lease Agreement",
  "MOA / AOA", "Trade License", "Trademark / IP", "Insurance Policy",
  "Bank Documents", "Other",
];

const blankLegalDoc = () => ({
  title: "",
  category: "Incorporation Certificate",
  issueDate: "",
  expiryDate: "",
  notes: "",
});

function expiryTone(expiryDate) {
  if (!expiryDate) return null;
  const days = (new Date(expiryDate) - new Date(todayISO())) / (1000 * 60 * 60 * 24);
  if (days < 0) return { tone: "red", text: "Expired" };
  if (days <= 30) return { tone: "amber", text: `Expires in ${Math.ceil(days)}d` };
  return { tone: "green", text: "Valid" };
}

function LegalDocsTab({ docs, setDocs, customCategories, setCustomCategories }) {
  const [open, setOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [activeId, setActiveId] = useState(null);
  const [form, setForm] = useState(blankLegalDoc());
  const [showNewCategory, setShowNewCategory] = useState(false);
  const [newCategoryText, setNewCategoryText] = useState("");

  const openAdd = () => { setForm(blankLegalDoc()); setEditingId(null); setActiveId(uid()); setShowNewCategory(false); setOpen(true); };
  const openEdit = (row) => { setForm({ ...blankLegalDoc(), ...row }); setEditingId(row.id); setActiveId(row.id); setShowNewCategory(false); setOpen(true); };

  const save = () => {
    if (!form.title) return;
    if (editingId) {
      setDocs(docs.map((d) => (d.id === editingId ? { ...d, ...form, id: editingId } : d)));
    } else {
      setDocs([...docs, { id: activeId, ...form }]);
    }
    setForm(blankLegalDoc());
    setEditingId(null);
    setOpen(false);
  };

  // Built-in categories stay fixed; your own categories slot in before "Other",
  // which always stays available as a catch-all fallback.
  const allCategories = [...LEGAL_CATEGORIES.filter((c) => c !== "Other"), ...customCategories, "Other"];

  const addCustomCategory = () => {
    const name = newCategoryText.trim();
    if (!name) return;
    const exists = allCategories.some((c) => c.toLowerCase() === name.toLowerCase());
    if (!exists) setCustomCategories([...customCategories, name]);
    setForm({ ...form, category: name });
    setNewCategoryText("");
    setShowNewCategory(false);
  };

  const removeCustomCategory = (name) => {
    setCustomCategories(customCategories.filter((c) => c !== name));
  };

  return (
    <div className="space-y-4">
      <div>
        <h2 className="font-bold text-lg text-neutral-900">Legal Documents</h2>
        <p className="text-xs text-neutral-400 mt-0.5">
          Company-wide records &#x2014; incorporation certificate, GST certificate, lease agreement, and other documents not tied to a specific transaction.
        </p>
      </div>

      {customCategories.length > 0 && (
        <div className="bg-white border border-neutral-200 rounded-xl p-3">
          <div className="text-[11px] font-semibold text-neutral-400 uppercase tracking-wide mb-1.5">Your custom categories</div>
          <div className="flex flex-wrap gap-1.5">
            {customCategories.map((c) => (
              <span key={c} className="inline-flex items-center gap-1 text-xs font-semibold bg-blue-50 text-blue-700 border border-blue-200 rounded-full pl-2.5 pr-1.5 py-0.5">
                {c}
                <button onClick={() => removeCustomCategory(c)} className="text-blue-400 hover:text-red-600" title="Remove this category">
                  <X size={12} />
                </button>
              </span>
            ))}
          </div>
        </div>
      )}

      <div className="flex justify-end">
        <AddButton onClick={openAdd} text="Add document" />
      </div>

      <Table
        emptyMsg="No legal documents added yet."
        columns={[
          { key: "title", label: "Document" },
          { key: "category", label: "Category" },
          { key: "issueDate", label: "Issued" },
          {
            key: "expiryDate",
            label: "Expiry",
            render: (r) => {
              const info = expiryTone(r.expiryDate);
              return r.expiryDate ? (
                <span>
                  {formatDateDMY(r.expiryDate)} {info && <Pill tone={info.tone}>{info.text}</Pill>}
                </span>
              ) : (
                <span className="text-neutral-400">No expiry</span>
              );
            },
          },
          { key: "notes", label: "Notes" },
        ]}
        rows={[...docs].sort((a, b) => (a.title > b.title ? 1 : -1))}
        onDelete={(id) => setDocs(docs.filter((d) => d.id !== id))}
        onEdit={openEdit}
      />

      {open && (
        <Modal title={editingId ? "Edit legal document" : "Add legal document"} onClose={() => setOpen(false)}>
          <div className="grid grid-cols-2 gap-3">
            <Field label="Document title">
              <input className={inputCls} value={form.title} onChange={(e) => setForm({ ...form, title: e.target.value })} placeholder="e.g. Certificate of Incorporation" />
            </Field>
            <Field label="Category">
              <select
                className={inputCls}
                value={showNewCategory ? "__new__" : form.category}
                onChange={(e) => {
                  if (e.target.value === "__new__") {
                    setShowNewCategory(true);
                  } else {
                    setShowNewCategory(false);
                    setForm({ ...form, category: e.target.value });
                  }
                }}
              >
                {allCategories.map((c) => <option key={c}>{c}</option>)}
                <option value="__new__">+ Add new category&#x2026;</option>
              </select>
              {showNewCategory && (
                <div className="flex gap-2 mt-1.5">
                  <input
                    className={inputCls}
                    placeholder="e.g. Fire Safety Certificate"
                    value={newCategoryText}
                    onChange={(e) => setNewCategoryText(e.target.value)}
                    onKeyDown={(e) => e.key === "Enter" && (e.preventDefault(), addCustomCategory())}
                  />
                  <button
                    onClick={addCustomCategory}
                    className="shrink-0 bg-red-600 hover:bg-red-700 text-white text-sm font-semibold px-3 rounded-lg transition"
                  >
                    Add
                  </button>
                </div>
              )}
              {!showNewCategory && (
                <span className="text-[11px] text-neutral-400">Don't see the right one? Pick "+ Add new category&#x2026;" &#x2014; it'll be saved for next time.</span>
              )}
            </Field>
            <Field label="Issue date">
              <DateInput className={inputCls} value={form.issueDate} onChange={(e) => setForm({ ...form, issueDate: e.target.value })} />
            </Field>
            <Field label="Expiry date (if applicable)">
              <DateInput className={inputCls} value={form.expiryDate} onChange={(e) => setForm({ ...form, expiryDate: e.target.value })} />
            </Field>
            <div className="col-span-2">
              <Field label="Notes">
                <input className={inputCls} value={form.notes} onChange={(e) => setForm({ ...form, notes: e.target.value })} />
              </Field>
            </div>
          </div>
          {activeId && <AttachmentsField recordId={activeId} label="Document file(s)" />}
          <div className="mt-4 flex justify-end">
            <AddButton onClick={save} text={editingId ? "Update document" : "Save document"} />
          </div>
        </Modal>
      )}
    </div>
  );
}

// ---------- CLIENT / VENDOR REGISTRATION ----------
function formatGSTIN(raw) {
  return raw.replace(/[^a-zA-Z0-9]/g, "").toUpperCase().slice(0, 15);
}
const GSTIN_REGEX = /^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}Z[0-9A-Z]{1}$/;
// Enforces the GSTIN shape live, position by position - same approach as
// formatPanStrict, since a GSTIN literally has a PAN embedded inside it
// (positions 3-12): 2 digits (state code) + 5 letters + 4 digits + 1 letter
// (that's the embedded PAN) + 1 entity code (1-9 or A-Z) + a fixed "Z" +
// 1 checksum character. A wrong-type keystroke for the current position is
// simply dropped instead of being accepted and only flagged later.
function formatGSTINStrict(raw) {
  const cleaned = raw.toUpperCase().replace(/[^A-Z0-9]/g, "");
  let result = "";
  for (const ch of cleaned) {
    const pos = result.length;
    if (pos < 2) {
      if (/[0-9]/.test(ch)) result += ch;
    } else if (pos < 7) {
      if (/[A-Z]/.test(ch)) result += ch;
    } else if (pos < 11) {
      if (/[0-9]/.test(ch)) result += ch;
    } else if (pos === 11) {
      if (/[A-Z]/.test(ch)) result += ch;
    } else if (pos === 12) {
      if (/[1-9A-Z]/.test(ch)) result += ch;
    } else if (pos === 13) {
      if (ch === "Z") result += ch;
    } else if (pos === 14) {
      if (/[0-9A-Z]/.test(ch)) result += ch;
    }
    if (result.length === 15) break;
  }
  return result;
}

const blankPartyReg = () => ({
  partyType: "Client",
  name: "",
  address: "",
  gstin: "",
  msmeStatus: "Non-MSME",
  beneficiaryName: "",
  bankName: "",
  accountNumber: "",
  ifsc: "",
  authority1Name: "",
  authority1Contact: "",
  authority1Email: "",
  authority2Name: "",
  authority2Contact: "",
  authority2Email: "",
});

// ---- Client / Vendor Excel import ----
// Today the sheet has ONE column - "Company Name" - and every other detail is
// filled in later in the app. The importer is alias-driven for every registration
// field though, so when the sheet grows (GSTIN, address, bank details, contacts-)
// those columns are picked up automatically with no code change. A column the app
// doesn't recognise is simply never read.
const PARTY_IMPORT_ALIASES = {
  name: ["companyname", "company", "name", "vendorname", "clientname", "partyname", "party", "vendor", "client", "suppliername", "supplier"],
  address: ["address", "registeredofficeaddress", "registeredaddress", "officeaddress"],
  gstin: ["gstin", "gstinno", "gstno", "gstnumber", "gst"],
  msmeStatus: ["msmestatus", "msme"],
  beneficiaryName: ["beneficiaryname", "beneficiary"],
  bankName: ["bankname", "bank"],
  accountNumber: ["accountnumber", "accountno", "accno", "bankaccountnumber"],
  ifsc: ["ifsc", "ifsccode"],
  authority1Name: ["authority1name", "primarycontactname", "contactperson", "contactname"],
  authority1Contact: ["authority1contact", "primarycontact", "contactnumber", "phone", "mobile"],
  authority1Email: ["authority1email", "primaryemail", "email"],
  authority2Name: ["authority2name", "secondarycontactname"],
  authority2Contact: ["authority2contact", "secondarycontact"],
  authority2Email: ["authority2email", "secondaryemail"],
};
const PARTY_TEMPLATE_COLUMNS = [{ label: "Company Name" }];
const partyNameKey = (n) => String(n || "").trim().toLowerCase().replace(/\s+/g, " ");

function downloadPartyTemplate() {
  exportExcel([], PARTY_TEMPLATE_COLUMNS.map((c) => ({ label: c.label, value: () => "" })), "Nova-Client-Vendor-Import-Template", "Companies");
}

// Reads an uploaded workbook (.xlsx/.xls/.csv) and adds every company as a new
// registration of `partyType` (the Client / Vendor view that's open). A name that
// is already registered under that type - or repeated within the file - is skipped
// rather than duplicated, so re-uploading the same file is safe.
async function parsePartyExcelFile(file, partyType, existing) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });

  const seen = new Set(existing.filter((r) => r.partyType === partyType).map((r) => partyNameKey(r.name)));
  const fresh = [];
  let duplicates = 0, blank = 0;

  rows.forEach((row) => {
    const norm = {};
    Object.entries(row).forEach(([k, v]) => { norm[normalizeHeader(k)] = v; });
    const get = (field) => {
      for (const alias of PARTY_IMPORT_ALIASES[field]) {
        if (norm[alias] !== undefined && String(norm[alias]).trim() !== "") return String(norm[alias]).trim();
      }
      return "";
    };
    let name = get("name");
    // A one-column sheet whose header isn't a recognised name (e.g. "Vendors")
    // still works - the first column is taken as the company name.
    if (!name && Object.keys(row).length) name = String(Object.values(row)[0] ?? "").trim();
    if (!name) { blank += 1; return; }
    const key = partyNameKey(name);
    if (seen.has(key)) { duplicates += 1; return; }
    seen.add(key);

    const msmeRaw = get("msmeStatus").toLowerCase();
    fresh.push({
      id: uid(),
      ...blankPartyReg(),
      partyType,
      name,
      address: get("address"),
      gstin: formatGSTINStrict(get("gstin")),
      msmeStatus: msmeRaw ? (msmeRaw.includes("non") || msmeRaw === "no" ? "Non-MSME" : "MSME") : "Non-MSME",
      beneficiaryName: get("beneficiaryName"),
      bankName: get("bankName"),
      accountNumber: formatAccountNumber(get("accountNumber")),
      ifsc: get("ifsc"),
      authority1Name: get("authority1Name"),
      authority1Contact: get("authority1Contact"),
      authority1Email: get("authority1Email"),
      authority2Name: get("authority2Name"),
      authority2Contact: get("authority2Contact"),
      authority2Email: get("authority2Email"),
    });
  });

  return { fresh, added: fresh.length, duplicates, blank, totalRows: rows.length };
}

function PartyRegistrationTab({ registrations, setRegistrations, company, setPrintContent, setPrintTitle }) {
  const [open, setOpen] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [activeId, setActiveId] = useState(null);
  const [form, setForm] = useState(blankPartyReg());
  const [query, setQuery] = useState("");
  const [viewType, setViewType] = useState("Client");
  const [importResult, setImportResult] = useState(null); // { added, duplicates, blank, totalRows, partyType } | { error }
  const [importing, setImporting] = useState(false);

  const handleImportFile = async (e) => {
    const file = e.target.files?.[0];
    e.target.value = ""; // so re-selecting the same file triggers onChange again
    if (!file) return;
    setImporting(true);
    setImportResult(null);
    try {
      const { fresh, added, duplicates, blank, totalRows } = await parsePartyExcelFile(file, viewType, registrations);
      if (fresh.length) setRegistrations([...registrations, ...fresh]);
      setImportResult({ added, duplicates, blank, totalRows, partyType: viewType });
    } catch (err) {
      setImportResult({ error: "Couldn't read that file. Use the Template button for the expected format, or make sure it's a valid .xlsx/.xls/.csv file." });
    }
    setImporting(false);
  };

  const openAdd = () => { setForm({ ...blankPartyReg(), partyType: viewType }); setEditingId(null); setActiveId(uid()); setOpen(true); };
  const openEdit = (row) => { setForm({ ...blankPartyReg(), ...row }); setEditingId(row.id); setActiveId(row.id); setOpen(true); };

  const save = () => {
    if (!form.name) return;
    if (editingId) {
      setRegistrations(registrations.map((r) => (r.id === editingId ? { ...r, ...form, id: editingId } : r)));
    } else {
      setRegistrations([...registrations, { id: activeId, ...form }]);
    }
    setForm(blankPartyReg());
    setEditingId(null);
    setOpen(false);
  };

  const nameLabel = form.partyType === "Vendor" ? "Vendor Name" : "Client Name";

  const clientCount = registrations.filter((r) => r.partyType === "Client").length;
  const vendorCount = registrations.filter((r) => r.partyType === "Vendor").length;

  // Everything below is scoped to whichever type is selected in the dropdown -
  // switching it changes the whole view, not just a filter on top of a mixed list.
  const viewRegistrations = registrations.filter((r) => r.partyType === viewType);
  const viewMsmeCount = viewRegistrations.filter((r) => r.msmeStatus === "MSME").length;
  const viewNonMsmeCount = viewRegistrations.length - viewMsmeCount;

  const q = query.trim().toLowerCase();
  const filteredRegistrations = q
    ? viewRegistrations.filter((r) => (r.name || "").toLowerCase().includes(q))
    : viewRegistrations;

  return (
    <div className="space-y-4">
      <div className="flex justify-between items-center flex-wrap gap-3">
        <div>
          <h2 className="font-bold text-lg text-neutral-900">Client / Vendor Registration</h2>
          <p className="text-xs text-neutral-400 mt-0.5">Registered office, GSTIN, MSME status, bank details, and authority contacts for each client or vendor.</p>
        </div>
        <div className="flex items-center gap-2 flex-wrap">
          <select
            className={`${inputCls} font-semibold`}
            value={viewType}
            onChange={(e) => setViewType(e.target.value)}
          >
            <option value="Client">Client</option>
            <option value="Vendor">Vendor</option>
          </select>
          <div className="relative">
            <Search size={15} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-neutral-400" />
            <input
              className={`${inputCls} pl-8 w-56`}
              placeholder={`Search ${viewType.toLowerCase()}\u2026`}
              value={query}
              onChange={(e) => setQuery(e.target.value)}
            />
          </div>
          <AddButton onClick={openAdd} text={`Add ${viewType.toLowerCase()}`} />
        </div>
      </div>

      <div className="flex justify-end items-center gap-2 flex-wrap -mt-2">
        <button
          onClick={downloadPartyTemplate}
          className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-lg transition"
        >
          <Download size={16} /> Template
        </button>
        <label className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-lg transition cursor-pointer" title={`Companies in the file are added as ${viewType.toLowerCase()}s`}>
          {importing ? <Loader2 size={16} className="animate-spin" /> : <Upload size={16} />}
          {importing ? "Importing\u2026" : `Import ${viewType.toLowerCase()}s from Excel`}
          <input type="file" accept=".xlsx,.xls,.csv" className="hidden" disabled={importing} onChange={handleImportFile} />
        </label>
        <button
          onClick={() => {
            setPrintTitle(`${viewType}-Registration-Register`);
            setPrintContent(<PartyRegistrationListPrintLayout registrations={filteredRegistrations} viewType={viewType} company={company} />);
          }}
          className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-sm font-semibold px-4 py-2 rounded-lg transition"
        >
          <Printer size={16} /> Download PDF
        </button>
      </div>

      {importResult && (
        importResult.error ? (
          <div className="flex items-start justify-between gap-3 bg-red-50 border border-red-200 rounded-xl p-3 text-sm text-red-700">
            <div className="flex items-start gap-2">
              <AlertTriangle size={16} className="mt-0.5 shrink-0" />
              <span>{importResult.error}</span>
            </div>
            <button onClick={() => setImportResult(null)} className="text-red-300 hover:text-red-600 shrink-0"><X size={14} /></button>
          </div>
        ) : (
          <div className="flex items-start justify-between gap-3 bg-emerald-50 border border-emerald-200 rounded-xl p-3 text-sm text-emerald-700">
            <div className="flex items-start gap-2">
              <CheckCircle2 size={16} className="mt-0.5 shrink-0" />
              <span>
                Import complete &#x2014; {importResult.added} {importResult.partyType.toLowerCase()}{importResult.added === 1 ? "" : "s"} added
                {importResult.duplicates > 0 && `, ${importResult.duplicates} skipped (already registered or repeated in the file)`}
                {importResult.blank > 0 && `, ${importResult.blank} empty row${importResult.blank === 1 ? "" : "s"} skipped`}
                {" "}out of {importResult.totalRows} row{importResult.totalRows === 1 ? "" : "s"} in the file. Open any entry to fill in GSTIN, bank and contact details.
              </span>
            </div>
            <button onClick={() => setImportResult(null)} className="text-emerald-300 hover:text-emerald-600 shrink-0"><X size={14} /></button>
          </div>
        )
      )}

      <div className="grid grid-cols-2 gap-4">
        <Card label={`${viewType}s Registered`} value={viewRegistrations.length} sub={`Out of ${registrations.length} total \u2014 ${clientCount} Clients \u00B7 ${vendorCount} Vendors`} />
        <Card label={`${viewType} MSME`} value={viewMsmeCount} tone={viewMsmeCount ? "good" : "default"} sub={`${viewNonMsmeCount} Non-MSME`} />
      </div>

      <Table
        emptyMsg={
          q
            ? `No ${viewType.toLowerCase()} matches "${query}".`
            : `No ${viewType.toLowerCase()} registrations added yet.`
        }
        columns={[
          { key: "name", label: "Name" },
          { key: "gstin", label: "GSTIN" },
          { key: "msmeStatus", label: "MSME Status", render: (r) => <Pill tone={r.msmeStatus === "MSME" ? "green" : "gray"}>{r.msmeStatus}</Pill> },
          { key: "authority1Name", label: "Primary Contact", render: (r) => r.authority1Name ? `${r.authority1Name} (${r.authority1Contact || "\u2014"})` : "\u2014" },
          { key: "authority2Name", label: "Secondary Contact", render: (r) => r.authority2Name ? `${r.authority2Name} (${r.authority2Contact || "\u2014"})` : "\u2014" },
          {
            key: "download",
            label: "",
            render: (r) => (
              <button
                onClick={() => {
                  setPrintTitle(`${r.name}-Company-Details`);
                  setPrintContent(<PartyRegistrationPrintLayout reg={r} company={company} />);
                }}
                className="inline-flex items-center gap-1 text-xs font-semibold text-red-600 hover:text-red-700 whitespace-nowrap"
              >
                <Printer size={13} /> Download File
              </button>
            ),
          },
        ]}
        rows={filteredRegistrations}
        onDelete={(id) => setRegistrations(registrations.filter((r) => r.id !== id))}
        onEdit={openEdit}
      />

      {open && (
        <Modal title={editingId ? "Edit registration" : "Add client / vendor registration"} onClose={() => setOpen(false)}>
          <div className="grid grid-cols-2 gap-3">
            <Field label="Party type">
              <select className={inputCls} value={form.partyType} onChange={(e) => setForm({ ...form, partyType: e.target.value })}>
                <option>Client</option>
                <option>Vendor</option>
              </select>
            </Field>
            <Field label={nameLabel}>
              <input className={inputCls} value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} />
            </Field>

            <div className="col-span-2">
              <Field label="Registered Office Address">
                <input className={inputCls} value={form.address} onChange={(e) => setForm({ ...form, address: e.target.value })} />
              </Field>
            </div>

            <Field label="GSTIN No.">
              <input
                className={inputCls}
                value={form.gstin}
                maxLength={15}
                placeholder="22AAAAA0000A1Z5"
                onChange={(e) => setForm({ ...form, gstin: formatGSTINStrict(e.target.value) })}
              />
              <span className="text-[11px] text-neutral-400">Format: 2 digits + 5 letters + 4 digits + 1 letter + entity code + "Z" + checksum.</span>
              {form.gstin && form.gstin.length < 15 && (
                <span className="text-xs text-amber-600">GSTIN must be exactly 15 characters &#x2014; {15 - form.gstin.length} more needed.</span>
              )}
            </Field>
            <Field label="MSME Status">
              <select className={inputCls} value={form.msmeStatus} onChange={(e) => setForm({ ...form, msmeStatus: e.target.value })}>
                <option>MSME</option>
                <option>Non-MSME</option>
              </select>
            </Field>

            <div className="col-span-2 border-t border-neutral-100 pt-3 text-sm font-semibold text-neutral-700">Bank details</div>
            <Field label="Beneficiary name">
              <input className={inputCls} value={form.beneficiaryName} onChange={(e) => setForm({ ...form, beneficiaryName: e.target.value })} />
            </Field>
            <Field label="Bank name">
              <input className={inputCls} value={form.bankName} onChange={(e) => setForm({ ...form, bankName: e.target.value })} />
            </Field>
            <Field label="Account number">
              <input
                className={inputCls}
                inputMode="numeric"
                value={form.accountNumber}
                onChange={(e) => setForm({ ...form, accountNumber: formatAccountNumber(e.target.value) })}
              />
              <span className="text-[11px] text-neutral-400">Numbers only.</span>
            </Field>
            <Field label="IFSC code">
              <input className={inputCls} value={form.ifsc} onChange={(e) => setForm({ ...form, ifsc: e.target.value })} />
            </Field>

            <div className="col-span-2 border-t border-neutral-100 pt-3 text-sm font-semibold text-neutral-700">Authority 1</div>
            <Field label="Authority name">
              <input className={inputCls} value={form.authority1Name} onChange={(e) => setForm({ ...form, authority1Name: e.target.value })} />
            </Field>
            <Field label="Contact number">
              <input
                className={inputCls}
                value={form.authority1Contact}
                maxLength={10}
                placeholder="10-digit mobile number"
                onChange={(e) => setForm({ ...form, authority1Contact: formatPhone10(e.target.value) })}
              />
            </Field>
            <div className="col-span-2">
              <Field label="Email ID">
                <input type="email" className={inputCls} value={form.authority1Email} onChange={(e) => setForm({ ...form, authority1Email: e.target.value })} />
              </Field>
            </div>

            <div className="col-span-2 border-t border-neutral-100 pt-3 text-sm font-semibold text-neutral-700">Authority 2 (optional)</div>
            <Field label="Authority name">
              <input className={inputCls} value={form.authority2Name} onChange={(e) => setForm({ ...form, authority2Name: e.target.value })} />
            </Field>
            <Field label="Contact number">
              <input
                className={inputCls}
                value={form.authority2Contact}
                maxLength={10}
                placeholder="10-digit mobile number"
                onChange={(e) => setForm({ ...form, authority2Contact: formatPhone10(e.target.value) })}
              />
            </Field>
            <div className="col-span-2">
              <Field label="Email ID">
                <input type="email" className={inputCls} value={form.authority2Email} onChange={(e) => setForm({ ...form, authority2Email: e.target.value })} />
              </Field>
            </div>
          </div>

          <div className="border-t border-neutral-100 pt-3">
            <div className="text-sm font-semibold text-neutral-700 mb-1">Document soft copies</div>
            <p className="text-xs text-neutral-400 mb-2">Upload scanned/photographed copies (image or PDF, under ~1.5 MB each).</p>
            {activeId && (
              <div className="space-y-3">
                <AttachmentsField recordId={`${activeId}-gstin`} label="GSTIN Certificate" />
                <AttachmentsField recordId={`${activeId}-pan`} label="PAN Card" />
                <AttachmentsField recordId={`${activeId}-msme`} label="MSME Certificate" />
                <AttachmentsField recordId={`${activeId}-incorp`} label="Certificate of Incorporation" />
                <AttachmentsField recordId={`${activeId}-cheque`} label="Cancelled Bank Cheque" />
              </div>
            )}
          </div>

          <div className="mt-4 flex justify-end">
            <AddButton onClick={save} text={editingId ? "Update registration" : "Save registration"} />
          </div>
        </Modal>
      )}
    </div>
  );
}

function PartyRegistrationListPrintLayout({ registrations, viewType, company }) {
  return (
    <div style={{ fontFamily: "Arial, sans-serif", padding: 24 }}>
      <h1 style={{ fontSize: 20, marginBottom: 2 }}>{company?.name || "Company"}</h1>
      <p style={{ fontSize: 12, color: "#666", marginTop: 0 }}>{company?.address}</p>
      <h2 style={{ fontSize: 16, marginTop: 20 }}>{viewType} Registration Register</h2>
      <p style={{ fontSize: 12, color: "#666" }}>{registrations.length} {viewType.toLowerCase()}(s)</p>

      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11, marginTop: 12 }}>
        <thead>
          <tr style={{ borderBottom: "1px solid #ccc" }}>
            <th style={{ textAlign: "left", padding: 4 }}>Name</th>
            <th style={{ textAlign: "left", padding: 4 }}>GSTIN</th>
            <th style={{ textAlign: "left", padding: 4 }}>MSME Status</th>
            <th style={{ textAlign: "left", padding: 4 }}>Primary Contact</th>
            <th style={{ textAlign: "left", padding: 4 }}>Secondary Contact</th>
            <th style={{ textAlign: "left", padding: 4 }}>Bank / A/c No.</th>
          </tr>
        </thead>
        <tbody>
          {registrations.map((r) => (
            <tr key={r.id} style={{ borderBottom: "1px solid #eee" }}>
              <td style={{ padding: 4 }}>{r.name}</td>
              <td style={{ padding: 4 }}>{r.gstin || "\u2014"}</td>
              <td style={{ padding: 4 }}>{r.msmeStatus}</td>
              <td style={{ padding: 4 }}>{r.authority1Name ? `${r.authority1Name} (${r.authority1Contact || "\u2014"})` : "\u2014"}</td>
              <td style={{ padding: 4 }}>{r.authority2Name ? `${r.authority2Name} (${r.authority2Contact || "\u2014"})` : "\u2014"}</td>
              <td style={{ padding: 4 }}>{r.bankName ? `${r.bankName} \u00B7 ${r.accountNumber || "\u2014"}` : "\u2014"}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

// ---------- PRODUCTION WORKFLOW (Kanban) ----------
const PRODUCTION_STAGES = [
  { key: "marketing", label: "Marketing", desc: "Requirement / remarks from client" },
  { key: "cad", label: "CAD Design", desc: "Design work + approval remarks" },
  { key: "machining", label: "Machining / 3D Printing / Preparation", desc: "Production based on CAD approval" },
  { key: "assembly", label: "Assembly & Painting", desc: "With 3D Printing remarks" },
  { key: "inspection", label: "Final Inspection", desc: "QC against original requirement" },
  { key: "completed", label: "Completed & Packaging / Dispatched", desc: "Remarks from QC team" },
];

// Mild/pastel color per stage so cards visually shift as they move through the Kanban board.
const STAGE_COLORS = {
  marketing:  { col: "bg-sky-50",     header: "text-sky-700",     badge: "bg-sky-100 text-sky-600",         card: "bg-sky-50/70 border-sky-200 hover:border-sky-400" },
  cad:        { col: "bg-violet-50",  header: "text-violet-700",  badge: "bg-violet-100 text-violet-600",   card: "bg-violet-50/70 border-violet-200 hover:border-violet-400" },
  machining:  { col: "bg-amber-50",   header: "text-amber-700",   badge: "bg-amber-100 text-amber-600",     card: "bg-amber-50/70 border-amber-200 hover:border-amber-400" },
  assembly:   { col: "bg-orange-50",  header: "text-orange-700",  badge: "bg-orange-100 text-orange-600",   card: "bg-orange-50/70 border-orange-200 hover:border-orange-400" },
  inspection: { col: "bg-cyan-50",    header: "text-cyan-700",    badge: "bg-cyan-100 text-cyan-600",       card: "bg-cyan-50/70 border-cyan-200 hover:border-cyan-400" },
  completed:  { col: "bg-emerald-50", header: "text-emerald-700", badge: "bg-emerald-100 text-emerald-600", card: "bg-emerald-50/70 border-emerald-200 hover:border-emerald-400" },
};

const blankStageData = () => ({ remarks: "", responsibleId: "", status: "Not started", date: "", pmApproved: false, pmApprovedBy: "", pmApprovalDate: "" });

function blankWorkflowRecord(orderId) {
  const stages = {};
  PRODUCTION_STAGES.forEach((s, i) => (stages[s.key] = { ...blankStageData(), status: i === 0 ? "In progress" : "Not started" }));
  return { id: orderId, orderId, currentStageIndex: 0, stages };
}

function ProjectCompletionPrintLayout({ order, rec, employees, company }) {
  const empName = (id) => employees.find((e) => e.id === id)?.name || "\u2014";
  const labelCell = { border: "1px solid #ddd", padding: "6px", fontSize: "12px", background: "#f8f8f8", fontWeight: "bold", width: "22%" };
  const cell = { border: "1px solid #ddd", padding: "6px", fontSize: "12px" };
  const dispatchDate = rec.stages.completed.date;

  return (
    <div style={{ fontFamily: "Arial, sans-serif", color: "#111", padding: "24px", maxWidth: "850px", margin: "0 auto" }}>
      <div style={{ borderBottom: "2px solid #dc2626", paddingBottom: "10px", marginBottom: "16px" }}>
        <div style={{ fontSize: "20px", fontWeight: "bold" }}>{company.name}</div>
        <div style={{ fontSize: "12px", color: "#555" }}>{company.address}</div>
      </div>

      <div style={{ textAlign: "center", fontSize: "16px", fontWeight: "bold", letterSpacing: "1px", margin: "10px 0 4px" }}>
        PROJECT COMPLETION REPORT
      </div>
      <div style={{ textAlign: "center", fontSize: "12px", color: "#555", marginBottom: "16px" }}>
        Completed &amp; Dispatched on {formatDateDMY(dispatchDate)}
      </div>

      <table style={{ width: "100%", borderCollapse: "collapse", marginBottom: "16px" }}>
        <tbody>
          <tr><td style={labelCell}>Project / Order ID</td><td style={cell} colSpan={3}>{order.name}</td></tr>
          <tr><td style={labelCell}>Client</td><td style={cell} colSpan={3}>{order.client}</td></tr>
          <tr><td style={labelCell}>Start Date</td><td style={cell}>{formatDateDMY(order.startDate)}</td><td style={labelCell}>Deadline</td><td style={cell}>{order.deadline}</td></tr>
        </tbody>
      </table>

      <div style={{ fontSize: "13px", fontWeight: "bold", margin: "12px 0 6px" }}>Production Stage History</div>
      <table style={{ width: "100%", borderCollapse: "collapse" }}>
        <thead>
          <tr style={{ background: "#f3f3f3" }}>
            <th style={cell}>Stage</th>
            <th style={cell}>Responsible</th>
            <th style={cell}>Remarks</th>
            <th style={cell}>PM Approved By</th>
            <th style={cell}>Date Completed</th>
          </tr>
        </thead>
        <tbody>
          {PRODUCTION_STAGES.map((s) => {
            const st = rec.stages[s.key];
            return (
              <tr key={s.key}>
                <td style={cell}>{s.label}</td>
                <td style={cell}>{st.responsibleId ? empName(st.responsibleId) : "\u2014"}</td>
                <td style={cell}>{st.remarks || "\u2014"}</td>
                <td style={cell}>{st.pmApprovedBy ? `${empName(st.pmApprovedBy)} (${formatDateDMY(st.pmApprovalDate)})` : "\u2014"}</td>
                <td style={cell}>{formatDateDMY(st.date) || "\u2014"}</td>
              </tr>
            );
          })}
        </tbody>
      </table>

      <div style={{ fontSize: "10px", color: "#777", margin: "20px 0 36px" }}>
        This is a computer-generated project completion report.
      </div>

      <table style={{ width: "100%", fontSize: "12px" }}>
        <tbody>
          <tr>
            <td style={{ width: "33%" }}>____________________<br />Prepared by</td>
            <td style={{ width: "33%" }}>____________________<br />QC Approved by</td>
            <td style={{ width: "33%" }}>____________________<br />Authorized Signatory</td>
          </tr>
        </tbody>
      </table>
    </div>
  );
}

function ProductionWorkflowTab({ orders, setOrders, employees, workflow, setWorkflow, materialRequests, setMaterialRequests, company, setPrintContent, setPrintTitle }) {
  const [detailOrderId, setDetailOrderId] = useState(null);

  // Material Requests: a way for whoever's running the project to flag "we
  // need more thinner/resin/clear coat for this job" - visible directly in
  // the Inventory tab so the Purchase Manager sees it and can order it in.
  const [matReqForm, setMatReqForm] = useState({ itemName: "", qty: "", unit: "", note: "" });
  const projectRequests = detailOrderId ? materialRequests.filter((r) => r.orderId === detailOrderId) : [];

  const addMaterialRequest = () => {
    if (!detailOrderId || !matReqForm.itemName.trim() || !matReqForm.qty) return;
    const order = orders.find((o) => o.id === detailOrderId);
    const request = {
      id: uid(),
      orderId: detailOrderId,
      orderName: order?.name || "",
      itemName: matReqForm.itemName.trim(),
      qty: matReqForm.qty,
      unit: matReqForm.unit,
      note: matReqForm.note.trim(),
      status: "Pending",
      requestedDate: todayISO(),
    };
    setMaterialRequests((prev) => [...prev, request]);
    setMatReqForm({ itemName: "", qty: "", unit: "", note: "" });
  };
  const cancelMaterialRequest = (id) => {
    setMaterialRequests((prev) => prev.filter((r) => r.id !== id));
  };

  // The link: any order without a workflow record yet gets one automatically,
  // starting at the Marketing stage - this is what makes new Orders/Projects
  // entries show up here without any manual setup.
  useEffect(() => {
    const missing = orders.filter((o) => !workflow.some((w) => w.orderId === o.id));
    if (missing.length > 0) {
      setWorkflow([...workflow, ...missing.map((o) => blankWorkflowRecord(o.id))]);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [orders.length]);

  const recordFor = (orderId) => workflow.find((w) => w.orderId === orderId) || blankWorkflowRecord(orderId);
  const orderFor = (orderId) => orders.find((o) => o.id === orderId);
  const empName = (id) => employees.find((e) => e.id === id)?.name || "";

  const updateRecord = (orderId, updater) => {
    setWorkflow((prev) => {
      const exists = prev.some((w) => w.orderId === orderId);
      const base = exists ? prev.find((w) => w.orderId === orderId) : blankWorkflowRecord(orderId);
      const updated = updater({ ...base, stages: { ...base.stages } });
      return exists ? prev.map((w) => (w.orderId === orderId ? updated : w)) : [...prev, updated];
    });
  };

  const updateStageField = (orderId, stageKey, field, value) => {
    updateRecord(orderId, (r) => ({
      ...r,
      stages: { ...r.stages, [stageKey]: { ...r.stages[stageKey], [field]: value } },
    }));
  };

  const approveStage = (orderId, stageKey, approverId) => {
    updateRecord(orderId, (r) => ({
      ...r,
      stages: {
        ...r.stages,
        [stageKey]: { ...r.stages[stageKey], pmApproved: true, pmApprovedBy: approverId, pmApprovalDate: todayISO() },
      },
    }));
  };

  const revokeApproval = (orderId, stageKey) => {
    updateRecord(orderId, (r) => ({
      ...r,
      stages: { ...r.stages, [stageKey]: { ...r.stages[stageKey], pmApproved: false, pmApprovalDate: "" } },
    }));
  };

  const moveNext = (orderId) => {
    const rec = recordFor(orderId);
    const stageKey = PRODUCTION_STAGES[rec.currentStageIndex].key;
    if (!rec.stages[stageKey].pmApproved) return; // gated: needs Program Manager approval first
    const newIndex = Math.min(PRODUCTION_STAGES.length - 1, rec.currentStageIndex + 1);
    const newStageKey = PRODUCTION_STAGES[newIndex].key;
    updateRecord(orderId, (r) => ({
      ...r,
      currentStageIndex: newIndex,
      stages: {
        ...r.stages,
        [stageKey]: { ...r.stages[stageKey], status: "Done", date: r.stages[stageKey].date || todayISO() },
        [newStageKey]: { ...r.stages[newStageKey], status: r.stages[newStageKey].status === "Done" ? "Done" : "In progress" },
      },
    }));
  };

  const moveBack = (orderId) => {
    const rec = recordFor(orderId);
    const newIndex = Math.max(0, rec.currentStageIndex - 1);
    updateRecord(orderId, (r) => ({ ...r, currentStageIndex: newIndex }));
  };

  const markCompleted = (orderId) => {
    const rec = recordFor(orderId);
    if (!rec.stages.completed.pmApproved) return; // gated: needs Program Manager approval first
    updateRecord(orderId, (r) => ({
      ...r,
      stages: { ...r.stages, completed: { ...r.stages.completed, status: "Done", date: r.stages.completed.date || todayISO() } },
    }));
    setOrders((prev) => prev.map((o) => (o.id === orderId ? { ...o, status: "Delivered" } : o)));
  };

  const detailOrder = detailOrderId ? orderFor(detailOrderId) : null;
  const detailRec = detailOrderId ? recordFor(detailOrderId) : null;

  return (
    <div className="space-y-4">
      <div>
        <h2 className="font-bold text-lg text-neutral-900">Production Workflow</h2>
        <p className="text-xs text-neutral-400 mt-0.5">
          Every order from Orders/Projects flows through here automatically &#x2014; click a card to move it forward and log remarks.
        </p>
      </div>

      {orders.length === 0 ? (
        <div className="text-center text-neutral-400 text-sm py-14 border border-dashed border-neutral-200 rounded-xl">
          Add an order in Orders/Projects first &#x2014; it'll appear here in Marketing automatically.
        </div>
      ) : (
        <div className="flex gap-3 overflow-x-auto pb-2">
          {PRODUCTION_STAGES.map((stage, colIndex) => {
            const colOrders = orders.filter((o) => recordFor(o.id).currentStageIndex === colIndex);
            const sc = STAGE_COLORS[stage.key];
            return (
              <div key={stage.key} className={`w-64 shrink-0 ${sc.col} rounded-xl p-2 transition-colors`}>
                <div className="px-2 py-1.5 mb-2">
                  <div className={`text-xs font-bold uppercase tracking-wide ${sc.header}`}>{stage.label}</div>
                  <div className="text-[11px] text-neutral-400">
                    {stage.desc} &#xB7; <span className={`inline-block px-1.5 py-0.5 rounded-full font-semibold ${sc.badge}`}>{colOrders.length}</span>
                  </div>
                </div>
                <div className="space-y-2">
                  {colOrders.map((o) => {
                    const rec = recordFor(o.id);
                    const stageData = rec.stages[stage.key];
                    const isCompletedCard = stage.key === "completed" && stageData?.status === "Done";
                    return (
                      <div
                        key={o.id}
                        onClick={() => setDetailOrderId(o.id)}
                        className={`w-full text-left border rounded-lg p-3 shadow-sm transition cursor-pointer ${sc.card}`}
                      >
                        <div className="font-semibold text-sm text-neutral-900">{o.name}</div>
                        <div className="text-xs text-neutral-500 mb-1">{o.client}</div>
                        {o.deadline && <div className="text-[11px] text-neutral-400">Deadline: {o.deadline}</div>}
                        {stageData?.responsibleId && (
                          <div className="text-[11px] text-neutral-500 mt-1">&#xD83D;&#xDC64; {empName(stageData.responsibleId)}</div>
                        )}
                        {stageData?.remarks && (
                          <div className="text-[11px] text-neutral-500 mt-1 line-clamp-2">"{stageData.remarks}"</div>
                        )}
                        {isCompletedCard && (
                          <button
                            onClick={(e) => {
                              e.stopPropagation();
                              setPrintTitle(`Project-Completion-${o.name}`);
                              setPrintContent(<ProjectCompletionPrintLayout order={o} rec={rec} employees={employees} company={company} />);
                            }}
                            className="mt-2 inline-flex items-center gap-1 text-[11px] font-semibold text-red-600 hover:text-red-700"
                          >
                            <Printer size={12} /> Download PDF
                          </button>
                        )}
                      </div>
                    );
                  })}
                  {colOrders.length === 0 && (
                    <div className="text-center text-[11px] text-neutral-300 py-4">No projects here</div>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      )}

      {detailOrder && detailRec && (
        <Modal title={`${detailOrder.name} \u2014 Production Workflow`} onClose={() => setDetailOrderId(null)}>
          <div className="flex items-start justify-between gap-3 mb-4">
            <div className="text-xs text-neutral-500">
              Client: <strong className="text-neutral-700">{detailOrder.client}</strong>
              {detailOrder.deadline && <> &#xB7; Deadline: <strong className="text-neutral-700">{detailOrder.deadline}</strong></>}
            </div>
            {detailRec.stages.completed.status === "Done" && (
              <button
                onClick={() => {
                  setPrintTitle(`Project-Completion-${detailOrder.name}`);
                  setPrintContent(<ProjectCompletionPrintLayout order={detailOrder} rec={detailRec} employees={employees} company={company} />);
                }}
                className="inline-flex items-center gap-1.5 bg-white border border-neutral-300 hover:border-red-400 text-xs font-semibold px-3 py-2 rounded-lg transition shrink-0"
              >
                <Printer size={14} /> Download PDF
              </button>
            )}
          </div>

          {/* Stepper */}
          <div className="flex items-center mb-5 overflow-x-auto pb-1">
            {PRODUCTION_STAGES.map((s, i) => {
              const st = detailRec.stages[s.key];
              const isCurrent = i === detailRec.currentStageIndex;
              const isDone = st.status === "Done";
              return (
                <div key={s.key} className="flex items-center shrink-0">
                  <div
                    className={`flex flex-col items-center px-2 ${isCurrent ? "" : ""}`}
                    title={s.label}
                  >
                    <div
                      className={`w-6 h-6 rounded-full flex items-center justify-center text-[10px] font-bold ${
                        isDone
                          ? "bg-emerald-600 text-white"
                          : isCurrent
                          ? "bg-red-600 text-white"
                          : "bg-neutral-200 text-neutral-500"
                      }`}
                    >
                      {isDone ? "\u2713" : i + 1}
                    </div>
                    <div className={`text-[10px] mt-1 w-16 text-center leading-tight ${isCurrent ? "text-red-600 font-semibold" : "text-neutral-400"}`}>
                      {s.label}
                    </div>
                  </div>
                  {i < PRODUCTION_STAGES.length - 1 && <div className="w-6 h-0.5 bg-neutral-200 mx-0.5" />}
                </div>
              );
            })}
          </div>

          {/* Current stage editor */}
          {(() => {
            const stage = PRODUCTION_STAGES[detailRec.currentStageIndex];
            const st = detailRec.stages[stage.key];
            const isLast = detailRec.currentStageIndex === PRODUCTION_STAGES.length - 1;
            return (
              <div className="border border-neutral-200 rounded-xl p-4 space-y-3">
                <div className="text-sm font-semibold text-neutral-800">Current stage: {stage.label}</div>
                <p className="text-xs text-neutral-400 -mt-2">{stage.desc}</p>
                <Field label="Responsible">
                  <select
                    className={inputCls}
                    value={st.responsibleId}
                    onChange={(e) => updateStageField(detailOrder.id, stage.key, "responsibleId", e.target.value)}
                  >
                    <option value="">&#x2014; none &#x2014;</option>
                    {employees.map((e) => (
                      <option key={e.id} value={e.id}>{e.name}</option>
                    ))}
                  </select>
                </Field>
                <Field label="Remarks">
                  <input
                    className={inputCls}
                    value={st.remarks}
                    onChange={(e) => updateStageField(detailOrder.id, stage.key, "remarks", e.target.value)}
                    placeholder="Requirement notes, approval remarks, QC notes&#x2026;"
                  />
                </Field>
                <AttachmentsField recordId={`${detailOrder.id}-${stage.key}`} label="Attachments (CAD file, inspection sheet, etc.)" />

                <div className="border-t border-neutral-100 pt-3">
                  <div className="text-sm font-semibold text-neutral-700 mb-2">Program Manager Approval</div>
                  {st.pmApproved ? (
                    <div className="flex items-center justify-between bg-emerald-50 border border-emerald-200 rounded-lg px-3 py-2">
                      <div className="text-xs text-emerald-700">
                        &#x2713; Approved by <strong>{empName(st.pmApprovedBy) || "\u2014"}</strong> on {formatDateDMY(st.pmApprovalDate)}
                      </div>
                      <button
                        onClick={() => revokeApproval(detailOrder.id, stage.key)}
                        className="text-xs font-semibold text-neutral-400 hover:text-red-600"
                      >
                        Revoke
                      </button>
                    </div>
                  ) : (
                    <div className="space-y-2">
                      <p className="text-xs text-amber-600 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2">
                        This stage can't move forward until a Program Manager approves it here.
                      </p>
                      <div className="flex gap-2">
                        <select id={`pm-select-${detailOrder.id}`} key={stage.key} className={`${inputCls} flex-1`} defaultValue="">
                          <option value="">&#x2014; select Program Manager &#x2014;</option>
                          {employees.map((e) => (
                            <option key={e.id} value={e.id}>{e.name}</option>
                          ))}
                        </select>
                        <button
                          onClick={() => {
                            const sel = document.getElementById(`pm-select-${detailOrder.id}`);
                            if (sel && sel.value) approveStage(detailOrder.id, stage.key, sel.value);
                          }}
                          className="bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold px-3 py-2 rounded-lg transition whitespace-nowrap"
                        >
                          Approve stage
                        </button>
                      </div>
                    </div>
                  )}
                </div>

                <div className="flex justify-between pt-2">
                  <button
                    onClick={() => moveBack(detailOrder.id)}
                    disabled={detailRec.currentStageIndex === 0}
                    className="inline-flex items-center gap-1 text-xs font-semibold text-neutral-500 hover:text-neutral-800 disabled:opacity-30 disabled:cursor-not-allowed"
                  >
                    <ArrowLeft size={14} /> Move back
                  </button>
                  {isLast ? (
                    <button
                      onClick={() => markCompleted(detailOrder.id)}
                      disabled={st.status === "Done" || !st.pmApproved}
                      title={!st.pmApproved ? "Needs Program Manager approval first" : ""}
                      className="inline-flex items-center gap-1.5 bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-semibold px-4 py-2 rounded-lg transition disabled:opacity-40 disabled:cursor-not-allowed"
                    >
                      &#x2713; {st.status === "Done" ? "Completed" : "Mark completed & dispatch"}
                    </button>
                  ) : (
                    <button
                      onClick={() => moveNext(detailOrder.id)}
                      disabled={!st.pmApproved}
                      title={!st.pmApproved ? "Needs Program Manager approval first" : ""}
                      className="inline-flex items-center gap-1.5 bg-red-600 hover:bg-red-700 text-white text-sm font-semibold px-4 py-2 rounded-lg transition disabled:opacity-40 disabled:cursor-not-allowed"
                    >
                      Move to next stage <ArrowRight size={14} />
                    </button>
                  )}
                </div>
              </div>
            );
          })()}

          {/* History of completed stages */}
          <div className="mt-4">
            <div className="text-xs font-semibold text-neutral-500 uppercase tracking-wide mb-2">Stage history</div>
            <div className="space-y-2">
              {PRODUCTION_STAGES.map((s, i) => {
                const st = detailRec.stages[s.key];
                if (st.status !== "Done") return null;
                return (
                  <div key={s.key} className="text-xs bg-neutral-50 border border-neutral-200 rounded-lg px-3 py-2">
                    <div className="font-semibold text-neutral-700">{s.label} <span className="text-neutral-400 font-normal">&#xB7; {formatDateDMY(st.date)}</span></div>
                    {st.responsibleId && <div className="text-neutral-500">Responsible: {empName(st.responsibleId)}</div>}
                    {st.pmApprovedBy && <div className="text-neutral-500">Approved by: {empName(st.pmApprovedBy)} (PM) on {formatDateDMY(st.pmApprovalDate)}</div>}
                    {st.remarks && <div className="text-neutral-500">"{st.remarks}"</div>}
                  </div>
                );
              })}
            </div>
          </div>

          {/* Material requests - notifies the Purchase Manager via Inventory */}
          <div className="mt-4">
            <div className="text-xs font-semibold text-neutral-500 uppercase tracking-wide mb-2">Material requests (notifies the Purchase Manager)</div>
            <p className="text-xs text-neutral-400 mb-2">
              Flag anything this project still needs &#x2014; thinner, resin, clear coat, whatever's short &#x2014; even if it isn't in Inventory yet. It shows up as a pending request on the Inventory tab for the Purchase Manager to buy and add in.
            </p>
            {projectRequests.length > 0 && (
              <div className="border border-neutral-200 rounded-lg overflow-hidden mb-3">
                <table className="w-full text-xs">
                  <thead className="bg-neutral-50 text-neutral-500">
                    <tr>
                      <th className="text-left px-3 py-2">Material</th>
                      <th className="text-right px-3 py-2">No. of Units</th>
                      <th className="text-left px-3 py-2">Unit</th>
                      <th className="text-left px-3 py-2">Requirement / Notes</th>
                      <th className="text-left px-3 py-2">Requested</th>
                      <th className="text-left px-3 py-2">Status</th>
                      <th className="px-3 py-2"></th>
                    </tr>
                  </thead>
                  <tbody>
                    {projectRequests.map((r) => (
                      <tr key={r.id} className="border-t border-neutral-100">
                        <td className="px-3 py-1.5 font-medium text-neutral-800">{r.itemName}</td>
                        <td className="px-3 py-1.5 text-right">{r.qty}</td>
                        <td className="px-3 py-1.5 text-neutral-500">{r.unit || "\u2014"}</td>
                        <td className="px-3 py-1.5 text-neutral-500">{r.note || "\u2014"}</td>
                        <td className="px-3 py-1.5">{formatDateDMY(r.requestedDate)}</td>
                        <td className="px-3 py-1.5">
                          <Pill tone={r.status === "Purchased" ? "green" : r.status === "Pending" ? "amber" : "gray"}>{r.status}</Pill>
                        </td>
                        <td className="px-3 py-1.5 text-right">
                          {r.status === "Pending" && (
                            <button onClick={() => { if (window.confirm(`Cancel the request for "${r.itemName}"?`)) cancelMaterialRequest(r.id); }} className="text-neutral-400 hover:text-red-600">
                              <Trash2 size={13} />
                            </button>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
            <div className="grid grid-cols-12 gap-1.5 items-start bg-neutral-50 border border-neutral-200 rounded-lg p-2">
              <div className="col-span-4">
                <input
                  className={`${inputCls} w-full px-2`}
                  placeholder="Material (e.g. Thinner)"
                  value={matReqForm.itemName}
                  onChange={(e) => setMatReqForm({ ...matReqForm, itemName: e.target.value })}
                />
              </div>
              <div className="col-span-2">
                <input
                  className={`${inputCls} w-full px-2`}
                  type="number"
                  step="0.5"
                  min="0"
                  placeholder="No. of Units"
                  value={matReqForm.qty}
                  onChange={(e) => setMatReqForm({ ...matReqForm, qty: e.target.value })}
                />
              </div>
              <div className="col-span-2">
                <select
                  className={`${inputCls} w-full px-2`}
                  value={matReqForm.unit}
                  onChange={(e) => setMatReqForm({ ...matReqForm, unit: e.target.value })}
                >
                  <option value="">Unit</option>
                  {UNIT_OPTIONS.map((u) => (
                    <option key={u} value={u}>{u}</option>
                  ))}
                </select>
              </div>
              <div className="col-span-3">
                <input
                  className={`${inputCls} w-full px-2`}
                  placeholder="Requirement / Notes"
                  value={matReqForm.note}
                  onChange={(e) => setMatReqForm({ ...matReqForm, note: e.target.value })}
                />
              </div>
              <button onClick={addMaterialRequest} className="col-span-1 text-red-600 hover:text-red-700 flex justify-center pt-2">
                <Plus size={16} />
              </button>
            </div>
          </div>
        </Modal>
      )}
    </div>
  );
}
