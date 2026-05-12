import { useState, useEffect, useMemo, useCallback, useRef } from "react";
import * as XLSX from "xlsx";
import Papa from "papaparse";
import { PieChart, Pie, Cell, BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer } from "recharts";
import { supabase } from "./supabase";

// ══════════════════════════════════════════════════════════════
//  CONSTANTS
// ══════════════════════════════════════════════════════════════
const STATUS = {
  not_contacted:  { label: "لم يُتواصل",      color: "#64748B", bg: "#F1F5F9", emoji: "⚪" },
  first_sent:     { label: "أُرسلت الأولى",    color: "#3B82F6", bg: "#DBEAFE", emoji: "📤" },
  replied:        { label: "رد",               color: "#8B5CF6", bg: "#EDE9FE", emoji: "💬" },
  interested:     { label: "مهتم",             color: "#16A34A", bg: "#DCFCE7", emoji: "✅" },
  not_interested: { label: "غير مهتم",         color: "#EF4444", bg: "#FEE2E2", emoji: "❌" },
  followup:       { label: "متابعة",           color: "#D97706", bg: "#FEF3C7", emoji: "🔔" },
  registered:     { label: "سجّل",             color: "#059669", bg: "#D1FAE5", emoji: "🎉" },
  invalid:        { label: "رقم خاطئ",         color: "#6B7280", bg: "#F3F4F6", emoji: "🚫" },
};

const INIT_TEMPLATES = [
  {
    id: "t1",
    name: "🟢 الرسالة الأولى",
    body: `السلام عليكم 👋\n\nراك مهتم بالتجارة الإلكترونية أو البيع أونلاين؟\n\nكاين حدث جديد في الجزائر اسمو {eventName} 🚀\nمش كورس عادي، هو مخيم تنافسي 4 أيام:\nفرق، منتجات حقيقية، إعلانات فعلية، ومبيعات مباشرة.\n\nإذا حاب نبعثلك التفاصيل وطريقة التسجيل، رد بـ:\n✅ مهتم`,
  },
  {
    id: "t2",
    name: "🔥 رسالة المهتم",
    body: `يعطيك الصحة 🔥\n\n{eventName} هو مخيم تنافسي للتجارة الإلكترونية في الجزائر.\n\nوش راح تلقى فيه:\n✅ تطبيق عملي على منتجات حقيقية\n✅ فرق تنافسية\n✅ إعلانات فعلية\n✅ Leaderboard مباشر\n✅ جوائز للفائزين\n\nرابط التسجيل:\n{registrationLink}`,
  },
  {
    id: "t3",
    name: "🔔 رسالة متابعة",
    body: `سلام 👋\n\nحبيت غير نأكد إذا وصلك مساج {eventName}.\nإذا التجارة الإلكترونية تهمك، هذا الحدث فرصة باش تتعلم وتطبق في نفس الوقت.\n\nرد بـ "مهتم" ونبعثلك التفاصيل 😊`,
  },
];

const INIT_SETTINGS = {
  eventName: "CAMPECOM",
  registrationLink: "https://campecom.dz/register",
};

// ══════════════════════════════════════════════════════════════
//  UTILS
// ══════════════════════════════════════════════════════════════
function genId() {
  return Math.random().toString(36).slice(2, 9) + Date.now().toString(36);
}

function cleanPhone(raw) {
  if (raw == null) return null;
  let p = String(raw).replace(/[\s\-\(\)\+\.]/g, "");
  if (p.startsWith("00213")) p = "213" + p.slice(5);
  else if (p.startsWith("0213")) p = "213" + p.slice(4);
  else if (p.startsWith("0033")) p = "33" + p.slice(4);
  else if (p.startsWith("033")) p = "33" + p.slice(3);
  else if (/^0[567]\d{8}$/.test(p)) p = "213" + p.slice(1);
  if (p.startsWith("213") && p.length === 12) return p;
  if (p.startsWith("33") && p.length === 11) return p;
  return null;
}

function getCountry(phone) {
  if (!phone) return "XX";
  if (phone.startsWith("213")) return "DZ";
  if (phone.startsWith("33")) return "FR";
  return "XX";
}

function applyVars(text, contact, settings) {
  return text
    .replace(/\{name\}/g, contact.name || "صديقي")
    .replace(/\{phone\}/g, contact.phone || "")
    .replace(/\{eventName\}/g, settings.eventName || "CAMPECOM")
    .replace(/\{registrationLink\}/g, settings.registrationLink || "");
}

function buildDemo() {
  const names = ["أحمد بن يوسف","كريم بوطاجين","سارة مزياني","عبد الرحمان بلعيد","نور الدين حمو","فاطمة إيدير","رياض بنمار","إيمان بلحوت","منير بودالي","ياسمين صغير","هشام قروج","سمير بكوش"];
  const groups = ["Général 01","Général 02","Général 03","E-com DZ","Business Algeria"];
  const statuses = Object.keys(STATUS);
  return Array.from({ length: 18 }, (_, i) => ({
    id: genId(),
    phone: "2136" + (5 + (i % 4)) + String(1000000 + Math.floor(Math.random() * 8999999)),
    name: names[i % names.length],
    sourceGroup: groups[i % groups.length],
    country: i === 3 || i === 11 ? "FR" : "DZ",
    status: statuses[i % statuses.length],
    interestLevel: "",
    lastMessageSent: "",
    lastContactedAt: i % 4 === 0 ? new Date(Date.now() - i * 3.6e6).toISOString() : null,
    followupDate: i % 6 === 0 ? new Date().toISOString().split("T")[0] : null,
    notes: "",
    tags: [],
    createdAt: new Date().toISOString(),
  }));
}

// ══════════════════════════════════════════════════════════════
//  MAIN APP
// ══════════════════════════════════════════════════════════════
export default function App() {
  const [contacts, setContacts] = useState([]);
  const [templates, setTemplates] = useState(INIT_TEMPLATES);
  const [settings, setSettings] = useState(INIT_SETTINGS);
  const [pendingSettings, setPendingSettings] = useState(INIT_SETTINGS);
  const [loading, setLoading] = useState(true);
  const [syncStatus, setSyncStatus] = useState("🔄 جاري الاتصال...");
  const [view, setView] = useState("dashboard");
  const [search, setSearch] = useState("");
  const [filters, setFilters] = useState({ country: "all", status: "all", group: "all" });
  const [importState, setImportState] = useState({ preview: null, done: null });
  const [campaignIdx, setCampaignIdx] = useState(0);
  const [activeTemplate, setActiveTemplate] = useState(INIT_TEMPLATES[0]);
  const [editContact, setEditContact] = useState(null);
  const [editTemplate, setEditTemplate] = useState(null);
  const [collapsed, setCollapsed] = useState(false);
  const [toast, setToast] = useState(null);
  const fileRef = useRef(null);
  const isFirstLoad = useRef(true);

  // ─── Load & real-time sync from Supabase ─────
  useEffect(() => {
    // Initial load
    async function loadAll() {
      try {
        const { data, error } = await supabase
          .from("crm_data")
          .select("*");
        if (error) throw error;

        const contactsRow = data?.find((r) => r.id === "contacts");
        const settingsRow = data?.find((r) => r.id === "settings");

        if (contactsRow?.data?.list?.length) {
          setContacts(contactsRow.data.list);
        } else {
          // أول مرة — نحط بيانات تجريبية
          const demo = buildDemo();
          setContacts(demo);
          await supabase.from("crm_data").upsert({
            id: "contacts",
            data: { list: demo },
            updated_at: new Date().toISOString(),
          });
        }

        if (settingsRow?.data) {
          if (settingsRow.data.settings) setSettings(settingsRow.data.settings);
          if (settingsRow.data.templates?.length) {
            setTemplates(settingsRow.data.templates);
            setActiveTemplate(settingsRow.data.templates[0]);
          }
        } else {
          await supabase.from("crm_data").upsert({
            id: "settings",
            data: { settings: INIT_SETTINGS, templates: INIT_TEMPLATES },
            updated_at: new Date().toISOString(),
          });
        }

        setSyncStatus("🟢 متزامن");
        isFirstLoad.current = false;
      } catch (e) {
        console.error(e);
        setSyncStatus("🔴 خطأ في الاتصال");
      } finally {
        setLoading(false);
      }
    }
    loadAll();

    // Real-time subscription
    const channel = supabase
      .channel("crm_changes")
      .on("postgres_changes",
        { event: "*", schema: "public", table: "crm_data" },
        (payload) => {
          if (!payload.new) return;
          if (payload.new.id === "contacts" && payload.new.data?.list) {
            setContacts(payload.new.data.list);
          }
          if (payload.new.id === "settings" && payload.new.data) {
            if (payload.new.data.settings) setSettings(payload.new.data.settings);
            if (payload.new.data.templates?.length) setTemplates(payload.new.data.templates);
          }
        }
      )
      .subscribe();

    return () => { supabase.removeChannel(channel); };
  }, []);

  // ─── Save contacts to Supabase (debounced) ───
  useEffect(() => {
    if (isFirstLoad.current || contacts.length === 0) return;
    setSyncStatus("⏳ جاري الحفظ...");
    const timer = setTimeout(async () => {
      try {
        await supabase.from("crm_data").upsert({
          id: "contacts",
          data: { list: contacts },
          updated_at: new Date().toISOString(),
        });
        setSyncStatus("🟢 متزامن");
      } catch (e) {
        setSyncStatus("🔴 خطأ في الحفظ");
      }
    }, 1000);
    return () => clearTimeout(timer);
  }, [contacts]);

  // ─── Save settings/templates to Supabase ─────
  useEffect(() => {
    if (isFirstLoad.current) return;
    const timer = setTimeout(async () => {
      try {
        await supabase.from("crm_data").upsert({
          id: "settings",
          data: { settings, templates },
          updated_at: new Date().toISOString(),
        });
      } catch (e) {}
    }, 1000);
    return () => clearTimeout(timer);
  }, [settings, templates]);

  // Sync pending settings when opening settings view
  useEffect(() => {
    if (view === "settings") setPendingSettings({ ...settings });
  }, [view]);

  // Toast helper
  function showToast(msg) {
    setToast(msg);
    setTimeout(() => setToast(null), 2500);
  }

  // ─── Derived state ───────────────────────────
  const filteredContacts = useMemo(() => {
    return contacts.filter((c) => {
      if (filters.country !== "all" && c.country !== filters.country) return false;
      if (filters.status !== "all" && c.status !== filters.status) return false;
      if (filters.group !== "all" && c.sourceGroup !== filters.group) return false;
      if (search) {
        const q = search.toLowerCase();
        return (c.name || "").toLowerCase().includes(q) || (c.phone || "").includes(q);
      }
      return true;
    });
  }, [contacts, filters, search]);

  const stats = useMemo(() => {
    const total = contacts.length;
    const sent = contacts.filter((c) => c.status !== "not_contacted").length;
    const replied = contacts.filter((c) => ["replied", "interested", "registered"].includes(c.status)).length;
    const interested = contacts.filter((c) => ["interested", "registered"].includes(c.status)).length;
    const registered = contacts.filter((c) => c.status === "registered").length;
    const dz = contacts.filter((c) => c.country === "DZ").length;
    const fr = contacts.filter((c) => c.country === "FR").length;
    const today = new Date().toISOString().split("T")[0];
    const followupToday = contacts.filter((c) => c.followupDate === today).length;
    const conv = sent > 0 ? ((interested / sent) * 100).toFixed(1) : 0;
    const notContacted = contacts.filter((c) => c.status === "not_contacted").length;
    return { total, sent, replied, interested, registered, dz, fr, followupToday, conv, notContacted };
  }, [contacts]);

  const groups = useMemo(() => [...new Set(contacts.map((c) => c.sourceGroup).filter(Boolean))], [contacts]);
  const campaignQueue = useMemo(() => contacts.filter((c) => ["not_contacted", "followup"].includes(c.status)), [contacts]);
  const todayStr = new Date().toISOString().split("T")[0];
  const todayFollowups = useMemo(() => contacts.filter((c) => c.followupDate === todayStr), [contacts, todayStr]);

  // ─── Actions ─────────────────────────────────
  const updateContact = useCallback((id, upd) => {
    setContacts((p) => p.map((c) => (c.id === id ? { ...c, ...upd } : c)));
  }, []);

  const deleteContact = useCallback((id) => {
    setContacts((p) => p.filter((c) => c.id !== id));
    showToast("تم الحذف");
  }, []);

  const openWA = useCallback((contact, tmpl) => {
    const msg = applyVars(tmpl.body, contact, settings);
    window.open(`https://wa.me/${contact.phone}?text=${encodeURIComponent(msg)}`, "_blank");
    updateContact(contact.id, {
      status: contact.status === "not_contacted" ? "first_sent" : contact.status,
      lastMessageSent: tmpl.name,
      lastContactedAt: new Date().toISOString(),
    });
    showToast("✅ تم فتح واتساب");
  }, [settings, updateContact]);

  // ─── File Import ─────────────────────────────
  function handleFile(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    e.target.value = "";
    const ext = file.name.split(".").pop().toLowerCase();
    if (ext === "csv") {
      Papa.parse(file, { header: true, skipEmptyLines: true, complete: (r) => parseRows(r.data) });
    } else {
      const reader = new FileReader();
      reader.onload = (ev) => {
        const wb = XLSX.read(ev.target.result, { type: "binary" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        parseRows(XLSX.utils.sheet_to_json(ws, { defval: "" }));
      };
      reader.readAsBinaryString(file);
    }
  }

  function parseRows(rows) {
    if (!rows.length) return;
    const cols = Object.keys(rows[0]);
    const find = (keys) => cols.find((c) => keys.some((k) => c.toLowerCase().trim() === k.toLowerCase()));
    const phoneCol = find(["phone number","phone","رقم","téléphone","telephone","mobile","numéro","phone_number"]) || cols[0];
    const nameCol  = find(["name","nom","اسم","full name","fullname","prenom","prénom"]);
    const groupCol = find(["source group","group","groupe","sourcegroup","مصدر","source"]);
    setImportState({ preview: { rows, preview20: rows.slice(0, 20), phoneCol, nameCol, groupCol }, done: null });
    setView("import");
  }

  function confirmImport() {
    const { rows, phoneCol, nameCol, groupCol } = importState.preview;
    const seen = new Set(contacts.map((c) => c.phone));
    let original = rows.length, cleaned = 0, dupes = 0, invalid = 0, dz = 0, fr = 0;
    const newC = [];
    for (const row of rows) {
      const phone = cleanPhone(row[phoneCol]);
      if (!phone) { invalid++; continue; }
      if (seen.has(phone)) { dupes++; continue; }
      seen.add(phone);
      cleaned++;
      const country = getCountry(phone);
      if (country === "DZ") dz++;
      if (country === "FR") fr++;
      newC.push({
        id: genId(), phone,
        name: nameCol ? String(row[nameCol] || "").trim() : "",
        sourceGroup: groupCol ? String(row[groupCol] || "مستورد").trim() : "مستورد",
        country, status: "not_contacted", interestLevel: "",
        lastMessageSent: "", lastContactedAt: null, followupDate: null,
        notes: "", tags: [], createdAt: new Date().toISOString(),
      });
    }
    setContacts((p) => [...p, ...newC]);
    setImportState({ preview: null, done: { original, added: newC.length, dupes, invalid, dz, fr } });
    showToast(`✅ تم إضافة ${newC.length} جهة اتصال`);
  }

  function doExport(type) {
    const map = {
      all: contacts,
      interested: contacts.filter((c) => ["interested", "registered"].includes(c.status)),
      followup: contacts.filter((c) => c.status === "followup"),
      not_interested: contacts.filter((c) => c.status === "not_interested"),
    };
    const data = map[type] || contacts;
    const rows = data.map((c) => ({
      "رقم الهاتف": c.phone, "الاسم": c.name, "المصدر": c.sourceGroup, "الدولة": c.country,
      "الحالة": STATUS[c.status]?.label || c.status,
      "رابط واتساب": `https://wa.me/${c.phone}`,
      "آخر تواصل": c.lastContactedAt ? new Date(c.lastContactedAt).toLocaleDateString("ar-DZ") : "",
      "تاريخ المتابعة": c.followupDate || "", "ملاحظات": c.notes,
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Contacts");
    XLSX.writeFile(wb, `campecom_${type}_${Date.now()}.xlsx`);
    showToast("📥 تم التصدير");
  }

  function campaignAction(contact, newStatus, followupDays) {
    const upd = { status: newStatus };
    if (followupDays) {
      const d = new Date();
      d.setDate(d.getDate() + followupDays);
      upd.followupDate = d.toISOString().split("T")[0];
    }
    updateContact(contact.id, upd);
    setCampaignIdx((p) => (p + 1 >= campaignQueue.length ? p : p + 1));
  }

  // ══════════════════════════════════════════════
  //  SHARED STYLES
  // ══════════════════════════════════════════════
  const S = {
    h1: { margin: "0 0 4px", fontWeight: 700, fontSize: 22, color: "#0F172A" },
    sub: { margin: 0, fontSize: 13, color: "#94A3B8" },
    card: { background: "white", borderRadius: 14, border: "1px solid #F1F5F9", padding: "20px 22px", boxShadow: "0 1px 3px rgba(0,0,0,0.04)" },
    cardTitle: { margin: "0 0 16px", fontWeight: 600, fontSize: 15, color: "#1E293B" },
    label: { display: "block", fontSize: 13, color: "#475569", marginBottom: 6, fontWeight: 500 },
    input: { border: "1px solid #E2E8F0", borderRadius: 8, padding: "9px 12px", fontSize: 14, color: "#0F172A", background: "white", outline: "none", fontFamily: "inherit" },
    select: { border: "1px solid #E2E8F0", borderRadius: 8, padding: "8px 12px", fontSize: 13, color: "#374151", background: "white", outline: "none", cursor: "pointer", fontFamily: "inherit" },
    btnGreen: { background: "#22C55E", color: "white", border: "none", borderRadius: 10, padding: "10px 18px", fontWeight: 600, fontSize: 14, cursor: "pointer", fontFamily: "inherit" },
    btnOutline: { background: "white", color: "#475569", border: "1px solid #E2E8F0", borderRadius: 10, padding: "10px 18px", fontWeight: 500, fontSize: 14, cursor: "pointer", fontFamily: "inherit" },
    btnGhost: { background: "#F8FAFC", color: "#64748B", border: "1px solid #F1F5F9", borderRadius: 10, padding: "10px 18px", fontWeight: 500, fontSize: 14, cursor: "pointer", fontFamily: "inherit" },
    btnWhite: { background: "white", color: "#16A34A", border: "none", borderRadius: 10, padding: "10px 24px", fontWeight: 700, fontSize: 14, cursor: "pointer" },
    iconBtn: { padding: "7px 10px", borderRadius: 8, border: "none", cursor: "pointer", fontSize: 14 },
  };

  // ══════════════════════════════════════════════
  //  DASHBOARD
  // ══════════════════════════════════════════════
  function renderDashboard() {
    const statusChart = Object.entries(STATUS)
      .map(([k, v]) => ({ name: v.label, value: contacts.filter((c) => c.status === k).length, color: v.color }))
      .filter((d) => d.value > 0);
    const countryChart = [
      { name: "🇩🇿 الجزائر", value: stats.dz, color: "#22C55E" },
      { name: "🇫🇷 فرنسا", value: stats.fr, color: "#3B82F6" },
    ];
    const cards = [
      { label: "إجمالي جهات الاتصال", value: stats.total, emoji: "👥", bg: "#EFF6FF", tc: "#2563EB" },
      { label: "تم الإرسال", value: stats.sent, emoji: "📤", bg: "#F0FDF4", tc: "#16A34A" },
      { label: "ردوا", value: stats.replied, emoji: "💬", bg: "#F5F3FF", tc: "#7C3AED" },
      { label: "مهتمين", value: stats.interested, emoji: "✅", bg: "#ECFDF5", tc: "#059669" },
      { label: "سجّلوا", value: stats.registered, emoji: "🎉", bg: "#F0FDF4", tc: "#047857" },
      { label: "نسبة التحويل", value: stats.conv + "%", emoji: "📈", bg: "#FFF7ED", tc: "#C2410C" },
      { label: "متابعات اليوم", value: stats.followupToday, emoji: "🔔", bg: "#FFFBEB", tc: "#B45309" },
      { label: "لم يُتواصل بعد", value: stats.notContacted, emoji: "⚪", bg: "#F8FAFC", tc: "#475569" },
    ];
    return (
      <div style={{ padding: 24 }} dir="rtl">
        <div style={{ marginBottom: 24 }}>
          <h1 style={S.h1}>لوحة التحكم</h1>
          <p style={S.sub}>نظرة عامة على حملة {settings.eventName}</p>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(155px,1fr))", gap: 12, marginBottom: 24 }}>
          {cards.map((c, i) => (
            <div key={i} style={{ background: c.bg, borderRadius: 12, padding: 16, border: "1px solid rgba(0,0,0,0.06)" }}>
              <div style={{ fontSize: 24, marginBottom: 6 }}>{c.emoji}</div>
              <div style={{ fontSize: 28, fontWeight: 700, color: c.tc }}>{c.value}</div>
              <div style={{ fontSize: 12, color: "#64748B", marginTop: 2 }}>{c.label}</div>
            </div>
          ))}
        </div>
        <div style={{ ...S.card, marginBottom: 24 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
            <span style={{ fontWeight: 600, color: "#1E293B" }}>تقدم الحملة</span>
            <span style={{ fontSize: 13, color: "#94A3B8" }}>{stats.sent} / {stats.total}</span>
          </div>
          <div style={{ background: "#F1F5F9", borderRadius: 99, height: 10, overflow: "hidden" }}>
            <div style={{ height: "100%", width: `${stats.total > 0 ? ((stats.sent / stats.total) * 100).toFixed(0) : 0}%`, background: "linear-gradient(90deg,#22C55E,#16A34A)", borderRadius: 99 }} />
          </div>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(280px,1fr))", gap: 20, marginBottom: 24 }}>
          <div style={S.card}>
            <h3 style={S.cardTitle}>توزيع الحالات</h3>
            <ResponsiveContainer width="100%" height={200}>
              <PieChart>
                <Pie data={statusChart} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius={75}>
                  {statusChart.map((e, i) => <Cell key={i} fill={e.color} />)}
                </Pie>
                <Tooltip />
              </PieChart>
            </ResponsiveContainer>
          </div>
          <div style={S.card}>
            <h3 style={S.cardTitle}>توزيع الدول</h3>
            <ResponsiveContainer width="100%" height={200}>
              <BarChart data={countryChart} barSize={50}>
                <XAxis dataKey="name" tick={{ fontSize: 12, fill: "#64748B" }} />
                <YAxis tick={{ fontSize: 11, fill: "#94A3B8" }} />
                <Tooltip />
                <Bar dataKey="value" radius={[6,6,0,0]}>
                  {countryChart.map((e, i) => <Cell key={i} fill={e.color} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
        <div style={{ background: "linear-gradient(135deg,#0F172A,#1E293B)", borderRadius: 16, padding: 24, color: "white" }}>
          <h3 style={{ fontWeight: 700, fontSize: 18, margin: "0 0 8px" }}>🚀 ابدأ الحملة الآن</h3>
          <p style={{ color: "rgba(255,255,255,0.7)", fontSize: 14, margin: "0 0 16px" }}>تبقى لك {stats.notContacted} شخص لم تتواصل معهم بعد</p>
          <button onClick={() => { setCampaignIdx(0); setView("campaign"); }} style={S.btnWhite}>▶ ابدأ وضع الحملة</button>
        </div>
      </div>
    );
  }

  // ══════════════════════════════════════════════
  //  IMPORT
  // ══════════════════════════════════════════════
  function renderImport() {
    const { preview, done } = importState;
    return (
      <div style={{ padding: 24 }} dir="rtl">
        <h1 style={S.h1}>استيراد جهات الاتصال</h1>
        {!preview && !done && (
          <div onClick={() => fileRef.current?.click()}
            style={{ border: "2px dashed #86EFAC", borderRadius: 20, padding: "48px 24px", textAlign: "center", background: "#F0FDF4", cursor: "pointer", marginBottom: 24 }}>
            <div style={{ fontSize: 48, marginBottom: 12 }}>📂</div>
            <p style={{ fontSize: 17, fontWeight: 600, color: "#166534", margin: "0 0 8px" }}>ارفع ملف Excel أو CSV</p>
            <p style={{ fontSize: 13, color: "#4ADE80", margin: 0 }}>يدعم .xlsx و .csv</p>
          </div>
        )}
        {preview && (
          <>
            <div style={{ background: "#EFF6FF", border: "1px solid #BFDBFE", borderRadius: 12, padding: "14px 18px", marginBottom: 16 }}>
              <p style={{ color: "#1D4ED8", fontWeight: 600, margin: "0 0 4px" }}>🔍 معاينة الملف — {preview.rows.length} صف</p>
              <p style={{ color: "#3B82F6", fontSize: 13, margin: 0 }}>
                هاتف: <strong>{preview.phoneCol}</strong>
                {preview.nameCol && <> · اسم: <strong>{preview.nameCol}</strong></>}
                {preview.groupCol && <> · مصدر: <strong>{preview.groupCol}</strong></>}
              </p>
            </div>
            <div style={{ ...S.card, overflow: "auto", marginBottom: 16, padding: 0 }}>
              <table style={{ width: "100%", fontSize: 13, borderCollapse: "collapse" }}>
                <thead>
                  <tr style={{ background: "#F8FAFC" }}>
                    {["رقم الهاتف","الاسم","المصدر","بعد التنظيف"].map((h) => (
                      <th key={h} style={{ padding: "10px 14px", textAlign: "right", color: "#64748B", fontWeight: 500, borderBottom: "1px solid #F1F5F9" }}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {preview.preview20.map((row, i) => {
                    const cleaned = cleanPhone(row[preview.phoneCol]);
                    return (
                      <tr key={i} style={{ background: !cleaned ? "#FEF2F2" : "white", borderBottom: "1px solid #F8FAFC" }}>
                        <td style={{ padding: "8px 14px", fontFamily: "monospace", fontSize: 12 }}>{String(row[preview.phoneCol])}</td>
                        <td style={{ padding: "8px 14px" }}>{preview.nameCol ? String(row[preview.nameCol] || "—") : "—"}</td>
                        <td style={{ padding: "8px 14px", color: "#94A3B8", fontSize: 12 }}>{preview.groupCol ? String(row[preview.groupCol] || "—") : "—"}</td>
                        <td style={{ padding: "8px 14px" }}>
                          {cleaned ? <span style={{ color: "#16A34A", fontFamily: "monospace", fontSize: 12 }}>{cleaned}</span>
                            : <span style={{ color: "#EF4444", fontSize: 12 }}>❌ غير صالح</span>}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
            <div style={{ display: "flex", gap: 12 }}>
              <button onClick={confirmImport} style={{ ...S.btnGreen, flex: 1, padding: "12px 0" }}>✅ تأكيد الاستيراد</button>
              <button onClick={() => setImportState({ preview: null, done: null })} style={S.btnGhost}>إلغاء</button>
            </div>
          </>
        )}
        {done && (
          <div style={{ background: "#F0FDF4", border: "1px solid #BBF7D0", borderRadius: 20, padding: 28 }}>
            <h3 style={{ color: "#15803D", fontWeight: 700, fontSize: 20, margin: "0 0 20px" }}>✅ تم الاستيراد!</h3>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(120px,1fr))", gap: 12, marginBottom: 20 }}>
              {[["إجمالي",done.original,"📊"],["أُضيف",done.added,"✅"],["مكررين",done.dupes,"🔄"],["غير صالحة",done.invalid,"❌"],["جزائرية",done.dz,"🇩🇿"],["فرنسية",done.fr,"🇫🇷"]].map(([l,v,e]) => (
                <div key={l} style={{ background: "white", borderRadius: 12, padding: 14, textAlign: "center", border: "1px solid #BBF7D0" }}>
                  <div style={{ fontSize: 22 }}>{e}</div>
                  <div style={{ fontSize: 22, fontWeight: 700, color: "#14532D" }}>{v}</div>
                  <div style={{ fontSize: 11, color: "#4ADE80" }}>{l}</div>
                </div>
              ))}
            </div>
            <div style={{ display: "flex", gap: 12 }}>
              <button onClick={() => { setImportState({ preview: null, done: null }); setView("contacts"); }} style={{ ...S.btnGreen, flex: 1, padding: "12px 0" }}>عرض جهات الاتصال →</button>
              <button onClick={() => { setImportState({ preview: null, done: null }); setTimeout(() => fileRef.current?.click(), 100); }} style={S.btnGhost}>استيراد آخر</button>
            </div>
          </div>
        )}
        <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={handleFile} style={{ display: "none" }} />
      </div>
    );
  }

  // ══════════════════════════════════════════════
  //  CONTACTS
  // ══════════════════════════════════════════════
  function renderContacts() {
    return (
      <div style={{ padding: 24 }} dir="rtl">
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 20, flexWrap: "wrap", gap: 12 }}>
          <div>
            <h1 style={S.h1}>جهات الاتصال</h1>
            <p style={S.sub}>{filteredContacts.length} / {contacts.length}</p>
          </div>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
            <button onClick={() => fileRef.current?.click()} style={S.btnGreen}>📂 رفع ملف</button>
            <button onClick={() => doExport("all")} style={S.btnOutline}>📥 تصدير كل</button>
            <button onClick={() => doExport("interested")} style={{ ...S.btnOutline, color: "#16A34A", borderColor: "#86EFAC" }}>✅ المهتمين</button>
          </div>
        </div>
        <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" onChange={handleFile} style={{ display: "none" }} />
        <div style={{ ...S.card, display: "flex", flexWrap: "wrap", gap: 10, marginBottom: 16, padding: "14px 18px" }}>
          <div style={{ flex: "1 1 180px", position: "relative" }}>
            <span style={{ position: "absolute", right: 10, top: "50%", transform: "translateY(-50%)", color: "#94A3B8", pointerEvents: "none" }}>🔍</span>
            <input type="text" placeholder="بحث بالاسم أو الرقم..." value={search} onChange={(e) => setSearch(e.target.value)}
              style={{ ...S.input, paddingRight: 34, width: "100%", boxSizing: "border-box" }} />
          </div>
          <select value={filters.status} onChange={(e) => setFilters((p) => ({ ...p, status: e.target.value }))} style={S.select}>
            <option value="all">كل الحالات</option>
            {Object.entries(STATUS).map(([k, v]) => <option key={k} value={k}>{v.emoji} {v.label}</option>)}
          </select>
          <select value={filters.country} onChange={(e) => setFilters((p) => ({ ...p, country: e.target.value }))} style={S.select}>
            <option value="all">كل الدول</option>
            <option value="DZ">🇩🇿 الجزائر</option>
            <option value="FR">🇫🇷 فرنسا</option>
          </select>
          <select value={filters.group} onChange={(e) => setFilters((p) => ({ ...p, group: e.target.value }))} style={S.select}>
            <option value="all">كل المصادر</option>
            {groups.map((g) => <option key={g} value={g}>{g}</option>)}
          </select>
          <button onClick={() => { setSearch(""); setFilters({ country: "all", status: "all", group: "all" }); }} style={{ ...S.btnGhost, fontSize: 12, padding: "8px 12px" }}>
            مسح ✕
          </button>
        </div>
        <div style={{ ...S.card, padding: 0, overflow: "hidden" }}>
          <div style={{ overflowX: "auto" }}>
            <table style={{ width: "100%", fontSize: 13, borderCollapse: "collapse", minWidth: 650 }}>
              <thead>
                <tr style={{ background: "#F8FAFC", borderBottom: "1px solid #F1F5F9" }}>
                  {["الاسم","الرقم","المصدر","الحالة","آخر تواصل","إجراءات"].map((h) => (
                    <th key={h} style={{ padding: "12px 14px", textAlign: "right", color: "#64748B", fontWeight: 500, whiteSpace: "nowrap" }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {filteredContacts.map((c) => (
                  <tr key={c.id} style={{ borderBottom: "1px solid #F8FAFC" }}>
                    <td style={{ padding: "11px 14px" }}>
                      <div style={{ fontWeight: 500, color: "#1E293B" }}>{c.name || <span style={{ color: "#CBD5E1" }}>بدون اسم</span>}</div>
                      <div style={{ fontSize: 11, color: "#94A3B8", marginTop: 2 }}>{c.country === "DZ" ? "🇩🇿" : c.country === "FR" ? "🇫🇷" : "🌍"}</div>
                    </td>
                    <td style={{ padding: "11px 14px", fontFamily: "monospace", fontSize: 12, color: "#475569" }}>{c.phone}</td>
                    <td style={{ padding: "11px 14px", fontSize: 12, color: "#64748B" }}>{c.sourceGroup}</td>
                    <td style={{ padding: "11px 14px" }}>
                      <span style={{ display: "inline-flex", alignItems: "center", gap: 4, padding: "3px 10px", borderRadius: 99, fontSize: 11, fontWeight: 500, background: STATUS[c.status]?.bg, color: STATUS[c.status]?.color }}>
                        {STATUS[c.status]?.emoji} {STATUS[c.status]?.label}
                      </span>
                    </td>
                    <td style={{ padding: "11px 14px", fontSize: 12, color: "#94A3B8", whiteSpace: "nowrap" }}>
                      {c.lastContactedAt ? new Date(c.lastContactedAt).toLocaleDateString("ar-DZ") : "—"}
                    </td>
                    <td style={{ padding: "11px 14px" }}>
                      <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                        <button onClick={() => openWA(c, activeTemplate)} style={{ ...S.iconBtn, background: "#DCFCE7", color: "#16A34A" }} title="فتح واتساب">📱</button>
                        <button onClick={() => setEditContact({ ...c })} style={{ ...S.iconBtn, background: "#DBEAFE", color: "#2563EB" }} title="تعديل">✏️</button>
                        <select value={c.status} onChange={(e) => updateContact(c.id, { status: e.target.value })}
                          style={{ fontSize: 11, border: "1px solid #E2E8F0", borderRadius: 6, padding: "3px 4px", color: "#64748B", background: "white", fontFamily: "inherit" }}>
                          {Object.entries(STATUS).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
                        </select>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {filteredContacts.length === 0 && (
            <div style={{ textAlign: "center", padding: "48px 24px", color: "#94A3B8" }}>
              <div style={{ fontSize: 40, marginBottom: 12 }}>🔍</div>
              <p>لا توجد نتائج</p>
            </div>
          )}
        </div>
        {editContact && (
          <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.5)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 100, padding: 16 }}>
            <div style={{ background: "white", borderRadius: 20, padding: 28, width: "100%", maxWidth: 440, maxHeight: "90vh", overflowY: "auto" }} dir="rtl">
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
                <h3 style={{ margin: 0, fontWeight: 700, fontSize: 18, color: "#0F172A" }}>تعديل جهة الاتصال</h3>
                <button onClick={() => setEditContact(null)} style={{ background: "none", border: "none", fontSize: 20, cursor: "pointer", color: "#94A3B8" }}>✕</button>
              </div>
              <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
                <div><label style={S.label}>الاسم</label><input type="text" value={editContact.name || ""} onChange={(e) => setEditContact((p) => ({ ...p, name: e.target.value }))} style={{ ...S.input, width: "100%", boxSizing: "border-box" }} /></div>
                <div><label style={S.label}>الحالة</label>
                  <select value={editContact.status} onChange={(e) => setEditContact((p) => ({ ...p, status: e.target.value }))} style={{ ...S.select, width: "100%" }}>
                    {Object.entries(STATUS).map(([k, v]) => <option key={k} value={k}>{v.emoji} {v.label}</option>)}
                  </select>
                </div>
                <div><label style={S.label}>تاريخ المتابعة</label><input type="date" value={editContact.followupDate || ""} onChange={(e) => setEditContact((p) => ({ ...p, followupDate: e.target.value }))} style={{ ...S.input, width: "100%", boxSizing: "border-box" }} /></div>
                <div><label style={S.label}>ملاحظات</label><textarea value={editContact.notes || ""} onChange={(e) => setEditContact((p) => ({ ...p, notes: e.target.value }))} rows={3} style={{ ...S.input, width: "100%", boxSizing: "border-box", resize: "vertical", minHeight: 70 }} /></div>
              </div>
              <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
                <button onClick={() => { updateContact(editContact.id, editContact); setEditContact(null); showToast("✅ تم الحفظ"); }} style={{ ...S.btnGreen, flex: 1, padding: "11px 0" }}>حفظ</button>
                <button onClick={() => { if (window.confirm("تأكيد الحذف؟")) { deleteContact(editContact.id); setEditContact(null); } }} style={{ ...S.btnOutline, color: "#EF4444", borderColor: "#FECACA", padding: "11px 18px" }}>🗑</button>
              </div>
            </div>
          </div>
        )}
      </div>
    );
  }

  // ══════════════════════════════════════════════
  //  CAMPAIGN
  // ══════════════════════════════════════════════
  function renderCampaign() {
    const contact = campaignQueue[campaignIdx] || null;
    const progress = campaignQueue.length > 0 ? ((campaignIdx / campaignQueue.length) * 100).toFixed(0) : 100;
    if (campaignQueue.length === 0) {
      return (
        <div style={{ padding: "48px 24px", textAlign: "center" }} dir="rtl">
          <div style={{ fontSize: 64, marginBottom: 16 }}>🎉</div>
          <h2 style={{ fontWeight: 700, fontSize: 24, color: "#0F172A", margin: "0 0 10px" }}>رائع! انتهيت من الحملة</h2>
          <p style={{ color: "#64748B", marginBottom: 28 }}>لا توجد أي جهة اتصال تحتاج للتواصل حالياً</p>
          <button onClick={() => setView("dashboard")} style={S.btnGreen}>العودة للداشبورد</button>
        </div>
      );
    }
    return (
      <div style={{ padding: 24, maxWidth: 560, margin: "0 auto" }} dir="rtl">
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
          <h1 style={{ ...S.h1, margin: 0 }}>🚀 وضع الحملة</h1>
          <span style={{ fontSize: 14, color: "#94A3B8" }}>{campaignIdx + 1} / {campaignQueue.length}</span>
        </div>
        <div style={{ background: "#F1F5F9", borderRadius: 99, height: 6, overflow: "hidden", marginBottom: 24 }}>
          <div style={{ height: "100%", width: `${progress}%`, background: "linear-gradient(90deg,#22C55E,#16A34A)", borderRadius: 99 }} />
        </div>
        {contact && (
          <div style={{ ...S.card, padding: 0, overflow: "hidden" }}>
            <div style={{ background: "linear-gradient(135deg,#0F172A,#1E293B)", padding: 24, color: "white" }}>
              <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
                <div style={{ width: 52, height: 52, borderRadius: "50%", background: "rgba(34,197,94,0.2)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22, fontWeight: 700, color: "#4ADE80", flexShrink: 0 }}>
                  {(contact.name || contact.phone).slice(0, 1)}
                </div>
                <div>
                  <div style={{ fontWeight: 700, fontSize: 18 }}>{contact.name || "بدون اسم"}</div>
                  <div style={{ color: "#94A3B8", fontSize: 13, marginTop: 2 }}>{contact.phone} · {contact.country === "DZ" ? "🇩🇿" : "🇫🇷"}</div>
                  <div style={{ color: "#64748B", fontSize: 12, marginTop: 2 }}>📌 {contact.sourceGroup}</div>
                </div>
              </div>
            </div>
            <div style={{ padding: "20px 24px", borderBottom: "1px solid #F1F5F9" }}>
              <div style={{ fontSize: 13, color: "#64748B", marginBottom: 10 }}>اختر الرسالة:</div>
              <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 14 }}>
                {templates.map((t) => (
                  <button key={t.id} onClick={() => setActiveTemplate(t)}
                    style={{ padding: "6px 12px", borderRadius: 8, border: "1px solid", fontSize: 12, fontWeight: 500, cursor: "pointer", fontFamily: "inherit",
                      background: activeTemplate.id === t.id ? "#22C55E" : "white",
                      color: activeTemplate.id === t.id ? "white" : "#475569",
                      borderColor: activeTemplate.id === t.id ? "#22C55E" : "#E2E8F0" }}>
                    {t.name}
                  </button>
                ))}
              </div>
              <div style={{ background: "#F8FAFC", borderRadius: 12, padding: 16, fontSize: 13, lineHeight: 1.9, color: "#334155", whiteSpace: "pre-wrap", maxHeight: 200, overflowY: "auto", direction: "rtl" }}>
                {applyVars(activeTemplate.body, contact, settings)}
              </div>
            </div>
            <div style={{ padding: "20px 24px" }}>
              <button onClick={() => openWA(contact, activeTemplate)}
                style={{ ...S.btnGreen, width: "100%", padding: "14px 0", fontSize: 16, marginBottom: 12, display: "block", textAlign: "center" }}>
                📱 فتح واتساب
              </button>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8, marginBottom: 10 }}>
                {[
                  ["✅ مهتم","interested",null,"#F0FDF4","#16A34A","#BBF7D0"],
                  ["❌ غير مهتم","not_interested",null,"#FEF2F2","#DC2626","#FECACA"],
                  ["🔔 متابعة","followup",2,"#FFFBEB","#D97706","#FDE68A"],
                  ["📤 تم الإرسال","first_sent",null,"#EFF6FF","#2563EB","#BFDBFE"],
                ].map(([label,status,days,bg,color,border]) => (
                  <button key={status} onClick={() => campaignAction(contact, status, days)}
                    style={{ padding: "10px 0", borderRadius: 10, border: `1px solid ${border}`, background: bg, color, fontSize: 13, fontWeight: 500, cursor: "pointer", fontFamily: "inherit" }}>
                    {label}
                  </button>
                ))}
              </div>
              <button onClick={() => setCampaignIdx((p) => Math.min(p + 1, campaignQueue.length - 1))}
                style={{ ...S.btnGhost, width: "100%", padding: "10px 0", textAlign: "center", display: "block" }}>
                التالي ⏭
              </button>
            </div>
            <div style={{ padding: "0 24px 20px" }}>
              <textarea placeholder="ملاحظات..." value={contact.notes || ""} onChange={(e) => updateContact(contact.id, { notes: e.target.value })} rows={2}
                style={{ ...S.input, width: "100%", boxSizing: "border-box", resize: "none", fontSize: 13 }} />
            </div>
          </div>
        )}
      </div>
    );
  }

  // ══════════════════════════════════════════════
  //  FOLLOWUPS
  // ══════════════════════════════════════════════
  function renderFollowups() {
    const upcoming = contacts.filter((c) => c.followupDate && c.followupDate >= todayStr).sort((a, b) => a.followupDate.localeCompare(b.followupDate));
    const later = upcoming.filter((c) => c.followupDate > todayStr);
    return (
      <div style={{ padding: 24 }} dir="rtl">
        <h1 style={S.h1}>المتابعات</h1>
        <p style={{ ...S.sub, marginBottom: 24 }}>{todayFollowups.length} اليوم · {upcoming.length} إجمالي</p>
        {todayFollowups.length > 0 && (
          <div style={{ marginBottom: 28 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 12 }}>
              <span style={{ fontWeight: 700, color: "#B45309" }}>🔔 متابعات اليوم</span>
              <span style={{ background: "#FEF3C7", color: "#B45309", fontSize: 11, padding: "2px 8px", borderRadius: 99 }}>{todayFollowups.length}</span>
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
              {todayFollowups.map((c) => (
                <div key={c.id} style={{ background: "#FFFBEB", border: "1px solid #FDE68A", borderRadius: 14, padding: "16px 18px", display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 10 }}>
                  <div>
                    <div style={{ fontWeight: 600, color: "#1E293B" }}>{c.name || "بدون اسم"}</div>
                    <div style={{ fontSize: 12, color: "#64748B", marginTop: 3 }}>{c.phone} · {c.sourceGroup}</div>
                    {c.notes && <div style={{ fontSize: 12, color: "#92400E", background: "#FEF9C3", padding: "2px 8px", borderRadius: 6, marginTop: 4, display: "inline-block" }}>{c.notes}</div>}
                  </div>
                  <div style={{ display: "flex", gap: 8 }}>
                    <button onClick={() => openWA(c, templates[2] || activeTemplate)} style={{ ...S.iconBtn, background: "#22C55E", color: "white", padding: "8px 12px" }}>📱</button>
                    <button onClick={() => updateContact(c.id, { status: "interested" })} style={{ ...S.iconBtn, background: "#DCFCE7", color: "#16A34A" }}>✅</button>
                    <button onClick={() => { const d = new Date(); d.setDate(d.getDate() + 2); updateContact(c.id, { followupDate: d.toISOString().split("T")[0] }); }}
                      style={{ ...S.iconBtn, background: "#EFF6FF", color: "#2563EB", fontSize: 12 }}>+يومين</button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}
        {later.length > 0 && (
          <div>
            <div style={{ fontWeight: 600, color: "#374151", marginBottom: 12 }}>📋 المتابعات القادمة</div>
            <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
              {later.map((c) => (
                <div key={c.id} style={{ ...S.card, display: "flex", justifyContent: "space-between", alignItems: "center", padding: "14px 18px", flexWrap: "wrap", gap: 8 }}>
                  <div>
                    <div style={{ fontWeight: 500, color: "#1E293B" }}>{c.name || "بدون اسم"}</div>
                    <div style={{ fontSize: 12, color: "#94A3B8" }}>{c.phone}</div>
                  </div>
                  <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                    <span style={{ fontSize: 12, background: "#EFF6FF", color: "#2563EB", padding: "4px 10px", borderRadius: 8 }}>📅 {new Date(c.followupDate).toLocaleDateString("ar-DZ")}</span>
                    <button onClick={() => openWA(c, templates[2] || activeTemplate)} style={{ ...S.iconBtn, background: "#22C55E", color: "white" }}>📱</button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}
        {upcoming.length === 0 && (
          <div style={{ textAlign: "center", padding: "48px 24px", color: "#94A3B8" }}>
            <div style={{ fontSize: 48, marginBottom: 12 }}>📅</div>
            <p>لا توجد متابعات مجدولة</p>
          </div>
        )}
      </div>
    );
  }

  // ══════════════════════════════════════════════
  //  TEMPLATES
  // ══════════════════════════════════════════════
  function renderTemplates() {
    return (
      <div style={{ padding: 24 }} dir="rtl">
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
          <h1 style={S.h1}>قوالب الرسائل</h1>
          <button onClick={() => setEditTemplate({ id: genId(), name: "قالب جديد", body: "" })} style={S.btnGreen}>+ إضافة قالب</button>
        </div>
        <div style={{ background: "#EFF6FF", border: "1px solid #BFDBFE", borderRadius: 12, padding: "12px 16px", marginBottom: 20, fontSize: 13, color: "#1D4ED8" }}>
          المتغيرات: {["{name}","{phone}","{eventName}","{registrationLink}"].map((v) => (
            <code key={v} style={{ background: "#DBEAFE", padding: "1px 6px", borderRadius: 4, marginLeft: 6, fontFamily: "monospace" }}>{v}</code>
          ))}
        </div>
        <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
          {templates.map((t) => (
            <div key={t.id} style={{ ...S.card, padding: 0, overflow: "hidden" }}>
              <div style={{ background: "#F8FAFC", borderBottom: "1px solid #F1F5F9", padding: "14px 18px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <span style={{ fontWeight: 600, color: "#0F172A" }}>{t.name}</span>
                <div style={{ display: "flex", gap: 8 }}>
                  <button onClick={() => setEditTemplate({ ...t })} style={{ ...S.btnOutline, padding: "5px 12px", fontSize: 12 }}>تعديل ✏️</button>
                  <button onClick={() => setActiveTemplate(t)}
                    style={{ ...S.btnOutline, padding: "5px 12px", fontSize: 12, ...(activeTemplate.id === t.id ? { background: "#22C55E", color: "white", borderColor: "#22C55E" } : {}) }}>
                    {activeTemplate.id === t.id ? "✅ مفعّل" : "تفعيل"}
                  </button>
                </div>
              </div>
              <div style={{ padding: "16px 18px", fontSize: 13, lineHeight: 1.9, color: "#374151", whiteSpace: "pre-wrap", direction: "rtl" }}>{t.body}</div>
            </div>
          ))}
        </div>
        {editTemplate && (
          <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.5)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 100, padding: 16 }}>
            <div style={{ background: "white", borderRadius: 20, padding: 28, width: "100%", maxWidth: 520, maxHeight: "90vh", overflowY: "auto" }} dir="rtl">
              <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 20 }}>
                <h3 style={{ margin: 0, fontWeight: 700, fontSize: 18 }}>تعديل القالب</h3>
                <button onClick={() => setEditTemplate(null)} style={{ background: "none", border: "none", fontSize: 20, cursor: "pointer", color: "#94A3B8" }}>✕</button>
              </div>
              <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
                <div><label style={S.label}>اسم القالب</label><input type="text" value={editTemplate.name} onChange={(e) => setEditTemplate((p) => ({ ...p, name: e.target.value }))} style={{ ...S.input, width: "100%", boxSizing: "border-box" }} /></div>
                <div><label style={S.label}>نص الرسالة</label>
                  <textarea value={editTemplate.body} onChange={(e) => setEditTemplate((p) => ({ ...p, body: e.target.value }))} rows={12}
                    style={{ ...S.input, width: "100%", boxSizing: "border-box", resize: "vertical", minHeight: 200, lineHeight: 1.8, direction: "rtl" }} />
                </div>
              </div>
              <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
                <button onClick={() => {
                  setTemplates((p) => { const ex = p.find((t) => t.id === editTemplate.id); return ex ? p.map((t) => t.id === editTemplate.id ? editTemplate : t) : [...p, editTemplate]; });
                  setEditTemplate(null); showToast("✅ تم الحفظ");
                }} style={{ ...S.btnGreen, flex: 1, padding: "11px 0" }}>حفظ</button>
                {templates.find((t) => t.id === editTemplate.id) && (
                  <button onClick={() => { setTemplates((p) => p.filter((t) => t.id !== editTemplate.id)); setEditTemplate(null); }}
                    style={{ ...S.btnOutline, color: "#EF4444", borderColor: "#FECACA", padding: "11px 18px" }}>🗑</button>
                )}
              </div>
            </div>
          </div>
        )}
      </div>
    );
  }

  // ══════════════════════════════════════════════
  //  SETTINGS
  // ══════════════════════════════════════════════
  function renderSettings() {
    return (
      <div style={{ padding: 24, maxWidth: 520 }} dir="rtl">
        <h1 style={S.h1}>الإعدادات</h1>
        <div style={{ ...S.card, marginBottom: 20 }}>
          <h3 style={S.cardTitle}>إعدادات الحدث</h3>
          <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
            <div><label style={S.label}>اسم الحدث</label><input type="text" value={pendingSettings.eventName} onChange={(e) => setPendingSettings((p) => ({ ...p, eventName: e.target.value }))} style={{ ...S.input, width: "100%", boxSizing: "border-box" }} /></div>
            <div><label style={S.label}>رابط التسجيل</label><input type="text" value={pendingSettings.registrationLink} onChange={(e) => setPendingSettings((p) => ({ ...p, registrationLink: e.target.value }))} style={{ ...S.input, width: "100%", boxSizing: "border-box" }} /></div>
            <button onClick={() => { setSettings(pendingSettings); showToast("✅ تم الحفظ"); }} style={{ ...S.btnGreen, padding: "12px 0", width: "100%" }}>حفظ الإعدادات</button>
          </div>
        </div>
        <div style={{ ...S.card, marginBottom: 20 }}>
          <h3 style={S.cardTitle}>تصدير البيانات</h3>
          <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
            {[
              ["all", `📊 كل جهات الاتصال (${contacts.length})`],
              ["interested", `✅ المهتمين (${stats.interested})`],
              ["followup", `🔔 قائمة المتابعة (${contacts.filter(c=>c.status==="followup").length})`],
              ["not_interested", `❌ غير المهتمين (${contacts.filter(c=>c.status==="not_interested").length})`],
            ].map(([type, label]) => (
              <button key={type} onClick={() => doExport(type)}
                style={{ display: "flex", justifyContent: "space-between", padding: "12px 16px", background: "#F8FAFC", border: "1px solid #F1F5F9", borderRadius: 10, cursor: "pointer", fontSize: 14, color: "#374151", fontFamily: "inherit" }}>
                <span>{label}</span><span style={{ color: "#94A3B8" }}>📥</span>
              </button>
            ))}
          </div>
        </div>
        <div style={{ background: "#FEF2F2", border: "1px solid #FECACA", borderRadius: 14, padding: 20 }}>
          <h3 style={{ fontWeight: 700, color: "#DC2626", margin: "0 0 12px", fontSize: 15 }}>⚠️ منطقة الخطر</h3>
          <button onClick={() => { if (window.confirm("هل أنت متأكد؟")) { setContacts(buildDemo()); showToast("تمت إعادة التعيين"); } }}
            style={{ width: "100%", padding: "10px 0", background: "#FEE2E2", border: "1px solid #FECACA", borderRadius: 10, color: "#DC2626", fontSize: 14, cursor: "pointer", fontFamily: "inherit" }}>
            إعادة تعيين كل البيانات
          </button>
        </div>
      </div>
    );
  }

  // ══════════════════════════════════════════════
  //  LAYOUT
  // ══════════════════════════════════════════════
  const navItems = [
    { id: "dashboard", label: "الداشبورد", emoji: "📊" },
    { id: "import", label: "استيراد", emoji: "📂" },
    { id: "contacts", label: "جهات الاتصال", emoji: "👥", badge: contacts.length },
    { id: "campaign", label: "وضع الحملة", emoji: "🚀", badge: campaignQueue.length },
    { id: "followups", label: "المتابعات", emoji: "🔔", badge: todayFollowups.length || null },
    { id: "templates", label: "الرسائل", emoji: "💬" },
    { id: "settings", label: "الإعدادات", emoji: "⚙️" },
  ];

  function renderContent() {
    switch (view) {
      case "dashboard": return renderDashboard();
      case "import": return renderImport();
      case "contacts": return renderContacts();
      case "campaign": return renderCampaign();
      case "followups": return renderFollowups();
      case "templates": return renderTemplates();
      case "settings": return renderSettings();
      default: return renderDashboard();
    }
  }

  if (loading) {
    return (
      <div style={{ position: "fixed", inset: 0, background: "#0F172A", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center" }}>
        <div style={{ fontSize: 48, marginBottom: 16 }}>🏕️</div>
        <div style={{ fontWeight: 800, fontSize: 22, color: "#4ADE80", marginBottom: 8 }}>CAMPECOM CRM</div>
        <div style={{ color: "#64748B", fontSize: 14 }}>جاري الاتصال بقاعدة البيانات...</div>
      </div>
    );
  }

  return (
    <div style={{ display: "flex", height: "100vh", fontFamily: "'Cairo', 'Segoe UI', sans-serif", overflow: "hidden", background: "#F8FAFC" }}>
      {/* Sidebar */}
      <div style={{ width: collapsed ? 60 : 220, flexShrink: 0, background: "#0F172A", display: "flex", flexDirection: "column", transition: "width 0.25s" }}>
        <div style={{ padding: collapsed ? "18px 0" : "20px 18px", borderBottom: "1px solid rgba(255,255,255,0.07)", textAlign: collapsed ? "center" : "right" }}>
          {collapsed ? <span style={{ fontSize: 22 }}>🏕️</span> : (
            <>
              <div style={{ fontWeight: 800, fontSize: 16, color: "#4ADE80", letterSpacing: 1 }}>CAMPECOM</div>
              <div style={{ fontSize: 11, color: "#475569", marginTop: 2 }}>CRM · واتساب</div>
            </>
          )}
        </div>
        <nav style={{ flex: 1, padding: "8px 0", overflowY: "auto" }}>
          {navItems.map((item) => {
            const active = view === item.id;
            return (
              <button key={item.id} onClick={() => setView(item.id)}
                style={{ display: "flex", alignItems: "center", gap: 10, width: "100%", padding: collapsed ? "12px 0" : "11px 16px", justifyContent: collapsed ? "center" : "flex-end", border: "none", background: active ? "rgba(34,197,94,0.15)" : "transparent", borderRight: active ? "3px solid #22C55E" : "3px solid transparent", color: active ? "#4ADE80" : "#94A3B8", cursor: "pointer", fontFamily: "inherit" }}>
                <span style={{ fontSize: 18, flexShrink: 0 }}>{item.emoji}</span>
                {!collapsed && (
                  <>
                    <span style={{ flex: 1, textAlign: "right", fontSize: 13, fontWeight: active ? 600 : 400 }}>{item.label}</span>
                    {item.badge > 0 && <span style={{ background: "#22C55E", color: "white", fontSize: 10, padding: "1px 6px", borderRadius: 99, minWidth: 20, textAlign: "center" }}>{item.badge}</span>}
                  </>
                )}
              </button>
            );
          })}
        </nav>
        {!collapsed && (
          <div style={{ padding: "8px 16px", borderTop: "1px solid rgba(255,255,255,0.07)", fontSize: 11, color: "#4ADE80", textAlign: "right" }}>
            {syncStatus}
          </div>
        )}
        <button onClick={() => setCollapsed((p) => !p)}
          style={{ padding: "14px 0", border: "none", borderTop: "1px solid rgba(255,255,255,0.07)", background: "transparent", color: "#475569", cursor: "pointer", fontSize: 13, fontFamily: "inherit" }}>
          {collapsed ? "→" : "← طي"}
        </button>
      </div>

      {/* Main */}
      <div style={{ flex: 1, overflowY: "auto", minWidth: 0 }}>
        {renderContent()}
      </div>

      {/* Toast */}
      {toast && (
        <div style={{ position: "fixed", bottom: 24, left: "50%", transform: "translateX(-50%)", background: "#0F172A", color: "white", padding: "12px 24px", borderRadius: 12, fontSize: 14, fontWeight: 500, zIndex: 200, direction: "rtl", whiteSpace: "nowrap", boxShadow: "0 4px 20px rgba(0,0,0,0.3)" }}>
          {toast}
        </div>
      )}
    </div>
  );
}
