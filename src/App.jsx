import { useState, useEffect, useRef } from "react";
import { supabase } from "./supabase";
import * as XLSX from "xlsx";
import { jsPDF } from "jspdf";
import autoTable from "jspdf-autotable";
import QRCode from "qrcode";
import { FIRMA_TIMBRE, FIRMA_TIMBRE_RATIO } from "./firmaTimbre";

const COLORS = {
  bg: "#f0f4f8",
  surface: "#ffffff",
  card: "#ffffff",
  border: "#e2e8f0",
  sidebar: "#1e3a6e",
  sidebarHover: "#2a4f96",
  sidebarActive: "#3b82f6",
  sidebarText: "#bfdbfe",
  accent: "#2563eb",
  accentDim: "#1d4ed8",
  success: "#059669",
  warning: "#d97706",
  danger: "#dc2626",
  text: "#1e293b",
  textMuted: "#64748b",
  textDim: "#94a3b8",
};

const SITE_URL = "https://clinicaolimpia.cl/";

const toAppt = (r) => ({ ...r, patientId: r.patient_id });
const toTreat = (r) => ({ ...r, patientId: r.patient_id });
const toBudget = (r) => ({ ...r, patientId: r.patient_id });
const addDays = (dateStr, days) => { const d = new Date(dateStr); d.setDate(d.getDate() + days); return d.toISOString().split("T")[0]; };

const treatmentCatalog = [
  "Diagnóstico",
  "Moldes",
  "Limpieza dental",
  "Obturación resina",
  "Obturación amalgama",
  "Extracción simple",
  "Extracción quirúrgica",
  "Radiografía periapical",
  "Radiografía panorámica",
  "Endodoncia",
  "Periodoncia",
  "Sellantes",
  "Plano oclusal",
  "Instalación ortodoncia",
  "Control ortodoncia",
  "Micro tornillos",
  "Placa retentiva",
  "Retiro",
  "Contención",
  "Control implante",
  "Control cirugía",
  "Carilla",
  "Blanqueamiento",
  "Corona cerámica",
  "Prótesis removible",
  "Implante",
  "Ortodoncia consulta",
  "Reconstrucción de Resina",
  "Resina oclusal",
  "Resina flow",
  "Incrustación",
  "Control",
  "Ajuste oclusal",
  "Retiro con contención",
  "Reparación prótesis",
  "Provisorio",
  "Ferulización",
  "Obturación vidrio ionómero",
];

// Estado de un tratamiento según lo pagado: saldado = completado; con deuda = pendiente de pago (salvo los planificados sin abono)
const calcTreatStatus = (cost, paid, current) => {
  if (cost > 0 && paid >= cost) return "completado";
  if (paid > 0) return "pendiente pago";
  if (cost > 0 && current !== "planificado") return "pendiente pago";
  return current;
};

const formatCLP = (n) => "$ " + Math.round(n || 0).toLocaleString("es-CL");
const formatDate = (d) => { if (!d) return ""; const [y, m, day] = d.split("-"); return `${day}/${m}/${y}`; };
const today = () => new Date().toISOString().split("T")[0];

function StatusBadge({ status }) {
  const map = {
    confirmada: { color: "#065f46", bg: "#d1fae5", label: "Confirmada" },
    pendiente: { color: "#92400e", bg: "#fef3c7", label: "Pendiente" },
    cancelada: { color: "#991b1b", bg: "#fee2e2", label: "Cancelada" },
    completada: { color: "#374151", bg: "#f3f4f6", label: "Completada" },
    "pendiente pago": { color: "#92400e", bg: "#fef3c7", label: "Pend. Pago" },
    completado: { color: "#065f46", bg: "#d1fae5", label: "Completado" },
  };
  const s = map[status] || { color: COLORS.textMuted, bg: COLORS.bg, label: status };
  return (
    <span style={{ background: s.bg, color: s.color, borderRadius: 20, padding: "3px 12px", fontSize: 12, fontWeight: 600 }}>
      {s.label}
    </span>
  );
}

function WhatsAppBtn({ phone, message }) {
  const url = `https://wa.me/${phone}?text=${encodeURIComponent(message)}`;
  return (
    <a href={url} target="_blank" rel="noreferrer" style={{ display: "inline-flex", alignItems: "center", gap: 6, background: "#25D36622", color: "#25D366", border: "1px solid #25D36644", borderRadius: 8, padding: "6px 14px", fontSize: 13, fontWeight: 600, textDecoration: "none", cursor: "pointer" }}>
      <svg width="16" height="16" viewBox="0 0 24 24" fill="currentColor"><path d="M17.472 14.382c-.297-.149-1.758-.867-2.03-.967-.273-.099-.471-.148-.67.15-.197.297-.767.966-.94 1.164-.173.199-.347.223-.644.075-.297-.15-1.255-.463-2.39-1.475-.883-.788-1.48-1.761-1.653-2.059-.173-.297-.018-.458.13-.606.134-.133.298-.347.446-.52.149-.174.198-.298.298-.497.099-.198.05-.371-.025-.52-.075-.149-.669-1.612-.916-2.207-.242-.579-.487-.5-.669-.51-.173-.008-.371-.01-.57-.01-.198 0-.52.074-.792.372-.272.297-1.04 1.016-1.04 2.479 0 1.462 1.065 2.875 1.213 3.074.149.198 2.096 3.2 5.077 4.487.709.306 1.262.489 1.694.625.712.227 1.36.195 1.871.118.571-.085 1.758-.719 2.006-1.413.248-.694.248-1.289.173-1.413-.074-.124-.272-.198-.57-.347z"/><path d="M12 0C5.373 0 0 5.373 0 12c0 2.126.554 4.122 1.523 5.855L.057 23.887a.75.75 0 00.921.921l6.032-1.466A11.945 11.945 0 0012 24c6.627 0 12-5.373 12-12S18.627 0 12 0zm0 21.75a9.712 9.712 0 01-4.952-1.356l-.355-.211-3.683.895.913-3.582-.231-.368A9.712 9.712 0 012.25 12C2.25 6.615 6.615 2.25 12 2.25S21.75 6.615 21.75 12 17.385 21.75 12 21.75z"/></svg>
      WhatsApp
    </a>
  );
}

function AgendaView({ appointments, patients, setAppointments, setView, setSelectedPatient, initialDate, initialFilter, syncGCal, gcalConnected, connectGCal }) {
  const [selectedDate, setSelectedDate] = useState(initialDate || today());
  const [filterStatus, setFilterStatus] = useState(initialFilter || "");
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState({ patientId: "", date: initialDate || today(), time: "09:00", duration: 60, treatment: "Limpieza dental", dentist: "Dra. María Florencia Muñoz", notes: "", status: "pendiente" });
  const [patientSearch, setPatientSearch] = useState("");
  const [patientSuggestions, setPatientSuggestions] = useState([]);
  const [filterPatientId, setFilterPatientId] = useState(null); // null = todos
  const [editAppt, setEditAppt] = useState(null); // cita siendo editada
  const [editForm, setEditForm] = useState({});
  // Buscador de paciente en formulario nueva cita
  const [formPatSearch, setFormPatSearch] = useState("");
  const [formPatSugg, setFormPatSugg] = useState([]);
  // Buscador de paciente en formulario editar cita
  const [editPatSearch, setEditPatSearch] = useState("");
  const [editPatSugg, setEditPatSugg] = useState([]);

  // Mes visible en el calendario
  const [calMonth, setCalMonth] = useState(() => {
    const d = new Date(initialDate || today());
    return { year: d.getFullYear(), month: d.getMonth() };
  });

  const getPatient = (id) => patients.find(p => p.id === Number(id));

  // Citas del día seleccionado (con filtro de estado y paciente)
  const dayAppts = appointments
    .filter(a => a.date === selectedDate
      && (!filterStatus || a.status === filterStatus)
      && (!filterPatientId || a.patientId === filterPatientId))
    .sort((a, b) => a.time.localeCompare(b.time));

  // Handler búsqueda de paciente
  const handlePatientSearch = (val) => {
    setPatientSearch(val);
    if (!val.trim()) { setPatientSuggestions([]); setFilterPatientId(null); return; }
    const q = val.toLowerCase().replace(/\./g, "").replace(/-/g, "");
    const matches = patients.filter(p => {
      const nameMatch = p.name?.toLowerCase().includes(q);
      const rutMatch = p.rut?.replace(/\./g, "").replace(/-/g, "").toLowerCase().includes(q);
      return nameMatch || rutMatch;
    }).slice(0, 6);
    setPatientSuggestions(matches);
  };

  const selectPatient = (p) => {
    setPatientSearch(p.name);
    setFilterPatientId(p.id);
    setPatientSuggestions([]);
  };

  const clearPatientFilter = () => {
    setPatientSearch("");
    setFilterPatientId(null);
    setPatientSuggestions([]);
  };

  const saveAppt = async () => {
    if (!form.patientId || !form.date || !form.time) return;
    const { data, error } = await supabase.from("appointments").insert([{
      patient_id: Number(form.patientId), date: form.date, time: form.time,
      duration: Number(form.duration), treatment: form.treatment,
      dentist: form.dentist, notes: form.notes, status: form.status,
    }]).select().single();
    if (!error) {
      const appt = toAppt(data);
      setAppointments(prev => [...prev, appt]);
      setShowForm(false);
      setSelectedDate(form.date);
      // Sincronizar con Google Calendar
      const p = patients.find(pt => pt.id === Number(form.patientId));
      syncGCal?.("create", { ...appt, patientName: p?.name || "Paciente" });
    }
  };

  const updateStatus = async (id, status) => {
    await supabase.from("appointments").update({ status }).eq("id", id);
    setAppointments(prev => prev.map(a => a.id === id ? { ...a, status } : a));
    // Sincronizar cambio de estado
    const appt = appointments.find(a => a.id === id);
    if (appt) {
      const p = patients.find(pt => pt.id === appt.patientId);
      syncGCal?.("update", { ...appt, status, patientName: p?.name || "Paciente" });
    }
  };

  const openEdit = (appt) => {
    setEditAppt(appt);
    setEditForm({
      patientId: String(appt.patientId),
      date: appt.date,
      time: appt.time,
      duration: appt.duration || 60,
      treatment: appt.treatment,
      dentist: appt.dentist || "Dra. María Florencia Muñoz",
      notes: appt.notes || "",
      status: appt.status,
    });
    const p = patients.find(pt => pt.id === appt.patientId);
    setEditPatSearch(p?.name || "");
    setEditPatSugg([]);
  };

  const handleFormPatSearch = (val) => {
    setFormPatSearch(val);
    setForm(f => ({ ...f, patientId: "" }));
    if (!val.trim()) { setFormPatSugg([]); return; }
    const q = val.toLowerCase().replace(/\./g, "").replace(/-/g, "");
    setFormPatSugg(patients.filter(p => p.name?.toLowerCase().includes(q) || p.rut?.replace(/\./g,"").replace(/-/g,"").toLowerCase().includes(q)).slice(0, 6));
  };

  const handleEditPatSearch = (val) => {
    setEditPatSearch(val);
    setEditForm(f => ({ ...f, patientId: "" }));
    if (!val.trim()) { setEditPatSugg([]); return; }
    const q = val.toLowerCase().replace(/\./g, "").replace(/-/g, "");
    setEditPatSugg(patients.filter(p => p.name?.toLowerCase().includes(q) || p.rut?.replace(/\./g,"").replace(/-/g,"").toLowerCase().includes(q)).slice(0, 6));
  };

  const saveEdit = async () => {
    if (!editAppt) return;
    const updates = {
      patient_id: Number(editForm.patientId),
      date: editForm.date,
      time: editForm.time,
      duration: Number(editForm.duration),
      treatment: editForm.treatment,
      dentist: editForm.dentist,
      notes: editForm.notes,
      status: editForm.status,
    };
    const { error } = await supabase.from("appointments").update(updates).eq("id", editAppt.id);
    if (!error) {
      const updated = { ...editAppt, ...updates, patientId: Number(editForm.patientId) };
      setAppointments(prev => prev.map(a => a.id === editAppt.id ? updated : a));
      const p = patients.find(pt => pt.id === Number(editForm.patientId));
      syncGCal?.("update", { ...updated, patientName: p?.name || "Paciente" });
      setEditAppt(null);
      setSelectedDate(editForm.date);
    }
  };

  const deleteAppt = async (appt) => {
    if (!window.confirm(`¿Eliminar cita de ${getPatient(appt.patientId)?.name || "este paciente"} el ${formatDate(appt.date)} a las ${appt.time}?`)) return;
    await supabase.from("appointments").delete().eq("id", appt.id);
    setAppointments(prev => prev.filter(a => a.id !== appt.id));
    syncGCal?.("delete", appt);
  };

  const buildWAMessage = (appt) => {
    const p = getPatient(appt.patientId);
    return `Hola ${p?.name?.split(" ")[0]} 👋, le recordamos su cita en *Clínica Estética y Dental Olimpia* para el día *${formatDate(appt.date)}* a las *${appt.time} hrs* para *${appt.treatment}*.\n\nPor favor confirme respondiendo *SÍ* o escríbanos si necesita reagendar.\n\n📍 Arturo Prat 350, Of. 506, Temuco`;
  };

  // Generar días del mes para el calendario
  const buildCalendar = () => {
    const { year, month } = calMonth;
    const firstDay = new Date(year, month, 1).getDay(); // 0=dom
    const daysInMonth = new Date(year, month + 1, 0).getDate();
    // Ajustar para que empiece lunes (0=lun)
    const startOffset = (firstDay === 0 ? 6 : firstDay - 1);
    const cells = [];
    for (let i = 0; i < startOffset; i++) cells.push(null);
    for (let d = 1; d <= daysInMonth; d++) {
      const dateStr = `${year}-${String(month + 1).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
      cells.push(dateStr);
    }
    return cells;
  };

  const calCells = buildCalendar();
  const monthNames = ["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"];
  const prevMonth = () => setCalMonth(m => m.month === 0 ? { year: m.year - 1, month: 11 } : { ...m, month: m.month - 1 });
  const nextMonth = () => setCalMonth(m => m.month === 11 ? { year: m.year + 1, month: 0 } : { ...m, month: m.month + 1 });

  const statusFilters = [
    { value: "", label: "Todas" },
    { value: "confirmada", label: "Confirmadas", color: COLORS.success },
    { value: "pendiente", label: "Pendientes", color: COLORS.warning },
    { value: "cancelada", label: "Canceladas", color: COLORS.danger },
    { value: "completada", label: "Completadas", color: COLORS.textMuted },
  ];

  return (
    <div>
      {/* Navegación de mes */}
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12 }}>
        <button onClick={prevMonth} style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 8, color: COLORS.text, cursor: "pointer", padding: "6px 12px", fontSize: 16 }}>‹</button>
        <div style={{ color: COLORS.text, fontWeight: 700, fontSize: 16 }}>{monthNames[calMonth.month]} {calMonth.year}</div>
        <button onClick={nextMonth} style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 8, color: COLORS.text, cursor: "pointer", padding: "6px 12px", fontSize: 16 }}>›</button>
      </div>

      {/* Cabecera días semana */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(7, 1fr)", gap: 3, marginBottom: 3, textAlign: "center" }}>
        {["Lun","Mar","Mié","Jue","Vie","Sáb","Dom"].map(d => (
          <div key={d} style={{ color: COLORS.textDim, fontSize: 11, fontWeight: 600, padding: "4px 0" }}>{d}</div>
        ))}
      </div>

      {/* Grid del mes */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(7, 1fr)", gap: 3, marginBottom: 20 }}>
        {calCells.map((dateStr, i) => {
          if (!dateStr) return <div key={i} />;
          const count = appointments.filter(a => a.date === dateStr && (!filterStatus || a.status === filterStatus) && (!filterPatientId || a.patientId === filterPatientId)).length;
          const isToday = dateStr === today();
          const isSelected = dateStr === selectedDate;
          const isSunday = (i % 7) === 6;
          return (
            <button key={dateStr} onClick={() => setSelectedDate(dateStr)}
              style={{ padding: "6px 2px", borderRadius: 8, border: `1px solid ${isSelected ? COLORS.accent : isToday ? COLORS.accent + "55" : COLORS.border}`, background: isSelected ? COLORS.accent : isToday ? COLORS.accent + "11" : COLORS.card, color: isSelected ? "#fff" : isSunday ? COLORS.danger : COLORS.text, cursor: "pointer", textAlign: "center", minHeight: 48 }}>
              <div style={{ fontWeight: isToday || isSelected ? 700 : 400, fontSize: 14 }}>{dateStr.split("-")[2]}</div>
              {count > 0 && (
                <div style={{ marginTop: 3, background: isSelected ? "#ffffff44" : COLORS.accent, borderRadius: 8, fontSize: 10, padding: "1px 4px", color: "#fff", fontWeight: 700, display: "inline-block" }}>{count}</div>
              )}
            </button>
          );
        })}
      </div>

      {/* Buscador de paciente */}
      <div style={{ position: "relative", marginBottom: 12 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 8, background: COLORS.card, border: `1px solid ${filterPatientId ? COLORS.accent : COLORS.border}`, borderRadius: 10, padding: "8px 12px" }}>
          <span style={{ fontSize: 15, color: COLORS.textMuted }}>🔍</span>
          <input
            value={patientSearch}
            onChange={e => handlePatientSearch(e.target.value)}
            placeholder="Buscar paciente por nombre o RUT…"
            style={{ flex: 1, border: "none", background: "transparent", outline: "none", fontSize: 13, color: COLORS.text }}
          />
          {filterPatientId && (
            <button onClick={clearPatientFilter} style={{ background: COLORS.accent + "22", border: "none", borderRadius: 6, color: COLORS.accent, cursor: "pointer", fontSize: 11, fontWeight: 700, padding: "2px 8px" }}>✕ Limpiar</button>
          )}
        </div>
        {patientSuggestions.length > 0 && (
          <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, zIndex: 50, boxShadow: "0 4px 16px rgba(0,0,0,0.12)", overflow: "hidden", marginTop: 4 }}>
            {patientSuggestions.map(p => (
              <div key={p.id} onClick={() => selectPatient(p)}
                style={{ padding: "10px 14px", cursor: "pointer", borderBottom: `1px solid ${COLORS.border}`, display: "flex", justifyContent: "space-between", alignItems: "center" }}
                onMouseEnter={e => e.currentTarget.style.background = COLORS.accent + "11"}
                onMouseLeave={e => e.currentTarget.style.background = "transparent"}>
                <span style={{ fontWeight: 600, color: COLORS.text, fontSize: 13 }}>{p.name}</span>
                {p.rut && <span style={{ fontSize: 11, color: COLORS.textMuted }}>{p.rut}</span>}
              </div>
            ))}
          </div>
        )}
      </div>

      {/* Filtros de estado */}
      <div style={{ display: "flex", gap: 6, marginBottom: 14, flexWrap: "wrap" }}>
        {statusFilters.map(f => (
          <button key={f.value} onClick={() => setFilterStatus(f.value)}
            style={{ padding: "4px 12px", borderRadius: 20, border: `1px solid ${filterStatus === f.value ? (f.color || COLORS.accent) : COLORS.border}`, background: filterStatus === f.value ? (f.color || COLORS.accent) + "22" : "transparent", color: filterStatus === f.value ? (f.color || COLORS.accent) : COLORS.textMuted, cursor: "pointer", fontSize: 12, fontWeight: 600 }}>
            {f.label}
          </button>
        ))}
      </div>

      <div style={{ marginBottom: 16, display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8 }}>
        <h3 style={{ color: COLORS.text, margin: 0, fontSize: 16 }}>
          📅 {formatDate(selectedDate)} — {dayAppts.length} cita{dayAppts.length !== 1 ? "s" : ""}
          {filterPatientId && <span style={{ fontSize: 12, fontWeight: 600, color: COLORS.accent, marginLeft: 8 }}>· {patientSearch}</span>}
        </h3>
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          {gcalConnected ? (
            <span style={{ fontSize: 12, color: "#34d399", background: "#16423044", padding: "6px 12px", borderRadius: 8, fontWeight: 600 }}>✅ Google Cal</span>
          ) : (
            <button onClick={connectGCal} style={{ background: "#fff", color: "#1a73e8", border: "1px solid #1a73e8", borderRadius: 8, padding: "7px 14px", fontWeight: 600, cursor: "pointer", fontSize: 12, display: "flex", alignItems: "center", gap: 6 }}>
              <span>📆</span> Conectar Google Cal
            </button>
          )}
          <button onClick={() => setShowForm(true)} style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "8px 16px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>+ Nueva cita</button>
        </div>
      </div>

      {dayAppts.length === 0 ? (
        <div style={{ textAlign: "center", padding: "60px 0", color: COLORS.textDim }}>
          <div style={{ fontSize: 40, marginBottom: 12 }}>🦷</div>
          <div>Sin citas para este día</div>
        </div>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
          {dayAppts.map(appt => {
            const p = getPatient(appt.patientId);
            return (
              <div key={appt.id} style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 12, padding: "16px 20px", borderLeft: `4px solid ${appt.status === "confirmada" ? COLORS.success : appt.status === "cancelada" ? COLORS.danger : COLORS.warning}` }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", flexWrap: "wrap", gap: 8 }}>
                  <div>
                    <div style={{ fontWeight: 700, color: COLORS.text, fontSize: 15 }}>{appt.time} hrs — {appt.treatment}</div>
                    <div style={{ color: COLORS.accent, fontSize: 13, marginTop: 3, cursor: "pointer" }}
                      onClick={() => { setSelectedPatient(p?.id); setView("patients"); }}>
                      👤 {p?.name || "Paciente desconocido"}
                    </div>
                    <div style={{ color: COLORS.textMuted, fontSize: 12, marginTop: 2 }}>⏱ {appt.duration} min · {appt.dentist}</div>
                    {appt.notes && <div style={{ color: COLORS.textDim, fontSize: 12, marginTop: 4 }}>📝 {appt.notes}</div>}
                  </div>
                  <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 6 }}>
                    <StatusBadge status={appt.status} />
                    <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                      {appt.status === "pendiente" && (
                        <button onClick={() => updateStatus(appt.id, "confirmada")} style={{ background: COLORS.success + "22", color: COLORS.success, border: `1px solid ${COLORS.success}44`, borderRadius: 6, padding: "4px 10px", fontSize: 11, cursor: "pointer", fontWeight: 600 }}>✓ Confirmar</button>
                      )}
                      {appt.status !== "cancelada" && appt.status !== "completada" && (
                        <button onClick={() => updateStatus(appt.id, "cancelada")} style={{ background: COLORS.danger + "22", color: COLORS.danger, border: `1px solid ${COLORS.danger}44`, borderRadius: 6, padding: "4px 10px", fontSize: 11, cursor: "pointer", fontWeight: 600 }}>✕ Cancelar</button>
                      )}
                      {appt.status === "confirmada" && (
                        <button onClick={() => updateStatus(appt.id, "completada")} style={{ background: COLORS.textDim + "22", color: COLORS.textMuted, border: `1px solid ${COLORS.textDim}44`, borderRadius: 6, padding: "4px 10px", fontSize: 11, cursor: "pointer", fontWeight: 600 }}>✓ Completar</button>
                      )}
                    </div>
                    {p?.phone && <WhatsAppBtn phone={p.phone} message={buildWAMessage(appt)} />}
                    <div style={{ display: "flex", gap: 6 }}>
                      <button onClick={() => openEdit(appt)} style={{ background: COLORS.accent + "18", color: COLORS.accent, border: `1px solid ${COLORS.accent}44`, borderRadius: 6, padding: "4px 10px", fontSize: 11, cursor: "pointer", fontWeight: 600 }}>✏️ Editar</button>
                      <button onClick={() => deleteAppt(appt)} style={{ background: COLORS.danger + "18", color: COLORS.danger, border: `1px solid ${COLORS.danger}44`, borderRadius: 6, padding: "4px 10px", fontSize: 11, cursor: "pointer", fontWeight: 600 }}>🗑 Eliminar</button>
                    </div>
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* Modal editar cita */}
      {editAppt && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 100, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 16, padding: 28, width: "100%", maxWidth: 480, maxHeight: "90vh", overflowY: "auto" }}>
            <h3 style={{ color: COLORS.text, margin: "0 0 20px" }}>✏️ Editar Cita</h3>
            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>

              {/* Buscador de paciente en edición */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Paciente</label>
                <div style={{ position: "relative" }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8, background: COLORS.bg, border: `1px solid ${editForm.patientId ? COLORS.accent : COLORS.border}`, borderRadius: 8, padding: "8px 12px" }}>
                    <span style={{ fontSize: 14 }}>👤</span>
                    <input
                      value={editPatSearch}
                      onChange={e => handleEditPatSearch(e.target.value)}
                      placeholder="Buscar por nombre o RUT…"
                      style={{ flex: 1, border: "none", background: "transparent", outline: "none", fontSize: 13, color: COLORS.text }}
                    />
                    {editForm.patientId && <span style={{ fontSize: 11, color: COLORS.success, fontWeight: 700 }}>✓</span>}
                  </div>
                  {editPatSugg.length > 0 && (
                    <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, zIndex: 200, boxShadow: "0 4px 16px rgba(0,0,0,0.15)", overflow: "hidden", marginTop: 4 }}>
                      {editPatSugg.map(p => (
                        <div key={p.id}
                          onClick={() => { setEditPatSearch(p.name); setEditForm(f => ({ ...f, patientId: String(p.id) })); setEditPatSugg([]); }}
                          style={{ padding: "10px 14px", cursor: "pointer", borderBottom: `1px solid ${COLORS.border}`, display: "flex", justifyContent: "space-between", alignItems: "center" }}
                          onMouseEnter={e => e.currentTarget.style.background = COLORS.accent + "11"}
                          onMouseLeave={e => e.currentTarget.style.background = "transparent"}>
                          <span style={{ fontWeight: 600, color: COLORS.text, fontSize: 13 }}>{p.name}</span>
                          {p.rut && <span style={{ fontSize: 11, color: COLORS.textMuted }}>{p.rut}</span>}
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>

              {[
                { label: "Fecha", key: "date", type: "date" },
                { label: "Hora", key: "time", type: "time" },
                { label: "Duración (min)", key: "duration", type: "number" },
                { label: "Tratamiento", key: "treatment", type: "select", options: treatmentCatalog.map(t => ({ value: t, label: t })) },
                { label: "Dentista", key: "dentist", type: "text" },
                { label: "Notas", key: "notes", type: "text" },
                { label: "Estado", key: "status", type: "select", options: [
                  { value: "pendiente", label: "Pendiente" },
                  { value: "confirmada", label: "Confirmada" },
                  { value: "cancelada", label: "Cancelada" },
                  { value: "completada", label: "Completada" },
                ]},
              ].map(f => (
                <div key={f.key}>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>{f.label}</label>
                  {f.type === "select" ? (
                    <select value={editForm[f.key]} onChange={e => setEditForm(p => ({ ...p, [f.key]: e.target.value }))} style={inputStyle}>
                      <option value="">Seleccionar...</option>
                      {f.options.map(o => <option key={o.value} value={o.value}>{o.label}</option>)}
                    </select>
                  ) : (
                    <input type={f.type} value={editForm[f.key]} onChange={e => setEditForm(p => ({ ...p, [f.key]: e.target.value }))} style={inputStyle} />
                  )}
                </div>
              ))}
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
              <button onClick={saveEdit} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "10px", fontWeight: 700, cursor: "pointer" }}>Guardar cambios</button>
              <button onClick={() => setEditAppt(null)} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "10px", cursor: "pointer" }}>Cancelar</button>
            </div>
          </div>
        </div>
      )}

      {showForm && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 100, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 16, padding: 28, width: "100%", maxWidth: 480, maxHeight: "90vh", overflowY: "auto" }}>
            <h3 style={{ color: COLORS.text, margin: "0 0 20px" }}>Nueva Cita</h3>
            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>

              {/* Buscador de paciente */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Paciente</label>
                <div style={{ position: "relative" }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8, background: COLORS.bg, border: `1px solid ${form.patientId ? COLORS.accent : COLORS.border}`, borderRadius: 8, padding: "8px 12px" }}>
                    <span style={{ fontSize: 14 }}>👤</span>
                    <input
                      value={formPatSearch}
                      onChange={e => handleFormPatSearch(e.target.value)}
                      placeholder="Buscar por nombre o RUT…"
                      style={{ flex: 1, border: "none", background: "transparent", outline: "none", fontSize: 13, color: COLORS.text }}
                    />
                    {form.patientId && <span style={{ fontSize: 11, color: COLORS.success, fontWeight: 700 }}>✓</span>}
                  </div>
                  {formPatSugg.length > 0 && (
                    <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, zIndex: 200, boxShadow: "0 4px 16px rgba(0,0,0,0.15)", overflow: "hidden", marginTop: 4 }}>
                      {formPatSugg.map(p => (
                        <div key={p.id}
                          onClick={() => { setFormPatSearch(p.name); setForm(f => ({ ...f, patientId: String(p.id) })); setFormPatSugg([]); }}
                          style={{ padding: "10px 14px", cursor: "pointer", borderBottom: `1px solid ${COLORS.border}`, display: "flex", justifyContent: "space-between", alignItems: "center" }}
                          onMouseEnter={e => e.currentTarget.style.background = COLORS.accent + "11"}
                          onMouseLeave={e => e.currentTarget.style.background = "transparent"}>
                          <span style={{ fontWeight: 600, color: COLORS.text, fontSize: 13 }}>{p.name}</span>
                          {p.rut && <span style={{ fontSize: 11, color: COLORS.textMuted }}>{p.rut}</span>}
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>

              {/* Resto de campos */}
              {[
                { label: "Fecha", key: "date", type: "date" },
                { label: "Hora", key: "time", type: "time" },
                { label: "Duración (min)", key: "duration", type: "number" },
                { label: "Tratamiento", key: "treatment", type: "select", options: treatmentCatalog.map(t => ({ value: t, label: t })) },
                { label: "Dentista", key: "dentist", type: "text" },
                { label: "Notas", key: "notes", type: "text" },
              ].map(f => (
                <div key={f.key}>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>{f.label}</label>
                  {f.type === "select" ? (
                    <select value={form[f.key]} onChange={e => setForm(p => ({ ...p, [f.key]: e.target.value }))} style={inputStyle}>
                      <option value="">Seleccionar...</option>
                      {f.options.map(o => <option key={o.value} value={o.value}>{o.label}</option>)}
                    </select>
                  ) : (
                    <input type={f.type} value={form[f.key]} onChange={e => setForm(p => ({ ...p, [f.key]: e.target.value }))} style={inputStyle} />
                  )}
                </div>
              ))}
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
              <button onClick={saveAppt} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "10px", fontWeight: 700, cursor: "pointer" }}>Guardar</button>
              <button onClick={() => { setShowForm(false); setFormPatSearch(""); setFormPatSugg([]); }} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "10px", cursor: "pointer" }}>Cancelar</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function PatientsView({ patients, setPatients, appointments, treatments, setTreatments, selectedPatient, setSelectedPatient }) {
  const [search, setSearch] = useState("");
  const [showForm, setShowForm] = useState(false);
  const [showEditForm, setShowEditForm] = useState(false);
  const [form, setForm] = useState({ name: "", rut: "", phone: "", email: "", dob: "", address: "", convenio: "", notes: "" });
  const [editForm, setEditForm] = useState({ name: "", rut: "", phone: "", email: "", dob: "", address: "", convenio: "", notes: "" });
  const [detail, setDetail] = useState(selectedPatient || null);
  const [showDeleteConfirm, setShowDeleteConfirm] = useState(false);

  // Estado para modal de agregar tratamiento desde ficha
  const [showTreatForm, setShowTreatForm] = useState(false);
  const [treatForm, setTreatForm] = useState({ date: today(), procedure: "Limpieza dental", tooth: "-", cost: "", paid: "", status: "completado", notes: "" });

  // Editar/eliminar tratamiento desde ficha
  const [editTreatDet, setEditTreatDet] = useState(null);

  const openEditTreatDet = (t) => setEditTreatDet({
    id: t.id, date: t.date, procedure: t.procedure,
    tooth: t.tooth || "-", cost: String(t.cost || ""), paid: String(t.paid || ""),
    status: t.status || "completado", notes: t.notes || "",
  });

  const saveEditTreatDet = async () => {
    if (!editTreatDet) return;
    const costNum = Number(editTreatDet.cost) || 0;
    const paidNum = Number(editTreatDet.paid) || 0;
    const autoStatus = calcTreatStatus(costNum, paidNum, editTreatDet.status);
    const autoDate = (!editTreatDet.date && (autoStatus === "completado" || autoStatus === "pendiente pago")) ? today() : editTreatDet.date;
    const { data, error } = await supabase.from("treatments").update({
      date: autoDate, procedure: editTreatDet.procedure, tooth: editTreatDet.tooth || "-",
      cost: costNum, paid: paidNum, status: autoStatus, notes: editTreatDet.notes,
    }).eq("id", editTreatDet.id).select().single();
    if (!error) { setTreatments(prev => prev.map(t => t.id === editTreatDet.id ? toTreat(data) : t)); setEditTreatDet(null); }
    else alert("Error: " + error.message);
  };

  const deleteTreatDet = async (id) => {
    if (!window.confirm("¿Eliminar este tratamiento? Esta acción no se puede deshacer.")) return;
    await supabase.from("treatments").delete().eq("id", id);
    setTreatments(prev => prev.filter(t => t.id !== id));
  };

  // Voz
  const [isRecording, setIsRecording] = useState(false);
  const [transcript, setTranscript] = useState("");
  const [isExtracting, setIsExtracting] = useState(false);
  const recRef = useRef(null);

  useEffect(() => { if (selectedPatient) setDetail(selectedPatient); }, [selectedPatient]);

  // Abonos directos a la deuda general
  const ABONO_METHODS = { efectivo: "Efectivo", tarjeta: "Tarjeta", transferencia: "Transferencia" };
  const [patientPayments, setPatientPayments] = useState([]);
  const [showAbono, setShowAbono] = useState(false);
  const [abonoForm, setAbonoForm] = useState({ amount: "", method: "efectivo", date: today() });
  useEffect(() => {
    if (!detail) { setPatientPayments([]); return; }
    supabase.from("patient_payments").select("*").eq("patient_id", detail).order("date", { ascending: false })
      .then(({ data }) => setPatientPayments(data || []));
  }, [detail]);

  const normalizeRut = (r) => (r || "").replace(/[.\-]/g, "").toLowerCase();
  const getPatientDebt = (patientId) =>
    treatments
      .filter(t => t.patientId === patientId && (t.status === "completado" || t.status === "pendiente pago"))
      .reduce((s, t) => s + ((t.cost || 0) - (t.paid || 0)), 0);

  const filtered = patients
    .filter(p => {
      const q = search.toLowerCase();
      return (
        p.name.toLowerCase().includes(q) ||
        normalizeRut(p.rut).includes(normalizeRut(search)) ||
        (p.phone || "").includes(q) ||
        (p.email || "").toLowerCase().includes(q)
      );
    })
    .sort((a, b) => getPatientDebt(b.id) - getPatientDebt(a.id));

  const savePatient = async () => {
    if (!form.name) return;
    const { data, error } = await supabase.from("patients").insert([{
      name: form.name, rut: form.rut, phone: form.phone, email: form.email,
      dob: form.dob, address: form.address, convenio: form.convenio || "", notes: form.notes,
    }]).select().single();
    if (!error) {
      setPatients(prev => [...prev, data]);
      setForm({ name: "", rut: "", phone: "", email: "", dob: "", address: "", convenio: "", notes: "" });
      setShowForm(false);
    } else alert("Error guardando paciente: " + error.message);
  };

  const parseWhatsApp = (text) => {
    const rut = text.match(/\b\d{1,2}\.?\d{3}\.?\d{3}-?[\dkK]\b/)?.[0] || "";
    const email = text.match(/[\w.-]+@[\w.-]+\.\w+/)?.[0] || "";
    const phone = text.match(/(?:56\s?)?(?:9\s?\d{4}\s?\d{4}|\d{8,9})/)?.[0]?.replace(/\s/g, "") || "";
    const fullPhone = phone && !phone.startsWith("56") ? "56" + phone.replace(/^0/, "") : phone;
    const dob = text.match(/\b(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{4})\b/);
    const dobFormatted = dob ? `${dob[3]}-${dob[2].padStart(2,"0")}-${dob[1].padStart(2,"0")}` : "";
    // Extraer nombre: líneas sin números que parezcan nombre
    const lines = text.split(/\n|,/).map(l => l.trim()).filter(Boolean);
    const nameLine = lines.find(l => /^[A-ZÁÉÍÓÚÑ][a-záéíóúñ]+(?: [A-ZÁÉÍÓÚÑ][a-záéíóúñ]+)+$/.test(l)) || "";
    // Buscar dirección: línea con calle, av, pasaje, etc.
    const addressLine = lines.find(l => /(?:calle|av\.|avenida|pasaje|villa|pje|sector|block|bl\.|#|\d+.*temuco|temuco)/i.test(l)) || "";
    // Notas: buscar alergias o condiciones
    const notesLine = lines.find(l => /(?:alérgic|alergic|diabét|hipert|medicament|no puede|toma)/i.test(l)) || "";
    setForm(f => ({
      ...f,
      name: nameLine || f.name,
      rut: rut || f.rut,
      phone: fullPhone || f.phone,
      email: email || f.email,
      dob: dobFormatted || f.dob,
      address: addressLine || f.address,
      notes: notesLine || f.notes,
    }));
  };

  const startVoice = () => {
    const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SR) { alert("El reconocimiento de voz solo funciona en Chrome o Edge. Intenta con otro navegador."); return; }
    const rec = new SR();
    rec.lang = "es-CL";
    rec.continuous = true;
    rec.interimResults = true;
    rec.onresult = (e) => {
      const t = Array.from(e.results).map(r => r[0].transcript).join(" ");
      setTranscript(t);
    };
    rec.onerror = () => setIsRecording(false);
    rec.onend = () => setIsRecording(false);
    recRef.current = rec;
    rec.start();
    setIsRecording(true);
    setTranscript("");
  };

  const stopVoice = () => {
    if (recRef.current) { recRef.current.stop(); recRef.current = null; }
    setIsRecording(false);
  };

  const extractVoiceInto = async (setter) => {
    if (!transcript) return;
    setIsExtracting(true);
    try {
      const { data } = await supabase.functions.invoke("extract-patient", { body: { text: transcript } });
      if (data && !data.error) {
        setter(f => ({
          name: data.name || f.name,
          rut: data.rut || f.rut,
          phone: data.phone || f.phone,
          email: data.email || f.email,
          dob: data.dob || f.dob,
          address: data.address || f.address,
          notes: data.notes || f.notes,
        }));
        setTranscript("");
      }
    } catch (e) { console.error("extractVoice error:", e); }
    setIsExtracting(false);
  };

  const deletePatient = async (id) => {
    // Eliminar en orden: tratamientos → citas → paciente
    await supabase.from("treatments").delete().eq("patient_id", id);
    await supabase.from("appointments").delete().eq("patient_id", id);
    const { error } = await supabase.from("patients").delete().eq("id", id);
    if (!error) {
      setPatients(prev => prev.filter(p => p.id !== id));
      setShowDeleteConfirm(false);
      setDetail(null);
      setSelectedPatient(null);
    }
  };

  const updatePatient = async (id) => {
    if (!editForm.name) return;
    const { data, error } = await supabase.from("patients").update({
      name: editForm.name, rut: editForm.rut, phone: editForm.phone, email: editForm.email,
      dob: editForm.dob, address: editForm.address, convenio: editForm.convenio || "", notes: editForm.notes,
    }).eq("id", id).select().single();
    if (!error) {
      setPatients(prev => prev.map(p => p.id === id ? data : p));
      setShowEditForm(false);
    } else alert("Error guardando cambios: " + error.message);
  };

  const saveTreatFromDetail = async (patientId) => {
    if (!treatForm.procedure) return;
    const costNum = Number(treatForm.cost) || 0;
    const paidNum = Number(treatForm.paid) || 0;
    const autoStatus = calcTreatStatus(costNum, paidNum, treatForm.status);
    const autoDate = (!treatForm.date && (autoStatus === "completado" || autoStatus === "pendiente pago")) ? today() : (treatForm.date || today());
    const { data, error } = await supabase.from("treatments").insert([{
      patient_id: patientId, date: autoDate, procedure: treatForm.procedure,
      tooth: treatForm.tooth || "-", cost: costNum, paid: paidNum,
      status: autoStatus, notes: treatForm.notes,
    }]).select().single();
    if (!error) {
      setTreatments(prev => [...prev, toTreat(data)]);
      setTreatForm({ date: today(), procedure: "Limpieza dental", tooth: "-", cost: "", paid: "", status: "completado", notes: "" });
      setShowTreatForm(false);
    }
  };

  // Registra un abono y lo reparte entre los tratamientos con saldo, del más antiguo al más nuevo
  const saveAbono = async (patient, debtTreats, totalDebt) => {
    const amount = Number(abonoForm.amount);
    if (!amount || amount <= 0) { alert("Ingresa un monto válido."); return; }
    if (amount > totalDebt) { alert(`El abono no puede superar el saldo pendiente (${formatCLP(totalDebt)}).`); return; }
    if (!abonoForm.date) { alert("Ingresa la fecha del abono."); return; }

    let remaining = amount;
    const allocations = [];
    const updates = [];
    const ordered = [...debtTreats].sort((a, b) => (a.date || "").localeCompare(b.date || "") || a.id - b.id);
    for (const t of ordered) {
      if (remaining <= 0) break;
      const owed = t.cost - t.paid;
      if (owed <= 0) continue;
      const pay = Math.min(owed, remaining);
      allocations.push({ treatment_id: t.id, amount: pay });
      updates.push({ t, newPaid: t.paid + pay });
      remaining -= pay;
    }

    const { data: payment, error } = await supabase.from("patient_payments").insert([{
      patient_id: patient.id, amount, method: abonoForm.method, date: abonoForm.date, allocations,
    }]).select().single();
    if (error) { alert("Error guardando el abono: " + error.message); return; }

    for (const { t, newPaid } of updates) {
      const status = newPaid >= t.cost ? "completado" : "pendiente pago";
      const { error: updError } = await supabase.from("treatments").update({ paid: newPaid, status }).eq("id", t.id);
      if (updError) alert("El abono quedó registrado pero no se pudo actualizar el tratamiento \"" + t.procedure + "\": " + updError.message);
      else setTreatments(prev => prev.map(x => x.id === t.id ? { ...x, paid: newPaid, status } : x));
    }
    setPatientPayments(prev => [payment, ...prev]);
    setAbonoForm({ amount: "", method: "efectivo", date: today() });
    setShowAbono(false);
  };

  // Reversa un abono: devuelve a cada tratamiento lo que se le había descontado y borra el registro
  const reverseAbono = async (ap) => {
    if (!window.confirm(`¿Reversar el abono de ${formatCLP(ap.amount)} del ${formatDate(ap.date)}? La deuda de los tratamientos afectados volverá a subir.`)) return;
    const { error } = await supabase.from("patient_payments").delete().eq("id", ap.id);
    if (error) { alert("Error reversando el abono: " + error.message); return; }
    for (const al of (ap.allocations || [])) {
      const t = treatments.find(x => x.id === al.treatment_id);
      if (!t) continue; // el tratamiento fue eliminado
      const newPaid = Math.max(0, t.paid - al.amount);
      const status = newPaid >= t.cost ? "completado" : "pendiente pago";
      const { error: updError } = await supabase.from("treatments").update({ paid: newPaid, status }).eq("id", t.id);
      if (updError) alert("El abono se eliminó pero no se pudo actualizar el tratamiento \"" + t.procedure + "\": " + updError.message);
      else setTreatments(prev => prev.map(x => x.id === t.id ? { ...x, paid: newPaid, status } : x));
    }
    setPatientPayments(prev => prev.filter(x => x.id !== ap.id));
  };

  if (detail) {
    const p = patients.find(pt => pt.id === detail);
    if (!p) { setDetail(null); setSelectedPatient(null); return null; }
    const pAppts = appointments.filter(a => a.patientId === p.id).sort((a, b) => b.date.localeCompare(a.date));
    const statusOrder = { "pendiente pago": 0, planificado: 1, completado: 2 };
    const pTreat = treatments.filter(t => t.patientId === p.id).sort((a, b) => {
      const so = (statusOrder[a.status] ?? 1) - (statusOrder[b.status] ?? 1);
      if (so !== 0) return so;
      return (b.date || "").localeCompare(a.date || "");
    });
    const totalDebt = pTreat.filter(t => t.status === "completado" || t.status === "pendiente pago").reduce((s, t) => s + (t.cost - t.paid), 0);

    const fields = [
      { label: "Nombre completo *", key: "name", type: "text" },
      { label: "RUT", key: "rut", type: "text" },
      { label: "Teléfono", key: "phone", type: "text" },
      { label: "Email", key: "email", type: "email" },
      { label: "Fecha de nacimiento", key: "dob", type: "date" },
      { label: "Dirección", key: "address", type: "text" },
      { label: "Convenio", key: "convenio", type: "text" },
      { label: "Alertas / Alergias", key: "notes", type: "text" },
    ];

    return (
      <div>
        <button onClick={() => { setDetail(null); setSelectedPatient(null); }} style={{ background: "none", border: "none", color: COLORS.accent, cursor: "pointer", marginBottom: 16, fontSize: 14 }}>← Volver a pacientes</button>
        <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 16, padding: 24, marginBottom: 20 }}>
          <div style={{ display: "flex", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
            <div>
              <h2 style={{ color: COLORS.text, margin: "0 0 8px", fontSize: 22 }}>{p.name}</h2>
              <div style={{ color: COLORS.textMuted, fontSize: 13, display: "flex", flexDirection: "column", gap: 3 }}>
                <span>🪪 {p.rut}</span>
                <span>📱 {p.phone} — <WhatsAppBtn phone={p.phone} message={`Hola ${p.name.split(" ")[0]}, le escribimos desde Clínica Olimpia 🦷`} /></span>
                <span>✉️ {p.email}</span>
                <span>🎂 {formatDate(p.dob)}</span>
                <span>📍 {p.address}</span>
                {p.convenio && <span>🏥 Convenio: <strong>{p.convenio}</strong></span>}
              </div>
              {p.notes && <div style={{ marginTop: 10, background: COLORS.warning + "11", border: `1px solid ${COLORS.warning}33`, borderRadius: 8, padding: "8px 12px", color: COLORS.warning, fontSize: 13 }}>⚠️ {p.notes}</div>}
            </div>
            <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 8 }}>
              <div style={{ textAlign: "right" }}>
                <div style={{ color: COLORS.textMuted, fontSize: 12 }}>Saldo pendiente</div>
                <div style={{ color: totalDebt > 0 ? COLORS.danger : COLORS.success, fontWeight: 700, fontSize: 24 }}>{formatCLP(totalDebt)}</div>
                {totalDebt > 0 && (
                  <button onClick={() => { setAbonoForm({ amount: "", method: "efectivo", date: today() }); setShowAbono(true); }}
                    style={{ marginTop: 6, background: COLORS.success + "15", color: COLORS.success, border: `1px solid ${COLORS.success}55`, borderRadius: 8, padding: "6px 14px", fontSize: 13, cursor: "pointer", fontWeight: 700 }}>
                    💵 Abonar a la deuda
                  </button>
                )}
              </div>
              <button onClick={() => { setEditForm({ name: p.name, rut: p.rut || "", phone: p.phone || "", email: p.email || "", dob: p.dob || "", address: p.address || "", convenio: p.convenio || "", notes: p.notes || "" }); setShowEditForm(true); }}
                style={{ background: COLORS.accent + "22", color: COLORS.accent, border: `1px solid ${COLORS.accent}44`, borderRadius: 8, padding: "6px 14px", fontSize: 13, cursor: "pointer", fontWeight: 600 }}>
                ✏️ Editar
              </button>
              <button onClick={() => setShowDeleteConfirm(true)}
                style={{ background: COLORS.danger + "15", color: COLORS.danger, border: `1px solid ${COLORS.danger}44`, borderRadius: 8, padding: "6px 14px", fontSize: 13, cursor: "pointer", fontWeight: 600 }}>
                🗑 Eliminar
              </button>
            </div>
          </div>
        </div>

        {showEditForm && (
          <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 100, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
            <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 16, padding: 28, width: "100%", maxWidth: 480, maxHeight: "90vh", overflowY: "auto" }}>
              <h3 style={{ color: COLORS.text, margin: "0 0 16px" }}>Editar Paciente</h3>

              {/* Voz en editar paciente */}
              <div style={{ background: "#eff6ff", border: "1px dashed #93c5fd", borderRadius: 10, padding: 12, marginBottom: 18 }}>
                <div style={{ color: COLORS.accent, fontSize: 12, fontWeight: 700, marginBottom: 8 }}>🎤 Actualizar datos por voz</div>
                <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
                  <button onClick={isRecording ? stopVoice : startVoice}
                    style={{ background: isRecording ? COLORS.danger : COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "7px 14px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>
                    {isRecording ? "⏹ Detener" : "🎤 Grabar"}
                  </button>
                  {isRecording && <span style={{ color: COLORS.danger, fontSize: 12, fontWeight: 700 }}>⬤ Grabando...</span>}
                </div>
                {transcript && isRecording && (
                  <div style={{ marginTop: 8, color: COLORS.textMuted, fontSize: 12, fontStyle: "italic", background: "#fff", borderRadius: 8, padding: "6px 10px" }}>"{transcript}"</div>
                )}
                {transcript && !isRecording && (
                  <div style={{ marginTop: 10 }}>
                    <div style={{ background: "#fff", border: "1px solid #bfdbfe", borderRadius: 8, padding: "8px 12px", color: COLORS.text, fontSize: 13, marginBottom: 8, fontStyle: "italic" }}>"{transcript}"</div>
                    <div style={{ display: "flex", gap: 8 }}>
                      <button onClick={() => extractVoiceInto(setEditForm)} disabled={isExtracting}
                        style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "7px 14px", fontSize: 13, fontWeight: 700, cursor: isExtracting ? "not-allowed" : "pointer", opacity: isExtracting ? 0.7 : 1 }}>
                        {isExtracting ? "⏳ Extrayendo..." : "✨ Actualizar campos"}
                      </button>
                      <button onClick={() => setTranscript("")}
                        style={{ background: "none", border: `1px solid ${COLORS.border}`, color: COLORS.textMuted, borderRadius: 8, padding: "7px 12px", fontSize: 13, cursor: "pointer" }}>
                        × Descartar
                      </button>
                    </div>
                  </div>
                )}
              </div>

              <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
                {fields.map(f => (
                  <div key={f.key}>
                    <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>{f.label}</label>
                    <input type={f.type} value={editForm[f.key]} onChange={e => setEditForm(prev => ({ ...prev, [f.key]: e.target.value }))} style={inputStyle} />
                  </div>
                ))}
              </div>
              <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
                <button onClick={() => updatePatient(p.id)} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "10px", fontWeight: 700, cursor: "pointer" }}>Guardar cambios</button>
                <button onClick={() => setShowEditForm(false)} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "10px", cursor: "pointer" }}>Cancelar</button>
              </div>
            </div>
          </div>
        )}

        {/* Modal abono a la deuda general */}
        {showAbono && (
          <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
            <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 16, padding: 28, width: "100%", maxWidth: 420 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
                <h3 style={{ color: COLORS.text, margin: 0 }}>💵 Abonar a la deuda</h3>
                <button onClick={() => setShowAbono(false)} style={{ background: "none", border: "none", color: COLORS.textMuted, cursor: "pointer", fontSize: 20 }}>×</button>
              </div>
              <div style={{ color: COLORS.textMuted, fontSize: 13, marginBottom: 16 }}>
                {p.name} · Saldo pendiente: <strong style={{ color: COLORS.danger }}>{formatCLP(totalDebt)}</strong>
              </div>
              <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Monto del abono ($) *</label>
                  <input type="number" min="1" max={totalDebt} value={abonoForm.amount} onChange={e => setAbonoForm(f => ({ ...f, amount: e.target.value }))} placeholder="0" style={inputStyle} autoFocus />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Tipo de abono *</label>
                  <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                    {Object.entries(ABONO_METHODS).map(([value, label]) => (
                      <button key={value} type="button" onClick={() => setAbonoForm(f => ({ ...f, method: value }))}
                        style={{ flex: 1, minWidth: 90, padding: "9px 10px", borderRadius: 8, cursor: "pointer", fontSize: 13, fontWeight: 700,
                          background: abonoForm.method === value ? COLORS.accent : COLORS.card,
                          color: abonoForm.method === value ? "#fff" : COLORS.textMuted,
                          border: `1px solid ${abonoForm.method === value ? COLORS.accent : COLORS.border}` }}>
                        {label}
                      </button>
                    ))}
                  </div>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha del abono *</label>
                  <input type="date" value={abonoForm.date} onChange={e => setAbonoForm(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
                </div>
                <div style={{ color: COLORS.textDim, fontSize: 12 }}>El abono se descuenta de los tratamientos con saldo, del más antiguo al más reciente.</div>
              </div>
              <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
                <button onClick={() => saveAbono(p, pTreat.filter(t => (t.status === "completado" || t.status === "pendiente pago") && t.cost > t.paid), totalDebt)}
                  style={{ flex: 2, background: COLORS.success, color: "#fff", border: "none", borderRadius: 8, padding: "10px", fontWeight: 700, cursor: "pointer" }}>Registrar abono</button>
                <button onClick={() => setShowAbono(false)} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "10px", cursor: "pointer" }}>Cancelar</button>
              </div>
            </div>
          </div>
        )}

        {/* Modal confirmar eliminación */}
        {showDeleteConfirm && (
          <div style={{ position: "fixed", inset: 0, background: "#00000099", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
            <div style={{ background: COLORS.surface, border: `2px solid ${COLORS.danger}44`, borderRadius: 16, padding: 28, width: "100%", maxWidth: 420 }}>
              <div style={{ textAlign: "center", marginBottom: 20 }}>
                <div style={{ fontSize: 48, marginBottom: 8 }}>⚠️</div>
                <h3 style={{ color: COLORS.danger, margin: "0 0 8px", fontSize: 18 }}>Eliminar paciente</h3>
                <div style={{ color: COLORS.text, fontWeight: 700, fontSize: 16, marginBottom: 12 }}>{p.name}</div>
                {(pAppts.length > 0 || pTreat.length > 0) && (
                  <div style={{ background: "#fff1f2", border: `1px solid ${COLORS.danger}33`, borderRadius: 10, padding: "10px 14px", marginBottom: 12, textAlign: "left" }}>
                    <div style={{ color: COLORS.danger, fontWeight: 700, fontSize: 13, marginBottom: 6 }}>Se eliminarán también:</div>
                    {pAppts.length > 0 && <div style={{ color: COLORS.textMuted, fontSize: 13 }}>📅 {pAppts.length} cita{pAppts.length !== 1 ? "s" : ""}</div>}
                    {pTreat.length > 0 && <div style={{ color: COLORS.textMuted, fontSize: 13 }}>🦷 {pTreat.length} tratamiento{pTreat.length !== 1 ? "s" : ""} e historial clínico</div>}
                  </div>
                )}
                <div style={{ color: COLORS.textMuted, fontSize: 13 }}>Esta acción no se puede deshacer.</div>
              </div>
              <div style={{ display: "flex", gap: 10 }}>
                <button onClick={() => deletePatient(p.id)}
                  style={{ flex: 1, background: COLORS.danger, color: "#fff", border: "none", borderRadius: 8, padding: "11px", fontWeight: 700, cursor: "pointer", fontSize: 14 }}>
                  Sí, eliminar
                </button>
                <button onClick={() => setShowDeleteConfirm(false)}
                  style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "11px", cursor: "pointer", fontSize: 14 }}>
                  Cancelar
                </button>
              </div>
            </div>
          </div>
        )}

        <h3 style={{ color: COLORS.text, marginBottom: 12 }}>Citas</h3>
        {pAppts.length === 0 ? <div style={{ color: COLORS.textDim, marginBottom: 20 }}>Sin citas registradas</div> : (
          <div style={{ display: "flex", flexDirection: "column", gap: 8, marginBottom: 24 }}>
            {pAppts.map(a => (
              <div key={a.id} style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "12px 16px", display: "flex", justifyContent: "space-between", flexWrap: "wrap", gap: 8 }}>
                <div>
                  <div style={{ color: COLORS.text, fontWeight: 600 }}>{formatDate(a.date)} {a.time} — {a.treatment}</div>
                  <div style={{ color: COLORS.textMuted, fontSize: 12 }}>{a.dentist}</div>
                </div>
                <StatusBadge status={a.status} />
              </div>
            ))}
          </div>
        )}

        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
          <h3 style={{ color: COLORS.text, margin: 0 }}>Historial clínico</h3>
          <button onClick={() => { setTreatForm({ date: today(), procedure: "Limpieza dental", tooth: "-", cost: "", paid: "", status: "completado", notes: "" }); setShowTreatForm(true); }}
            style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "7px 14px", fontWeight: 700, cursor: "pointer", fontSize: 13, display: "flex", alignItems: "center", gap: 6 }}>
            🦷 + Agregar tratamiento
          </button>
        </div>
        {pTreat.length === 0 ? <div style={{ color: COLORS.textDim }}>Sin tratamientos registrados</div> : (
          <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
            {pTreat.map(t => {
              const cardStyle = t.status === "completado"
                ? { background: "#f0fdf4", border: "1.5px solid #86efac" }
                : t.status === "pendiente pago"
                ? { background: "#fefce8", border: "1.5px solid #fde047" }
                : { background: COLORS.card, border: `1px solid ${COLORS.border}` };
              return (
              <div key={t.id} style={{ ...cardStyle, borderRadius: 10, padding: "12px 16px" }}>
                <div style={{ display: "flex", justifyContent: "space-between", flexWrap: "wrap", gap: 8, marginBottom: 8 }}>
                  <div>
                    <div style={{ color: COLORS.text, fontWeight: 600 }}>
                      {t.date ? formatDate(t.date) : <span style={{ color: COLORS.textDim, fontStyle: "italic" }}>Sin fecha</span>}
                      {" — "}{t.procedure}
                    </div>
                    {t.tooth && t.tooth !== "-" && <div style={{ color: COLORS.textMuted, fontSize: 12 }}>🦷 FDI {t.tooth}</div>}
                    {t.notes && <div style={{ color: COLORS.textDim, fontSize: 12 }}>{t.notes}</div>}
                  </div>
                  <div style={{ textAlign: "right" }}>
                    <div style={{ color: COLORS.text, fontWeight: 700 }}>{formatCLP(t.cost)}</div>
                    <div style={{ color: t.cost === t.paid ? COLORS.success : COLORS.danger, fontSize: 12 }}>Pagado: {formatCLP(t.paid)}</div>
                    <StatusBadge status={t.status} />
                  </div>
                </div>
                <div style={{ display: "flex", gap: 6 }}>
                  <button onClick={() => openEditTreatDet(t)}
                    style={{ background: COLORS.warning + "15", color: COLORS.warning, border: `1px solid ${COLORS.warning}44`, borderRadius: 6, padding: "4px 10px", fontSize: 11, cursor: "pointer", fontWeight: 700 }}>
                    ✏️ Editar
                  </button>
                  <button onClick={() => deleteTreatDet(t.id)}
                    style={{ background: COLORS.danger + "10", color: COLORS.danger, border: `1px solid ${COLORS.danger}33`, borderRadius: 6, padding: "4px 10px", fontSize: 11, cursor: "pointer", fontWeight: 700 }}>
                    🗑 Eliminar
                  </button>
                </div>
              </div>
              );
            })}
          </div>
        )}

        {patientPayments.length > 0 && (
          <div style={{ marginTop: 24 }}>
            <h3 style={{ color: COLORS.text, marginBottom: 12 }}>Abonos realizados</h3>
            <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
              {patientPayments.map(ap => (
                <div key={ap.id} style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "10px 16px", display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8 }}>
                  <div>
                    <div style={{ color: COLORS.text, fontWeight: 600 }}>{formatDate(ap.date)}</div>
                    <div style={{ color: COLORS.textMuted, fontSize: 12 }}>{ABONO_METHODS[ap.method] || ap.method}</div>
                  </div>
                  <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                    <div style={{ color: COLORS.success, fontWeight: 700 }}>{formatCLP(ap.amount)}</div>
                    <button onClick={() => reverseAbono(ap)}
                      style={{ background: COLORS.danger + "10", color: COLORS.danger, border: `1px solid ${COLORS.danger}33`, borderRadius: 6, padding: "4px 10px", fontSize: 11, cursor: "pointer", fontWeight: 700 }}>
                      ↩ Reversar
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Modal agregar tratamiento desde ficha del paciente */}
        {showTreatForm && (
          <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
            <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 16, padding: 28, width: "100%", maxWidth: 480, maxHeight: "90vh", overflowY: "auto" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
                <h3 style={{ color: COLORS.text, margin: 0 }}>🦷 Nuevo Tratamiento</h3>
                <button onClick={() => setShowTreatForm(false)} style={{ background: "none", border: "none", color: COLORS.textMuted, cursor: "pointer", fontSize: 20 }}>×</button>
              </div>

              {/* Paciente pre-seleccionado */}
              <div style={{ background: COLORS.accent + "15", border: `1px solid ${COLORS.accent}33`, borderRadius: 10, padding: "10px 14px", marginBottom: 18, display: "flex", alignItems: "center", gap: 10 }}>
                <span style={{ fontSize: 18 }}>👤</span>
                <div>
                  <div style={{ color: COLORS.accent, fontSize: 11, fontWeight: 700 }}>PACIENTE</div>
                  <div style={{ color: COLORS.text, fontWeight: 700, fontSize: 14 }}>{p.name}</div>
                  {p.rut && <div style={{ color: COLORS.textMuted, fontSize: 12 }}>{p.rut}</div>}
                </div>
              </div>

              <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha</label>
                  <input type="date" value={treatForm.date} onChange={e => setTreatForm(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Procedimiento</label>
                  <select value={treatForm.procedure} onChange={e => setTreatForm(f => ({ ...f, procedure: e.target.value }))} style={inputStyle}>
                    {treatmentCatalog.map(t => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 6 }}>Pieza(s) dental(es) — Nomenclatura FDI</label>
                  <ToothSelector value={treatForm.tooth} onChange={v => setTreatForm(f => ({ ...f, tooth: v }))} />
                </div>
                <div style={{ display: "flex", gap: 10 }}>
                  <div style={{ flex: 1 }}>
                    <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Costo total ($)</label>
                    <input type="number" value={treatForm.cost} onChange={e => setTreatForm(f => ({ ...f, cost: e.target.value }))} placeholder="0" style={inputStyle} />
                  </div>
                  <div style={{ flex: 1 }}>
                    <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Monto pagado ($)</label>
                    <input type="number" value={treatForm.paid} onChange={e => setTreatForm(f => ({ ...f, paid: e.target.value }))} placeholder="0" style={inputStyle} />
                  </div>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Estado</label>
                  <select value={treatForm.status} onChange={e => setTreatForm(f => ({ ...f, status: e.target.value }))} style={inputStyle}>
                    <option value="completado">Completado</option>
                    <option value="pendiente pago">Pendiente de pago</option>
                    <option value="en proceso">En proceso</option>
                    <option value="planificado">Planificado</option>
                  </select>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Notas</label>
                  <input type="text" value={treatForm.notes} onChange={e => setTreatForm(f => ({ ...f, notes: e.target.value }))} placeholder="Observaciones, materiales usados…" style={inputStyle} />
                </div>
              </div>

              <div style={{ display: "flex", gap: 10, marginTop: 22 }}>
                <button onClick={() => saveTreatFromDetail(p.id)} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "11px", fontWeight: 700, cursor: "pointer", fontSize: 15 }}>
                  ✓ Guardar tratamiento
                </button>
                <button onClick={() => setShowTreatForm(false)} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "11px", cursor: "pointer" }}>
                  Cancelar
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Modal editar tratamiento desde ficha */}
        {editTreatDet && (
          <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 300, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
            <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 16, padding: 28, width: "100%", maxWidth: 480, maxHeight: "90vh", overflowY: "auto" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 18 }}>
                <h3 style={{ color: COLORS.text, margin: 0 }}>✏️ Editar Tratamiento</h3>
                <button onClick={() => setEditTreatDet(null)} style={{ background: "none", border: "none", color: COLORS.textMuted, cursor: "pointer", fontSize: 22 }}>×</button>
              </div>
              <div style={{ background: COLORS.accent + "15", borderRadius: 8, padding: "10px 14px", marginBottom: 16, fontSize: 13, color: COLORS.accent, fontWeight: 600 }}>
                👤 {p.name}
              </div>
              <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha</label>
                  <input type="date" value={editTreatDet.date} onChange={e => setEditTreatDet(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Procedimiento</label>
                  <select value={editTreatDet.procedure} onChange={e => setEditTreatDet(f => ({ ...f, procedure: e.target.value }))} style={inputStyle}>
                    {treatmentCatalog.map(t => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 6 }}>Pieza(s) dental(es) — FDI</label>
                  <ToothSelector value={editTreatDet.tooth} onChange={v => setEditTreatDet(f => ({ ...f, tooth: v }))} />
                </div>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                  <div>
                    <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Costo total ($)</label>
                    <input type="number" value={editTreatDet.cost} onChange={e => setEditTreatDet(f => ({ ...f, cost: e.target.value }))} placeholder="0" style={inputStyle} />
                  </div>
                  <div>
                    <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Pagado ($)</label>
                    <input type="number" value={editTreatDet.paid} onChange={e => setEditTreatDet(f => ({ ...f, paid: e.target.value }))} placeholder="0" style={inputStyle} />
                  </div>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Estado</label>
                  <select value={editTreatDet.status} onChange={e => setEditTreatDet(f => ({ ...f, status: e.target.value }))} style={inputStyle}>
                    <option value="completado">Completado</option>
                    <option value="pendiente pago">Pendiente de pago</option>
                    <option value="en proceso">En proceso</option>
                    <option value="planificado">Planificado</option>
                  </select>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Notas</label>
                  <input type="text" value={editTreatDet.notes} onChange={e => setEditTreatDet(f => ({ ...f, notes: e.target.value }))} placeholder="Observaciones…" style={inputStyle} />
                </div>
              </div>
              <div style={{ display: "flex", gap: 10, marginTop: 22 }}>
                <button onClick={saveEditTreatDet} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "11px", fontWeight: 700, cursor: "pointer", fontSize: 15 }}>
                  ✓ Guardar cambios
                </button>
                <button onClick={() => setEditTreatDet(null)} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "11px", cursor: "pointer" }}>
                  Cancelar
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    );
  }

  return (
    <div>
      <div style={{ display: "flex", gap: 10, marginBottom: 8 }}>
        <div style={{ position: "relative", flex: 1 }}>
          <span style={{ position: "absolute", left: 12, top: "50%", transform: "translateY(-50%)", color: COLORS.textDim, fontSize: 16 }}>🔍</span>
          <input
            placeholder="Buscar por nombre, RUT o teléfono..."
            value={search}
            onChange={e => setSearch(e.target.value)}
            style={{ ...inputStyle, paddingLeft: 38, width: "100%" }}
          />
          {search && (
            <button onClick={() => setSearch("")} style={{ position: "absolute", right: 10, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", color: COLORS.textDim, cursor: "pointer", fontSize: 18, lineHeight: 1 }}>×</button>
          )}
        </div>
        <button onClick={() => setShowForm(true)} style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "8px 18px", fontWeight: 700, cursor: "pointer", whiteSpace: "nowrap" }}>+ Paciente</button>
        <button onClick={() => { setShowForm(true); setTimeout(() => document.getElementById("wa-paste-area")?.focus(), 200); }}
          style={{ background: "#25D36622", color: "#16a34a", border: "1.5px solid #86efac", borderRadius: 8, padding: "8px 14px", fontWeight: 700, cursor: "pointer", whiteSpace: "nowrap", fontSize: 13 }}>
          📋 Pegar WhatsApp
        </button>
        <button onClick={() => { setShowForm(true); }}
          style={{ background: "#eff6ff", color: COLORS.accent, border: `1.5px solid #93c5fd`, borderRadius: 8, padding: "8px 14px", fontWeight: 700, cursor: "pointer", whiteSpace: "nowrap", fontSize: 13 }}>
          🎤 Voz
        </button>
      </div>

      <div style={{ color: COLORS.textDim, fontSize: 12, marginBottom: 14 }}>
        {search ? `${filtered.length} resultado${filtered.length !== 1 ? "s" : ""} para "${search}"` : `${patients.length} paciente${patients.length !== 1 ? "s" : ""} en total`}
      </div>

      <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
        {filtered.length === 0 && search && (
          <div style={{ textAlign: "center", color: COLORS.textDim, padding: 40 }}>No se encontró ningún paciente con "{search}"</div>
        )}
        {filtered.map(p => {
          const pDebt = getPatientDebt(p.id);
          const hasDebt = pDebt > 0;
          return (
            <div key={p.id} onClick={() => setDetail(p.id)}
              style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 12, padding: "14px 18px", cursor: "pointer", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div>
                <div style={{ color: hasDebt ? COLORS.danger : COLORS.text, fontWeight: 600, fontSize: 15 }}>{p.name}</div>
                <div style={{ color: COLORS.textMuted, fontSize: 12, marginTop: 2 }}>{p.rut} · {p.phone}</div>
                {p.notes && <div style={{ color: COLORS.warning, fontSize: 11, marginTop: 2 }}>⚠️ {p.notes}</div>}
              </div>
              <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 4 }}>
                {hasDebt && <span style={{ color: COLORS.danger, fontWeight: 700, fontSize: 13 }}>Debe {formatCLP(pDebt)}</span>}
                <span style={{ color: COLORS.textDim, fontSize: 12 }}>{appointments.filter(a => a.patientId === p.id).length} citas</span>
                <span style={{ color: COLORS.accent, fontSize: 12 }}>Ver ficha →</span>
              </div>
            </div>
          );
        })}
      </div>

      {showForm && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 100, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 16, padding: 28, width: "100%", maxWidth: 480, maxHeight: "90vh", overflowY: "auto" }}>
            <h3 style={{ color: COLORS.text, margin: "0 0 16px" }}>Nuevo Paciente</h3>

            {/* Dictar por voz */}
            <div style={{ background: "#eff6ff", border: "1px dashed #93c5fd", borderRadius: 10, padding: 12, marginBottom: 12 }}>
              <div style={{ color: COLORS.accent, fontSize: 12, fontWeight: 700, marginBottom: 8 }}>🎤 Dictar datos por voz</div>
              <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
                <button
                  onClick={isRecording ? stopVoice : startVoice}
                  style={{ background: isRecording ? COLORS.danger : COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "8px 16px", fontWeight: 700, cursor: "pointer", fontSize: 13, display: "flex", alignItems: "center", gap: 6 }}>
                  {isRecording ? "⏹ Detener" : "🎤 Grabar"}
                </button>
                {isRecording && <span style={{ color: COLORS.danger, fontSize: 12, fontWeight: 700 }}>⬤ Grabando...</span>}
              </div>
              {transcript && isRecording && (
                <div style={{ marginTop: 8, color: COLORS.textMuted, fontSize: 12, fontStyle: "italic", background: "#fff", borderRadius: 8, padding: "6px 10px" }}>"{transcript}"</div>
              )}
              {transcript && !isRecording && (
                <div style={{ marginTop: 10 }}>
                  <div style={{ background: "#fff", border: "1px solid #bfdbfe", borderRadius: 8, padding: "8px 12px", color: COLORS.text, fontSize: 13, marginBottom: 8, fontStyle: "italic" }}>
                    "{transcript}"
                  </div>
                  <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                    <button onClick={() => extractVoiceInto(setForm)} disabled={isExtracting}
                      style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "7px 14px", fontSize: 13, fontWeight: 700, cursor: isExtracting ? "not-allowed" : "pointer", opacity: isExtracting ? 0.7 : 1 }}>
                      {isExtracting ? "⏳ Extrayendo..." : "✨ Rellenar formulario"}
                    </button>
                    <button onClick={() => setTranscript("")}
                      style={{ background: "none", border: `1px solid ${COLORS.border}`, color: COLORS.textMuted, borderRadius: 8, padding: "7px 12px", fontSize: 13, cursor: "pointer" }}>
                      × Descartar
                    </button>
                  </div>
                </div>
              )}
              <div style={{ color: COLORS.textDim, fontSize: 11, marginTop: 6 }}>Solo funciona en Chrome o Edge. Ej: "El paciente es Juan Pérez, RUT 12.345.678-9, teléfono 56912345678"</div>
            </div>

            {/* Pegar desde WhatsApp */}
            <div style={{ background: "#25D36611", border: "1px dashed #25D36644", borderRadius: 10, padding: 12, marginBottom: 18 }}>
              <div style={{ color: "#25D366", fontSize: 12, fontWeight: 700, marginBottom: 6 }}>📋 Pegar texto de WhatsApp</div>
              <textarea
                id="wa-paste-area"
                placeholder={"Pega aquí el mensaje del paciente...\nEj: Hola, soy María González, RUT 12.345.678-9, teléfono 56912345678, vivo en Los Robles 123 Temuco"}
                onPaste={e => { setTimeout(() => parseWhatsApp(e.target.value), 50); }}
                onChange={e => parseWhatsApp(e.target.value)}
                style={{ ...inputStyle, height: 80, resize: "vertical", fontSize: 12, color: COLORS.textMuted }}
              />
              <div style={{ color: COLORS.textDim, fontSize: 11, marginTop: 4 }}>Los datos se rellenan automáticamente abajo. Revisa y corrige si es necesario.</div>
            </div>

            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
              {[
                { label: "Nombre completo *", key: "name", type: "text" },
                { label: "RUT", key: "rut", type: "text" },
                { label: "Teléfono (56912345678)", key: "phone", type: "text" },
                { label: "Email", key: "email", type: "email" },
                { label: "Fecha de nacimiento", key: "dob", type: "date" },
                { label: "Dirección", key: "address", type: "text" },
                { label: "Convenio", key: "convenio", type: "text" },
                { label: "Alertas / Alergias", key: "notes", type: "text" },
              ].map(f => (
                <div key={f.key}>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>{f.label}</label>
                  <input type={f.type} value={form[f.key]} onChange={e => setForm(p => ({ ...p, [f.key]: e.target.value }))} style={{ ...inputStyle, borderColor: form[f.key] ? COLORS.accent + "66" : COLORS.border }} />
                </div>
              ))}
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
              <button onClick={savePatient} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "10px", fontWeight: 700, cursor: "pointer" }}>Guardar</button>
              <button onClick={() => { setShowForm(false); setForm({ name: "", rut: "", phone: "", email: "", dob: "", address: "", convenio: "", notes: "" }); }} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "10px", cursor: "pointer" }}>Cancelar</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ── Selector FDI / ISO 3950 ──────────────────────────────────────────
function ToothSelector({ value, onChange }) {
  const [showTemp, setShowTemp] = useState(false);

  // Permanentes — Q1–Q4
  const upperLeft  = [18,17,16,15,14,13,12,11];
  const upperRight = [21,22,23,24,25,26,27,28];
  const lowerLeft  = [48,47,46,45,44,43,42,41];
  const lowerRight = [31,32,33,34,35,36,37,38];

  // Temporales (deciduos) — Q5–Q8
  const tempUpperLeft  = [55,54,53,52,51];
  const tempUpperRight = [61,62,63,64,65];
  const tempLowerLeft  = [85,84,83,82,81];
  const tempLowerRight = [71,72,73,74,75];

  const toothName = {
    // Permanentes
    11:"Inc.C",12:"Inc.L",13:"Can",14:"Pre1",15:"Pre2",16:"Mol1",17:"Mol2",18:"Mol3",
    21:"Inc.C",22:"Inc.L",23:"Can",24:"Pre1",25:"Pre2",26:"Mol1",27:"Mol2",28:"Mol3",
    31:"Inc.C",32:"Inc.L",33:"Can",34:"Pre1",35:"Pre2",36:"Mol1",37:"Mol2",38:"Mol3",
    41:"Inc.C",42:"Inc.L",43:"Can",44:"Pre1",45:"Pre2",46:"Mol1",47:"Mol2",48:"Mol3",
    // Temporales
    51:"Inc.C",52:"Inc.L",53:"Can",54:"Mol1",55:"Mol2",
    61:"Inc.C",62:"Inc.L",63:"Can",64:"Mol1",65:"Mol2",
    71:"Inc.C",72:"Inc.L",73:"Can",74:"Mol1",75:"Mol2",
    81:"Inc.C",82:"Inc.L",83:"Can",84:"Mol1",85:"Mol2",
  };

  const selected = value && value !== "-" ? value.split(",").map(v => v.trim()).filter(Boolean) : [];

  const toggle = (tooth) => {
    const t = String(tooth);
    const next = selected.includes(t) ? selected.filter(s => s !== t) : [...selected, t];
    onChange(next.length ? next.join(",") : "-");
  };

  const Btn = ({ t, temp }) => {
    const on = selected.includes(String(t));
    return (
      <button type="button" title={`${t} — ${toothName[t]}`} onClick={() => toggle(t)}
        style={{ width: temp ? 28 : 26, height: temp ? 28 : 26, borderRadius: 4, padding: 0,
          fontSize: 9, fontWeight: 700, cursor: "pointer",
          border: on ? `2px solid ${temp ? "#d97706" : COLORS.accent}` : `1px solid ${COLORS.border}`,
          background: on ? (temp ? "#d97706" : COLORS.accent) : COLORS.surface,
          color: on ? "#fff" : COLORS.text, transition: "all 0.1s" }}>
        {t}
      </button>
    );
  };

  const Row = ({ left, right, temp }) => (
    <div style={{ display: "flex", justifyContent: "center", gap: 2 }}>
      {left.map(t => <Btn key={t} t={t} temp={temp} />)}
      <div style={{ width: 6, borderLeft: `1px dashed ${COLORS.border}` }} />
      {right.map(t => <Btn key={t} t={t} temp={temp} />)}
    </div>
  );

  return (
    <div style={{ background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "12px 10px" }}>
      {/* Dientes permanentes */}
      <div style={{ display: "flex", justifyContent: "space-between", fontSize: 10, color: COLORS.textDim, marginBottom: 6, padding: "0 2px" }}>
        <span>D — Derecha px</span>
        <span style={{ color: COLORS.textMuted, fontWeight: 700, fontSize: 9 }}>FDI / ISO 3950 — Permanentes</span>
        <span>Izquierda px — I</span>
      </div>
      <Row left={upperLeft} right={upperRight} />
      <div style={{ height: 6, borderBottom: `1px dashed ${COLORS.border}`, margin: "3px 0" }} />
      <Row left={lowerLeft} right={lowerRight} />

      {/* Toggle dientes temporales */}
      <button type="button" onClick={() => setShowTemp(s => !s)}
        style={{ marginTop: 10, width: "100%", background: showTemp ? "#fef3c7" : COLORS.surface,
          border: `1px dashed #d97706`, borderRadius: 6, padding: "5px 10px",
          fontSize: 11, fontWeight: 700, color: "#92400e", cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", gap: 6 }}>
        🦷 {showTemp ? "▲ Ocultar" : "▼ Mostrar"} dientes temporales (deciduos)
      </button>

      {/* Dientes temporales — Q5–Q8 */}
      {showTemp && (
        <div style={{ marginTop: 8, background: "#fffbeb", border: "1px solid #fde68a", borderRadius: 8, padding: "10px 8px" }}>
          <div style={{ display: "flex", justifyContent: "space-between", fontSize: 10, color: "#92400e", marginBottom: 6 }}>
            <span>D — Derecha px</span>
            <span style={{ fontWeight: 700 }}>Temporales / Deciduos</span>
            <span>Izquierda px — I</span>
          </div>
          <Row left={tempUpperLeft} right={tempUpperRight} temp />
          <div style={{ height: 6, borderBottom: `1px dashed #fde68a`, margin: "3px 0" }} />
          <Row left={tempLowerLeft} right={tempLowerRight} temp />
        </div>
      )}

      {selected.length > 0 ? (
        <div style={{ marginTop: 8, display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
          <span style={{ color: COLORS.accent, fontSize: 13, fontWeight: 700 }}>
            Pieza{selected.length > 1 ? "s" : ""}: {selected.join(", ")}
          </span>
          <button type="button" onClick={() => onChange("-")}
            style={{ background: "none", border: "none", color: COLORS.textMuted, cursor: "pointer", fontSize: 13 }}>
            × Limpiar
          </button>
        </div>
      ) : (
        <div style={{ marginTop: 6, fontSize: 11, color: COLORS.textDim, textAlign: "center" }}>
          Selecciona el/los dientes afectados (puedes elegir varios)
        </div>
      )}
    </div>
  );
}

function TreatmentsView({ treatments, setTreatments, patients }) {
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState({ patientId: "", date: today(), procedure: "Limpieza dental", tooth: "-", cost: "", paid: "", status: "completado", notes: "" });

  // Editar pago
  const [editPayment, setEditPayment] = useState(null);

  // Editar tratamiento completo
  const [editTreat, setEditTreat] = useState(null);

  const openEditTreat = (t) => {
    setEditTreat({ id: t.id, patientId: t.patientId, date: t.date, procedure: t.procedure,
      tooth: t.tooth || "-", cost: String(t.cost || ""), paid: String(t.paid || ""),
      status: t.status || "completado", notes: t.notes || "" });
  };

  const saveEditTreat = async () => {
    if (!editTreat) return;
    const costNum = Number(editTreat.cost) || 0;
    const paidNum = Number(editTreat.paid) || 0;
    const autoStatus = calcTreatStatus(costNum, paidNum, editTreat.status);
    const { data, error } = await supabase.from("treatments").update({
      date: editTreat.date, procedure: editTreat.procedure, tooth: editTreat.tooth || "-",
      cost: costNum, paid: paidNum, status: autoStatus, notes: editTreat.notes,
    }).eq("id", editTreat.id).select().single();
    if (!error) { setTreatments(prev => prev.map(t => t.id === editTreat.id ? toTreat(data) : t)); setEditTreat(null); }
    else alert("Error: " + error.message);
  };

  const deleteTreat = async (id) => {
    if (!window.confirm("¿Eliminar este tratamiento del historial clínico? Esta acción no se puede deshacer.")) return;
    await supabase.from("treatments").delete().eq("id", id);
    setTreatments(prev => prev.filter(t => t.id !== id));
  };

  // Voz para tratamientos
  const [isRecordingT, setIsRecordingT] = useState(false);
  const [transcriptT, setTranscriptT] = useState("");
  const [isExtractingT, setIsExtractingT] = useState(false);
  const recRefT = useRef(null);

  const getPatient = (id) => patients.find(p => p.id === Number(id));

  const save = async () => {
    if (!form.patientId || !form.procedure) return;
    const paidNum = Number(form.paid) || 0;
    const costNum = Number(form.cost) || 0;
    const autoStatus = calcTreatStatus(costNum, paidNum, form.status);
    const { data, error } = await supabase.from("treatments").insert([{
      patient_id: Number(form.patientId), date: form.date, procedure: form.procedure,
      tooth: form.tooth || "-", cost: costNum, paid: paidNum,
      status: autoStatus, notes: form.notes,
    }]).select().single();
    if (!error) {
      setTreatments(prev => [...prev, toTreat(data)]);
      setForm({ patientId: "", date: today(), procedure: "Limpieza dental", tooth: "-", cost: "", paid: "", status: "completado", notes: "" });
      setShowForm(false);
    }
  };

  const savePaymentEdit = async () => {
    if (!editPayment) return;
    const paidNum = Number(editPayment.paid) || 0;
    const costNum = Number(editPayment.cost) || 0;
    const newStatus = paidNum >= costNum && costNum > 0 ? "completado" : paidNum > 0 ? "pendiente pago" : "pendiente pago";
    await supabase.from("treatments").update({ paid: paidNum, status: newStatus }).eq("id", editPayment.id);
    setTreatments(prev => prev.map(t => t.id === editPayment.id ? { ...t, paid: paidNum, status: newStatus } : t));
    setEditPayment(null);
  };

  const startVoiceT = () => {
    const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SR) { alert("Solo funciona en Chrome o Edge."); return; }
    const rec = new SR();
    rec.lang = "es-CL";
    rec.continuous = true;
    rec.interimResults = true;
    rec.onresult = (e) => {
      const t = Array.from(e.results).map(r => r[0].transcript).join(" ");
      setTranscriptT(t);
    };
    rec.onerror = () => setIsRecordingT(false);
    rec.onend = () => setIsRecordingT(false);
    recRefT.current = rec;
    rec.start();
    setIsRecordingT(true);
    setTranscriptT("");
  };

  const stopVoiceT = () => {
    if (recRefT.current) { recRefT.current.stop(); recRefT.current = null; }
    setIsRecordingT(false);
  };

  const extractVoiceT = async () => {
    if (!transcriptT) return;
    setIsExtractingT(true);
    try {
      const { data } = await supabase.functions.invoke("extract-treatment", { body: { text: transcriptT } });
      if (data && !data.error) {
        // Buscar paciente por nombre si se menciona
        let patientId = form.patientId;
        if (data.patientName) {
          const match = patients.find(p => p.name.toLowerCase().includes(data.patientName.toLowerCase().split(" ")[0]));
          if (match) patientId = String(match.id);
        }
        setForm(f => ({
          patientId: patientId || f.patientId,
          date: data.date || f.date,
          procedure: data.procedure || f.procedure,
          tooth: data.tooth || f.tooth,
          cost: data.cost != null ? String(data.cost) : f.cost,
          paid: data.paid != null ? String(data.paid) : f.paid,
          status: f.status,
          notes: data.notes || f.notes,
        }));
        setTranscriptT("");
      }
    } catch (e) { console.error("extractVoiceT error:", e); }
    setIsExtractingT(false);
  };

  const sorted = [...treatments].sort((a, b) => b.date.localeCompare(a.date));

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "flex-end", marginBottom: 16 }}>
        <button onClick={() => setShowForm(true)} style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "8px 18px", fontWeight: 700, cursor: "pointer" }}>+ Tratamiento</button>
      </div>

      <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
        {sorted.map(t => {
          const p = getPatient(t.patientId);
          const isChargeable = t.status === "completado" || t.status === "pendiente pago";
          const debt = isChargeable ? t.cost - t.paid : 0;
          return (
            <div key={t.id} style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 12, padding: "14px 18px" }}>
              <div style={{ display: "flex", justifyContent: "space-between", flexWrap: "wrap", gap: 8 }}>
                <div>
                  <div style={{ color: COLORS.text, fontWeight: 600 }}>{p?.name} — {t.procedure}</div>
                  <div style={{ color: COLORS.textMuted, fontSize: 12, marginTop: 2 }}>📅 {formatDate(t.date)}{t.tooth && t.tooth !== "-" ? ` · 🦷 FDI ${t.tooth}` : ""}</div>
                  {t.notes && <div style={{ color: COLORS.textDim, fontSize: 12 }}>{t.notes}</div>}
                </div>
                <div style={{ textAlign: "right" }}>
                  <div style={{ color: COLORS.text, fontWeight: 700, fontSize: 16 }}>{formatCLP(t.cost)}</div>
                  <div style={{ fontSize: 12, color: debt > 0 ? COLORS.danger : COLORS.success }}>
                    {debt > 0 ? `Debe: ${formatCLP(debt)} · Pagado: ${formatCLP(t.paid)}` : "✓ Pagado completo"}
                  </div>
                  <StatusBadge status={t.status} />
                </div>
              </div>
              {/* Botones de acción */}
              <div style={{ marginTop: 10, display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
                <button onClick={() => openEditTreat(t)}
                  style={{ background: COLORS.warning + "15", color: COLORS.warning, border: `1px solid ${COLORS.warning}44`, borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 700 }}>
                  ✏️ Editar
                </button>
                <button onClick={() => deleteTreat(t.id)}
                  style={{ background: COLORS.danger + "10", color: COLORS.danger, border: `1px solid ${COLORS.danger}33`, borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 700 }}>
                  🗑 Eliminar
                </button>
                <button
                  onClick={() => setEditPayment({ id: t.id, cost: t.cost, paid: t.paid, status: t.status, patientName: p?.name, procedure: t.procedure })}
                  style={{ background: COLORS.accent + "18", color: COLORS.accent, border: `1px solid ${COLORS.accent}44`, borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 700 }}>
                  💳 Editar pago
                </button>
                {debt > 0 && (
                  <>
                    <button onClick={async () => {
                      const newPaid = Math.min(t.paid + debt / 2, t.cost);
                      const newStatus = newPaid >= t.cost ? "completado" : "pendiente pago";
                      await supabase.from("treatments").update({ paid: newPaid, status: newStatus }).eq("id", t.id);
                      setTreatments(prev => prev.map(x => x.id === t.id ? { ...x, paid: newPaid, status: newStatus } : x));
                    }} style={{ background: COLORS.success + "22", color: COLORS.success, border: `1px solid ${COLORS.success}44`, borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 600 }}>
                      +50% ({formatCLP(debt / 2)})
                    </button>
                    <button onClick={async () => {
                      await supabase.from("treatments").update({ paid: t.cost, status: "completado" }).eq("id", t.id);
                      setTreatments(prev => prev.map(x => x.id === t.id ? { ...x, paid: t.cost, status: "completado" } : x));
                    }} style={{ background: COLORS.success + "22", color: COLORS.success, border: `1px solid ${COLORS.success}44`, borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 600 }}>
                      Pago total ({formatCLP(debt)})
                    </button>
                  </>
                )}
              </div>
            </div>
          );
        })}
      </div>

      {/* Modal editar tratamiento completo */}
      {editTreat && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 16, padding: 28, width: "100%", maxWidth: 480, maxHeight: "90vh", overflowY: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 18 }}>
              <h3 style={{ color: COLORS.text, margin: 0 }}>✏️ Editar Tratamiento</h3>
              <button onClick={() => setEditTreat(null)} style={{ background: "none", border: "none", color: COLORS.textMuted, cursor: "pointer", fontSize: 22 }}>×</button>
            </div>
            {/* Paciente (solo lectura) */}
            <div style={{ background: COLORS.bg, borderRadius: 8, padding: "10px 14px", marginBottom: 16, fontSize: 13, color: COLORS.textMuted }}>
              👤 {getPatient(editTreat.patientId)?.name || "Paciente"}
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha</label>
                <input type="date" value={editTreat.date} onChange={e => setEditTreat(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Procedimiento</label>
                <select value={editTreat.procedure} onChange={e => setEditTreat(f => ({ ...f, procedure: e.target.value }))} style={inputStyle}>
                  {treatmentCatalog.map(t => <option key={t} value={t}>{t}</option>)}
                </select>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 6 }}>Pieza(s) dental(es) — FDI</label>
                <ToothSelector value={editTreat.tooth} onChange={v => setEditTreat(f => ({ ...f, tooth: v }))} />
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Costo total ($)</label>
                  <input type="number" value={editTreat.cost} onChange={e => setEditTreat(f => ({ ...f, cost: e.target.value }))} placeholder="0" style={inputStyle} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Pagado ($)</label>
                  <input type="number" value={editTreat.paid} onChange={e => setEditTreat(f => ({ ...f, paid: e.target.value }))} placeholder="0" style={inputStyle} />
                </div>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Estado</label>
                <select value={editTreat.status} onChange={e => setEditTreat(f => ({ ...f, status: e.target.value }))} style={inputStyle}>
                  <option value="completado">Completado</option>
                  <option value="pendiente pago">Pendiente de pago</option>
                  <option value="en proceso">En proceso</option>
                  <option value="planificado">Planificado</option>
                </select>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Notas</label>
                <input type="text" value={editTreat.notes} onChange={e => setEditTreat(f => ({ ...f, notes: e.target.value }))} placeholder="Observaciones…" style={inputStyle} />
              </div>
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 22 }}>
              <button onClick={saveEditTreat} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "11px", fontWeight: 700, cursor: "pointer", fontSize: 15 }}>
                ✓ Guardar cambios
              </button>
              <button onClick={() => setEditTreat(null)} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "11px", cursor: "pointer" }}>
                Cancelar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal editar pago */}
      {editPayment && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 16, padding: 28, width: "100%", maxWidth: 420 }}>
            <h3 style={{ color: COLORS.text, margin: "0 0 6px" }}>💳 Editar Pago</h3>
            <div style={{ color: COLORS.textMuted, fontSize: 13, marginBottom: 20 }}>{editPayment.patientName} — {editPayment.procedure}</div>

            <div style={{ background: COLORS.bg, borderRadius: 10, padding: "12px 16px", marginBottom: 20 }}>
              <div style={{ display: "flex", justifyContent: "space-between", fontSize: 13 }}>
                <span style={{ color: COLORS.textMuted }}>Costo total</span>
                <span style={{ color: COLORS.text, fontWeight: 700 }}>{formatCLP(editPayment.cost)}</span>
              </div>
              <div style={{ display: "flex", justifyContent: "space-between", fontSize: 13, marginTop: 6 }}>
                <span style={{ color: COLORS.textMuted }}>Por cobrar</span>
                <span style={{ color: COLORS.danger, fontWeight: 700 }}>{formatCLP(editPayment.cost - editPayment.paid)}</span>
              </div>
            </div>

            <div style={{ marginBottom: 16 }}>
              <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 6 }}>Total pagado hasta ahora ($)</label>
              <input
                type="number"
                value={editPayment.paid}
                min={0}
                max={editPayment.cost}
                onChange={e => setEditPayment(ep => ({ ...ep, paid: e.target.value }))}
                style={{ ...inputStyle, fontSize: 18, fontWeight: 700, textAlign: "center" }}
              />
              <div style={{ display: "flex", gap: 6, marginTop: 8 }}>
                <button onClick={() => setEditPayment(ep => ({ ...ep, paid: 0 }))}
                  style={{ flex: 1, background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 6, padding: "5px", fontSize: 12, cursor: "pointer", color: COLORS.textMuted }}>
                  $0
                </button>
                <button onClick={() => setEditPayment(ep => ({ ...ep, paid: Math.round(ep.cost / 2) }))}
                  style={{ flex: 1, background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 6, padding: "5px", fontSize: 12, cursor: "pointer", color: COLORS.textMuted }}>
                  50% ({formatCLP(Math.round(editPayment.cost / 2))})
                </button>
                <button onClick={() => setEditPayment(ep => ({ ...ep, paid: ep.cost }))}
                  style={{ flex: 1, background: "#f0fdf4", border: `1px solid ${COLORS.success}44`, borderRadius: 6, padding: "5px", fontSize: 12, cursor: "pointer", color: COLORS.success, fontWeight: 700 }}>
                  Total ({formatCLP(editPayment.cost)})
                </button>
              </div>
            </div>

            <div style={{ marginBottom: 20 }}>
              <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 6 }}>Estado</label>
              <select value={editPayment.status} onChange={e => setEditPayment(ep => ({ ...ep, status: e.target.value }))} style={inputStyle}>
                <option value="completado">Completado</option>
                <option value="pendiente pago">Pendiente de pago</option>
                <option value="completada">Completada</option>
              </select>
            </div>

            <div style={{ display: "flex", gap: 10 }}>
              <button onClick={savePaymentEdit} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "11px", fontWeight: 700, cursor: "pointer", fontSize: 15 }}>
                ✓ Guardar pago
              </button>
              <button onClick={() => setEditPayment(null)} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "11px", cursor: "pointer" }}>
                Cancelar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal nuevo tratamiento */}
      {showForm && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 100, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 16, padding: 28, width: "100%", maxWidth: 480, maxHeight: "90vh", overflowY: "auto" }}>
            <h3 style={{ color: COLORS.text, margin: "0 0 16px" }}>Nuevo Tratamiento</h3>

            {/* Voz para tratamiento */}
            <div style={{ background: "#eff6ff", border: "1px dashed #93c5fd", borderRadius: 10, padding: 12, marginBottom: 18 }}>
              <div style={{ color: COLORS.accent, fontSize: 12, fontWeight: 700, marginBottom: 8 }}>🎤 Dictar tratamiento por voz</div>
              <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
                <button onClick={isRecordingT ? stopVoiceT : startVoiceT}
                  style={{ background: isRecordingT ? COLORS.danger : COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "8px 16px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>
                  {isRecordingT ? "⏹ Detener" : "🎤 Grabar"}
                </button>
                {isRecordingT && <span style={{ color: COLORS.danger, fontSize: 12, fontWeight: 700 }}>⬤ Grabando...</span>}
              </div>
              {transcriptT && isRecordingT && (
                <div style={{ marginTop: 8, color: COLORS.textMuted, fontSize: 12, fontStyle: "italic", background: "#fff", borderRadius: 8, padding: "6px 10px" }}>"{transcriptT}"</div>
              )}
              {transcriptT && !isRecordingT && (
                <div style={{ marginTop: 10 }}>
                  <div style={{ background: "#fff", border: "1px solid #bfdbfe", borderRadius: 8, padding: "8px 12px", color: COLORS.text, fontSize: 13, marginBottom: 8, fontStyle: "italic" }}>"{transcriptT}"</div>
                  <div style={{ display: "flex", gap: 8 }}>
                    <button onClick={extractVoiceT} disabled={isExtractingT}
                      style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "7px 14px", fontSize: 13, fontWeight: 700, cursor: isExtractingT ? "not-allowed" : "pointer", opacity: isExtractingT ? 0.7 : 1 }}>
                      {isExtractingT ? "⏳ Extrayendo..." : "✨ Rellenar formulario"}
                    </button>
                    <button onClick={() => setTranscriptT("")}
                      style={{ background: "none", border: `1px solid ${COLORS.border}`, color: COLORS.textMuted, borderRadius: 8, padding: "7px 12px", fontSize: 13, cursor: "pointer" }}>
                      × Descartar
                    </button>
                  </div>
                </div>
              )}
              <div style={{ color: COLORS.textDim, fontSize: 11, marginTop: 6 }}>Ej: "Paciente Juan Pérez, limpieza dental, costo cincuenta mil, pagó veinte mil"</div>
            </div>

            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
              {[
                { label: "Paciente", key: "patientId", type: "select", options: patients.map(p => ({ value: p.id, label: p.name })) },
                { label: "Fecha", key: "date", type: "date" },
                { label: "Procedimiento", key: "procedure", type: "select", options: treatmentCatalog.map(t => ({ value: t, label: t })) },
                { label: "Costo total ($)", key: "cost", type: "number" },
                { label: "Monto pagado ($)", key: "paid", type: "number" },
                { label: "Notas", key: "notes", type: "text" },
              ].map(f => (
                <div key={f.key}>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>{f.label}</label>
                  {f.type === "select" ? (
                    <select value={form[f.key]} onChange={e => setForm(p => ({ ...p, [f.key]: e.target.value }))} style={inputStyle}>
                      <option value="">Seleccionar...</option>
                      {f.options.map(o => <option key={o.value} value={o.value}>{o.label}</option>)}
                    </select>
                  ) : (
                    <input type={f.type} value={form[f.key]} onChange={e => setForm(p => ({ ...p, [f.key]: e.target.value }))} style={inputStyle} />
                  )}
                </div>
              ))}
              {/* Selector FDI de piezas dentales */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 6 }}>Pieza(s) dental(es) — Nomenclatura FDI</label>
                <ToothSelector value={form.tooth} onChange={v => setForm(f => ({ ...f, tooth: v }))} />
              </div>
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
              <button onClick={save} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "10px", fontWeight: 700, cursor: "pointer" }}>Guardar</button>
              <button onClick={() => setShowForm(false)} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "10px", cursor: "pointer" }}>Cancelar</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ── Dashboard de rendimiento mensual ────────────────────────────────
function PerformanceView({ appointments, treatments, patients, orthodonticsCases, implantologyCases, endodonticsCases }) {
  const [month, setMonth] = useState(() => today().slice(0, 7));

  const prevMonthStr = (m) => {
    const [y, mo] = m.split("-").map(Number);
    const d = new Date(y, mo - 2, 1);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
  };
  const nextMonthStr = (m) => {
    const [y, mo] = m.split("-").map(Number);
    const d = new Date(y, mo, 1);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
  };

  const [year, mo] = month.split("-").map(Number);
  const daysInMonth = new Date(year, mo, 0).getDate();
  const monthLabel = new Date(year, mo - 1, 1)
    .toLocaleDateString("es-CL", { month: "long", year: "numeric" })
    .replace(/^./, c => c.toUpperCase());
  const prevM = prevMonthStr(month);

  // Datos del mes actual y anterior
  const mT = treatments.filter(t => t.date.startsWith(month));
  const mA = appointments.filter(a => a.date.startsWith(month));
  const pmT = treatments.filter(t => t.date.startsWith(prevM));
  const pmA = appointments.filter(a => a.date.startsWith(prevM));

  // KPIs principales
  const revenue   = mT.reduce((s, t) => s + (t.paid || 0), 0);
  const billed    = mT.filter(t => t.status !== "planificado").reduce((s, t) => s + (t.cost || 0), 0);
  const debt      = mT.filter(t => t.status === "completado" || t.status === "pendiente pago").reduce((s, t) => s + ((t.cost || 0) - (t.paid || 0)), 0);
  const collRate  = billed > 0 ? Math.round(revenue / billed * 100) : 0;
  const prevRev   = pmT.reduce((s, t) => s + (t.paid || 0), 0);
  const prevBill  = pmT.filter(t => t.status !== "planificado").reduce((s, t) => s + (t.cost || 0), 0);

  // Pago a colegas del mes
  const mOrtho = (orthodonticsCases || []).filter(c => (c.start_date || "").startsWith(month));
  const mImpl  = (implantologyCases || []).filter(c => (c.date || "").startsWith(month));
  const mEndo  = (endodonticsCases  || []).filter(c => (c.date || "").startsWith(month));
  const { endoPago: endoPagoM, orthoPago: orthoPagoM, implPago: implPagoM, total: totalColegasM } = calcColegasPagos(mT, mOrtho, mImpl, mEndo);
  const netClinicaM = revenue - totalColegasM;

  // Pago a colegas acumulado total (todos los tiempos)
  const { endoPago: endoPagoTotal, orthoPago: orthoPagoTotal, implPago: implPagoTotal, total: totalColegasTotal } = calcColegasPagos(treatments, orthodonticsCases || [], implantologyCases || [], endodonticsCases || []);

  // Desglose por profesional (ortodoncia + implantología)
  const profMap = {};
  [...(orthodonticsCases || []), ...(implantologyCases || [])].forEach(c => {
    if (!c.professional) return;
    const isOrtho = "start_date" in c;
    const base = isOrtho
      ? (c.total_cost || 0) - (c.lab_cost || 0) - (c.bracket_cost || 0)
      : (c.total_cost || 0) - (c.lab_cost || 0);
    const profTotal = Math.round(base * (c.professional_pct || 0) / 100);
    const ratio = c.total_cost > 0 ? Math.min((c.paid || 0) / c.total_cost, 1) : 0;
    const pago = Math.round(profTotal * ratio);
    if (!profMap[c.professional]) profMap[c.professional] = { pago: 0, casos: 0, pct: c.professional_pct };
    profMap[c.professional].pago += pago;
    profMap[c.professional].casos++;
  });

  const totalA    = mA.length;
  const confirmedA = mA.filter(a => ["confirmada", "completada", "completado"].includes(a.status)).length;
  const cancelledA = mA.filter(a => a.status === "cancelada").length;
  const pendingA   = mA.filter(a => a.status === "pendiente").length;
  const attendRate = totalA > 0 ? Math.round(confirmedA / totalA * 100) : 0;
  const prevTotalA = pmA.length;

  const newPatients = patients.filter(p => (p.created_at || "").startsWith(month)).length;
  const prevNewP    = patients.filter(p => (p.created_at || "").startsWith(prevM)).length;

  // Delta vs mes anterior
  const delta = (cur, prev) => {
    if (prev === 0 && cur === 0) return null;
    if (prev === 0) return { label: "Nuevo", color: COLORS.success };
    const p = Math.round((cur - prev) / prev * 100);
    if (p > 0) return { label: `↑ ${p}%`, color: COLORS.success };
    if (p < 0) return { label: `↓ ${Math.abs(p)}%`, color: COLORS.danger };
    return { label: "= 0%", color: COLORS.textMuted };
  };

  // Datos diarios para el gráfico de barras
  const dailyData = Array.from({ length: daysInMonth }, (_, i) => {
    const d = String(i + 1).padStart(2, "0");
    const dateStr = `${month}-${d}`;
    const dow = new Date(dateStr).getDay();
    return {
      day: i + 1,
      dateStr,
      revenue: mT.filter(t => t.date === dateStr).reduce((s, t) => s + (t.paid || 0), 0),
      appts:   mA.filter(a => a.date === dateStr).length,
      isToday: dateStr === today(),
      isWeekend: dow === 0 || dow === 6,
    };
  });
  const maxDailyRev = Math.max(...dailyData.map(d => d.revenue), 1);

  // Procedimientos
  const procMap = {};
  mT.forEach(t => {
    if (!procMap[t.procedure]) procMap[t.procedure] = { count: 0, revenue: 0 };
    procMap[t.procedure].count++;
    procMap[t.procedure].revenue += t.paid || 0;
  });
  const topProcs = Object.entries(procMap)
    .sort((a, b) => b[1].count - a[1].count)
    .slice(0, 7);
  const maxProcCount = Math.max(...topProcs.map(p => p[1].count), 1);

  const Card = ({ icon, label, value, sub, delta: d, color = COLORS.accent, bg = "#eff6ff", small = false }) => (
    <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 14, padding: "16px 18px", boxShadow: "0 1px 4px rgba(0,0,0,0.06)" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
        <div style={{ width: 36, height: 36, borderRadius: 9, background: bg, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18 }}>{icon}</div>
        {d && <span style={{ fontSize: 11, fontWeight: 700, color: d.color, background: d.color + "18", padding: "2px 8px", borderRadius: 20 }}>{d.label}</span>}
      </div>
      <div style={{ color: COLORS.text, fontWeight: 800, fontSize: small ? 17 : 24, marginTop: 10, lineHeight: 1.1 }}>{value}</div>
      <div style={{ color: COLORS.textMuted, fontSize: 12, marginTop: 4 }}>{label}</div>
      {sub && <div style={{ color: COLORS.textDim, fontSize: 11, marginTop: 2 }}>{sub}</div>}
    </div>
  );

  return (
    <div>
      {/* Selector de mes */}
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 24, background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 12, padding: "12px 18px", width: "fit-content" }}>
        <button onClick={() => setMonth(prevMonthStr(month))}
          style={{ background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 8, width: 32, height: 32, cursor: "pointer", fontSize: 16, display: "flex", alignItems: "center", justifyContent: "center", color: COLORS.text }}>‹</button>
        <span style={{ fontWeight: 700, fontSize: 16, color: COLORS.text, minWidth: 160, textAlign: "center" }}>{monthLabel}</span>
        <button onClick={() => setMonth(nextMonthStr(month))}
          style={{ background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 8, width: 32, height: 32, cursor: "pointer", fontSize: 16, display: "flex", alignItems: "center", justifyContent: "center", color: COLORS.text }}>›</button>
      </div>

      {/* Fila 1: Ingresos */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: 12, marginBottom: 12 }}>
        <Card icon="💰" label="Ingresos cobrados" value={formatCLP(revenue)}      sub={`vs ${formatCLP(prevRev)} mes ant.`} delta={delta(revenue, prevRev)} bg="#f0fdf4" />
        <Card icon="📋" label="Total facturado"   value={formatCLP(billed)}       sub={`vs ${formatCLP(prevBill)} mes ant.`} delta={delta(billed, prevBill)}   bg="#eff6ff" />
        <Card icon="👨‍⚕️" label="Pago colegas"    value={formatCLP(totalColegasM)} sub={`Endo ${formatCLP(endoPagoM)} · Ortod ${formatCLP(orthoPagoM)} · Impl ${formatCLP(implPagoM)}`} bg="#f5f3ff" color="#7c3aed" />
        <Card icon="🏥" label="Neto clínica"      value={formatCLP(netClinicaM)}  sub="Cobrado menos pago colegas" bg="#f0fdf4" color={COLORS.success} />
        <Card icon="💸" label="Por cobrar"        value={formatCLP(debt)}         sub={`${mT.filter(t=>(t.status==="completado"||t.status==="pendiente pago")&&t.cost>t.paid).length} tratamientos`} bg="#fff1f2" color={COLORS.danger} />
        <Card icon="📊" label="Tasa de cobro"     value={`${collRate}%`}          sub={`${mT.length} tratamientos`} bg="#fdf4ff" color="#7c3aed" />
      </div>

      {/* Fila 2: Citas */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: 12, marginBottom: 28 }}>
        <Card icon="📅" label="Total citas"       value={totalA}       sub={`vs ${prevTotalA} mes ant.`} delta={delta(totalA, prevTotalA)} bg="#eff6ff" />
        <Card icon="✅" label="Confirmadas/Realiz" value={confirmedA}   sub={`${attendRate}% asistencia`} bg="#f0fdf4" color={COLORS.success} />
        <Card icon="❌" label="Canceladas"         value={cancelledA}   sub={`${pendingA} pendientes`}    bg="#fff1f2" color={COLORS.danger} />
        <Card icon="👥" label="Pacientes nuevos"   value={newPatients}  sub={`vs ${prevNewP} mes ant.`} delta={delta(newPatients, prevNewP)} bg="#fdf4ff" color="#7c3aed" />
      </div>

      {/* Gráfico diario de ingresos */}
      <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 14, padding: "20px 18px", marginBottom: 24 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
          <h3 style={{ margin: 0, color: COLORS.text, fontSize: 15 }}>💰 Ingresos diarios</h3>
          <span style={{ fontSize: 12, color: COLORS.textMuted }}>Total: {formatCLP(revenue)}</span>
        </div>
        <div style={{ overflowX: "auto", paddingBottom: 4 }}>
          <div style={{ display: "flex", alignItems: "flex-end", gap: 3, height: 90, minWidth: daysInMonth * 24 }}>
            {dailyData.map(d => {
              const h = d.revenue > 0 ? Math.max(Math.round((d.revenue / maxDailyRev) * 82), 6) : 0;
              return (
                <div key={d.day} title={`${d.dateStr}\n${formatCLP(d.revenue)}\n${d.appts} cita${d.appts !== 1 ? "s" : ""}`}
                  style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", cursor: "default", minWidth: 18 }}>
                  {d.appts > 0 && <div style={{ width: 5, height: 5, borderRadius: "50%", background: COLORS.accent, marginBottom: 3, opacity: 0.7 }} />}
                  <div style={{ width: "100%", height: h || 3, borderRadius: "3px 3px 0 0",
                    background: d.isToday ? COLORS.warning : d.revenue > 0 ? COLORS.accent : COLORS.border,
                    opacity: d.isWeekend && d.revenue === 0 ? 0.3 : 1,
                    transition: "opacity 0.2s" }} />
                </div>
              );
            })}
          </div>
          {/* Eje X */}
          <div style={{ display: "flex", gap: 3, marginTop: 4, minWidth: daysInMonth * 24 }}>
            {dailyData.map(d => (
              <div key={d.day} style={{ flex: 1, minWidth: 18, textAlign: "center", fontSize: 8, color: d.isToday ? COLORS.warning : COLORS.textDim, fontWeight: d.isToday ? 700 : 400 }}>
                {d.day % 5 === 1 || d.day === 1 ? d.day : ""}
              </div>
            ))}
          </div>
        </div>
        <div style={{ display: "flex", gap: 14, marginTop: 10, fontSize: 11, color: COLORS.textDim }}>
          <span>● Punto = cita agendada</span>
          <span style={{ color: COLORS.warning }}>■ Hoy</span>
          <span style={{ color: COLORS.accent }}>■ Con ingresos</span>
        </div>
      </div>

      {/* Dos columnas: procedimientos + estado citas */}
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 24 }}>

        {/* Procedimientos más frecuentes */}
        <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 14, padding: "20px 18px" }}>
          <h3 style={{ margin: "0 0 16px", color: COLORS.text, fontSize: 15 }}>🦷 Procedimientos del mes</h3>
          {topProcs.length === 0
            ? <div style={{ color: COLORS.textDim, fontSize: 13 }}>Sin tratamientos este mes</div>
            : topProcs.map(([proc, data]) => (
              <div key={proc} style={{ marginBottom: 12 }}>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
                  <span style={{ fontSize: 12, color: COLORS.text, fontWeight: 600 }}>{proc}</span>
                  <span style={{ fontSize: 11, color: COLORS.textMuted }}>{data.count}x · {formatCLP(data.revenue)}</span>
                </div>
                <div style={{ height: 6, background: COLORS.border, borderRadius: 4, overflow: "hidden" }}>
                  <div style={{ height: "100%", width: `${Math.round(data.count / maxProcCount * 100)}%`, background: COLORS.accent, borderRadius: 4, transition: "width 0.5s" }} />
                </div>
              </div>
            ))
          }
        </div>

        {/* Estado de citas */}
        <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 14, padding: "20px 18px" }}>
          <h3 style={{ margin: "0 0 16px", color: COLORS.text, fontSize: 15 }}>📅 Estado de citas</h3>
          {totalA === 0
            ? <div style={{ color: COLORS.textDim, fontSize: 13 }}>Sin citas este mes</div>
            : (
              <>
                {/* Barra apilada */}
                <div style={{ height: 12, borderRadius: 6, overflow: "hidden", display: "flex", marginBottom: 16 }}>
                  {confirmedA > 0 && <div style={{ flex: confirmedA, background: COLORS.success }} />}
                  {pendingA   > 0 && <div style={{ flex: pendingA,   background: COLORS.warning }} />}
                  {cancelledA > 0 && <div style={{ flex: cancelledA, background: COLORS.danger  }} />}
                </div>
                {[
                  { label: "Confirmadas / Realizadas", count: confirmedA, color: COLORS.success },
                  { label: "Pendientes",               count: pendingA,   color: COLORS.warning },
                  { label: "Canceladas",               count: cancelledA, color: COLORS.danger  },
                ].map(s => (
                  <div key={s.label} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                      <div style={{ width: 10, height: 10, borderRadius: 3, background: s.color, flexShrink: 0 }} />
                      <span style={{ fontSize: 13, color: COLORS.text }}>{s.label}</span>
                    </div>
                    <div style={{ textAlign: "right" }}>
                      <span style={{ fontSize: 15, fontWeight: 700, color: COLORS.text }}>{s.count}</span>
                      <span style={{ fontSize: 11, color: COLORS.textMuted, marginLeft: 4 }}>({totalA > 0 ? Math.round(s.count / totalA * 100) : 0}%)</span>
                    </div>
                  </div>
                ))}
                <div style={{ marginTop: 8, paddingTop: 12, borderTop: `1px solid ${COLORS.border}` }}>
                  <div style={{ display: "flex", justifyContent: "space-between" }}>
                    <span style={{ fontSize: 13, color: COLORS.textMuted }}>Total citas</span>
                    <span style={{ fontWeight: 700, color: COLORS.text }}>{totalA}</span>
                  </div>
                </div>
              </>
            )
          }
        </div>
      </div>

      {/* Pago a colegas */}
      <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 14, padding: "20px 18px", marginBottom: 16 }}>
        <h3 style={{ margin: "0 0 16px", color: COLORS.text, fontSize: 15 }}>👨‍⚕️ Distribución a colegas</h3>

        {/* Mes actual */}
        <div style={{ marginBottom: 16 }}>
          <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.textMuted, textTransform: "uppercase", letterSpacing: 1, marginBottom: 10 }}>Este mes — {monthLabel}</div>
          <div style={{ display: "flex", flexDirection: "column", gap: 0, background: COLORS.bg, borderRadius: 12, overflow: "hidden", border: `1px solid ${COLORS.border}` }}>
            {[
              { label: `Endodoncia (${ENDO_COLEGA_PCT}% colega)`,    value: endoPagoM,   icon: "🦷", count: mT.filter(t => t.procedure === "Endodoncia").length + " trat." },
              { label: `Ortodoncia (% por caso)`,                    value: orthoPagoM,  icon: "🔧", count: mOrtho.length + " casos" },
              { label: `Implantología (% por caso)`,                 value: implPagoM,   icon: "⚙️", count: mImpl.length + " casos" },
            ].map((row, i) => (
              <div key={row.label} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "10px 14px", borderBottom: i < 2 ? `1px solid ${COLORS.border}` : "none" }}>
                <span style={{ color: COLORS.textMuted, fontSize: 13 }}>{row.icon} {row.label} <span style={{ color: COLORS.textDim, fontSize: 11 }}>({row.count})</span></span>
                <span style={{ fontWeight: 700, color: "#7c3aed", fontSize: 13 }}>{formatCLP(row.value)}</span>
              </div>
            ))}
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "12px 14px", background: "#f5f3ff", borderTop: `2px solid #c4b5fd` }}>
              <span style={{ fontWeight: 700, color: "#7c3aed", fontSize: 14 }}>Total pago colegas</span>
              <span style={{ fontWeight: 800, color: "#7c3aed", fontSize: 16 }}>{formatCLP(totalColegasM)}</span>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "12px 14px", background: "#f0fdf4", borderTop: `1px solid #86efac` }}>
              <span style={{ fontWeight: 700, color: COLORS.success, fontSize: 14 }}>🏥 Neto clínica</span>
              <span style={{ fontWeight: 800, color: COLORS.success, fontSize: 16 }}>{formatCLP(netClinicaM)}</span>
            </div>
          </div>
        </div>

        {/* Desglose por profesional (ortodoncia + implantología) */}
        {Object.keys(profMap).length > 0 && (
          <div>
            <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.textMuted, textTransform: "uppercase", letterSpacing: 1, marginBottom: 10 }}>Por profesional (acumulado total)</div>
            <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
              {Object.entries(profMap).sort((a, b) => b[1].pago - a[1].pago).map(([name, data]) => (
                <div key={name} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", background: COLORS.bg, borderRadius: 10, padding: "10px 14px" }}>
                  <div>
                    <div style={{ fontWeight: 700, color: COLORS.text, fontSize: 13 }}>👨‍⚕️ {name}</div>
                    <div style={{ color: COLORS.textDim, fontSize: 11 }}>{data.casos} caso{data.casos !== 1 ? "s" : ""} · {data.pct}% comisión</div>
                  </div>
                  <span style={{ fontWeight: 800, color: "#7c3aed", fontSize: 15 }}>{formatCLP(data.pago)}</span>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>

      {/* Resumen vs mes anterior */}
      <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 14, padding: "20px 18px" }}>
        <h3 style={{ margin: "0 0 16px", color: COLORS.text, fontSize: 15 }}>📈 Comparación vs mes anterior</h3>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(140px, 1fr))", gap: 12 }}>
          {[
            { label: "Ingresos cobrados", cur: revenue,      prev: prevRev,    fmt: formatCLP },
            { label: "Total facturado",   cur: billed,       prev: prevBill,   fmt: formatCLP },
            { label: "Nº citas",          cur: totalA,       prev: prevTotalA, fmt: x => x },
            { label: "Pacientes nuevos",  cur: newPatients,  prev: prevNewP,   fmt: x => x },
          ].map(({ label, cur, prev, fmt }) => {
            const d = delta(cur, prev);
            return (
              <div key={label} style={{ background: COLORS.bg, borderRadius: 10, padding: "12px 14px" }}>
                <div style={{ fontSize: 11, color: COLORS.textMuted, marginBottom: 6 }}>{label}</div>
                <div style={{ fontWeight: 800, fontSize: 18, color: COLORS.text }}>{fmt(cur)}</div>
                <div style={{ fontSize: 11, color: COLORS.textDim, marginTop: 2 }}>ant: {fmt(prev)}</div>
                {d && <div style={{ marginTop: 6, fontSize: 12, fontWeight: 700, color: d.color }}>{d.label}</div>}
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}

// ═══════════════════════════════════════════════════════
// ENDODONCIA
// ═══════════════════════════════════════════════════════
function EndodonciaView({ cases, setCases, patients }) {
  const toEndo = (r) => ({ ...r, patientId: r.patient_id, sessions: r.sessions || [] });
  const getPatient = (id) => patients.find(p => p.id === Number(id));

  const ENDO_TYPES = ["Unirradicular", "Birradicular", "Multirradicular", "Retratamiento unirradicular", "Retratamiento birradicular", "Retratamiento multirradicular"];

  const defaultForm = { patientId: "", professional: "", professional_pct: 60, date: today(), tooth: "", endo_type: "Unirradicular", total_cost: "", lab_cost: "", paid: "", status: "en proceso", notes: "" };
  const [showForm, setShowForm]   = useState(false);
  const [form, setForm]           = useState(defaultForm);
  const [patSearch, setPatSearch] = useState("");
  const [patSugg, setPatSugg]     = useState([]);
  const [detail, setDetail]       = useState(null);
  const [addSession, setAddSession] = useState(false);
  const [sessionForm, setSessionForm] = useState({ date: today(), notes: "" });
  const [payInput, setPayInput]   = useState("");
  const [editCase, setEditCase]   = useState(null);

  const handlePatSearch = (val) => {
    setPatSearch(val); setForm(f => ({ ...f, patientId: "" }));
    if (!val.trim()) { setPatSugg([]); return; }
    const q = val.toLowerCase().replace(/\./g, "").replace(/-/g, "");
    setPatSugg(patients.filter(p => p.name?.toLowerCase().includes(q) || p.rut?.replace(/\./g,"").replace(/-/g,"").toLowerCase().includes(q)).slice(0, 6));
  };

  const saveForm = async () => {
    if (!form.patientId || !form.professional) return;
    const payload = {
      patient_id: Number(form.patientId), professional: form.professional,
      professional_pct: Number(form.professional_pct) || 60,
      date: form.date, tooth: form.tooth, endo_type: form.endo_type,
      total_cost: Number(form.total_cost) || 0, lab_cost: Number(form.lab_cost) || 0,
      paid: Number(form.paid) || 0, status: form.status, notes: form.notes, sessions: [],
    };
    const { data, error } = await supabase.from("endodontics").insert([payload]).select().single();
    if (!error) { setCases(prev => [toEndo(data), ...prev]); setShowForm(false); setForm(defaultForm); setPatSearch(""); }
    else alert("Error: " + error.message);
  };

  const addSessionToCase = async (caseId) => {
    const c = cases.find(x => x.id === caseId);
    if (!c) return;
    const newSessions = [...(c.sessions || []), { date: sessionForm.date, notes: sessionForm.notes }];
    const { error } = await supabase.from("endodontics").update({ sessions: newSessions }).eq("id", caseId);
    if (!error) { setCases(prev => prev.map(x => x.id === caseId ? { ...x, sessions: newSessions } : x)); setAddSession(false); setSessionForm({ date: today(), notes: "" }); }
  };

  const deleteCase = async (id) => {
    if (!window.confirm("¿Eliminar este caso?")) return;
    await supabase.from("endodontics").delete().eq("id", id);
    setCases(prev => prev.filter(x => x.id !== id)); setDetail(null);
  };

  const saveEdit = async () => {
    if (!editCase) return;
    const payload = {
      professional: editCase.professional,
      professional_pct: Number(editCase.professional_pct) || 60,
      date: editCase.date, tooth: editCase.tooth, endo_type: editCase.endo_type,
      total_cost: Number(editCase.total_cost) || 0, lab_cost: Number(editCase.lab_cost) || 0,
      paid: Number(editCase.paid) || 0, status: editCase.status, notes: editCase.notes || "",
    };
    const { error } = await supabase.from("endodontics").update(payload).eq("id", editCase.id);
    if (!error) { setCases(prev => prev.map(x => x.id === editCase.id ? { ...x, ...payload } : x)); setEditCase(null); }
    else alert("Error: " + error.message);
  };

  const updateStatus = async (id, status) => {
    await supabase.from("endodontics").update({ status }).eq("id", id);
    setCases(prev => prev.map(x => x.id === id ? { ...x, status } : x));
  };

  const registerPay = async (c) => {
    const amount = Number(payInput) || 0; if (!amount) return;
    const newPaid = Math.min((c.paid || 0) + amount, c.total_cost);
    await supabase.from("endodontics").update({ paid: newPaid }).eq("id", c.id);
    setCases(prev => prev.map(x => x.id === c.id ? { ...x, paid: newPaid } : x)); setPayInput("");
  };

  const calcEarnings = (c) => {
    const base = (c.total_cost || 0) - (c.lab_cost || 0);
    const profEarnings  = Math.round(base * (c.professional_pct || 0) / 100);
    const clinicEarnings = base - profEarnings;
    const debt = (c.total_cost || 0) - (c.paid || 0);
    return { base, profEarnings, clinicEarnings, debt };
  };

  const statusColor = { "en proceso": COLORS.accent, completado: COLORS.success, planificado: COLORS.warning };
  const statusBg    = { "en proceso": "#eff6ff", completado: "#f0fdf4", planificado: "#fffbeb" };
  const inputStyle  = { width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" };

  const detailCase   = cases.find(c => c.id === detail);
  const enProceso    = cases.filter(c => c.status === "en proceso").length;
  const totalCobrado = cases.reduce((s, c) => s + (c.paid || 0), 0);
  const totalDeuda   = cases.filter(c => c.status === "en proceso" || c.status === "completado").reduce((s, c) => s + Math.max(0, (c.total_cost || 0) - (c.paid || 0)), 0);
  const totalProfPay = cases.reduce((s, c) => s + calcEarnings(c).profEarnings, 0);

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div>
          <h2 style={{ margin: 0, color: COLORS.text, fontSize: 20 }}>🦷 Endodoncia</h2>
          <p style={{ margin: "4px 0 0", color: COLORS.textMuted, fontSize: 13 }}>{cases.length} caso{cases.length !== 1 ? "s" : ""} registrado{cases.length !== 1 ? "s" : ""}</p>
        </div>
        <button onClick={() => setShowForm(true)} style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 10, padding: "10px 18px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>+ Nuevo caso</button>
      </div>

      {cases.length > 0 && (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))", gap: 10 }}>
          {[
            { label: "En proceso", value: enProceso,            icon: "⚡", color: COLORS.accent,  bg: "#eff6ff" },
            { label: "Cobrado",    value: formatCLP(totalCobrado), icon: "💰", color: COLORS.success, bg: "#f0fdf4" },
            { label: "Por cobrar", value: formatCLP(totalDeuda),   icon: "💸", color: COLORS.danger,  bg: "#fff1f2" },
            { label: "Pago colega (60%)", value: formatCLP(totalProfPay), icon: "👨‍⚕️", color: "#7c3aed", bg: "#f5f3ff" },
          ].map(card => (
            <div key={card.label} style={{ background: card.bg, borderRadius: 12, padding: "14px 16px" }}>
              <div style={{ fontSize: 11, color: COLORS.textMuted, marginBottom: 4 }}>{card.icon} {card.label}</div>
              <div style={{ fontWeight: 800, fontSize: 17, color: card.color }}>{card.value}</div>
            </div>
          ))}
        </div>
      )}

      {/* Lista */}
      {cases.length === 0
        ? <div style={{ textAlign: "center", color: COLORS.textDim, padding: 60, background: COLORS.card, borderRadius: 14, border: `1px solid ${COLORS.border}` }}>
            <div style={{ fontSize: 40, marginBottom: 8 }}>🦷</div>
            <div>No hay casos de endodoncia registrados</div>
          </div>
        : <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
            {cases.map(c => {
              const p = getPatient(c.patientId);
              const { debt } = calcEarnings(c);
              const showDebt = debt > 0 && (c.status === "en proceso" || c.status === "completado");
              return (
                <div key={c.id} onClick={() => setDetail(c.id)}
                  style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 12, padding: "14px 18px", cursor: "pointer", display: "flex", justifyContent: "space-between", alignItems: "center", gap: 12 }}>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontWeight: 700, fontSize: 15, color: COLORS.text }}>{p?.name || "—"}</div>
                    <div style={{ fontSize: 12, color: COLORS.textMuted, marginTop: 2 }}>
                      👨‍⚕️ {c.professional} · {c.professional_pct}% · {c.endo_type}{c.tooth ? ` · Pieza ${c.tooth}` : ""}
                    </div>
                    <div style={{ fontSize: 11, color: COLORS.textDim, marginTop: 2 }}>{formatDate(c.date)} · {(c.sessions || []).length} sesión{(c.sessions || []).length !== 1 ? "es" : ""}</div>
                  </div>
                  <div style={{ textAlign: "right", flexShrink: 0 }}>
                    <div style={{ fontWeight: 700, fontSize: 14, color: COLORS.text }}>{formatCLP(c.total_cost)}</div>
                    {showDebt && <div style={{ fontSize: 12, color: COLORS.danger }}>Debe {formatCLP(debt)}</div>}
                    <span style={{ background: statusBg[c.status] || COLORS.bg, color: statusColor[c.status] || COLORS.textMuted, borderRadius: 20, padding: "2px 10px", fontSize: 11, fontWeight: 700 }}>{c.status}</span>
                    <div style={{ display: "flex", gap: 4, marginTop: 6, justifyContent: "flex-end" }}>
                      <button onClick={e => { e.stopPropagation(); setEditCase({ ...c }); }}
                        style={{ background: COLORS.accent + "18", color: COLORS.accent, border: "none", borderRadius: 6, padding: "3px 8px", fontSize: 11, cursor: "pointer", fontWeight: 600 }}>✏️ Editar</button>
                      <button onClick={e => { e.stopPropagation(); deleteCase(c.id); }}
                        style={{ background: COLORS.danger + "18", color: COLORS.danger, border: "none", borderRadius: 6, padding: "3px 8px", fontSize: 11, cursor: "pointer", fontWeight: 600 }}>🗑</button>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
      }

      {/* MODAL DETALLE */}
      {detailCase && (() => {
        const p = getPatient(detailCase.patientId);
        const { base, profEarnings, clinicEarnings, debt } = calcEarnings(detailCase);
        return (
          <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
            <div style={{ background: COLORS.surface, borderRadius: 18, padding: 28, width: "100%", maxWidth: 560, maxHeight: "90vh", overflowY: "auto", display: "flex", flexDirection: "column", gap: 18 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <h3 style={{ margin: 0, color: COLORS.text }}>🦷 Caso Endodoncia</h3>
                <button onClick={() => { setDetail(null); setPayInput(""); }} style={{ background: "none", border: "none", fontSize: 24, cursor: "pointer", color: COLORS.textMuted }}>×</button>
              </div>

              <div style={{ background: COLORS.accent + "15", borderRadius: 10, padding: "12px 16px" }}>
                <div style={{ fontWeight: 700, color: COLORS.text, fontSize: 15 }}>{p?.name}</div>
                <div style={{ color: COLORS.textMuted, fontSize: 13 }}>👨‍⚕️ {detailCase.professional} · {detailCase.professional_pct}% comisión</div>
                <div style={{ color: COLORS.textDim, fontSize: 12, marginTop: 2 }}>
                  {detailCase.endo_type}{detailCase.tooth ? ` · Pieza ${detailCase.tooth}` : ""} · {formatDate(detailCase.date)}
                </div>
                <div style={{ marginTop: 6 }}>
                  <select value={detailCase.status} onChange={e => updateStatus(detailCase.id, e.target.value)}
                    style={{ fontSize: 12, fontWeight: 700, padding: "3px 10px", borderRadius: 20, border: "none", background: statusBg[detailCase.status] || COLORS.bg, color: statusColor[detailCase.status] || COLORS.textMuted, cursor: "pointer" }}>
                    <option value="planificado">Planificado</option>
                    <option value="en proceso">En proceso</option>
                    <option value="completado">Completado</option>
                  </select>
                </div>
              </div>

              {/* Desglose financiero */}
              <div style={{ background: COLORS.bg, borderRadius: 12, padding: "16px 18px" }}>
                <div style={{ fontWeight: 700, color: COLORS.text, marginBottom: 10, fontSize: 13 }}>💵 Desglose financiero</div>
                {[
                  { label: "Total tratamiento",               value: formatCLP(detailCase.total_cost), bold: true },
                  { label: "Laboratorio (excluido %)",        value: `– ${formatCLP(detailCase.lab_cost)}`, color: COLORS.textMuted },
                  { label: "Base para comisión",              value: formatCLP(base),          color: COLORS.accent },
                  { label: `Colega (${detailCase.professional_pct}%)`,   value: formatCLP(profEarnings),  color: "#7c3aed" },
                  { label: `Clínica (${100 - detailCase.professional_pct}%)`, value: formatCLP(clinicEarnings), color: COLORS.success },
                ].map(row => (
                  <div key={row.label} style={{ display: "flex", justifyContent: "space-between", fontSize: 13, paddingBottom: 7, marginBottom: 7, borderBottom: `1px solid ${COLORS.border}` }}>
                    <span style={{ color: COLORS.textMuted }}>{row.label}</span>
                    <span style={{ fontWeight: row.bold ? 700 : 600, color: row.color || COLORS.text }}>{row.value}</span>
                  </div>
                ))}
                <div style={{ display: "flex", justifyContent: "space-between", fontSize: 14, marginTop: 4 }}>
                  <span style={{ color: COLORS.textMuted }}>Pagado</span>
                  <span style={{ fontWeight: 700, color: COLORS.success }}>{formatCLP(detailCase.paid)}</span>
                </div>
                <div style={{ display: "flex", justifyContent: "space-between", fontSize: 14, marginTop: 4 }}>
                  <span style={{ color: COLORS.textMuted }}>Por cobrar</span>
                  <span style={{ fontWeight: 700, color: debt > 0 ? COLORS.danger : COLORS.success }}>{formatCLP(debt)}</span>
                </div>
                <div style={{ display: "flex", gap: 8, marginTop: 12 }}>
                  <input type="number" placeholder="Monto a registrar" value={payInput} onChange={e => setPayInput(e.target.value)}
                    style={{ flex: 1, padding: "7px 10px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13 }} />
                  <button onClick={() => registerPay(detailCase)}
                    style={{ background: COLORS.success, color: "#fff", border: "none", borderRadius: 8, padding: "7px 14px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>
                    + Pago
                  </button>
                </div>
              </div>

              {/* Sesiones */}
              <div>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                  <div style={{ fontWeight: 700, color: COLORS.text, fontSize: 13 }}>📋 Sesiones ({(detailCase.sessions || []).length})</div>
                  <button onClick={() => setAddSession(true)}
                    style={{ background: COLORS.accent + "18", color: COLORS.accent, border: `1px solid ${COLORS.accent}44`, borderRadius: 8, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 700 }}>
                    + Agregar sesión
                  </button>
                </div>
                {(detailCase.sessions || []).length === 0
                  ? <div style={{ color: COLORS.textDim, fontSize: 13, fontStyle: "italic" }}>Sin sesiones registradas</div>
                  : <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                      {[...(detailCase.sessions || [])].reverse().map((s, i) => (
                        <div key={i} style={{ background: COLORS.bg, borderRadius: 8, padding: "8px 12px" }}>
                          <div style={{ fontWeight: 600, color: COLORS.accent, fontSize: 12 }}>{formatDate(s.date)}</div>
                          <div style={{ color: COLORS.text, fontSize: 13, marginTop: 2 }}>{s.notes || "—"}</div>
                        </div>
                      ))}
                    </div>
                }
              </div>

              {detailCase.notes && (
                <div style={{ background: COLORS.bg, borderRadius: 8, padding: "10px 14px", fontSize: 13, color: COLORS.textMuted }}>📝 {detailCase.notes}</div>
              )}

              <button onClick={() => deleteCase(detailCase.id)}
                style={{ background: COLORS.danger + "18", color: COLORS.danger, border: `1px solid ${COLORS.danger}44`, borderRadius: 8, padding: "9px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>
                🗑 Eliminar caso
              </button>
            </div>
          </div>
        );
      })()}

      {/* MODAL EDITAR CASO */}
      {editCase && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 300, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, borderRadius: 18, padding: 28, width: "100%", maxWidth: 520, maxHeight: "90vh", overflowY: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
              <h3 style={{ margin: 0, color: COLORS.text }}>✏️ Editar caso endodoncia</h3>
              <button onClick={() => setEditCase(null)} style={{ background: "none", border: "none", fontSize: 22, cursor: "pointer", color: COLORS.textMuted }}>×</button>
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Profesional *</label>
                <input value={editCase.professional} onChange={e => setEditCase(f => ({ ...f, professional: e.target.value }))} placeholder="Nombre del endodoncista" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>% Comisión colega</label>
                <input type="number" value={editCase.professional_pct} min={0} max={100} onChange={e => setEditCase(f => ({ ...f, professional_pct: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Tipo de endodoncia</label>
                  <select value={editCase.endo_type} onChange={e => setEditCase(f => ({ ...f, endo_type: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }}>
                    {["Unirradicular","Birradicular","Multirradicular","Retratamiento unirradicular","Retratamiento birradicular","Retratamiento multirradicular"].map(t => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Pieza dental</label>
                  <input value={editCase.tooth || ""} onChange={e => setEditCase(f => ({ ...f, tooth: e.target.value }))} placeholder="Ej: 26" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
                </div>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha</label>
                <input type="date" value={editCase.date} onChange={e => setEditCase(f => ({ ...f, date: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Costo total ($)</label>
                <input type="number" value={editCase.total_cost} onChange={e => setEditCase(f => ({ ...f, total_cost: e.target.value }))} placeholder="0" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Laboratorios ($)</label>
                <input type="number" value={editCase.lab_cost} onChange={e => setEditCase(f => ({ ...f, lab_cost: e.target.value }))} placeholder="0" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Monto pagado ($)</label>
                <input type="number" value={editCase.paid} onChange={e => setEditCase(f => ({ ...f, paid: e.target.value }))} placeholder="0" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Estado</label>
                <select value={editCase.status} onChange={e => setEditCase(f => ({ ...f, status: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }}>
                  <option value="planificado">Planificado</option>
                  <option value="en proceso">En proceso</option>
                  <option value="completado">Completado</option>
                </select>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Notas</label>
                <textarea value={editCase.notes || ""} onChange={e => setEditCase(f => ({ ...f, notes: e.target.value }))} rows={2} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box", resize: "vertical" }} />
              </div>
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
              <button onClick={() => setEditCase(null)} style={{ flex: 1, background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "10px", cursor: "pointer", color: COLORS.textMuted }}>Cancelar</button>
              <button onClick={saveEdit} style={{ flex: 2, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 10, padding: "10px", fontWeight: 700, cursor: "pointer", fontSize: 14 }}>Guardar cambios</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL AGREGAR SESIÓN */}
      {addSession && detail && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 300, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, borderRadius: 16, padding: 24, width: "100%", maxWidth: 400 }}>
            <h4 style={{ margin: "0 0 16px", color: COLORS.text }}>📋 Agregar sesión</h4>
            <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha</label>
                <input type="date" value={sessionForm.date} onChange={e => setSessionForm(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Observaciones</label>
                <textarea value={sessionForm.notes} onChange={e => setSessionForm(f => ({ ...f, notes: e.target.value }))} rows={3}
                  placeholder="Procedimiento realizado, evolución..." style={{ ...inputStyle, resize: "vertical" }} />
              </div>
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 16 }}>
              <button onClick={() => setAddSession(false)} style={{ flex: 1, background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "9px", cursor: "pointer", color: COLORS.textMuted }}>Cancelar</button>
              <button onClick={() => addSessionToCase(detail)} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "9px", cursor: "pointer", fontWeight: 700 }}>Guardar</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL NUEVO CASO */}
      {showForm && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, borderRadius: 18, padding: 28, width: "100%", maxWidth: 520, maxHeight: "90vh", overflowY: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
              <h3 style={{ margin: 0, color: COLORS.text }}>🦷 Nuevo caso endodoncia</h3>
              <button onClick={() => setShowForm(false)} style={{ background: "none", border: "none", fontSize: 22, cursor: "pointer", color: COLORS.textMuted }}>×</button>
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
              {/* Paciente */}
              <div style={{ position: "relative" }}>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Paciente *</label>
                <input value={patSearch} onChange={e => handlePatSearch(e.target.value)} placeholder="Buscar paciente..." style={inputStyle} />
                {patSugg.length > 0 && (
                  <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, zIndex: 300, boxShadow: "0 8px 24px rgba(0,0,0,0.12)", marginTop: 4 }}>
                    {patSugg.map(p => (
                      <div key={p.id} onClick={() => { setPatSearch(p.name); setForm(f => ({ ...f, patientId: String(p.id) })); setPatSugg([]); }}
                        style={{ padding: "10px 14px", cursor: "pointer", display: "flex", justifyContent: "space-between", borderBottom: `1px solid ${COLORS.border}` }}
                        onMouseEnter={e => e.currentTarget.style.background = COLORS.bg}
                        onMouseLeave={e => e.currentTarget.style.background = ""}>
                        <span style={{ fontWeight: 600 }}>{p.name}</span>
                        {p.rut && <span style={{ color: COLORS.textMuted, fontSize: 12 }}>{p.rut}</span>}
                      </div>
                    ))}
                  </div>
                )}
              </div>
              {/* Profesional */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Profesional *</label>
                <input value={form.professional} onChange={e => setForm(f => ({ ...f, professional: e.target.value }))} placeholder="Nombre del endodoncista" style={inputStyle} />
              </div>
              {/* % Comisión */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>% Comisión colega</label>
                <input type="number" value={form.professional_pct} min={0} max={100} onChange={e => setForm(f => ({ ...f, professional_pct: e.target.value }))} style={inputStyle} />
              </div>
              {/* Tipo y pieza */}
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Tipo de endodoncia</label>
                  <select value={form.endo_type} onChange={e => setForm(f => ({ ...f, endo_type: e.target.value }))} style={inputStyle}>
                    {ENDO_TYPES.map(t => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Pieza dental</label>
                  <input value={form.tooth} onChange={e => setForm(f => ({ ...f, tooth: e.target.value }))} placeholder="Ej: 36" style={inputStyle} />
                </div>
              </div>
              {/* Fecha */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha</label>
                <input type="date" value={form.date} onChange={e => setForm(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
              </div>
              {/* Costos */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Costo total ($)</label>
                <input type="number" value={form.total_cost} onChange={e => setForm(f => ({ ...f, total_cost: e.target.value }))} placeholder="0" style={inputStyle} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Laboratorio ($) — excluido de comisión</label>
                <input type="number" value={form.lab_cost} onChange={e => setForm(f => ({ ...f, lab_cost: e.target.value }))} placeholder="0" style={inputStyle} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Monto pagado ($)</label>
                <input type="number" value={form.paid} onChange={e => setForm(f => ({ ...f, paid: e.target.value }))} placeholder="0" style={inputStyle} />
              </div>
              {/* Vista previa distribución */}
              {Number(form.total_cost) > 0 && (() => {
                const base  = Number(form.total_cost) - Number(form.lab_cost || 0);
                const profE = Math.round(base * Number(form.professional_pct || 0) / 100);
                return (
                  <div style={{ background: "#f0fdf4", border: "1px solid #86efac", borderRadius: 10, padding: "12px 14px" }}>
                    <div style={{ fontWeight: 700, color: COLORS.success, marginBottom: 8, fontSize: 12 }}>Vista previa distribución</div>
                    <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, marginBottom: 4 }}>
                      <span style={{ color: COLORS.textMuted }}>Base neta (sin laboratorio)</span><span style={{ fontWeight: 700 }}>{formatCLP(base)}</span>
                    </div>
                    <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, marginBottom: 4 }}>
                      <span style={{ color: "#7c3aed" }}>Colega ({form.professional_pct}%)</span><span style={{ fontWeight: 700, color: "#7c3aed" }}>{formatCLP(profE)}</span>
                    </div>
                    <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12 }}>
                      <span style={{ color: COLORS.success }}>Clínica ({100 - Number(form.professional_pct)}%)</span><span style={{ fontWeight: 700, color: COLORS.success }}>{formatCLP(base - profE)}</span>
                    </div>
                  </div>
                );
              })()}
              {/* Estado */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Estado</label>
                <select value={form.status} onChange={e => setForm(f => ({ ...f, status: e.target.value }))} style={inputStyle}>
                  <option value="planificado">Planificado</option>
                  <option value="en proceso">En proceso</option>
                  <option value="completado">Completado</option>
                </select>
              </div>
              {/* Notas */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Notas</label>
                <textarea value={form.notes} onChange={e => setForm(f => ({ ...f, notes: e.target.value }))} rows={2} style={{ ...inputStyle, resize: "vertical" }} />
              </div>
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
              <button onClick={() => setShowForm(false)} style={{ flex: 1, background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "10px", cursor: "pointer", color: COLORS.textMuted }}>Cancelar</button>
              <button onClick={saveForm} disabled={!form.patientId || !form.professional}
                style={{ flex: 2, background: !form.patientId || !form.professional ? COLORS.textDim : COLORS.accent, color: "#fff", border: "none", borderRadius: 10, padding: "10px", fontWeight: 700, cursor: "pointer", fontSize: 14 }}>
                Guardar caso
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════
// ORTODONCIA
// ═══════════════════════════════════════════════════════
function OrtodonciaView({ cases, setCases, patients, setPatients }) {
  const toOrtho = (r) => ({ ...r, patientId: r.patient_id, controls: r.controls || [], payments: r.payments || [] });
  const getPatient = (id) => patients.find(p => p.id === Number(id));

  const [showNewPatient, setShowNewPatient] = useState(false);
  const [newPatientForm, setNewPatientForm] = useState({ name: "", rut: "", phone: "", dob: "" });

  const createPatient = async () => {
    if (!newPatientForm.name.trim()) return;
    const { data, error } = await supabase.from("patients").insert([{
      name: newPatientForm.name, rut: newPatientForm.rut, phone: newPatientForm.phone,
      dob: newPatientForm.dob || null, origin: "orthodontics",
    }]).select().single();
    if (!error) {
      setPatients(prev => [...prev, data]);
      setForm(f => ({ ...f, patientId: String(data.id) }));
      setPatSearch(data.name);
      setPatSugg([]);
      setShowNewPatient(false);
      setNewPatientForm({ name: "", rut: "", phone: "", dob: "" });
    } else alert("Error creando paciente: " + error.message);
  };

  const ORTHO_ITEMS = [
    { value: "inst_superior", label: "Instalación Superior",  icon: "⬆️" },
    { value: "inst_inferior", label: "Instalación Inferior",  icon: "⬇️" },
    { value: "control",       label: "Control",               icon: "🔧" },
    { value: "bracket",       label: "Reposición de bracket", icon: "🔩" },
    { value: "retiro",        label: "Retiro de brackets",    icon: "✅" },
  ];
  const PAYMENT_TYPES = ORTHO_ITEMS; // alias para el sistema de cobros

  const defaultForm = { patientId: "", professional: "", professional_pct: 40, diagnosis_date: today(), start_date: today(), inst_superior_date: "", inst_inferior_date: "", control_price: "", estimated_end: "", total_cost: "", lab_cost: "", bracket_cost: "", paid: "", status: "activo", notes: "" };
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState(defaultForm);
  const [patSearch, setPatSearch] = useState("");
  const [patSugg, setPatSugg] = useState([]);
  const [detail, setDetail] = useState(null);
  const [addControl, setAddControl] = useState(false);
  const [controlForm, setControlForm] = useState({ date: today(), type: "control", control_fee: "", bracket_fee: "", tooth: "", notes: "" });
  const [addPayment, setAddPayment] = useState(false);
  const [paymentForm, setPaymentForm] = useState({ date: today(), type: "inst_superior", amount: "", notes: "" });
  const [editCase, setEditCase] = useState(null);

  const handlePatSearch = (val) => {
    setPatSearch(val); setForm(f => ({ ...f, patientId: "" }));
    if (!val.trim()) { setPatSugg([]); return; }
    const q = val.toLowerCase().replace(/\./g, "").replace(/-/g, "");
    setPatSugg(patients.filter(p => p.name?.toLowerCase().includes(q) || p.rut?.replace(/\./g,"").replace(/-/g,"").toLowerCase().includes(q)).slice(0, 6));
  };

  const saveForm = async () => {
    if (!form.patientId) return;
    const payload = {
      patient_id: Number(form.patientId), professional: form.professional,
      professional_pct: Number(form.professional_pct) || 0,
      diagnosis_date: form.diagnosis_date || null,
      start_date: form.start_date,
      inst_superior_date: form.inst_superior_date || null,
      inst_inferior_date: form.inst_inferior_date || null,
      control_price: Number(form.control_price) || 0,
      estimated_end: form.estimated_end || null,
      total_cost: Number(form.total_cost) || 0, lab_cost: Number(form.lab_cost) || 0,
      bracket_cost: Number(form.bracket_cost) || 0, paid: Number(form.paid) || 0,
      status: form.status, notes: form.notes, controls: [], payments: [],
    };
    const { data, error } = await supabase.from("orthodontics").insert([payload]).select().single();
    if (!error) { setCases(prev => [toOrtho(data), ...prev]); setShowForm(false); setForm(defaultForm); setPatSearch(""); }
    else alert("Error: " + error.message);
  };

  const addControlToCase = async (caseId) => {
    const c = cases.find(x => x.id === caseId);
    if (!c) return;
    const controlFee   = Number(controlForm.control_fee) || 0;
    const bracketFee   = Number(controlForm.bracket_fee) || 0;
    const newControl   = { date: controlForm.date, type: controlForm.type, control_fee: controlFee, bracket_fee: bracketFee, tooth: controlForm.tooth, notes: controlForm.notes };
    const newControls  = [...(c.controls || []), newControl];
    // auto-register payments
    const newPayments  = [...(c.payments || [])];
    if (controlFee > 0)  newPayments.push({ date: controlForm.date, type: "control",  amount: controlFee,  notes: controlForm.notes });
    if (bracketFee > 0)  newPayments.push({ date: controlForm.date, type: "bracket",  amount: bracketFee,  notes: controlForm.tooth ? `Diente ${controlForm.tooth}` : "" });
    const newPaid = newPayments.reduce((s, p) => s + (p.amount || 0), 0);
    const { error } = await supabase.from("orthodontics").update({ controls: newControls, payments: newPayments, paid: newPaid }).eq("id", caseId);
    if (!error) {
      setCases(prev => prev.map(x => x.id === caseId ? { ...x, controls: newControls, payments: newPayments, paid: newPaid } : x));
      setAddControl(false);
      setControlForm({ date: today(), type: "control", control_fee: "", bracket_fee: "", tooth: "", notes: "" });
    }
  };

  const deleteCase = async (id) => {
    if (!window.confirm("¿Eliminar este caso?")) return;
    await supabase.from("orthodontics").delete().eq("id", id);
    setCases(prev => prev.filter(x => x.id !== id)); setDetail(null);
  };

  const saveEdit = async () => {
    if (!editCase) return;
    const payload = {
      professional: editCase.professional,
      professional_pct: Number(editCase.professional_pct) || 0,
      start_date: editCase.start_date,
      inst_superior_date: editCase.inst_superior_date || null,
      inst_inferior_date: editCase.inst_inferior_date || null,
      control_price: Number(editCase.control_price) || 0,
      estimated_end: editCase.estimated_end || null,
      total_cost: Number(editCase.total_cost) || 0, lab_cost: Number(editCase.lab_cost) || 0,
      bracket_cost: Number(editCase.bracket_cost) || 0, paid: Number(editCase.paid) || 0,
      status: editCase.status, notes: editCase.notes || "",
    };
    const { error } = await supabase.from("orthodontics").update(payload).eq("id", editCase.id);
    if (!error) { setCases(prev => prev.map(x => x.id === editCase.id ? { ...x, ...payload } : x)); setEditCase(null); }
    else alert("Error: " + error.message);
  };

  const updateStatus = async (id, status) => {
    await supabase.from("orthodontics").update({ status }).eq("id", id);
    setCases(prev => prev.map(x => x.id === id ? { ...x, status } : x));
  };

  const addPaymentToCase = async (caseId) => {
    const amount = Number(paymentForm.amount) || 0;
    if (!amount) return;
    const c = cases.find(x => x.id === caseId);
    if (!c) return;
    const newPayment = { date: paymentForm.date, type: paymentForm.type, amount, notes: paymentForm.notes };
    const newPayments = [...(c.payments || []), newPayment];
    const newPaid = newPayments.reduce((s, p) => s + (p.amount || 0), 0);
    const { error } = await supabase.from("orthodontics").update({ payments: newPayments, paid: newPaid }).eq("id", caseId);
    if (!error) {
      setCases(prev => prev.map(x => x.id === caseId ? { ...x, payments: newPayments, paid: newPaid } : x));
      setAddPayment(false);
      setPaymentForm({ date: today(), type: "instalacion", amount: "", notes: "" });
    } else alert("Error: " + error.message);
  };

  const calcEarnings = (c) => {
    const base = (c.total_cost || 0) - (c.lab_cost || 0) - (c.bracket_cost || 0);
    const profEarnings = Math.round(base * (c.professional_pct || 0) / 100);
    const clinicEarnings = base - profEarnings;
    const debt = (c.total_cost || 0) - (c.paid || 0);
    return { base, profEarnings, clinicEarnings, debt };
  };

  const statusColor = { activo: COLORS.accent, completado: COLORS.success, abandonado: COLORS.textMuted };
  const statusBg    = { activo: "#eff6ff", completado: "#f0fdf4", abandonado: COLORS.bg };
  const inputStyle  = { width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" };

  const detailCase = cases.find(c => c.id === detail);

  const totalActivos   = cases.filter(c => c.status === "activo").length;
  const totalCobrado   = cases.reduce((s, c) => s + (c.paid || 0), 0);
  const totalDeuda     = cases.filter(c => c.status === "activo" || c.status === "completado").reduce((s, c) => s + Math.max(0, (c.total_cost || 0) - (c.paid || 0)), 0);
  const totalProfPay   = cases.reduce((s, c) => s + calcEarnings(c).profEarnings, 0);

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div>
          <h2 style={{ margin: 0, color: COLORS.text, fontSize: 20 }}>🦷 Ortodoncia</h2>
          <p style={{ margin: "4px 0 0", color: COLORS.textMuted, fontSize: 13 }}>{cases.length} caso{cases.length !== 1 ? "s" : ""} registrado{cases.length !== 1 ? "s" : ""}</p>
        </div>
        <button onClick={() => setShowForm(true)} style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 10, padding: "10px 18px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>+ Nuevo caso</button>
      </div>

      {cases.length > 0 && (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))", gap: 10 }}>
          {[
            { label: "Casos activos", value: totalActivos, icon: "⚡", color: COLORS.accent, bg: "#eff6ff" },
            { label: "Cobrado", value: formatCLP(totalCobrado), icon: "💰", color: COLORS.success, bg: "#f0fdf4" },
            { label: "Por cobrar", value: formatCLP(totalDeuda), icon: "💸", color: COLORS.danger, bg: "#fff1f2" },
            { label: "Pago profesionales", value: formatCLP(totalProfPay), icon: "👨‍⚕️", color: "#7c3aed", bg: "#f5f3ff" },
          ].map(card => (
            <div key={card.label} style={{ background: card.bg, borderRadius: 12, padding: "14px 16px" }}>
              <div style={{ fontSize: 11, color: COLORS.textMuted, marginBottom: 4 }}>{card.icon} {card.label}</div>
              <div style={{ fontWeight: 800, fontSize: 17, color: card.color }}>{card.value}</div>
            </div>
          ))}
        </div>
      )}

      {cases.length === 0
        ? <div style={{ textAlign: "center", color: COLORS.textDim, padding: 60, background: COLORS.card, borderRadius: 14, border: `1px solid ${COLORS.border}` }}>
            <div style={{ fontSize: 40, marginBottom: 8 }}>🦷</div>
            <div>No hay casos de ortodoncia registrados</div>
          </div>
        : <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
            {cases.map(c => {
              const p = getPatient(c.patientId);
              const { profEarnings, clinicEarnings, debt } = calcEarnings(c);
              const showDebt = debt > 0 && (c.status === "activo" || c.status === "completado");
              return (
                <div key={c.id} onClick={() => setDetail(c.id)}
                  style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 12, padding: "14px 18px", cursor: "pointer", display: "flex", justifyContent: "space-between", alignItems: "center", gap: 12 }}>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontWeight: 700, fontSize: 15, color: COLORS.text }}>{p?.name || "—"}</div>
                    <div style={{ fontSize: 12, color: COLORS.textMuted, marginTop: 2 }}>👨‍⚕️ {c.professional} · {c.professional_pct}% comisión</div>
                    <div style={{ fontSize: 11, color: COLORS.textDim, marginTop: 2 }}>Moldes: {formatDate(c.start_date)}{c.estimated_end ? ` · Fin est.: ${formatDate(c.estimated_end)}` : ""}</div>
                  </div>
                  <div style={{ textAlign: "right", flexShrink: 0 }}>
                    <div style={{ fontWeight: 700, fontSize: 14, color: COLORS.text }}>{formatCLP(c.total_cost)}</div>
                    {showDebt && <div style={{ fontSize: 12, color: COLORS.danger }}>Debe {formatCLP(debt)}</div>}
                    <span style={{ background: statusBg[c.status] || COLORS.bg, color: statusColor[c.status] || COLORS.textMuted, borderRadius: 20, padding: "2px 10px", fontSize: 11, fontWeight: 700 }}>{c.status}</span>
                    <div style={{ display: "flex", gap: 4, marginTop: 6, justifyContent: "flex-end" }}>
                      <button onClick={e => { e.stopPropagation(); setEditCase({ ...c }); }}
                        style={{ background: COLORS.accent + "18", color: COLORS.accent, border: "none", borderRadius: 6, padding: "3px 8px", fontSize: 11, cursor: "pointer", fontWeight: 600 }}>✏️ Editar</button>
                      <button onClick={e => { e.stopPropagation(); deleteCase(c.id); }}
                        style={{ background: COLORS.danger + "18", color: COLORS.danger, border: "none", borderRadius: 6, padding: "3px 8px", fontSize: 11, cursor: "pointer", fontWeight: 600 }}>🗑</button>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
      }

      {/* MODAL DETALLE */}
      {detailCase && (() => {
        const p = getPatient(detailCase.patientId);
        const { base, profEarnings, clinicEarnings, debt } = calcEarnings(detailCase);
        return (
          <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
            <div style={{ background: COLORS.surface, borderRadius: 18, padding: 28, width: "100%", maxWidth: 560, maxHeight: "90vh", overflowY: "auto", display: "flex", flexDirection: "column", gap: 18 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <h3 style={{ margin: 0, color: COLORS.text }}>🦷 Caso Ortodoncia</h3>
                <button onClick={() => setDetail(null)} style={{ background: "none", border: "none", fontSize: 24, cursor: "pointer", color: COLORS.textMuted }}>×</button>
              </div>

              <div style={{ background: COLORS.accent + "15", borderRadius: 10, padding: "12px 16px" }}>
                <div style={{ fontWeight: 700, color: COLORS.text, fontSize: 15 }}>{p?.name}</div>
                <div style={{ color: COLORS.textMuted, fontSize: 13 }}>👨‍⚕️ {detailCase.professional} · {detailCase.professional_pct}% comisión</div>
                <div style={{ color: COLORS.textDim, fontSize: 12, marginTop: 4, display: "flex", flexDirection: "column", gap: 2 }}>
                  <span>📅 Moldes: {formatDate(detailCase.start_date)}{detailCase.estimated_end ? ` · Fin est.: ${formatDate(detailCase.estimated_end)}` : ""}</span>
                  {(detailCase.inst_superior_date || detailCase.inst_inferior_date) && (
                    <span>⬆️ Sup: {detailCase.inst_superior_date ? formatDate(detailCase.inst_superior_date) : "—"} · ⬇️ Inf: {detailCase.inst_inferior_date ? formatDate(detailCase.inst_inferior_date) : "—"}</span>
                  )}
                  {detailCase.control_price > 0 && <span>💰 Precio por control: {formatCLP(detailCase.control_price)}</span>}
                </div>
                <div style={{ marginTop: 6 }}>
                  <select value={detailCase.status} onChange={e => updateStatus(detailCase.id, e.target.value)}
                    style={{ fontSize: 12, fontWeight: 700, padding: "3px 10px", borderRadius: 20, border: "none", background: statusBg[detailCase.status] || COLORS.bg, color: statusColor[detailCase.status] || COLORS.textMuted, cursor: "pointer" }}>
                    <option value="activo">Activo</option>
                    <option value="completado">Completado</option>
                    <option value="abandonado">Abandonado</option>
                  </select>
                </div>
              </div>

              {/* Desglose financiero */}
              <div style={{ background: COLORS.bg, borderRadius: 12, padding: "16px 18px" }}>
                <div style={{ fontWeight: 700, color: COLORS.text, marginBottom: 10, fontSize: 13 }}>💵 Desglose financiero</div>
                {[
                  { label: "Total tratamiento", value: formatCLP(detailCase.total_cost), bold: true },
                  { label: "Laboratorios (excluido %)", value: `– ${formatCLP(detailCase.lab_cost)}`, color: COLORS.textMuted },
                  { label: "Reposición brackets (excluido %)", value: `– ${formatCLP(detailCase.bracket_cost)}`, color: COLORS.textMuted },
                  { label: "Base para comisión", value: formatCLP(base), color: COLORS.accent, separator: true },
                  { label: `Profesional (${detailCase.professional_pct}%)`, value: formatCLP(profEarnings), color: "#7c3aed" },
                  { label: `Clínica (${100 - detailCase.professional_pct}%)`, value: formatCLP(clinicEarnings), color: COLORS.success },
                ].map(row => (
                  <div key={row.label} style={{ display: "flex", justifyContent: "space-between", fontSize: 13, paddingBottom: 7, marginBottom: 7, borderBottom: `1px solid ${COLORS.border}` }}>
                    <span style={{ color: COLORS.textMuted }}>{row.label}</span>
                    <span style={{ fontWeight: row.bold ? 700 : 600, color: row.color || COLORS.text }}>{row.value}</span>
                  </div>
                ))}
                {/* Resumen pagos por tipo */}
                {(detailCase.payments || []).length > 0 && (() => {
                  const byType = PAYMENT_TYPES.map(pt => ({
                    ...pt,
                    total: (detailCase.payments || []).filter(p => p.type === pt.value).reduce((s, p) => s + (p.amount || 0), 0),
                  })).filter(pt => pt.total > 0);
                  return (
                    <div style={{ marginTop: 8, display: "flex", flexDirection: "column", gap: 4 }}>
                      {byType.map(pt => (
                        <div key={pt.value} style={{ display: "flex", justifyContent: "space-between", fontSize: 12 }}>
                          <span style={{ color: COLORS.textMuted }}>{pt.icon} {pt.label}</span>
                          <span style={{ fontWeight: 600, color: COLORS.success }}>{formatCLP(pt.total)}</span>
                        </div>
                      ))}
                    </div>
                  );
                })()}
                <div style={{ display: "flex", justifyContent: "space-between", fontSize: 14, marginTop: 8, paddingTop: 8, borderTop: `1px solid ${COLORS.border}` }}>
                  <span style={{ color: COLORS.textMuted }}>Total pagado</span>
                  <span style={{ fontWeight: 700, color: COLORS.success }}>{formatCLP(detailCase.paid)}</span>
                </div>
                <div style={{ display: "flex", justifyContent: "space-between", fontSize: 14, marginTop: 4 }}>
                  <span style={{ color: COLORS.textMuted }}>Por cobrar</span>
                  <span style={{ fontWeight: 700, color: debt > 0 ? COLORS.danger : COLORS.success }}>{formatCLP(debt)}</span>
                </div>
                <button onClick={() => setAddPayment(true)}
                  style={{ marginTop: 12, width: "100%", background: COLORS.success, color: "#fff", border: "none", borderRadius: 8, padding: "9px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>
                  💳 Registrar pago
                </button>
              </div>

              {/* Historial de pagos */}
              {(detailCase.payments || []).length > 0 && (
                <div>
                  <div style={{ fontWeight: 700, color: COLORS.text, fontSize: 13, marginBottom: 8 }}>💳 Historial de cobros ({(detailCase.payments || []).length})</div>
                  <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                    {[...(detailCase.payments || [])].reverse().map((pmt, i) => {
                      const pt = PAYMENT_TYPES.find(x => x.value === pmt.type) || { icon: "💰", label: pmt.type };
                      return (
                        <div key={i} style={{ background: COLORS.bg, borderRadius: 8, padding: "8px 12px", display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
                          <div>
                            <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.accent }}>{pt.icon} {pt.label}</div>
                            <div style={{ fontSize: 11, color: COLORS.textDim, marginTop: 1 }}>{formatDate(pmt.date)}{pmt.notes ? ` · ${pmt.notes}` : ""}</div>
                          </div>
                          <span style={{ fontWeight: 700, color: COLORS.success, fontSize: 13 }}>{formatCLP(pmt.amount)}</span>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}

              {/* Controles */}
              <div>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                  <div style={{ fontWeight: 700, color: COLORS.text, fontSize: 13 }}>📋 Atenciones ({(detailCase.controls || []).length})</div>
                  <button onClick={() => setAddControl(true)}
                    style={{ background: COLORS.accent + "18", color: COLORS.accent, border: `1px solid ${COLORS.accent}44`, borderRadius: 8, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 700 }}>
                    + Agregar
                  </button>
                </div>
                {(detailCase.controls || []).length === 0
                  ? <div style={{ color: COLORS.textDim, fontSize: 13, fontStyle: "italic" }}>Sin atenciones registradas</div>
                  : <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                      {[...(detailCase.controls || [])].reverse().map((ctrl, i) => {
                        const item = ORTHO_ITEMS.find(x => x.value === ctrl.type) || { icon: "📋", label: ctrl.type || "Control" };
                        return (
                          <div key={i} style={{ background: COLORS.bg, borderRadius: 8, padding: "9px 12px" }}>
                            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                              <span style={{ fontWeight: 700, color: COLORS.accent, fontSize: 12 }}>{item.icon} {item.label}</span>
                              <span style={{ fontSize: 11, color: COLORS.textDim }}>{formatDate(ctrl.date)}</span>
                            </div>
                            <div style={{ display: "flex", gap: 12, marginTop: 4, flexWrap: "wrap" }}>
                              {ctrl.control_fee > 0 && <span style={{ fontSize: 11, color: COLORS.success, fontWeight: 600 }}>💰 {formatCLP(ctrl.control_fee)}</span>}
                              {ctrl.bracket_fee > 0 && <span style={{ fontSize: 11, color: "#7c3aed", fontWeight: 600 }}>🔩 Bracket {formatCLP(ctrl.bracket_fee)}{ctrl.tooth ? ` · Diente ${ctrl.tooth}` : ""}</span>}
                            </div>
                            {ctrl.notes && <div style={{ color: COLORS.text, fontSize: 12, marginTop: 3 }}>{ctrl.notes}</div>}
                          </div>
                        );
                      })}
                    </div>
                }
              </div>

              {detailCase.notes && (
                <div style={{ background: COLORS.bg, borderRadius: 8, padding: "10px 14px", fontSize: 13, color: COLORS.textMuted }}>📝 {detailCase.notes}</div>
              )}

              <button onClick={() => deleteCase(detailCase.id)}
                style={{ background: COLORS.danger + "18", color: COLORS.danger, border: `1px solid ${COLORS.danger}44`, borderRadius: 8, padding: "9px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>
                🗑 Eliminar caso
              </button>
            </div>
          </div>
        );
      })()}

      {/* MODAL REGISTRAR PAGO */}
      {addPayment && detail && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 300, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, borderRadius: 16, padding: 24, width: "100%", maxWidth: 420 }}>
            <h4 style={{ margin: "0 0 16px", color: COLORS.text }}>💳 Registrar cobro</h4>
            <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Tipo de cobro</label>
                <select value={paymentForm.type} onChange={e => setPaymentForm(f => ({ ...f, type: e.target.value }))}
                  style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }}>
                  {PAYMENT_TYPES.map(pt => <option key={pt.value} value={pt.value}>{pt.icon} {pt.label}</option>)}
                </select>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha</label>
                <input type="date" value={paymentForm.date} onChange={e => setPaymentForm(f => ({ ...f, date: e.target.value }))}
                  style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Monto ($)</label>
                <input type="number" value={paymentForm.amount} onChange={e => setPaymentForm(f => ({ ...f, amount: e.target.value }))} placeholder="0"
                  style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Observaciones (opcional)</label>
                <input value={paymentForm.notes} onChange={e => setPaymentForm(f => ({ ...f, notes: e.target.value }))} placeholder="Notas del cobro..."
                  style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 16 }}>
              <button onClick={() => { setAddPayment(false); setPaymentForm({ date: today(), type: "instalacion", amount: "", notes: "" }); }}
                style={{ flex: 1, background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "9px", cursor: "pointer", color: COLORS.textMuted }}>Cancelar</button>
              <button onClick={() => addPaymentToCase(detail)} disabled={!paymentForm.amount}
                style={{ flex: 2, background: !paymentForm.amount ? COLORS.textDim : COLORS.success, color: "#fff", border: "none", borderRadius: 8, padding: "9px", cursor: "pointer", fontWeight: 700 }}>Registrar cobro</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL EDITAR CASO */}
      {editCase && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 300, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, borderRadius: 18, padding: 28, width: "100%", maxWidth: 520, maxHeight: "90vh", overflowY: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
              <h3 style={{ margin: 0, color: COLORS.text }}>✏️ Editar caso ortodoncia</h3>
              <button onClick={() => setEditCase(null)} style={{ background: "none", border: "none", fontSize: 22, cursor: "pointer", color: COLORS.textMuted }}>×</button>
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Profesional *</label>
                <input value={editCase.professional} onChange={e => setEditCase(f => ({ ...f, professional: e.target.value }))} placeholder="Nombre del ortodoncista" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>% Comisión profesional</label>
                <input type="number" value={editCase.professional_pct} min={0} max={100} onChange={e => setEditCase(f => ({ ...f, professional_pct: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha moldes</label>
                  <input type="date" value={editCase.start_date} onChange={e => setEditCase(f => ({ ...f, start_date: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha instalación superior</label>
                  <input type="date" value={editCase.inst_superior_date || ""} onChange={e => setEditCase(f => ({ ...f, inst_superior_date: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
                </div>
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha instalación inferior</label>
                  <input type="date" value={editCase.inst_inferior_date || ""} onChange={e => setEditCase(f => ({ ...f, inst_inferior_date: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Precio por control ($)</label>
                  <input type="number" value={editCase.control_price || ""} onChange={e => setEditCase(f => ({ ...f, control_price: e.target.value }))} placeholder="0" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
                </div>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fin estimado</label>
                <input type="date" value={editCase.estimated_end || ""} onChange={e => setEditCase(f => ({ ...f, estimated_end: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Costo total ($)</label>
                <input type="number" value={editCase.total_cost} onChange={e => setEditCase(f => ({ ...f, total_cost: e.target.value }))} placeholder="0" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Laboratorios ($)</label>
                  <input type="number" value={editCase.lab_cost} onChange={e => setEditCase(f => ({ ...f, lab_cost: e.target.value }))} placeholder="0" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Reposición brackets ($)</label>
                  <input type="number" value={editCase.bracket_cost} onChange={e => setEditCase(f => ({ ...f, bracket_cost: e.target.value }))} placeholder="0" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
                </div>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Monto pagado ($)</label>
                <input type="number" value={editCase.paid} onChange={e => setEditCase(f => ({ ...f, paid: e.target.value }))} placeholder="0" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Estado</label>
                <select value={editCase.status} onChange={e => setEditCase(f => ({ ...f, status: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }}>
                  <option value="activo">Activo</option>
                  <option value="completado">Completado</option>
                  <option value="abandonado">Abandonado</option>
                </select>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Notas</label>
                <textarea value={editCase.notes || ""} onChange={e => setEditCase(f => ({ ...f, notes: e.target.value }))} rows={2} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box", resize: "vertical" }} />
              </div>
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
              <button onClick={() => setEditCase(null)} style={{ flex: 1, background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "10px", cursor: "pointer", color: COLORS.textMuted }}>Cancelar</button>
              <button onClick={saveEdit} style={{ flex: 2, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 10, padding: "10px", fontWeight: 700, cursor: "pointer", fontSize: 14 }}>Guardar cambios</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL AGREGAR CONTROL */}
      {addControl && detail && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 300, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, borderRadius: 16, padding: 24, width: "100%", maxWidth: 440 }}>
            <h4 style={{ margin: "0 0 16px", color: COLORS.text }}>📋 Registrar control</h4>
            <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Tipo de atención</label>
                  <select value={controlForm.type} onChange={e => setControlForm(f => ({ ...f, type: e.target.value }))} style={inputStyle}>
                    {ORTHO_ITEMS.map(it => <option key={it.value} value={it.value}>{it.icon} {it.label}</option>)}
                  </select>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha</label>
                  <input type="date" value={controlForm.date} onChange={e => setControlForm(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
                </div>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>💰 Valor del control ($)</label>
                <input type="number" value={controlForm.control_fee} onChange={e => setControlForm(f => ({ ...f, control_fee: e.target.value }))}
                  placeholder={detailCase?.control_price > 0 ? `Precio fijo: $ ${Number(detailCase.control_price).toLocaleString("es-CL")}` : "0"} style={inputStyle} />
              </div>
              <div style={{ background: COLORS.bg, borderRadius: 10, padding: "12px 14px", display: "flex", flexDirection: "column", gap: 10 }}>
                <div style={{ fontWeight: 700, color: COLORS.textMuted, fontSize: 12 }}>🔩 Reposición de bracket <span style={{ fontWeight: 400 }}>(opcional)</span></div>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
                  <div>
                    <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Valor reposición ($)</label>
                    <input type="number" value={controlForm.bracket_fee} onChange={e => setControlForm(f => ({ ...f, bracket_fee: e.target.value }))}
                      placeholder="0" style={inputStyle} />
                  </div>
                  <div>
                    <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>N° diente</label>
                    <input value={controlForm.tooth} onChange={e => setControlForm(f => ({ ...f, tooth: e.target.value }))}
                      placeholder="Ej: 14" style={inputStyle} />
                  </div>
                </div>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Observaciones</label>
                <textarea value={controlForm.notes} onChange={e => setControlForm(f => ({ ...f, notes: e.target.value }))} rows={2}
                  placeholder="Ajustes, evolución..." style={{ ...inputStyle, resize: "vertical" }} />
              </div>
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 16 }}>
              <button onClick={() => setAddControl(false)} style={{ flex: 1, background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "9px", cursor: "pointer", color: COLORS.textMuted }}>Cancelar</button>
              <button onClick={() => addControlToCase(detail)} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "9px", cursor: "pointer", fontWeight: 700 }}>Guardar</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL NUEVO CASO */}
      {showForm && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, borderRadius: 18, padding: 28, width: "100%", maxWidth: 520, maxHeight: "90vh", overflowY: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
              <h3 style={{ margin: 0, color: COLORS.text }}>🦷 Nuevo caso ortodoncia</h3>
              <button onClick={() => setShowForm(false)} style={{ background: "none", border: "none", fontSize: 22, cursor: "pointer", color: COLORS.textMuted }}>×</button>
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
              <div style={{ position: "relative" }}>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Paciente *</label>
                <input value={patSearch} onChange={e => handlePatSearch(e.target.value)} placeholder="Buscar paciente..." style={inputStyle} />
                {patSugg.length > 0 && (
                  <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, zIndex: 300, boxShadow: "0 8px 24px rgba(0,0,0,0.12)", marginTop: 4 }}>
                    {patSugg.map(p => (
                      <div key={p.id} onClick={() => { setPatSearch(p.name); setForm(f => ({ ...f, patientId: String(p.id) })); setPatSugg([]); }}
                        style={{ padding: "10px 14px", cursor: "pointer", display: "flex", justifyContent: "space-between", borderBottom: `1px solid ${COLORS.border}` }}
                        onMouseEnter={e => e.currentTarget.style.background = COLORS.bg}
                        onMouseLeave={e => e.currentTarget.style.background = ""}>
                        <span style={{ fontWeight: 600 }}>{p.name}</span>
                        {p.rut && <span style={{ color: COLORS.textMuted, fontSize: 12 }}>{p.rut}</span>}
                      </div>
                    ))}
                  </div>
                )}
                <button type="button" onClick={() => setShowNewPatient(s => !s)}
                  style={{ background: "none", border: "none", color: COLORS.accent, fontSize: 12, fontWeight: 600, cursor: "pointer", padding: "6px 0 0" }}>
                  {showNewPatient ? "× Cancelar" : "+ Crear paciente nuevo"}
                </button>
                {showNewPatient && (
                  <div style={{ background: COLORS.bg, borderRadius: 10, padding: 12, marginTop: 8, display: "flex", flexDirection: "column", gap: 8 }}>
                    <input value={newPatientForm.name} onChange={e => setNewPatientForm(f => ({ ...f, name: e.target.value }))} placeholder="Nombre completo *" style={inputStyle} />
                    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
                      <input value={newPatientForm.rut} onChange={e => setNewPatientForm(f => ({ ...f, rut: e.target.value }))} placeholder="RUT" style={inputStyle} />
                      <input value={newPatientForm.phone} onChange={e => setNewPatientForm(f => ({ ...f, phone: e.target.value }))} placeholder="Teléfono" style={inputStyle} />
                    </div>
                    <input type="date" value={newPatientForm.dob} onChange={e => setNewPatientForm(f => ({ ...f, dob: e.target.value }))} style={inputStyle} />
                    <button type="button" onClick={createPatient} disabled={!newPatientForm.name.trim()}
                      style={{ background: !newPatientForm.name.trim() ? COLORS.textDim : COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "9px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>
                      Guardar paciente
                    </button>
                  </div>
                )}
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha moldes</label>
                  <input type="date" value={form.start_date} onChange={e => setForm(f => ({ ...f, start_date: e.target.value }))} style={inputStyle} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha instalación superior</label>
                  <input type="date" value={form.inst_superior_date} onChange={e => setForm(f => ({ ...f, inst_superior_date: e.target.value }))} style={inputStyle} />
                </div>
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha instalación inferior</label>
                  <input type="date" value={form.inst_inferior_date} onChange={e => setForm(f => ({ ...f, inst_inferior_date: e.target.value }))} style={inputStyle} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Precio por control ($)</label>
                  <input type="number" value={form.control_price} onChange={e => setForm(f => ({ ...f, control_price: e.target.value }))} placeholder="0" style={inputStyle} />
                </div>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Costo total tratamiento ($)</label>
                <input type="number" value={form.total_cost} onChange={e => setForm(f => ({ ...f, total_cost: e.target.value }))} placeholder="0" style={inputStyle} />
              </div>
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
              <button onClick={() => setShowForm(false)} style={{ flex: 1, background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "10px", cursor: "pointer", color: COLORS.textMuted }}>Cancelar</button>
              <button onClick={saveForm} disabled={!form.patientId}
                style={{ flex: 2, background: !form.patientId ? COLORS.textDim : COLORS.accent, color: "#fff", border: "none", borderRadius: 10, padding: "10px", fontWeight: 700, cursor: "pointer", fontSize: 14 }}>
                Guardar caso
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════
// IMPLANTOLOGÍA
// ═══════════════════════════════════════════════════════
function ImplantologiaView({ cases, setCases, patients }) {
  const toImpl = (r) => ({ ...r, patientId: r.patient_id, phases: r.phases || [] });
  const getPatient = (id) => patients.find(p => p.id === Number(id));

  const IMPLANT_TYPES = ["Implante unitario", "Implante múltiple", "All-on-4", "All-on-6", "Implante cigomático", "Mini-implante", "Implante post-extracción", "Otro"];

  const defaultForm = { patientId: "", professional: "", professional_pct: 40, date: today(), implant_type: "Implante unitario", tooth: "", total_cost: "", lab_cost: "", paid: "", status: "planificado", notes: "" };
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState(defaultForm);
  const [patSearch, setPatSearch] = useState("");
  const [patSugg, setPatSugg] = useState([]);
  const [detail, setDetail] = useState(null);
  const [addPhase, setAddPhase] = useState(false);
  const [phaseForm, setPhaseForm] = useState({ date: today(), name: "Cirugía de implante", notes: "" });
  const [payInput, setPayInput] = useState("");
  const [editCase, setEditCase] = useState(null);

  const PHASE_NAMES = ["Evaluación y planificación", "Cirugía de implante", "Período de oseointegración", "Instalación de cicatrizal", "Toma de impresión", "Instalación de corona", "Control post-operatorio"];

  const handlePatSearch = (val) => {
    setPatSearch(val); setForm(f => ({ ...f, patientId: "" }));
    if (!val.trim()) { setPatSugg([]); return; }
    const q = val.toLowerCase().replace(/\./g, "").replace(/-/g, "");
    setPatSugg(patients.filter(p => p.name?.toLowerCase().includes(q) || p.rut?.replace(/\./g,"").replace(/-/g,"").toLowerCase().includes(q)).slice(0, 6));
  };

  const saveForm = async () => {
    if (!form.patientId || !form.professional) return;
    const payload = {
      patient_id: Number(form.patientId), professional: form.professional,
      professional_pct: Number(form.professional_pct) || 0,
      date: form.date, implant_type: form.implant_type, tooth: form.tooth,
      total_cost: Number(form.total_cost) || 0, lab_cost: Number(form.lab_cost) || 0,
      paid: Number(form.paid) || 0, status: form.status, notes: form.notes, phases: [],
    };
    const { data, error } = await supabase.from("implantology").insert([payload]).select().single();
    if (!error) { setCases(prev => [toImpl(data), ...prev]); setShowForm(false); setForm(defaultForm); setPatSearch(""); }
    else alert("Error: " + error.message);
  };

  const addPhaseToCase = async (caseId) => {
    const c = cases.find(x => x.id === caseId);
    if (!c) return;
    const newPhases = [...(c.phases || []), { date: phaseForm.date, name: phaseForm.name, notes: phaseForm.notes }];
    const { error } = await supabase.from("implantology").update({ phases: newPhases }).eq("id", caseId);
    if (!error) { setCases(prev => prev.map(x => x.id === caseId ? { ...x, phases: newPhases } : x)); setAddPhase(false); setPhaseForm({ date: today(), name: "Cirugía de implante", notes: "" }); }
  };

  const deleteCase = async (id) => {
    if (!window.confirm("¿Eliminar este caso?")) return;
    await supabase.from("implantology").delete().eq("id", id);
    setCases(prev => prev.filter(x => x.id !== id)); setDetail(null);
  };

  const saveEdit = async () => {
    if (!editCase) return;
    const payload = {
      professional: editCase.professional,
      professional_pct: Number(editCase.professional_pct) || 0,
      date: editCase.date, implant_type: editCase.implant_type, tooth: editCase.tooth || "",
      total_cost: Number(editCase.total_cost) || 0, lab_cost: Number(editCase.lab_cost) || 0,
      paid: Number(editCase.paid) || 0, status: editCase.status, notes: editCase.notes || "",
    };
    const { error } = await supabase.from("implantology").update(payload).eq("id", editCase.id);
    if (!error) { setCases(prev => prev.map(x => x.id === editCase.id ? { ...x, ...payload } : x)); setEditCase(null); }
    else alert("Error: " + error.message);
  };

  const updateStatus = async (id, status) => {
    await supabase.from("implantology").update({ status }).eq("id", id);
    setCases(prev => prev.map(x => x.id === id ? { ...x, status } : x));
  };

  const registerPay = async (c) => {
    const amount = Number(payInput) || 0;
    if (!amount) return;
    const newPaid = Math.min((c.paid || 0) + amount, c.total_cost);
    await supabase.from("implantology").update({ paid: newPaid }).eq("id", c.id);
    setCases(prev => prev.map(x => x.id === c.id ? { ...x, paid: newPaid } : x));
    setPayInput("");
  };

  const calcEarnings = (c) => {
    const base = (c.total_cost || 0) - (c.lab_cost || 0);
    const profEarnings = Math.round(base * (c.professional_pct || 0) / 100);
    const clinicEarnings = base - profEarnings;
    const debt = (c.total_cost || 0) - (c.paid || 0);
    return { base, profEarnings, clinicEarnings, debt };
  };

  const statusColor = { planificado: COLORS.warning, "en proceso": COLORS.accent, completado: COLORS.success };
  const statusBg    = { planificado: "#fffbeb", "en proceso": "#eff6ff", completado: "#f0fdf4" };
  const inputStyle  = { width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" };

  const detailCase = cases.find(c => c.id === detail);
  const totalCobrado = cases.reduce((s, c) => s + (c.paid || 0), 0);
  const totalDeuda   = cases.filter(c => c.status === "en proceso" || c.status === "completado").reduce((s, c) => s + Math.max(0, (c.total_cost || 0) - (c.paid || 0)), 0);
  const totalProfPay = cases.reduce((s, c) => s + calcEarnings(c).profEarnings, 0);
  const enProceso    = cases.filter(c => c.status === "en proceso").length;

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div>
          <h2 style={{ margin: 0, color: COLORS.text, fontSize: 20 }}>⚙️ Implantología</h2>
          <p style={{ margin: "4px 0 0", color: COLORS.textMuted, fontSize: 13 }}>{cases.length} caso{cases.length !== 1 ? "s" : ""} registrado{cases.length !== 1 ? "s" : ""}</p>
        </div>
        <button onClick={() => setShowForm(true)} style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 10, padding: "10px 18px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>+ Nuevo caso</button>
      </div>

      {cases.length > 0 && (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))", gap: 10 }}>
          {[
            { label: "En proceso", value: enProceso, icon: "⚡", color: COLORS.accent, bg: "#eff6ff" },
            { label: "Cobrado", value: formatCLP(totalCobrado), icon: "💰", color: COLORS.success, bg: "#f0fdf4" },
            { label: "Por cobrar", value: formatCLP(totalDeuda), icon: "💸", color: COLORS.danger, bg: "#fff1f2" },
            { label: "Pago profesionales", value: formatCLP(totalProfPay), icon: "👨‍⚕️", color: "#7c3aed", bg: "#f5f3ff" },
          ].map(card => (
            <div key={card.label} style={{ background: card.bg, borderRadius: 12, padding: "14px 16px" }}>
              <div style={{ fontSize: 11, color: COLORS.textMuted, marginBottom: 4 }}>{card.icon} {card.label}</div>
              <div style={{ fontWeight: 800, fontSize: 17, color: card.color }}>{card.value}</div>
            </div>
          ))}
        </div>
      )}

      {cases.length === 0
        ? <div style={{ textAlign: "center", color: COLORS.textDim, padding: 60, background: COLORS.card, borderRadius: 14, border: `1px solid ${COLORS.border}` }}>
            <div style={{ fontSize: 40, marginBottom: 8 }}>⚙️</div>
            <div>No hay casos de implantología registrados</div>
          </div>
        : <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
            {cases.map(c => {
              const p = getPatient(c.patientId);
              const { debt } = calcEarnings(c);
              const showDebt = debt > 0 && (c.status === "en proceso" || c.status === "completado");
              return (
                <div key={c.id} onClick={() => setDetail(c.id)}
                  style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 12, padding: "14px 18px", cursor: "pointer", display: "flex", justifyContent: "space-between", alignItems: "center", gap: 12 }}>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontWeight: 700, fontSize: 15, color: COLORS.text }}>{p?.name || "—"}</div>
                    <div style={{ fontSize: 12, color: COLORS.textMuted, marginTop: 2 }}>👨‍⚕️ {c.professional} · {c.professional_pct}% · {c.implant_type}{c.tooth ? ` · Pieza ${c.tooth}` : ""}</div>
                    <div style={{ fontSize: 11, color: COLORS.textDim, marginTop: 2 }}>{formatDate(c.date)} · {(c.phases || []).length} fase{(c.phases || []).length !== 1 ? "s" : ""}</div>
                  </div>
                  <div style={{ textAlign: "right", flexShrink: 0 }}>
                    <div style={{ fontWeight: 700, fontSize: 14, color: COLORS.text }}>{formatCLP(c.total_cost)}</div>
                    {showDebt && <div style={{ fontSize: 12, color: COLORS.danger }}>Debe {formatCLP(debt)}</div>}
                    <span style={{ background: statusBg[c.status] || COLORS.bg, color: statusColor[c.status] || COLORS.textMuted, borderRadius: 20, padding: "2px 10px", fontSize: 11, fontWeight: 700 }}>{c.status}</span>
                    <div style={{ display: "flex", gap: 4, marginTop: 6, justifyContent: "flex-end" }}>
                      <button onClick={e => { e.stopPropagation(); setEditCase({ ...c }); }}
                        style={{ background: COLORS.accent + "18", color: COLORS.accent, border: "none", borderRadius: 6, padding: "3px 8px", fontSize: 11, cursor: "pointer", fontWeight: 600 }}>✏️ Editar</button>
                      <button onClick={e => { e.stopPropagation(); deleteCase(c.id); }}
                        style={{ background: COLORS.danger + "18", color: COLORS.danger, border: "none", borderRadius: 6, padding: "3px 8px", fontSize: 11, cursor: "pointer", fontWeight: 600 }}>🗑</button>
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
      }

      {/* MODAL DETALLE */}
      {detailCase && (() => {
        const p = getPatient(detailCase.patientId);
        const { base, profEarnings, clinicEarnings, debt } = calcEarnings(detailCase);
        return (
          <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
            <div style={{ background: COLORS.surface, borderRadius: 18, padding: 28, width: "100%", maxWidth: 560, maxHeight: "90vh", overflowY: "auto", display: "flex", flexDirection: "column", gap: 18 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <h3 style={{ margin: 0, color: COLORS.text }}>⚙️ Caso Implantología</h3>
                <button onClick={() => { setDetail(null); setPayInput(""); }} style={{ background: "none", border: "none", fontSize: 24, cursor: "pointer", color: COLORS.textMuted }}>×</button>
              </div>

              <div style={{ background: COLORS.accent + "15", borderRadius: 10, padding: "12px 16px" }}>
                <div style={{ fontWeight: 700, color: COLORS.text, fontSize: 15 }}>{p?.name}</div>
                <div style={{ color: COLORS.textMuted, fontSize: 13 }}>👨‍⚕️ {detailCase.professional} · {detailCase.professional_pct}% comisión</div>
                <div style={{ color: COLORS.textDim, fontSize: 12, marginTop: 2 }}>{detailCase.implant_type}{detailCase.tooth ? ` · Pieza ${detailCase.tooth}` : ""} · {formatDate(detailCase.date)}</div>
                <div style={{ marginTop: 6 }}>
                  <select value={detailCase.status} onChange={e => updateStatus(detailCase.id, e.target.value)}
                    style={{ fontSize: 12, fontWeight: 700, padding: "3px 10px", borderRadius: 20, border: "none", background: statusBg[detailCase.status] || COLORS.bg, color: statusColor[detailCase.status] || COLORS.textMuted, cursor: "pointer" }}>
                    <option value="planificado">Planificado</option>
                    <option value="en proceso">En proceso</option>
                    <option value="completado">Completado</option>
                  </select>
                </div>
              </div>

              {/* Desglose financiero */}
              <div style={{ background: COLORS.bg, borderRadius: 12, padding: "16px 18px" }}>
                <div style={{ fontWeight: 700, color: COLORS.text, marginBottom: 10, fontSize: 13 }}>💵 Desglose financiero</div>
                {[
                  { label: "Total tratamiento", value: formatCLP(detailCase.total_cost), bold: true },
                  { label: "Laboratorios (excluido %)", value: `– ${formatCLP(detailCase.lab_cost)}`, color: COLORS.textMuted },
                  { label: "Base para comisión", value: formatCLP(base), color: COLORS.accent },
                  { label: `Profesional (${detailCase.professional_pct}%)`, value: formatCLP(profEarnings), color: "#7c3aed" },
                  { label: `Clínica (${100 - detailCase.professional_pct}%)`, value: formatCLP(clinicEarnings), color: COLORS.success },
                ].map(row => (
                  <div key={row.label} style={{ display: "flex", justifyContent: "space-between", fontSize: 13, paddingBottom: 7, marginBottom: 7, borderBottom: `1px solid ${COLORS.border}` }}>
                    <span style={{ color: COLORS.textMuted }}>{row.label}</span>
                    <span style={{ fontWeight: row.bold ? 700 : 600, color: row.color || COLORS.text }}>{row.value}</span>
                  </div>
                ))}
                <div style={{ display: "flex", justifyContent: "space-between", fontSize: 14, marginTop: 4 }}>
                  <span style={{ color: COLORS.textMuted }}>Pagado</span>
                  <span style={{ fontWeight: 700, color: COLORS.success }}>{formatCLP(detailCase.paid)}</span>
                </div>
                <div style={{ display: "flex", justifyContent: "space-between", fontSize: 14, marginTop: 4 }}>
                  <span style={{ color: COLORS.textMuted }}>Por cobrar</span>
                  <span style={{ fontWeight: 700, color: debt > 0 ? COLORS.danger : COLORS.success }}>{formatCLP(debt)}</span>
                </div>
                <div style={{ display: "flex", gap: 8, marginTop: 12 }}>
                  <input type="number" placeholder="Monto a registrar" value={payInput} onChange={e => setPayInput(e.target.value)}
                    style={{ flex: 1, padding: "7px 10px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13 }} />
                  <button onClick={() => registerPay(detailCase)}
                    style={{ background: COLORS.success, color: "#fff", border: "none", borderRadius: 8, padding: "7px 14px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>
                    + Pago
                  </button>
                </div>
              </div>

              {/* Fases */}
              <div>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                  <div style={{ fontWeight: 700, color: COLORS.text, fontSize: 13 }}>🔬 Fases ({(detailCase.phases || []).length})</div>
                  <button onClick={() => setAddPhase(true)}
                    style={{ background: COLORS.accent + "18", color: COLORS.accent, border: `1px solid ${COLORS.accent}44`, borderRadius: 8, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 700 }}>
                    + Agregar fase
                  </button>
                </div>
                {(detailCase.phases || []).length === 0
                  ? <div style={{ color: COLORS.textDim, fontSize: 13, fontStyle: "italic" }}>Sin fases registradas</div>
                  : <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                      {[...(detailCase.phases || [])].reverse().map((ph, i) => (
                        <div key={i} style={{ background: COLORS.bg, borderRadius: 8, padding: "8px 12px" }}>
                          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                            <span style={{ fontWeight: 700, color: COLORS.text, fontSize: 13 }}>{ph.name}</span>
                            <span style={{ fontWeight: 600, color: COLORS.accent, fontSize: 12 }}>{formatDate(ph.date)}</span>
                          </div>
                          {ph.notes && <div style={{ color: COLORS.textMuted, fontSize: 12, marginTop: 3 }}>{ph.notes}</div>}
                        </div>
                      ))}
                    </div>
                }
              </div>

              {detailCase.notes && (
                <div style={{ background: COLORS.bg, borderRadius: 8, padding: "10px 14px", fontSize: 13, color: COLORS.textMuted }}>📝 {detailCase.notes}</div>
              )}

              <button onClick={() => deleteCase(detailCase.id)}
                style={{ background: COLORS.danger + "18", color: COLORS.danger, border: `1px solid ${COLORS.danger}44`, borderRadius: 8, padding: "9px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>
                🗑 Eliminar caso
              </button>
            </div>
          </div>
        );
      })()}

      {/* MODAL EDITAR CASO */}
      {editCase && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 300, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, borderRadius: 18, padding: 28, width: "100%", maxWidth: 520, maxHeight: "90vh", overflowY: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
              <h3 style={{ margin: 0, color: COLORS.text }}>✏️ Editar caso implantología</h3>
              <button onClick={() => setEditCase(null)} style={{ background: "none", border: "none", fontSize: 22, cursor: "pointer", color: COLORS.textMuted }}>×</button>
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Profesional *</label>
                <input value={editCase.professional} onChange={e => setEditCase(f => ({ ...f, professional: e.target.value }))} placeholder="Nombre del implantólogo" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>% Comisión profesional</label>
                <input type="number" value={editCase.professional_pct} min={0} max={100} onChange={e => setEditCase(f => ({ ...f, professional_pct: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Tipo de implante</label>
                  <select value={editCase.implant_type} onChange={e => setEditCase(f => ({ ...f, implant_type: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }}>
                    {["Implante unitario","Implante múltiple","All-on-4","All-on-6","Implante cigomático","Mini-implante","Implante post-extracción","Otro"].map(t => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Pieza dental</label>
                  <input value={editCase.tooth || ""} onChange={e => setEditCase(f => ({ ...f, tooth: e.target.value }))} placeholder="Ej: 16" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
                </div>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha</label>
                <input type="date" value={editCase.date} onChange={e => setEditCase(f => ({ ...f, date: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Costo total ($)</label>
                <input type="number" value={editCase.total_cost} onChange={e => setEditCase(f => ({ ...f, total_cost: e.target.value }))} placeholder="0" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Laboratorios ($) — excluido de comisión</label>
                <input type="number" value={editCase.lab_cost} onChange={e => setEditCase(f => ({ ...f, lab_cost: e.target.value }))} placeholder="0" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Monto pagado ($)</label>
                <input type="number" value={editCase.paid} onChange={e => setEditCase(f => ({ ...f, paid: e.target.value }))} placeholder="0" style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Estado</label>
                <select value={editCase.status} onChange={e => setEditCase(f => ({ ...f, status: e.target.value }))} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" }}>
                  <option value="planificado">Planificado</option>
                  <option value="en proceso">En proceso</option>
                  <option value="completado">Completado</option>
                </select>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Notas</label>
                <textarea value={editCase.notes || ""} onChange={e => setEditCase(f => ({ ...f, notes: e.target.value }))} rows={2} style={{ width: "100%", padding: "8px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 13, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box", resize: "vertical" }} />
              </div>
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
              <button onClick={() => setEditCase(null)} style={{ flex: 1, background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "10px", cursor: "pointer", color: COLORS.textMuted }}>Cancelar</button>
              <button onClick={saveEdit} style={{ flex: 2, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 10, padding: "10px", fontWeight: 700, cursor: "pointer", fontSize: 14 }}>Guardar cambios</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL AGREGAR FASE */}
      {addPhase && detail && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 300, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, borderRadius: 16, padding: 24, width: "100%", maxWidth: 420 }}>
            <h4 style={{ margin: "0 0 16px", color: COLORS.text }}>🔬 Registrar fase</h4>
            <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fase</label>
                <select value={phaseForm.name} onChange={e => setPhaseForm(f => ({ ...f, name: e.target.value }))} style={inputStyle}>
                  {PHASE_NAMES.map(n => <option key={n} value={n}>{n}</option>)}
                </select>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha</label>
                <input type="date" value={phaseForm.date} onChange={e => setPhaseForm(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Observaciones</label>
                <textarea value={phaseForm.notes} onChange={e => setPhaseForm(f => ({ ...f, notes: e.target.value }))} rows={3}
                  placeholder="Detalles de la fase..." style={{ ...inputStyle, resize: "vertical" }} />
              </div>
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 16 }}>
              <button onClick={() => setAddPhase(false)} style={{ flex: 1, background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "9px", cursor: "pointer", color: COLORS.textMuted }}>Cancelar</button>
              <button onClick={() => addPhaseToCase(detail)} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "9px", cursor: "pointer", fontWeight: 700 }}>Guardar</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL NUEVO CASO */}
      {showForm && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, borderRadius: 18, padding: 28, width: "100%", maxWidth: 520, maxHeight: "90vh", overflowY: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
              <h3 style={{ margin: 0, color: COLORS.text }}>⚙️ Nuevo caso implantología</h3>
              <button onClick={() => setShowForm(false)} style={{ background: "none", border: "none", fontSize: 22, cursor: "pointer", color: COLORS.textMuted }}>×</button>
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
              <div style={{ position: "relative" }}>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Paciente *</label>
                <input value={patSearch} onChange={e => handlePatSearch(e.target.value)} placeholder="Buscar paciente..." style={inputStyle} />
                {patSugg.length > 0 && (
                  <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, zIndex: 300, boxShadow: "0 8px 24px rgba(0,0,0,0.12)", marginTop: 4 }}>
                    {patSugg.map(p => (
                      <div key={p.id} onClick={() => { setPatSearch(p.name); setForm(f => ({ ...f, patientId: String(p.id) })); setPatSugg([]); }}
                        style={{ padding: "10px 14px", cursor: "pointer", display: "flex", justifyContent: "space-between", borderBottom: `1px solid ${COLORS.border}` }}
                        onMouseEnter={e => e.currentTarget.style.background = COLORS.bg}
                        onMouseLeave={e => e.currentTarget.style.background = ""}>
                        <span style={{ fontWeight: 600 }}>{p.name}</span>
                        {p.rut && <span style={{ color: COLORS.textMuted, fontSize: 12 }}>{p.rut}</span>}
                      </div>
                    ))}
                  </div>
                )}
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Profesional *</label>
                <input value={form.professional} onChange={e => setForm(f => ({ ...f, professional: e.target.value }))} placeholder="Nombre del implantólogo" style={inputStyle} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>% Comisión profesional</label>
                <input type="number" value={form.professional_pct} min={0} max={100} onChange={e => setForm(f => ({ ...f, professional_pct: e.target.value }))} style={inputStyle} />
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Tipo de implante</label>
                  <select value={form.implant_type} onChange={e => setForm(f => ({ ...f, implant_type: e.target.value }))} style={inputStyle}>
                    {IMPLANT_TYPES.map(t => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Pieza dental</label>
                  <input value={form.tooth} onChange={e => setForm(f => ({ ...f, tooth: e.target.value }))} placeholder="Ej: 16" style={inputStyle} />
                </div>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha</label>
                <input type="date" value={form.date} onChange={e => setForm(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Costo total ($)</label>
                <input type="number" value={form.total_cost} onChange={e => setForm(f => ({ ...f, total_cost: e.target.value }))} placeholder="0" style={inputStyle} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Laboratorios ($) — excluido de comisión</label>
                <input type="number" value={form.lab_cost} onChange={e => setForm(f => ({ ...f, lab_cost: e.target.value }))} placeholder="0" style={inputStyle} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Monto pagado ($)</label>
                <input type="number" value={form.paid} onChange={e => setForm(f => ({ ...f, paid: e.target.value }))} placeholder="0" style={inputStyle} />
              </div>
              {Number(form.total_cost) > 0 && (() => {
                const base = Number(form.total_cost) - Number(form.lab_cost || 0);
                const profE = Math.round(base * Number(form.professional_pct || 0) / 100);
                const clinicE = base - profE;
                return (
                  <div style={{ background: "#f0fdf4", border: "1px solid #86efac", borderRadius: 10, padding: "12px 14px" }}>
                    <div style={{ fontWeight: 700, color: COLORS.success, marginBottom: 8, fontSize: 12 }}>Vista previa distribución</div>
                    <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, marginBottom: 4 }}>
                      <span style={{ color: COLORS.textMuted }}>Base neta (sin laboratorio)</span><span style={{ fontWeight: 700 }}>{formatCLP(base)}</span>
                    </div>
                    <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, marginBottom: 4 }}>
                      <span style={{ color: "#7c3aed" }}>Profesional ({form.professional_pct}%)</span><span style={{ fontWeight: 700, color: "#7c3aed" }}>{formatCLP(profE)}</span>
                    </div>
                    <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12 }}>
                      <span style={{ color: COLORS.success }}>Clínica ({100 - Number(form.professional_pct)}%)</span><span style={{ fontWeight: 700, color: COLORS.success }}>{formatCLP(clinicE)}</span>
                    </div>
                  </div>
                );
              })()}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Estado</label>
                <select value={form.status} onChange={e => setForm(f => ({ ...f, status: e.target.value }))} style={inputStyle}>
                  <option value="planificado">Planificado</option>
                  <option value="en proceso">En proceso</option>
                  <option value="completado">Completado</option>
                </select>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Notas</label>
                <textarea value={form.notes} onChange={e => setForm(f => ({ ...f, notes: e.target.value }))} rows={2} style={{ ...inputStyle, resize: "vertical" }} />
              </div>
            </div>
            <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
              <button onClick={() => setShowForm(false)} style={{ flex: 1, background: COLORS.bg, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "10px", cursor: "pointer", color: COLORS.textMuted }}>Cancelar</button>
              <button onClick={saveForm} disabled={!form.patientId || !form.professional}
                style={{ flex: 2, background: !form.patientId || !form.professional ? COLORS.textDim : COLORS.accent, color: "#fff", border: "none", borderRadius: 10, padding: "10px", fontWeight: 700, cursor: "pointer", fontSize: 14 }}>
                Guardar caso
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// Porcentaje fijo de endodoncia para colega externo
const ENDO_COLEGA_PCT = 60;

// Calcula el pago total adeudado a profesionales (basado en lo cobrado)
function calcColegasPagos(treatments, orthodonticsCases, implantologyCases, endodonticsCases) {
  // Endodoncia: pago colega según % de cada caso (tabla endodontics)
  const endoPago = (endodonticsCases || []).reduce((s, c) => {
    const base = (c.total_cost || 0) - (c.lab_cost || 0);
    const profTotal = Math.round(base * (c.professional_pct || ENDO_COLEGA_PCT) / 100);
    const ratio = c.total_cost > 0 ? Math.min((c.paid || 0) / c.total_cost, 1) : 0;
    return s + Math.round(profTotal * ratio);
  }, 0)
  // También incluye endodoncias registradas en historial clínico (tratamientos generales)
  + treatments.filter(t => t.procedure === "Endodoncia").reduce((s, t) => s + Math.round((t.paid || 0) * ENDO_COLEGA_PCT / 100), 0);

  // Ortodoncia: pct% de la base (total - lab - brackets) × proporción cobrada
  const orthoPago = orthodonticsCases.reduce((s, c) => {
    const base = (c.total_cost || 0) - (c.lab_cost || 0) - (c.bracket_cost || 0);
    const profTotal = Math.round(base * (c.professional_pct || 0) / 100);
    const ratio = c.total_cost > 0 ? Math.min((c.paid || 0) / c.total_cost, 1) : 0;
    return s + Math.round(profTotal * ratio);
  }, 0);

  // Implantología: pct% de la base (total - lab) × proporción cobrada
  const implPago = implantologyCases.reduce((s, c) => {
    const base = (c.total_cost || 0) - (c.lab_cost || 0);
    const profTotal = Math.round(base * (c.professional_pct || 0) / 100);
    const ratio = c.total_cost > 0 ? Math.min((c.paid || 0) / c.total_cost, 1) : 0;
    return s + Math.round(profTotal * ratio);
  }, 0);

  return { endoPago, orthoPago, implPago, total: endoPago + orthoPago + implPago };
}

function DashboardView({ appointments, treatments, patients, orthodonticsCases, implantologyCases, endodonticsCases, setView, setAgendaConfig }) {
  const todayAppts = appointments.filter(a => a.date === today());
  const pending = appointments.filter(a => a.status === "pendiente").length;
  const confirmed = appointments.filter(a => a.status === "confirmada").length;
  const totalDebt = treatments.filter(t => t.status === "completado" || t.status === "pendiente pago").reduce((s, t) => s + (t.cost - t.paid), 0);
  const thisMonth = new Date().toISOString().slice(0, 7);
  const monthRevenue = treatments.filter(t => t.date.startsWith(thisMonth)).reduce((s, t) => s + t.paid, 0);

  const mTreat = treatments.filter(t => t.date.startsWith(thisMonth));
  const mOrtho = orthodonticsCases.filter(c => (c.start_date || "").startsWith(thisMonth));
  const mImpl  = implantologyCases.filter(c => (c.date || "").startsWith(thisMonth));
  const mEndo  = endodonticsCases.filter(c => (c.date || "").startsWith(thisMonth));
  const { endoPago, orthoPago, implPago, total: totalColegasPago } = calcColegasPagos(mTreat, mOrtho, mImpl, mEndo);
  const netClinica = monthRevenue - endoPago - orthoPago - implPago;

  const goAgenda = (filter = "", date = today()) => {
    setAgendaConfig({ filter, date });
    setView("agenda");
  };

  return (
    <div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))", gap: 12, marginBottom: 24 }}>
        {[
          { label: "Citas hoy", value: todayAppts.length, color: COLORS.accent, bg: "#eff6ff", icon: "📅", action: () => goAgenda("", today()) },
          { label: "Confirmadas", value: confirmed, color: COLORS.success, bg: "#f0fdf4", icon: "✅", action: () => goAgenda("confirmada") },
          { label: "Pendientes", value: pending, color: COLORS.warning, bg: "#fffbeb", icon: "⏳", action: () => goAgenda("pendiente") },
          { label: "Pacientes", value: patients.length, color: "#7c3aed", bg: "#f5f3ff", icon: "👥", action: () => setView("patients") },
          { label: "Ingreso mes", value: formatCLP(monthRevenue), color: COLORS.success, bg: "#f0fdf4", icon: "💰", small: true, action: () => setView("treatments") },
          { label: "Pago colegas", value: formatCLP(totalColegasPago), color: "#7c3aed", bg: "#f5f3ff", icon: "👨‍⚕️", small: true, action: () => setView("performance") },
          { label: "Neto clínica", value: formatCLP(netClinica), color: COLORS.accent, bg: "#eff6ff", icon: "🏥", small: true, action: () => setView("performance") },
          { label: "Por cobrar", value: formatCLP(totalDebt), color: COLORS.danger, bg: "#fff1f2", icon: "💸", small: true, action: () => setView("treatments") },
        ].map(card => (
          <div key={card.label} onClick={card.action}
            style={{ background: COLORS.card, borderRadius: 14, padding: "20px 18px", cursor: "pointer", boxShadow: "0 1px 4px rgba(0,0,0,0.07)", border: `1px solid ${COLORS.border}`, transition: "box-shadow 0.2s, transform 0.15s" }}
            onMouseEnter={e => { e.currentTarget.style.boxShadow = "0 4px 16px rgba(0,0,0,0.12)"; e.currentTarget.style.transform = "translateY(-2px)"; }}
            onMouseLeave={e => { e.currentTarget.style.boxShadow = "0 1px 4px rgba(0,0,0,0.07)"; e.currentTarget.style.transform = "translateY(0)"; }}>
            <div style={{ width: 42, height: 42, borderRadius: 10, background: card.bg, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 22, marginBottom: 14 }}>{card.icon}</div>
            <div style={{ color: COLORS.text, fontWeight: 800, fontSize: card.small ? 18 : 32, lineHeight: 1 }}>{card.value}</div>
            <div style={{ color: COLORS.textMuted, fontSize: 13, marginTop: 6 }}>{card.label}</div>
            <div style={{ color: card.color, fontSize: 11, marginTop: 8, fontWeight: 600 }}>Ver detalle →</div>
          </div>
        ))}
      </div>

      <h3 style={{ color: COLORS.text, marginBottom: 12 }}>Citas de hoy</h3>
      {todayAppts.length === 0 ? (
        <div style={{ color: COLORS.textDim, padding: "30px 0", textAlign: "center" }}>Sin citas para hoy</div>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
          {todayAppts.sort((a, b) => a.time.localeCompare(b.time)).map(a => {
            const p = patients.find(pt => pt.id === a.patientId);
            return (
              <div key={a.id} style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "12px 16px", display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8 }}>
                <div>
                  <span style={{ color: COLORS.accent, fontWeight: 700, marginRight: 10 }}>{a.time}</span>
                  <span style={{ color: COLORS.text }}>{p?.name} — {a.treatment}</span>
                </div>
                <StatusBadge status={a.status} />
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

const inputStyle = {
  width: "100%", boxSizing: "border-box", background: "#f8fafc", border: `1.5px solid ${COLORS.border}`,
  borderRadius: 8, padding: "9px 12px", color: COLORS.text, fontSize: 14, outline: "none",
};

function RegistroView() {
  const [form, setForm] = useState({ name: "", rut: "", phone: "", email: "", dob: "", address: "", notes: "" });
  const [sent, setSent] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");

  const handleSubmit = async (e) => {
    e.preventDefault();
    if (!form.name || !form.rut || !form.phone) { setError("Nombre, RUT y teléfono son obligatorios."); return; }
    setLoading(true);
    setError("");
    const { error } = await supabase.from("patients").insert([{
      name: form.name, rut: form.rut, phone: form.phone,
      email: form.email, dob: form.dob, address: form.address, notes: form.notes,
    }]);
    if (error) { setError("Error al guardar. Intenta nuevamente."); setLoading(false); }
    else setSent(true);
  };

  if (sent) return (
    <div style={{ minHeight: "100vh", background: COLORS.bg, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
      <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 20, padding: 40, width: "100%", maxWidth: 420, textAlign: "center" }}>
        <div style={{ fontSize: 56, marginBottom: 16 }}>✅</div>
        <h2 style={{ color: COLORS.text, margin: "0 0 10px" }}>¡Datos recibidos!</h2>
        <p style={{ color: COLORS.textMuted, fontSize: 14, margin: 0 }}>Gracias {form.name.split(" ")[0]}, tus datos fueron registrados correctamente en Clínica Olimpia. Te contactaremos pronto.</p>
        <div style={{ marginTop: 24, color: COLORS.textDim, fontSize: 12 }}>🦷 Clínica Estética y Dental Olimpia · Arturo Prat 350, Of. 506, Temuco</div>
      </div>
    </div>
  );

  return (
    <div style={{ minHeight: "100vh", background: COLORS.bg, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
      <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 20, padding: 32, width: "100%", maxWidth: 480 }}>
        <div style={{ textAlign: "center", marginBottom: 24 }}>
          <div style={{ fontSize: 42, marginBottom: 8 }}>🦷</div>
          <div style={{ fontWeight: 800, fontSize: 20, color: COLORS.text }}>Registro de Paciente</div>
          <div style={{ fontSize: 12, color: COLORS.textDim, marginTop: 4 }}>Clínica Estética y Dental Olimpia · Temuco</div>
        </div>
        <form onSubmit={handleSubmit} style={{ display: "flex", flexDirection: "column", gap: 14 }}>
          {[
            { label: "Nombre completo *", key: "name", type: "text", placeholder: "Ej: Juan Pérez González" },
            { label: "RUT *", key: "rut", type: "text", placeholder: "Ej: 12.345.678-9" },
            { label: "Teléfono *", key: "phone", type: "text", placeholder: "Ej: 56912345678" },
            { label: "Email", key: "email", type: "email", placeholder: "correo@ejemplo.com" },
            { label: "Fecha de nacimiento", key: "dob", type: "date" },
            { label: "Dirección", key: "address", type: "text", placeholder: "Calle y número" },
            { label: "Alergias o condiciones importantes", key: "notes", type: "text", placeholder: "Ej: Alérgico a penicilina" },
          ].map(f => (
            <div key={f.key}>
              <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>{f.label}</label>
              <input type={f.type} value={form[f.key]} onChange={e => setForm(p => ({ ...p, [f.key]: e.target.value }))} placeholder={f.placeholder || ""} style={inputStyle} />
            </div>
          ))}
          {error && <div style={{ color: COLORS.danger, fontSize: 13, textAlign: "center" }}>{error}</div>}
          <button type="submit" disabled={loading} style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "12px", fontWeight: 700, cursor: "pointer", fontSize: 15, marginTop: 4 }}>
            {loading ? "Guardando..." : "Enviar mis datos"}
          </button>
        </form>
      </div>
    </div>
  );
}

const RECEIPT_PAYMENT_LABEL = { efectivo: "Efectivo", debito: "Tarjeta de Débito", credito: "Tarjeta de Crédito" };

function VerificarView() {
  const [status, setStatus] = useState("loading"); // loading | found | notfound
  const [receipt, setReceipt] = useState(null);
  const [patient, setPatient] = useState(null);

  useEffect(() => {
    const code = decodeURIComponent(window.location.hash.split("=")[1] || "").trim();
    if (!code) { setStatus("notfound"); return; }
    (async () => {
      const { data, error } = await supabase.from("receipts").select("*").eq("code", code).maybeSingle();
      if (error || !data) { setStatus("notfound"); return; }
      setReceipt(data);
      if (data.patient_id) {
        const { data: pat } = await supabase.from("patients").select("name, rut").eq("id", data.patient_id).maybeSingle();
        setPatient(pat || null);
      }
      setStatus("found");
    })();
  }, []);

  if (status === "loading") return (
    <div style={{ minHeight: "100vh", background: COLORS.bg, display: "flex", alignItems: "center", justifyContent: "center" }}>
      <div style={{ color: COLORS.textMuted, fontSize: 14 }}>Verificando documento…</div>
    </div>
  );

  if (status === "notfound") return (
    <div style={{ minHeight: "100vh", background: COLORS.bg, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
      <div style={{ background: COLORS.surface, border: `2px solid ${COLORS.danger}44`, borderRadius: 20, padding: 40, width: "100%", maxWidth: 420, textAlign: "center" }}>
        <div style={{ fontSize: 56, marginBottom: 16 }}>❌</div>
        <h2 style={{ color: COLORS.danger, margin: "0 0 10px" }}>Documento no válido</h2>
        <p style={{ color: COLORS.textMuted, fontSize: 14, margin: 0 }}>No encontramos ningún certificado con este código. Verifica el enlace o contacta directamente a Clínica Olimpia.</p>
        <div style={{ marginTop: 20, color: COLORS.textDim, fontSize: 12 }}>🦷 Clínica Estética y Dental Olimpia · Arturo Prat 350, Of. 506, Temuco</div>
      </div>
    </div>
  );

  return (
    <div style={{ minHeight: "100vh", background: COLORS.bg, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
      <div style={{ background: COLORS.surface, border: `2px solid ${COLORS.success}55`, borderRadius: 20, padding: 36, width: "100%", maxWidth: 460 }}>
        <div style={{ textAlign: "center", marginBottom: 22 }}>
          <div style={{ fontSize: 52, marginBottom: 6 }}>✅</div>
          <div style={{ fontWeight: 800, fontSize: 20, color: COLORS.success }}>Documento Auténtico</div>
          <div style={{ fontSize: 12, color: COLORS.textDim, marginTop: 4 }}>Certificado de Recepción de Dinero · Clínica Olimpia</div>
        </div>

        <div style={{ display: "flex", flexDirection: "column", gap: 12, background: COLORS.bg, borderRadius: 12, padding: "16px 18px" }}>
          {[
            ["Paciente", patient?.name || "—"],
            ["RUT", patient?.rut || "—"],
            ["Monto recibido", formatCLP(receipt.amount)],
            ["Medio de pago", RECEIPT_PAYMENT_LABEL[receipt.payment_method] || receipt.payment_method],
            ["N° de boleta", receipt.receipt_number],
            ["Concepto", receipt.concept],
            ["Fecha", formatDate(receipt.date)],
            ["Emitido por", receipt.professional],
            ["Código", receipt.code],
          ].map(([label, value]) => (
            <div key={label} style={{ display: "flex", justifyContent: "space-between", gap: 12, fontSize: 13, borderBottom: `1px solid ${COLORS.border}`, paddingBottom: 8 }}>
              <span style={{ color: COLORS.textMuted, fontWeight: 600 }}>{label}</span>
              <span style={{ color: COLORS.text, fontWeight: 700, textAlign: "right" }}>{value}</span>
            </div>
          ))}
        </div>

        <div style={{ marginTop: 20, textAlign: "center", fontSize: 11, color: COLORS.textDim }}>
          🦷 Clínica Estética y Dental Olimpia · Arturo Prat 350, Of. 506, Temuco
        </div>
      </div>
    </div>
  );
}

// Usuarios con acceso restringido: mapean un nombre de usuario simple a su correo real de Supabase Auth
const USERNAME_LOGINS = {
  ortodoncia: "ortodoncia@clinicaolimpia.cl",
};

function LoginView({ onLogin }) {
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);

  const handleLogin = async (e) => {
    e.preventDefault();
    setLoading(true);
    setError("");
    const key = email.trim().toLowerCase();
    const realEmail = USERNAME_LOGINS[key] || email;
    const { error } = await supabase.auth.signInWithPassword({ email: realEmail, password });
    if (error) { setError("Usuario o contraseña incorrectos"); setLoading(false); }
    else onLogin();
  };

  return (
    <div style={{ minHeight: "100vh", background: COLORS.sidebar, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
      <div style={{ background: "#fff", borderRadius: 20, padding: "40px 36px", width: "100%", maxWidth: 380, boxShadow: "0 20px 60px rgba(0,0,0,0.3)" }}>
        <div style={{ textAlign: "center", marginBottom: 32 }}>
          <div style={{ width: 64, height: 64, background: COLORS.accent, borderRadius: 16, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 32, margin: "0 auto 16px" }}>🦷</div>
          <div style={{ fontWeight: 800, fontSize: 22, color: COLORS.text }}>Clínica Olimpia</div>
          <div style={{ fontSize: 13, color: COLORS.textMuted, marginTop: 4 }}>Arturo Prat 350, Of. 506 · Temuco</div>
        </div>
        <form onSubmit={handleLogin} style={{ display: "flex", flexDirection: "column", gap: 16 }}>
          <div>
            <label style={{ color: COLORS.textMuted, fontSize: 13, fontWeight: 600, display: "block", marginBottom: 6 }}>Usuario</label>
            <input type="text" value={email} onChange={e => setEmail(e.target.value)} style={{ ...inputStyle, fontSize: 15, padding: "11px 14px" }} required autoFocus placeholder="correo@clinica.cl" />
          </div>
          <div>
            <label style={{ color: COLORS.textMuted, fontSize: 13, fontWeight: 600, display: "block", marginBottom: 6 }}>Contraseña</label>
            <input type="password" value={password} onChange={e => setPassword(e.target.value)} style={{ ...inputStyle, fontSize: 15, padding: "11px 14px" }} required placeholder="••••••••" />
          </div>
          {error && <div style={{ color: COLORS.danger, fontSize: 13, textAlign: "center", background: "#fee2e2", borderRadius: 8, padding: "8px 12px" }}>{error}</div>}
          <button type="submit" disabled={loading} style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 10, padding: "13px", fontWeight: 700, cursor: "pointer", fontSize: 15, marginTop: 4, boxShadow: "0 4px 12px rgba(37,99,235,0.35)" }}>
            {loading ? "Ingresando..." : "Ingresar"}
          </button>
        </form>
      </div>
    </div>
  );
}

// ── Módulo Presupuestos ────────────────────────────────────────────
const BUDGET_STATUS = {
  borrador:       { label: "Borrador",        color: "#64748b", bg: "#f1f5f9" },
  enviado:        { label: "Enviado",          color: "#2563eb", bg: "#eff6ff" },
  aceptado:       { label: "Aceptado ✓",      color: "#059669", bg: "#f0fdf4" },
  rechazado:      { label: "Rechazado",        color: "#dc2626", bg: "#fff1f2" },
  vencido:        { label: "Vencido",          color: "#d97706", bg: "#fffbeb" },
};

// Filas editables de los procedimientos de un presupuesto
function BudgetItemRows({ items, onChange }) {
  const cell = { width: "100%", padding: "5px 6px", border: `1px solid ${COLORS.border}`, borderRadius: 6, fontSize: 12, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" };
  const cols = "1fr 56px 50px 84px 76px 28px";
  const update = (idx, patch) => onChange(items.map((it, i) => i === idx ? { ...it, ...patch } : it));
  const procedures = (proc) => treatmentCatalog.includes(proc) ? treatmentCatalog : [proc, ...treatmentCatalog];
  return (
    <>
      <div style={{ display: "grid", gridTemplateColumns: cols, gap: 6, padding: "0 4px 6px", borderBottom: `1px solid ${COLORS.border}`, marginBottom: 6 }}>
        {["Procedimiento", "Pieza", "Cant.", "Precio unit.", "Total", ""].map(h => (
          <div key={h} style={{ fontSize: 10, color: COLORS.textMuted, fontWeight: 700 }}>{h}</div>
        ))}
      </div>
      {items.map((it, idx) => (
        <div key={it.id || idx} style={{ display: "grid", gridTemplateColumns: cols, gap: 6, padding: "4px", borderBottom: `1px solid ${COLORS.border}44`, alignItems: "center" }}>
          <select value={it.procedure} onChange={e => update(idx, { procedure: e.target.value })} style={cell}>
            {procedures(it.procedure).map(t => <option key={t} value={t}>{t}</option>)}
          </select>
          <input value={it.tooth === "-" ? "" : it.tooth} placeholder="—" onChange={e => update(idx, { tooth: e.target.value || "-" })} style={{ ...cell, textAlign: "center" }} />
          <input type="number" min={1} value={it.quantity} onChange={e => update(idx, { quantity: Math.max(1, Number(e.target.value) || 1) })} style={{ ...cell, textAlign: "center" }} />
          <input type="number" min={0} value={it.unitPrice} onChange={e => update(idx, { unitPrice: Math.max(0, Number(e.target.value) || 0) })} style={{ ...cell, textAlign: "right" }} />
          <div style={{ fontSize: 12, color: COLORS.text, textAlign: "right", fontWeight: 600 }}>{formatCLP(it.quantity * it.unitPrice)}</div>
          <button onClick={() => onChange(items.filter((_, i) => i !== idx))} title="Quitar"
            style={{ background: COLORS.danger + "15", color: COLORS.danger, border: "none", borderRadius: 4, padding: "3px 7px", fontSize: 12, cursor: "pointer" }}>×</button>
        </div>
      ))}
    </>
  );
}

function BudgetStatusBadge({ status }) {
  const s = BUDGET_STATUS[status] || BUDGET_STATUS.borrador;
  return (
    <span style={{ background: s.bg, color: s.color, border: `1px solid ${s.color}33`,
      borderRadius: 20, padding: "3px 10px", fontSize: 11, fontWeight: 700 }}>
      {s.label}
    </span>
  );
}

// ── Módulo Estética Dental ─────────────────────────────────────────
const AESTHETIC_CATALOG = [
  { name: "Blanqueamiento LED en clínica",  icon: "✨", sessions: 1  },
  { name: "Blanqueamiento en casa (kit)",   icon: "🏠", sessions: 3  },
  { name: "Carillas de porcelana",          icon: "💎", sessions: 3  },
  { name: "Carillas de composite",          icon: "🦷", sessions: 2  },
  { name: "Diseño de sonrisa digital",      icon: "😁", sessions: 4  },
  { name: "Ortodoncia metálica",            icon: "🔧", sessions: 24 },
  { name: "Ortodoncia cerámica",            icon: "🔮", sessions: 24 },
  { name: "Alineadores invisibles",         icon: "🫧", sessions: 12 },
  { name: "Corona cerámica estética",       icon: "👑", sessions: 2  },
  { name: "Implante + corona estética",     icon: "⚙️", sessions: 4  },
  { name: "Contorneado y remodelado",       icon: "✏️", sessions: 1  },
  { name: "Cierre de diastemas",            icon: "🔗", sessions: 1  },
  { name: "Sonrisa Hollywood",              icon: "⭐", sessions: 6  },
  { name: "Toxina botulínica dental",       icon: "💉", sessions: 1  },
  { name: "Gingivoplastia estética",        icon: "🌸", sessions: 2  },
];

const AESTHETIC_STATUS = {
  planificado:  { label: "Planificado",    color: "#64748b", bg: "#f1f5f9" },
  "en proceso": { label: "En proceso",     color: "#d97706", bg: "#fffbeb" },
  completado:   { label: "Completado ✓",   color: "#059669", bg: "#f0fdf4" },
  pausado:      { label: "Pausado",        color: "#7c3aed", bg: "#f5f3ff" },
  cancelado:    { label: "Cancelado",      color: "#dc2626", bg: "#fff1f2" },
};

const toAesthetic = (r) => ({ ...r, patientId: r.patient_id, session_log: r.session_log || [] });

function AestheticStatusBadge({ status }) {
  const s = AESTHETIC_STATUS[status] || AESTHETIC_STATUS.planificado;
  return (
    <span style={{ background: s.bg, color: s.color, border: `1px solid ${s.color}33`,
      borderRadius: 20, padding: "3px 10px", fontSize: 11, fontWeight: 700 }}>{s.label}</span>
  );
}

function AestheticView({ aestheticCases, setAestheticCases, patients }) {
  const getPatient = (id) => patients.find(p => p.id === Number(id));
  const getCatalog = (name) => AESTHETIC_CATALOG.find(c => c.name === name) || { icon: "🦷", sessions: 1 };

  // List filters
  const [search, setSearch]               = useState("");
  const [filterStatus, setFilterStatus]   = useState("");
  const [filterTreat, setFilterTreat]     = useState("");

  // Create form
  const [showForm, setShowForm]           = useState(false);
  const [patSearch, setPatSearch]         = useState("");
  const [patSugg, setPatSugg]             = useState([]);
  const defaultForm = () => ({
    patientId: "", treatment: AESTHETIC_CATALOG[0].name,
    start_date: today(), end_date: "",
    sessions_total: AESTHETIC_CATALOG[0].sessions, sessions_done: 0,
    cost: "", paid: "", status: "planificado",
    goals: "", notes: "", photo_before: "", photo_after: "",
  });
  const [form, setForm] = useState(defaultForm);

  // Detail modal
  const [detail, setDetail]               = useState(null);
  const [showAddSession, setShowAddSession] = useState(false);
  const [sessionNote, setSessionNote]     = useState("");

  // Patient search
  const handlePatSearch = (val) => {
    setPatSearch(val);
    setForm(f => ({ ...f, patientId: "" }));
    if (!val.trim()) { setPatSugg([]); return; }
    const q = val.toLowerCase().replace(/\./g, "").replace(/-/g, "");
    setPatSugg(patients.filter(p =>
      p.name?.toLowerCase().includes(q) ||
      p.rut?.replace(/\./g,"").replace(/-/g,"").toLowerCase().includes(q)
    ).slice(0, 6));
  };

  // When treatment changes, update default sessions
  const handleTreatmentChange = (name) => {
    const cat = getCatalog(name);
    setForm(f => ({ ...f, treatment: name, sessions_total: cat.sessions }));
  };

  // Save new case
  const saveCase = async () => {
    if (!form.patientId) { alert("Selecciona un paciente."); return; }
    const { data, error } = await supabase.from("aesthetic_cases").insert([{
      patient_id: Number(form.patientId),
      treatment: form.treatment,
      start_date: form.start_date,
      end_date: form.end_date || null,
      sessions_total: Number(form.sessions_total) || 1,
      sessions_done: 0,
      cost: Number(form.cost) || 0,
      paid: Number(form.paid) || 0,
      status: form.status,
      goals: form.goals,
      notes: form.notes,
      photo_before: form.photo_before,
      photo_after: form.photo_after,
      session_log: [],
    }]).select().single();
    if (!error) {
      setAestheticCases(prev => [toAesthetic(data), ...prev]);
      setForm(defaultForm()); setPatSearch(""); setPatSugg([]);
      setShowForm(false);
    } else alert("Error: " + error.message);
  };

  // Add session to detail case
  const addSessionToCase = async () => {
    if (!sessionNote.trim()) return;
    const c = detail;
    const num = (c.sessions_done || 0) + 1;
    const newLog = [...(c.session_log || []), { date: today(), note: sessionNote, number: num }];
    const newDone = Math.min(num, c.sessions_total || 1);
    const autoStatus = newDone >= (c.sessions_total || 1) ? "completado" : "en proceso";
    await supabase.from("aesthetic_cases").update({ session_log: newLog, sessions_done: newDone, status: autoStatus }).eq("id", c.id);
    const updated = { ...c, session_log: newLog, sessions_done: newDone, status: autoStatus };
    setAestheticCases(prev => prev.map(x => x.id === c.id ? updated : x));
    setDetail(updated);
    setSessionNote(""); setShowAddSession(false);
  };

  // Update payment
  const updatePayment = async (id, paid) => {
    const paidNum = Number(paid) || 0;
    await supabase.from("aesthetic_cases").update({ paid: paidNum }).eq("id", id);
    setAestheticCases(prev => prev.map(x => x.id === id ? { ...x, paid: paidNum } : x));
    setDetail(prev => prev?.id === id ? { ...prev, paid: paidNum } : prev);
  };

  // Update status
  const updateStatus = async (id, status) => {
    await supabase.from("aesthetic_cases").update({ status }).eq("id", id);
    setAestheticCases(prev => prev.map(x => x.id === id ? { ...x, status } : x));
    setDetail(prev => prev?.id === id ? { ...prev, status } : prev);
  };

  // Delete case
  const deleteCase = async (id) => {
    if (!window.confirm("¿Eliminar este caso estético?")) return;
    await supabase.from("aesthetic_cases").delete().eq("id", id);
    setAestheticCases(prev => prev.filter(x => x.id !== id));
    if (detail?.id === id) setDetail(null);
  };

  // Filtered list
  const filtered = [...aestheticCases]
    .filter(c => {
      const p = getPatient(c.patientId);
      const q = search.toLowerCase();
      return (!search || (p?.name || "").toLowerCase().includes(q) || (p?.rut || "").includes(q))
        && (!filterStatus || c.status === filterStatus)
        && (!filterTreat  || c.treatment === filterTreat);
    })
    .sort((a, b) => b.id - a.id);

  // Stats
  const enProceso  = aestheticCases.filter(c => c.status === "en proceso").length;
  const completados = aestheticCases.filter(c => c.status === "completado").length;
  const totalBilled = aestheticCases.reduce((s, c) => s + (c.cost || 0), 0);
  const totalPaid   = aestheticCases.reduce((s, c) => s + (c.paid || 0), 0);

  return (
    <div>
      {/* Stats */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(130px,1fr))", gap: 12, marginBottom: 22 }}>
        {[
          { label: "Total casos",    value: aestheticCases.length, color: "#7c3aed", bg: "#f5f3ff", icon: "✨" },
          { label: "En proceso",     value: enProceso,             color: COLORS.warning, bg: "#fffbeb", icon: "⏳" },
          { label: "Completados",    value: completados,           color: COLORS.success, bg: "#f0fdf4", icon: "✅" },
          { label: "Facturado",      value: formatCLP(totalBilled),color: COLORS.accent,  bg: "#eff6ff", icon: "💰" },
          { label: "Cobrado",        value: formatCLP(totalPaid),  color: COLORS.success, bg: "#f0fdf4", icon: "✓"  },
        ].map(s => (
          <div key={s.label} style={{ background: s.bg, border: `1px solid ${s.color}22`, borderRadius: 12, padding: "14px 16px" }}>
            <div style={{ fontSize: 20, marginBottom: 4 }}>{s.icon}</div>
            <div style={{ fontWeight: 800, fontSize: 18, color: s.color }}>{s.value}</div>
            <div style={{ fontSize: 11, color: COLORS.textMuted, marginTop: 2 }}>{s.label}</div>
          </div>
        ))}
      </div>

      {/* Toolbar */}
      <div style={{ display: "flex", gap: 10, marginBottom: 18, flexWrap: "wrap" }}>
        <div style={{ position: "relative", flex: 1, minWidth: 180 }}>
          <span style={{ position: "absolute", left: 12, top: "50%", transform: "translateY(-50%)", fontSize: 14 }}>🔍</span>
          <input value={search} onChange={e => setSearch(e.target.value)}
            placeholder="Buscar paciente…"
            style={{ ...inputStyle, paddingLeft: 36 }} />
        </div>
        <select value={filterStatus} onChange={e => setFilterStatus(e.target.value)} style={{ ...inputStyle, width: 150 }}>
          <option value="">Todos los estados</option>
          {Object.entries(AESTHETIC_STATUS).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
        </select>
        <select value={filterTreat} onChange={e => setFilterTreat(e.target.value)} style={{ ...inputStyle, width: 180 }}>
          <option value="">Todos los tratamientos</option>
          {AESTHETIC_CATALOG.map(c => <option key={c.name} value={c.name}>{c.icon} {c.name}</option>)}
        </select>
        <button onClick={() => { setForm(defaultForm()); setPatSearch(""); setPatSugg([]); setShowForm(true); }}
          style={{ background: "#7c3aed", color: "#fff", border: "none", borderRadius: 8, padding: "8px 18px", fontWeight: 700, cursor: "pointer", fontSize: 13, display: "flex", alignItems: "center", gap: 6 }}>
          ✨ + Nuevo caso
        </button>
      </div>

      {/* Case cards */}
      {filtered.length === 0 ? (
        <div style={{ textAlign: "center", padding: "60px 20px", color: COLORS.textMuted }}>
          <div style={{ fontSize: 52, marginBottom: 12 }}>✨</div>
          <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 6 }}>Sin casos estéticos</div>
          <div style={{ fontSize: 13 }}>Registra el primer caso con el botón de arriba</div>
        </div>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
          {filtered.map(c => {
            const p = getPatient(c.patientId);
            const cat = getCatalog(c.treatment);
            const pct = c.sessions_total > 0 ? Math.round((c.sessions_done / c.sessions_total) * 100) : 0;
            const debt = (c.cost || 0) - (c.paid || 0);
            return (
              <div key={c.id} style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 14, padding: "18px 20px", cursor: "pointer" }}
                onClick={() => setDetail(c)}>
                <div style={{ display: "flex", justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
                  {/* Left info */}
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 8, flexWrap: "wrap" }}>
                      <span style={{ fontSize: 24 }}>{cat.icon}</span>
                      <div>
                        <div style={{ fontWeight: 700, fontSize: 15, color: COLORS.text }}>{c.treatment}</div>
                        <div style={{ fontSize: 13, color: COLORS.textMuted }}>{p?.name || "—"} {p?.rut && <span style={{ fontSize: 11 }}>· {p.rut}</span>}</div>
                      </div>
                      <AestheticStatusBadge status={c.status} />
                    </div>
                    {/* Session progress */}
                    <div style={{ marginBottom: 6 }}>
                      <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: COLORS.textMuted, marginBottom: 4 }}>
                        <span>Sesiones: {c.sessions_done}/{c.sessions_total}</span>
                        <span>{pct}%</span>
                      </div>
                      <div style={{ height: 8, background: COLORS.border, borderRadius: 4, overflow: "hidden" }}>
                        <div style={{ height: "100%", width: `${pct}%`, background: c.status === "completado" ? COLORS.success : "#7c3aed", borderRadius: 4, transition: "width 0.4s" }} />
                      </div>
                    </div>
                    <div style={{ fontSize: 12, color: COLORS.textMuted }}>
                      📅 Inicio: {formatDate(c.start_date)} {c.end_date && `→ ${formatDate(c.end_date)}`}
                    </div>
                    {c.goals && <div style={{ fontSize: 12, color: COLORS.textDim, marginTop: 4, fontStyle: "italic" }}>🎯 {c.goals}</div>}
                  </div>
                  {/* Right costs */}
                  <div style={{ textAlign: "right", flexShrink: 0 }}>
                    <div style={{ fontWeight: 800, fontSize: 18, color: COLORS.text }}>{formatCLP(c.cost)}</div>
                    <div style={{ fontSize: 12, color: debt > 0 ? COLORS.danger : COLORS.success, marginTop: 2 }}>
                      {debt > 0 ? `Debe: ${formatCLP(debt)}` : "✓ Pagado"}
                    </div>
                    {(c.photo_before || c.photo_after) && (
                      <div style={{ marginTop: 6, fontSize: 11, color: "#7c3aed" }}>📷 Fotos adjuntas</div>
                    )}
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* ── MODAL NUEVO CASO ─────────────────────────────────────── */}
      {showForm && (
        <div style={{ position: "fixed", inset: 0, background: "#00000099", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 18, padding: 28, width: "100%", maxWidth: 580, maxHeight: "92vh", overflowY: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
              <h3 style={{ color: COLORS.text, margin: 0 }}>✨ Nuevo Caso Estético</h3>
              <button onClick={() => setShowForm(false)} style={{ background: "none", border: "none", color: COLORS.textMuted, cursor: "pointer", fontSize: 22 }}>×</button>
            </div>

            <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
              {/* Paciente */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Paciente *</label>
                <div style={{ position: "relative" }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8, background: COLORS.bg, border: `1px solid ${form.patientId ? "#7c3aed" : COLORS.border}`, borderRadius: 8, padding: "8px 12px" }}>
                    <span>👤</span>
                    <input value={patSearch} onChange={e => handlePatSearch(e.target.value)}
                      placeholder="Buscar por nombre o RUT…"
                      style={{ flex: 1, border: "none", background: "transparent", outline: "none", fontSize: 13, color: COLORS.text }} />
                    {form.patientId && <span style={{ fontSize: 11, color: "#7c3aed", fontWeight: 700 }}>✓</span>}
                  </div>
                  {patSugg.length > 0 && (
                    <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, zIndex: 300, boxShadow: "0 8px 24px rgba(0,0,0,0.12)" }}>
                      {patSugg.map(pp => (
                        <div key={pp.id} onClick={() => { setPatSearch(pp.name); setForm(f => ({ ...f, patientId: String(pp.id) })); setPatSugg([]); }}
                          style={{ padding: "10px 14px", cursor: "pointer", display: "flex", justifyContent: "space-between", borderBottom: `1px solid ${COLORS.border}` }}
                          onMouseEnter={e => e.currentTarget.style.background = COLORS.bg}
                          onMouseLeave={e => e.currentTarget.style.background = ""}>
                          <span style={{ fontWeight: 600, color: COLORS.text }}>{pp.name}</span>
                          {pp.rut && <span style={{ color: COLORS.textMuted, fontSize: 12 }}>{pp.rut}</span>}
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>

              {/* Tratamiento */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Tratamiento estético</label>
                <select value={form.treatment} onChange={e => handleTreatmentChange(e.target.value)} style={inputStyle}>
                  {AESTHETIC_CATALOG.map(c => <option key={c.name} value={c.name}>{c.icon} {c.name}</option>)}
                </select>
              </div>

              {/* Fechas */}
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha de inicio</label>
                  <input type="date" value={form.start_date} onChange={e => setForm(f => ({ ...f, start_date: e.target.value }))} style={inputStyle} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha estimada fin</label>
                  <input type="date" value={form.end_date} onChange={e => setForm(f => ({ ...f, end_date: e.target.value }))} style={inputStyle} />
                </div>
              </div>

              {/* Sesiones y costo */}
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 12 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Sesiones planificadas</label>
                  <input type="number" min={1} value={form.sessions_total} onChange={e => setForm(f => ({ ...f, sessions_total: e.target.value }))} style={inputStyle} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Costo total ($)</label>
                  <input type="number" value={form.cost} onChange={e => setForm(f => ({ ...f, cost: e.target.value }))} placeholder="0" style={inputStyle} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Pagado ($)</label>
                  <input type="number" value={form.paid} onChange={e => setForm(f => ({ ...f, paid: e.target.value }))} placeholder="0" style={inputStyle} />
                </div>
              </div>

              {/* Estado */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Estado inicial</label>
                <select value={form.status} onChange={e => setForm(f => ({ ...f, status: e.target.value }))} style={inputStyle}>
                  {Object.entries(AESTHETIC_STATUS).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
                </select>
              </div>

              {/* Objetivos */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Objetivos / Expectativas del paciente</label>
                <input type="text" value={form.goals} onChange={e => setForm(f => ({ ...f, goals: e.target.value }))}
                  placeholder="Ej: mejorar color, cerrar espacios, sonrisa más armónica…" style={inputStyle} />
              </div>

              {/* Fotos */}
              <div style={{ background: COLORS.bg, borderRadius: 10, padding: "12px 14px" }}>
                <div style={{ fontWeight: 700, color: COLORS.textMuted, fontSize: 12, marginBottom: 10 }}>📷 Fotos (URL de imagen)</div>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
                  <div>
                    <label style={{ color: COLORS.textMuted, fontSize: 11, display: "block", marginBottom: 3 }}>Foto ANTES (URL)</label>
                    <input type="url" value={form.photo_before} onChange={e => setForm(f => ({ ...f, photo_before: e.target.value }))}
                      placeholder="https://…" style={{ ...inputStyle, fontSize: 11 }} />
                  </div>
                  <div>
                    <label style={{ color: COLORS.textMuted, fontSize: 11, display: "block", marginBottom: 3 }}>Foto DESPUÉS (URL)</label>
                    <input type="url" value={form.photo_after} onChange={e => setForm(f => ({ ...f, photo_after: e.target.value }))}
                      placeholder="https://…" style={{ ...inputStyle, fontSize: 11 }} />
                  </div>
                </div>
              </div>

              {/* Notas */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Notas clínicas</label>
                <textarea value={form.notes} onChange={e => setForm(f => ({ ...f, notes: e.target.value }))}
                  placeholder="Observaciones, indicaciones previas, consideraciones…"
                  rows={3} style={{ ...inputStyle, resize: "vertical", fontFamily: "inherit" }} />
              </div>
            </div>

            <div style={{ display: "flex", gap: 10, marginTop: 22 }}>
              <button onClick={saveCase}
                style={{ flex: 1, background: "#7c3aed", color: "#fff", border: "none", borderRadius: 8, padding: "12px", fontWeight: 700, cursor: "pointer", fontSize: 15 }}>
                ✓ Guardar caso
              </button>
              <button onClick={() => setShowForm(false)}
                style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "12px", cursor: "pointer" }}>
                Cancelar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ── MODAL DETALLE / SESIONES ──────────────────────────────── */}
      {detail && (
        <div style={{ position: "fixed", inset: 0, background: "#00000099", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 18, width: "100%", maxWidth: 600, maxHeight: "92vh", overflowY: "auto" }}>
            {/* Header */}
            <div style={{ background: "linear-gradient(135deg, #7c3aed 0%, #5b21b6 100%)", borderRadius: "18px 18px 0 0", padding: "20px 24px" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
                <div>
                  <div style={{ fontSize: 32, marginBottom: 4 }}>{getCatalog(detail.treatment).icon}</div>
                  <div style={{ color: "#fff", fontWeight: 800, fontSize: 18 }}>{detail.treatment}</div>
                  <div style={{ color: "#ddd6fe", fontSize: 13, marginTop: 4 }}>
                    {getPatient(detail.patientId)?.name} · {getPatient(detail.patientId)?.rut}
                  </div>
                </div>
                <button onClick={() => setDetail(null)}
                  style={{ background: "#ffffff22", border: "none", color: "#fff", borderRadius: 8, padding: "6px 12px", cursor: "pointer", fontSize: 16 }}>×</button>
              </div>
              {/* Progress bar in header */}
              <div style={{ marginTop: 14 }}>
                <div style={{ display: "flex", justifyContent: "space-between", color: "#ddd6fe", fontSize: 12, marginBottom: 6 }}>
                  <span>Progreso: {detail.sessions_done}/{detail.sessions_total} sesiones</span>
                  <span>{detail.sessions_total > 0 ? Math.round(detail.sessions_done/detail.sessions_total*100) : 0}%</span>
                </div>
                <div style={{ height: 10, background: "#ffffff33", borderRadius: 5, overflow: "hidden" }}>
                  <div style={{ height: "100%", width: `${detail.sessions_total > 0 ? Math.round(detail.sessions_done/detail.sessions_total*100) : 0}%`, background: "#a78bfa", borderRadius: 5, transition: "width 0.4s" }} />
                </div>
              </div>
            </div>

            <div style={{ padding: "24px 24px" }}>
              {/* Info grid */}
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12, marginBottom: 20 }}>
                {[
                  { label: "Estado",       value: <AestheticStatusBadge status={detail.status} /> },
                  { label: "Inicio",       value: formatDate(detail.start_date) },
                  { label: "Fin estimado", value: detail.end_date ? formatDate(detail.end_date) : "—" },
                  { label: "Costo total",  value: formatCLP(detail.cost) },
                ].map(row => (
                  <div key={row.label} style={{ background: COLORS.bg, borderRadius: 8, padding: "10px 14px" }}>
                    <div style={{ fontSize: 10, color: COLORS.textMuted, fontWeight: 700, marginBottom: 4 }}>{row.label.toUpperCase()}</div>
                    <div style={{ fontWeight: 600, color: COLORS.text, fontSize: 13 }}>{row.value}</div>
                  </div>
                ))}
              </div>

              {/* Payment bar */}
              <div style={{ background: COLORS.bg, borderRadius: 10, padding: "14px 16px", marginBottom: 20 }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
                  <span style={{ fontWeight: 700, color: COLORS.text, fontSize: 13 }}>💳 Pagos</span>
                  <span style={{ color: (detail.cost - detail.paid) > 0 ? COLORS.danger : COLORS.success, fontWeight: 700, fontSize: 13 }}>
                    {(detail.cost - detail.paid) > 0 ? `Debe: ${formatCLP(detail.cost - detail.paid)}` : "✓ Pagado completo"}
                  </span>
                </div>
                <div style={{ height: 8, background: COLORS.border, borderRadius: 4, overflow: "hidden", marginBottom: 10 }}>
                  <div style={{ height: "100%", width: `${detail.cost > 0 ? Math.min(100, Math.round(detail.paid/detail.cost*100)) : 0}%`, background: COLORS.success, borderRadius: 4 }} />
                </div>
                <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                  <span style={{ fontSize: 12, color: COLORS.textMuted, flexShrink: 0 }}>Pagado: {formatCLP(detail.paid)} / {formatCLP(detail.cost)}</span>
                  <input type="number" defaultValue={detail.paid} onBlur={e => updatePayment(detail.id, e.target.value)}
                    style={{ ...inputStyle, width: 110, fontSize: 12, padding: "5px 8px", marginLeft: "auto" }}
                    placeholder="Actualizar pago" />
                </div>
              </div>

              {/* Objectives & Notes */}
              {detail.goals && (
                <div style={{ background: "#f5f3ff", border: "1px solid #ddd6fe", borderRadius: 10, padding: "10px 14px", marginBottom: 14 }}>
                  <div style={{ fontSize: 10, fontWeight: 700, color: "#7c3aed", marginBottom: 4 }}>🎯 OBJETIVOS</div>
                  <div style={{ fontSize: 13, color: COLORS.text }}>{detail.goals}</div>
                </div>
              )}
              {detail.notes && (
                <div style={{ background: "#fffbeb", border: "1px solid #fde68a", borderRadius: 10, padding: "10px 14px", marginBottom: 14 }}>
                  <div style={{ fontSize: 10, fontWeight: 700, color: COLORS.warning, marginBottom: 4 }}>📋 NOTAS CLÍNICAS</div>
                  <div style={{ fontSize: 13, color: COLORS.text }}>{detail.notes}</div>
                </div>
              )}

              {/* Before/After photos */}
              {(detail.photo_before || detail.photo_after) && (
                <div style={{ marginBottom: 20 }}>
                  <div style={{ fontWeight: 700, fontSize: 13, color: COLORS.text, marginBottom: 10 }}>📷 Fotografías</div>
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
                    {["before", "after"].map(type => {
                      const url = type === "before" ? detail.photo_before : detail.photo_after;
                      const label = type === "before" ? "ANTES" : "DESPUÉS";
                      return (
                        <div key={type} style={{ background: COLORS.bg, borderRadius: 10, overflow: "hidden", border: `1px solid ${COLORS.border}` }}>
                          <div style={{ padding: "6px 10px", fontSize: 10, fontWeight: 700, color: type === "before" ? COLORS.warning : COLORS.success, background: type === "before" ? "#fffbeb" : "#f0fdf4" }}>
                            {label}
                          </div>
                          {url ? (
                            <img src={url} alt={label} style={{ width: "100%", height: 140, objectFit: "cover", display: "block" }}
                              onError={e => { e.target.style.display = "none"; }} />
                          ) : (
                            <div style={{ height: 100, display: "flex", alignItems: "center", justifyContent: "center", color: COLORS.textDim, fontSize: 12 }}>Sin foto</div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}

              {/* Session log */}
              <div>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
                  <div style={{ fontWeight: 700, fontSize: 14, color: COLORS.text }}>📅 Registro de sesiones</div>
                  {detail.status !== "completado" && detail.status !== "cancelado" && (
                    <button onClick={() => setShowAddSession(true)}
                      style={{ background: "#7c3aed", color: "#fff", border: "none", borderRadius: 8, padding: "6px 14px", fontWeight: 700, cursor: "pointer", fontSize: 12 }}>
                      + Registrar sesión
                    </button>
                  )}
                </div>

                {/* Add session form */}
                {showAddSession && (
                  <div style={{ background: "#f5f3ff", border: "1px dashed #7c3aed55", borderRadius: 10, padding: "12px 14px", marginBottom: 12 }}>
                    <div style={{ fontWeight: 700, fontSize: 12, color: "#7c3aed", marginBottom: 8 }}>
                      Sesión #{(detail.sessions_done || 0) + 1} · {new Date().toLocaleDateString("es-CL", { day: "numeric", month: "long", year: "numeric" })}
                    </div>
                    <textarea value={sessionNote} onChange={e => setSessionNote(e.target.value)}
                      placeholder="Describe lo realizado en esta sesión: procedimientos, observaciones, indicaciones post-tratamiento…"
                      rows={3} style={{ ...inputStyle, width: "100%", resize: "vertical", fontFamily: "inherit", marginBottom: 8, boxSizing: "border-box" }} />
                    <div style={{ display: "flex", gap: 8 }}>
                      <button onClick={addSessionToCase}
                        style={{ background: "#7c3aed", color: "#fff", border: "none", borderRadius: 8, padding: "8px 16px", fontWeight: 700, cursor: "pointer", fontSize: 13 }}>
                        ✓ Guardar sesión
                      </button>
                      <button onClick={() => { setShowAddSession(false); setSessionNote(""); }}
                        style={{ background: "none", border: `1px solid ${COLORS.border}`, color: COLORS.textMuted, borderRadius: 8, padding: "8px 12px", cursor: "pointer", fontSize: 13 }}>
                        Cancelar
                      </button>
                    </div>
                  </div>
                )}

                {/* Session history */}
                {(detail.session_log || []).length === 0 ? (
                  <div style={{ color: COLORS.textDim, fontSize: 13, padding: "12px 0" }}>Sin sesiones registradas aún.</div>
                ) : (
                  <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                    {[...(detail.session_log || [])].reverse().map((s, i) => (
                      <div key={i} style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, padding: "12px 16px", display: "flex", gap: 12 }}>
                        <div style={{ width: 28, height: 28, borderRadius: "50%", background: "#7c3aed", color: "#fff", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12, fontWeight: 800, flexShrink: 0 }}>
                          {s.number}
                        </div>
                        <div style={{ flex: 1 }}>
                          <div style={{ fontWeight: 600, fontSize: 12, color: COLORS.textMuted, marginBottom: 4 }}>{formatDate(s.date)}</div>
                          <div style={{ fontSize: 13, color: COLORS.text }}>{s.note}</div>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>

              {/* Footer actions */}
              <div style={{ display: "flex", gap: 10, marginTop: 20, paddingTop: 16, borderTop: `1px solid ${COLORS.border}`, flexWrap: "wrap" }}>
                <select value={detail.status} onChange={e => updateStatus(detail.id, e.target.value)}
                  style={{ ...inputStyle, flex: 1, minWidth: 140 }}>
                  {Object.entries(AESTHETIC_STATUS).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
                </select>
                <button onClick={() => deleteCase(detail.id)}
                  style={{ background: COLORS.danger + "12", color: COLORS.danger, border: `1px solid ${COLORS.danger}33`, borderRadius: 8, padding: "9px 16px", fontWeight: 600, cursor: "pointer", fontSize: 13 }}>
                  🗑 Eliminar caso
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function BudgetView({ budgets, setBudgets, patients, treatments, setTreatments }) {
  const getPatient = (id) => patients.find(p => p.id === Number(id));

  // List state
  const [search, setSearch] = useState("");
  const [filterStatus, setFilterStatus] = useState("");

  // Form state
  const [showForm, setShowForm] = useState(false);
  const [patSearch, setPatSearch] = useState("");
  const [patSugg, setPatSugg] = useState([]);
  const [form, setForm] = useState({ patientId: "", date: today(), validUntil: addDays(today(), 30), items: [], discount: 0, notes: "", status: "borrador" });
  const [newItem, setNewItem] = useState({ procedure: "Limpieza dental", tooth: "-", quantity: 1, unitPrice: "" });

  // Preview state
  const [preview, setPreview] = useState(null); // budget object

  // Certificado de recepción de dinero
  const [receiptBudget, setReceiptBudget] = useState(null); // budget al que se asocia
  const [receiptForm, setReceiptForm] = useState({ amount: "", paymentMethod: "efectivo", receiptNumber: "", date: today(), concept: "" });

  // Edit state
  const [showEditForm, setShowEditForm] = useState(false);
  const [editId, setEditId] = useState(null);
  const [editForm, setEditForm] = useState({ patientId: "", date: today(), validUntil: "", items: [], discount: 0, notes: "", status: "borrador" });
  const [editPatSearch, setEditPatSearch] = useState("");
  const [editPatSugg, setEditPatSugg] = useState([]);
  const [editNewItem, setEditNewItem] = useState({ procedure: "Limpieza dental", tooth: "-", quantity: 1, unitPrice: "" });

  const resetForm = () => {
    setForm({ patientId: "", date: today(), validUntil: addDays(today(), 30), items: [], discount: 0, notes: "", status: "borrador" });
    setPatSearch(""); setPatSugg([]); setNewItem({ procedure: "Limpieza dental", tooth: "-", quantity: 1, unitPrice: "" });
  };

  // Computed totals
  const calcSubtotal = (items) => items.reduce((s, it) => s + (it.quantity * it.unitPrice), 0);
  const calcDiscount = (items, pct) => Math.round(calcSubtotal(items) * pct / 100);
  const calcTotal = (items, pct) => calcSubtotal(items) - calcDiscount(items, pct);

  // Patient search
  const handlePatSearch = (val) => {
    setPatSearch(val);
    setForm(f => ({ ...f, patientId: "" }));
    if (!val.trim()) { setPatSugg([]); return; }
    const q = val.toLowerCase().replace(/\./g, "").replace(/-/g, "");
    setPatSugg(patients.filter(p => p.name?.toLowerCase().includes(q) || p.rut?.replace(/\./g,"").replace(/-/g,"").toLowerCase().includes(q)).slice(0, 6));
  };

  // Add line item
  const addItem = () => {
    if (!newItem.procedure) { alert("Selecciona un procedimiento."); return; }
    if (!newItem.unitPrice || Number(newItem.unitPrice) <= 0) { alert("Ingresa el precio unitario."); return; }
    setForm(f => ({ ...f, items: [...f.items, { ...newItem, unitPrice: Number(newItem.unitPrice), id: Date.now() }] }));
    setNewItem({ procedure: "Limpieza dental", tooth: "-", quantity: 1, unitPrice: "" });
  };

  // Si el usuario escribió el nombre completo pero no alcanzó a hacer clic en la sugerencia, intenta resolverlo igual
  const resolvePatientId = (patientId, search) => {
    if (patientId) return patientId;
    const q = search.trim().toLowerCase();
    if (!q) return "";
    const match = patients.find(p => p.name?.trim().toLowerCase() === q);
    return match ? String(match.id) : "";
  };

  // Save budget to Supabase
  const saveBudget = async () => {
    const resolvedId = resolvePatientId(form.patientId, patSearch);
    if (!resolvedId) { alert("Selecciona un paciente de la lista de sugerencias (haz clic sobre su nombre)."); return; }
    if (form.items.length === 0) { alert("Agrega al menos un procedimiento con el botón \"+\" antes de guardar."); return; }
    const { data, error } = await supabase.from("budgets").insert([{
      patient_id: Number(resolvedId), date: form.date,
      valid_until: form.validUntil || null, items: form.items,
      discount: Number(form.discount) || 0, notes: form.notes, status: form.status,
    }]).select().single();
    if (!error) { setBudgets(prev => [toBudget(data), ...prev]); resetForm(); setShowForm(false); }
    else alert("Error guardando: " + error.message);
  };

  // Update status
  const updateStatus = async (id, status) => {
    await supabase.from("budgets").update({ status }).eq("id", id);
    setBudgets(prev => prev.map(b => b.id === id ? { ...b, status } : b));
    if (preview?.id === id) setPreview(p => ({ ...p, status }));
  };

  // Delete
  const deleteBudget = async (id) => {
    if (!window.confirm("¿Eliminar este presupuesto?")) return;
    await supabase.from("budgets").delete().eq("id", id);
    setBudgets(prev => prev.filter(b => b.id !== id));
    if (preview?.id === id) setPreview(null);
  };

  // Open edit modal pre-filled
  const openEdit = (b) => {
    const p = getPatient(b.patientId);
    setEditId(b.id);
    setEditForm({
      patientId: String(b.patientId),
      date: b.date,
      validUntil: b.valid_until || "",
      items: (b.items || []).map(it => ({ ...it, id: it.id || Date.now() + Math.random() })),
      discount: b.discount || 0,
      notes: b.notes || "",
      status: b.status || "borrador",
    });
    setEditPatSearch(p?.name || "");
    setEditPatSugg([]);
    setEditNewItem({ procedure: "Limpieza dental", tooth: "-", quantity: 1, unitPrice: "" });
    setShowEditForm(true);
  };

  const handleEditPatSearch = (val) => {
    setEditPatSearch(val);
    setEditForm(f => ({ ...f, patientId: "" }));
    if (!val.trim()) { setEditPatSugg([]); return; }
    const q = val.toLowerCase().replace(/\./g, "").replace(/-/g, "");
    setEditPatSugg(patients.filter(p => p.name?.toLowerCase().includes(q) || p.rut?.replace(/\./g,"").replace(/-/g,"").toLowerCase().includes(q)).slice(0, 6));
  };

  const addEditItem = () => {
    if (!editNewItem.procedure) { alert("Selecciona un procedimiento."); return; }
    if (!editNewItem.unitPrice || Number(editNewItem.unitPrice) <= 0) { alert("Ingresa el precio unitario."); return; }
    setEditForm(f => ({ ...f, items: [...f.items, { ...editNewItem, unitPrice: Number(editNewItem.unitPrice), id: Date.now() }] }));
    setEditNewItem({ procedure: "Limpieza dental", tooth: "-", quantity: 1, unitPrice: "" });
  };

  const saveEdit = async () => {
    const resolvedEditId = resolvePatientId(editForm.patientId, editPatSearch);
    if (!resolvedEditId) { alert("Selecciona un paciente de la lista de sugerencias (haz clic sobre su nombre)."); return; }
    if (editForm.items.length === 0) { alert("Agrega al menos un procedimiento con el botón \"+\" antes de guardar."); return; }
    const { data, error } = await supabase.from("budgets").update({
      patient_id: Number(resolvedEditId),
      date: editForm.date,
      valid_until: editForm.validUntil || null,
      items: editForm.items,
      discount: Number(editForm.discount) || 0,
      notes: editForm.notes,
      status: editForm.status,
    }).eq("id", editId).select().single();
    if (!error) {
      const updated = toBudget(data);
      setBudgets(prev => prev.map(b => b.id === editId ? updated : b));
      if (preview?.id === editId) setPreview(updated);
      setShowEditForm(false);
    } else alert("Error guardando: " + error.message);
  };

  // Convertir presupuesto en tratamientos del historial clínico
  const createTreatmentsFromBudget = async (budget) => {
    const p = getPatient(budget.patientId);
    const items = budget.items || [];
    if (items.length === 0) { alert("Este presupuesto no tiene ítems."); return; }
    if (!window.confirm(
      `¿Agregar ${items.length} tratamiento${items.length !== 1 ? "s" : ""} al historial clínico de ${p?.name || "este paciente"}?\n\nSe crearán como "Planificado" con el costo del presupuesto.`
    )) return;

    const rows = items.map(it => ({
      patient_id: Number(budget.patientId),
      date: today(),
      procedure: it.procedure,
      tooth: it.tooth || "-",
      cost: Number(it.unitPrice) * Number(it.quantity),
      paid: 0,
      status: "planificado",
      notes: `Generado desde presupuesto #${String(budget.id).padStart(4, "0")}`,
    }));

    const { data, error } = await supabase.from("treatments").insert(rows).select();
    if (error) { alert("Error al crear tratamientos: " + error.message); return; }

    setTreatments(prev => [...prev, ...(data || []).map(toTreat)]);
    // Marcar presupuesto como aceptado si no lo estaba
    if (budget.status !== "aceptado") await updateStatus(budget.id, "aceptado");
    alert(`✅ Se crearon ${(data || []).length} tratamiento${(data || []).length !== 1 ? "s" : ""} en el historial clínico de ${p?.name}.`);
  };

  // Send budget by email via mailto
  const sendBudgetEmail = (budget) => {
    const p = getPatient(budget.patientId);
    if (!p?.email) { alert("Este paciente no tiene correo registrado. Agrégalo en su ficha."); return; }
    const sub = calcSubtotal(budget.items);
    const disc = calcDiscount(budget.items, budget.discount);
    const total = calcTotal(budget.items, budget.discount);
    const num = `N° ${String(budget.id).padStart(4, "0")}`;

    const itemLines = (budget.items || []).map((it, i) =>
      `  ${i + 1}. ${it.procedure}${it.tooth && it.tooth !== "-" ? ` (FDI ${it.tooth})` : ""}  x${it.quantity}  ${formatCLP(it.unitPrice)}  →  ${formatCLP(it.quantity * it.unitPrice)}`
    ).join("\n");

    const discLine = budget.discount > 0 ? `\nDescuento (${budget.discount}%):   -${formatCLP(disc)}` : "";

    const body = `Estimado/a ${p.name},

Junto con saludar, le hacemos llegar el Presupuesto Dental ${num} de Clínica Olimpia.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  PRESUPUESTO DENTAL  ${num}
  Fecha: ${formatDate(budget.date)}${budget.valid_until ? `   |   Válido hasta: ${formatDate(budget.valid_until)}` : ""}
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

PROCEDIMIENTOS:
${itemLines}

────────────────────────────────
Subtotal:   ${formatCLP(sub)}${discLine}
TOTAL:      ${formatCLP(total)}
────────────────────────────────

${budget.notes ? `Observaciones:\n${budget.notes}\n\n` : ""}Para consultas o agendar su hora, no dude en contactarnos.

Saludos cordiales,
Dra. María Florencia Muñoz — Cirujano Dentista
Clínica Olimpia · Arturo Prat 350, Of. 506 · Temuco`;

    const mailto = `mailto:${p.email}?subject=${encodeURIComponent(`Presupuesto Dental ${num} — Clínica Olimpia`)}&body=${encodeURIComponent(body)}`;
    window.open(mailto, "_blank");
    if (budget.status === "borrador") updateStatus(budget.id, "enviado");
  };

  // Export PDF
  const exportPDF = (budget) => {
    const p = getPatient(budget.patientId);
    const sub = calcSubtotal(budget.items);
    const disc = calcDiscount(budget.items, budget.discount);
    const total = calcTotal(budget.items, budget.discount);
    const budgetNum = `N° ${String(budget.id).padStart(4, "0")}`;

    const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });

    // Header background
    doc.setFillColor(30, 58, 110);
    doc.rect(0, 0, 210, 38, "F");
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(22);
    doc.setFont("helvetica", "bold");
    doc.text("Clínica Olimpia", 14, 17);
    doc.setFontSize(9);
    doc.setFont("helvetica", "normal");
    doc.text("Arturo Prat 350, Of. 506 · Temuco, La Araucanía", 14, 25);
    doc.text("Dra. María Florencia Muñoz · Cirujano Dentista", 14, 31);

    // Budget title
    doc.setTextColor(30, 58, 110);
    doc.setFontSize(18);
    doc.setFont("helvetica", "bold");
    doc.text("PRESUPUESTO DENTAL", 14, 52);

    // Budget meta (top right)
    doc.setFontSize(9);
    doc.setFont("helvetica", "normal");
    doc.setTextColor(100, 116, 139);
    doc.text(budgetNum, 196, 52, { align: "right" });
    doc.text(`Fecha: ${formatDate(budget.date)}`, 196, 59, { align: "right" });
    if (budget.valid_until) doc.text(`Válido hasta: ${formatDate(budget.valid_until)}`, 196, 66, { align: "right" });

    // Patient info box
    doc.setFillColor(240, 244, 248);
    doc.roundedRect(14, 57, 125, 24, 3, 3, "F");
    doc.setFontSize(8);
    doc.setFont("helvetica", "bold");
    doc.setTextColor(100, 116, 139);
    doc.text("PACIENTE", 18, 64);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(11);
    doc.setTextColor(30, 41, 59);
    doc.text(p?.name || "—", 18, 71);
    doc.setFont("helvetica", "normal");
    doc.setFontSize(9);
    doc.setTextColor(100, 116, 139);
    const metaLine = [p?.rut && `RUT: ${p.rut}`, p?.phone && `Tel: ${p.phone}`, p?.email].filter(Boolean).join("   ·   ");
    if (metaLine) doc.text(metaLine, 18, 77);

    // Status badge
    const st = BUDGET_STATUS[budget.status] || BUDGET_STATUS.borrador;
    doc.setFillColor(st.bg.startsWith("#f0f") ? 240 : 239, st.bg.startsWith("#f0f") ? 253 : 246, st.bg.startsWith("#f0f") ? 244 : 255);
    doc.setFontSize(9);
    doc.setFont("helvetica", "bold");
    doc.setTextColor(5, 150, 105);
    doc.text(st.label.toUpperCase(), 155, 70);

    // Items table
    autoTable(doc, {
      startY: 87,
      head: [["N°", "Procedimiento", "Pieza FDI", "Cant.", "Precio Unit.", "Subtotal"]],
      body: budget.items.map((it, i) => [
        i + 1,
        it.procedure,
        it.tooth && it.tooth !== "-" ? `FDI ${it.tooth}` : "—",
        it.quantity,
        formatCLP(it.unitPrice),
        formatCLP(it.quantity * it.unitPrice),
      ]),
      headStyles: { fillColor: [37, 99, 235], textColor: 255, fontStyle: "bold", fontSize: 9, halign: "center" },
      bodyStyles: { fontSize: 9, textColor: [30, 41, 59] },
      alternateRowStyles: { fillColor: [247, 250, 252] },
      columnStyles: {
        0: { halign: "center", cellWidth: 10 },
        2: { halign: "center", cellWidth: 22 },
        3: { halign: "center", cellWidth: 14 },
        4: { halign: "right", cellWidth: 32 },
        5: { halign: "right", cellWidth: 32 },
      },
      margin: { left: 14, right: 14 },
      tableLineColor: [226, 232, 240],
      tableLineWidth: 0.1,
    });

    let y = doc.lastAutoTable.finalY + 6;

    // Totals
    const rX = 196, lX = 140;
    doc.setFontSize(9);
    doc.setFont("helvetica", "normal");
    doc.setTextColor(100, 116, 139);
    doc.text("Subtotal:", lX, y);
    doc.text(formatCLP(sub), rX, y, { align: "right" });
    y += 7;
    if (budget.discount > 0) {
      doc.text(`Descuento (${budget.discount}%):`, lX, y);
      doc.setTextColor(220, 38, 38);
      doc.text(`- ${formatCLP(disc)}`, rX, y, { align: "right" });
      y += 7;
      doc.setTextColor(100, 116, 139);
    }
    // Total box
    doc.setFillColor(37, 99, 235);
    doc.roundedRect(130, y - 1, 66, 13, 2, 2, "F");
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(11);
    doc.setFont("helvetica", "bold");
    doc.text("TOTAL:", 134, y + 7);
    doc.text(formatCLP(total), rX, y + 7, { align: "right" });
    y += 20;

    // Notes
    if (budget.notes) {
      doc.setFontSize(9);
      doc.setFont("helvetica", "bold");
      doc.setTextColor(30, 41, 59);
      doc.text("Observaciones:", 14, y);
      doc.setFont("helvetica", "normal");
      doc.setTextColor(100, 116, 139);
      const noteLines = doc.splitTextToSize(budget.notes, 182);
      doc.text(noteLines, 14, y + 6);
      y += 6 + noteLines.length * 5 + 6;
    }

    // Firma del paciente (izquierda) y firma + timbre de la Dra. (derecha)
    const sigW = 46, sigH = sigW / FIRMA_TIMBRE_RATIO;
    const sigY = Math.min(Math.max(y + 10, 232), 282 - 8);
    doc.addImage(FIRMA_TIMBRE, "PNG", 160 - sigW / 2, sigY - sigH + 4, sigW, sigH);
    doc.setDrawColor(200, 210, 220);
    doc.line(14, sigY, 85, sigY);
    doc.setFontSize(8);
    doc.setFont("helvetica", "normal");
    doc.setTextColor(100, 116, 139);
    doc.text("Firma y aceptación del paciente", 14, sigY + 5);

    // Footer
    doc.setFillColor(240, 244, 248);
    doc.rect(0, 282, 210, 15, "F");
    doc.setFontSize(8);
    doc.setFont("helvetica", "italic");
    doc.setTextColor(148, 163, 184);
    doc.text("Este presupuesto es referencial y tiene una validez de 30 días desde su fecha de emisión. Los precios están sujetos a cambio.", 105, 289, { align: "center" });
    doc.text("Clínica Olimpia · Arturo Prat 350, Of. 506 · Temuco", 105, 294, { align: "center" });

    doc.save(`Presupuesto_${p?.name?.replace(/ /g, "_") || "Paciente"}_${budget.date}.pdf`);
  };

  // Abrir modal de certificado pre-llenado desde un presupuesto
  const openReceipt = (budget) => {
    const total = calcTotal(budget.items || [], budget.discount || 0);
    const procList = (budget.items || []).map(it => it.procedure).join(", ");
    setReceiptBudget(budget);
    setReceiptForm({
      amount: String(total),
      paymentMethod: "efectivo",
      receiptNumber: "",
      date: today(),
      concept: procList || "Tratamiento dental",
    });
  };

  const PAYMENT_METHOD_LABEL = { efectivo: "Efectivo", debito: "Tarjeta de Débito", credito: "Tarjeta de Crédito" };

  // Exportar certificado de recepción de dinero en PDF (con QR verificable)
  const exportReceiptPDF = async () => {
    if (!receiptBudget) return;
    const p = getPatient(receiptBudget.patientId);
    const amountNum = Number(receiptForm.amount) || 0;
    if (amountNum <= 0) { alert("Ingresa el monto recibido."); return; }
    if (!receiptForm.receiptNumber) { alert("Ingresa el número de boleta asociado."); return; }

    // Código único de verificación
    const rawId = (typeof crypto !== "undefined" && crypto.randomUUID) ? crypto.randomUUID() : `${Date.now()}${Math.random()}`;
    const code = `OL-${rawId.replace(/-/g, "").slice(0, 8).toUpperCase()}`;

    // Guardar el certificado en Supabase para que sea verificable
    const { error: saveError } = await supabase.from("receipts").insert([{
      code,
      patient_id: Number(receiptBudget.patientId),
      budget_id: receiptBudget.id || null,
      amount: amountNum,
      payment_method: receiptForm.paymentMethod,
      receipt_number: receiptForm.receiptNumber,
      concept: receiptForm.concept || "Tratamiento dental",
      date: receiptForm.date,
    }]);
    if (saveError) { alert("Error guardando el certificado: " + saveError.message); return; }

    // Generar QR que apunta a la página de verificación pública
    const verifyUrl = `${SITE_URL}#verificar=${code}`;
    let qrDataUrl = "";
    try { qrDataUrl = await QRCode.toDataURL(verifyUrl, { margin: 1, width: 240 }); }
    catch (e) { console.error("Error generando QR:", e); }

    const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });

    // Header
    doc.setFillColor(30, 58, 110);
    doc.rect(0, 0, 210, 34, "F");
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(20);
    doc.setFont("helvetica", "bold");
    doc.text("Clínica Olimpia", 14, 15);
    doc.setFontSize(9);
    doc.setFont("helvetica", "normal");
    doc.text("Arturo Prat 350, Of. 506 · Temuco, La Araucanía", 14, 22);
    doc.text("Dra. María Florencia Muñoz · Cirujano Dentista", 14, 28);

    // Título
    doc.setTextColor(30, 58, 110);
    doc.setFontSize(17);
    doc.setFont("helvetica", "bold");
    doc.text("CERTIFICADO DE RECEPCIÓN DE DINERO", 105, 48, { align: "center" });
    doc.setDrawColor(37, 99, 235);
    doc.setLineWidth(0.6);
    doc.line(45, 52, 165, 52);

    doc.setFontSize(9);
    doc.setFont("helvetica", "normal");
    doc.setTextColor(100, 116, 139);
    doc.text(`Fecha: ${formatDate(receiptForm.date)}`, 196, 62, { align: "right" });

    // Cuerpo — texto tipo declaración
    let y = 74;
    doc.setFontSize(11);
    doc.setTextColor(30, 41, 59);
    doc.setFont("helvetica", "normal");

    const bodyLine = (label, value) => {
      doc.setFont("helvetica", "bold");
      doc.text(label, 20, y);
      doc.setFont("helvetica", "normal");
      const labelW = doc.getTextWidth(label);
      doc.text(value, 20 + labelW + 2, y);
      y += 10;
    };

    doc.text("Se certifica haber recibido de:", 20, y);
    y += 10;
    bodyLine("Paciente:", p?.name || "—");
    if (p?.rut) bodyLine("RUT:", p.rut);
    bodyLine("La suma de:", formatCLP(amountNum));

    // Concepto (multi-línea)
    doc.setFont("helvetica", "bold");
    doc.text("Por concepto de:", 20, y);
    doc.setFont("helvetica", "normal");
    const conceptLines = doc.splitTextToSize(receiptForm.concept || "Tratamiento dental", 165);
    doc.text(conceptLines, 20, y + 7);
    y += 7 + conceptLines.length * 6 + 6;

    bodyLine("Medio de pago:", PAYMENT_METHOD_LABEL[receiptForm.paymentMethod]);
    bodyLine("N° de boleta asociado:", receiptForm.receiptNumber);
    if (receiptBudget.id) bodyLine("Presupuesto asociado:", `N° ${String(receiptBudget.id).padStart(4, "0")}`);

    y += 6;
    doc.setFontSize(9);
    doc.setFont("helvetica", "italic");
    doc.setTextColor(100, 116, 139);
    doc.text("Este documento certifica la recepción del pago indicado y no reemplaza la boleta o factura tributaria emitida.", 20, y, { maxWidth: 170 });

    // Zona de timbre, QR de verificación y firma
    const boxY = 195;
    doc.setDrawColor(200, 210, 220);
    doc.setLineWidth(0.3);

    // QR de verificación
    if (qrDataUrl) doc.addImage(qrDataUrl, "PNG", 30, boxY, 32, 32);
    doc.setFontSize(7);
    doc.setFont("helvetica", "normal");
    doc.setTextColor(100, 116, 139);
    doc.text("Escanee para verificar", 46, boxY + 36, { align: "center" });
    doc.setFont("helvetica", "bold");
    doc.setFontSize(8);
    doc.setTextColor(30, 41, 59);
    doc.text(code, 46, boxY + 41, { align: "center" });

    // Firma y timbre de la Dra.
    const sigW = 46, sigH = sigW / FIRMA_TIMBRE_RATIO;
    doc.addImage(FIRMA_TIMBRE, "PNG", 160 - sigW / 2, boxY - 2, sigW, sigH);

    // Footer
    doc.setFillColor(240, 244, 248);
    doc.rect(0, 282, 210, 15, "F");
    doc.setFontSize(8);
    doc.setFont("helvetica", "italic");
    doc.setTextColor(148, 163, 184);
    doc.text(`Verifique este documento en ${SITE_URL}#verificar=${code}`, 105, 291, { align: "center" });

    doc.save(`Certificado_Pago_${p?.name?.replace(/ /g, "_") || "Paciente"}_${receiptForm.date}.pdf`);
    setReceiptBudget(null);
  };

  // Filtered list
  const filtered = [...budgets]
    .filter(b => {
      const p = getPatient(b.patientId);
      const q = search.toLowerCase();
      return (!search || (p?.name || "").toLowerCase().includes(q) || (p?.rut || "").includes(q))
        && (!filterStatus || b.status === filterStatus);
    })
    .sort((a, b) => b.id - a.id);

  // Stats
  const total_budgets = budgets.length;
  const total_aceptados = budgets.filter(b => b.status === "aceptado").length;
  const total_pendientes = budgets.filter(b => ["borrador", "enviado"].includes(b.status)).length;
  const total_revenue = budgets.filter(b => b.status === "aceptado")
    .reduce((s, b) => s + calcTotal(b.items || [], b.discount || 0), 0);

  return (
    <div>
      {/* Stats strip */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(130px, 1fr))", gap: 12, marginBottom: 22 }}>
        {[
          { label: "Total presupuestos", value: total_budgets, color: COLORS.accent, icon: "📋" },
          { label: "Pendientes",         value: total_pendientes, color: COLORS.warning, icon: "⏳" },
          { label: "Aceptados",          value: total_aceptados, color: COLORS.success, icon: "✅" },
          { label: "Ingresos potenciales", value: formatCLP(total_revenue), color: COLORS.success, icon: "💰" },
        ].map(s => (
          <div key={s.label} style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 12, padding: "14px 16px" }}>
            <div style={{ fontSize: 18, marginBottom: 4 }}>{s.icon}</div>
            <div style={{ fontWeight: 800, fontSize: 20, color: s.color }}>{s.value}</div>
            <div style={{ fontSize: 11, color: COLORS.textMuted, marginTop: 2 }}>{s.label}</div>
          </div>
        ))}
      </div>

      {/* Toolbar */}
      <div style={{ display: "flex", gap: 10, marginBottom: 18, flexWrap: "wrap" }}>
        <div style={{ position: "relative", flex: 1, minWidth: 200 }}>
          <span style={{ position: "absolute", left: 12, top: "50%", transform: "translateY(-50%)", fontSize: 14 }}>🔍</span>
          <input value={search} onChange={e => setSearch(e.target.value)}
            placeholder="Buscar por paciente o RUT…"
            style={{ ...inputStyle, paddingLeft: 36 }} />
        </div>
        <select value={filterStatus} onChange={e => setFilterStatus(e.target.value)} style={{ ...inputStyle, width: 160 }}>
          <option value="">Todos los estados</option>
          {Object.entries(BUDGET_STATUS).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
        </select>
        <button onClick={() => { resetForm(); setShowForm(true); }}
          style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "8px 18px", fontWeight: 700, cursor: "pointer", fontSize: 13, display: "flex", alignItems: "center", gap: 6 }}>
          📋 + Nuevo presupuesto
        </button>
      </div>

      {/* Budget list */}
      {filtered.length === 0 ? (
        <div style={{ textAlign: "center", padding: "60px 20px", color: COLORS.textMuted }}>
          <div style={{ fontSize: 48, marginBottom: 12 }}>📋</div>
          <div style={{ fontWeight: 700, fontSize: 16, marginBottom: 6 }}>Sin presupuestos</div>
          <div style={{ fontSize: 13 }}>Crea el primer presupuesto con el botón de arriba</div>
        </div>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          {filtered.map(b => {
            const p = getPatient(b.patientId);
            const tot = calcTotal(b.items || [], b.discount || 0);
            const procList = (b.items || []).map(it => it.procedure).slice(0, 3).join(", ");
            return (
              <div key={b.id} style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 14, padding: "16px 20px" }}>
                <div style={{ display: "flex", justifyContent: "space-between", flexWrap: "wrap", gap: 10 }}>
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 6, flexWrap: "wrap" }}>
                      <span style={{ color: COLORS.textMuted, fontSize: 12, fontWeight: 700 }}>#{String(b.id).padStart(4, "0")}</span>
                      <span style={{ color: COLORS.text, fontWeight: 700, fontSize: 15 }}>{p?.name || "Paciente"}</span>
                      {p?.rut && <span style={{ color: COLORS.textMuted, fontSize: 12 }}>{p.rut}</span>}
                      <BudgetStatusBadge status={b.status} />
                    </div>
                    <div style={{ color: COLORS.textMuted, fontSize: 12, marginBottom: 4 }}>
                      📅 {formatDate(b.date)} {b.valid_until && `→ vence ${formatDate(b.valid_until)}`}
                    </div>
                    {procList && <div style={{ color: COLORS.textDim, fontSize: 12 }}>🦷 {procList}{(b.items || []).length > 3 ? ` +${(b.items || []).length - 3} más` : ""}</div>}
                  </div>
                  <div style={{ textAlign: "right", flexShrink: 0 }}>
                    <div style={{ fontWeight: 800, fontSize: 20, color: COLORS.text }}>{formatCLP(tot)}</div>
                    {b.discount > 0 && <div style={{ fontSize: 11, color: COLORS.success }}>Descuento {b.discount}% aplicado</div>}
                    <div style={{ fontSize: 11, color: COLORS.textMuted }}>{(b.items || []).length} ítem{(b.items || []).length !== 1 ? "s" : ""}</div>
                  </div>
                </div>
                {/* Actions */}
                <div style={{ display: "flex", gap: 8, marginTop: 12, flexWrap: "wrap" }}>
                  <button onClick={() => setPreview(b)}
                    style={{ background: COLORS.accent + "18", color: COLORS.accent, border: `1px solid ${COLORS.accent}33`, borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 600 }}>
                    👁 Ver / PDF
                  </button>
                  <button onClick={() => sendBudgetEmail(b)}
                    title={p?.email ? `Enviar a ${p.email}` : "Sin correo registrado"}
                    style={{ background: p?.email ? "#eff6ff" : COLORS.bg, color: p?.email ? COLORS.accent : COLORS.textDim, border: `1px solid ${p?.email ? COLORS.accent + "44" : COLORS.border}`, borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 600, display: "flex", alignItems: "center", gap: 4 }}>
                    ✉️ Enviar correo
                  </button>
                  <button onClick={() => openReceipt(b)}
                    style={{ background: "#f5f3ff", color: "#7c3aed", border: "1px solid #7c3aed44", borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 600, display: "flex", alignItems: "center", gap: 4 }}>
                    🧾 Certificado de pago
                  </button>
                  <button onClick={() => openEdit(b)}
                    style={{ background: COLORS.warning + "15", color: COLORS.warning, border: `1px solid ${COLORS.warning}44`, borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 600 }}>
                    ✏️ Editar
                  </button>
                  <button onClick={() => createTreatmentsFromBudget(b)}
                    style={{ background: "#f0fdf4", color: COLORS.success, border: `1px solid ${COLORS.success}44`, borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 700, display: "flex", alignItems: "center", gap: 4 }}>
                    🦷 Agregar tratamiento
                  </button>
                  {b.status !== "aceptado" && (
                    <button onClick={() => updateStatus(b.id, "aceptado")}
                      style={{ background: COLORS.success + "15", color: COLORS.success, border: `1px solid ${COLORS.success}33`, borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 600 }}>
                      ✓ Marcar aceptado
                    </button>
                  )}
                  {b.status === "borrador" && (
                    <button onClick={() => updateStatus(b.id, "enviado")}
                      style={{ background: "#eff6ff", color: COLORS.accent, border: `1px solid ${COLORS.accent}33`, borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 600 }}>
                      📤 Marcar enviado
                    </button>
                  )}
                  {b.status !== "rechazado" && b.status !== "aceptado" && (
                    <button onClick={() => updateStatus(b.id, "rechazado")}
                      style={{ background: COLORS.danger + "10", color: COLORS.danger, border: `1px solid ${COLORS.danger}33`, borderRadius: 6, padding: "5px 12px", fontSize: 12, cursor: "pointer", fontWeight: 600 }}>
                      ✕ Rechazado
                    </button>
                  )}
                  <button onClick={() => deleteBudget(b.id)}
                    style={{ background: COLORS.danger + "10", color: COLORS.danger, border: `1px solid ${COLORS.danger}22`, borderRadius: 6, padding: "5px 10px", fontSize: 12, cursor: "pointer" }}>
                    🗑
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* ── MODAL NUEVO PRESUPUESTO ───────────────────────────────── */}
      {showForm && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 18, padding: 28, width: "100%", maxWidth: 620, maxHeight: "92vh", overflowY: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
              <h3 style={{ color: COLORS.text, margin: 0 }}>📋 Nuevo Presupuesto</h3>
              <button onClick={() => { setShowForm(false); resetForm(); }} style={{ background: "none", border: "none", color: COLORS.textMuted, cursor: "pointer", fontSize: 22 }}>×</button>
            </div>

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginBottom: 14 }}>
              {/* Paciente */}
              <div style={{ gridColumn: "1 / -1" }}>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Paciente *</label>
                <div style={{ position: "relative" }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8, background: COLORS.bg, border: `1px solid ${form.patientId ? COLORS.accent : COLORS.border}`, borderRadius: 8, padding: "8px 12px" }}>
                    <span>👤</span>
                    <input value={patSearch} onChange={e => handlePatSearch(e.target.value)}
                      placeholder="Buscar por nombre o RUT…"
                      style={{ flex: 1, border: "none", background: "transparent", outline: "none", fontSize: 13, color: COLORS.text }} />
                    {form.patientId && <span style={{ fontSize: 11, color: COLORS.success, fontWeight: 700 }}>✓</span>}
                  </div>
                  {patSugg.length > 0 && (
                    <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, zIndex: 300, boxShadow: "0 8px 24px rgba(0,0,0,0.12)" }}>
                      {patSugg.map(p => (
                        <div key={p.id}
                          onMouseDown={e => { e.preventDefault(); setPatSearch(p.name); setForm(f => ({ ...f, patientId: String(p.id) })); setPatSugg([]); }}
                          style={{ padding: "10px 14px", cursor: "pointer", display: "flex", justifyContent: "space-between", borderBottom: `1px solid ${COLORS.border}` }}
                          onMouseEnter={e => e.currentTarget.style.background = COLORS.bg}
                          onMouseLeave={e => e.currentTarget.style.background = ""}>
                          <span style={{ fontWeight: 600, color: COLORS.text }}>{p.name}</span>
                          {p.rut && <span style={{ color: COLORS.textMuted, fontSize: 12 }}>{p.rut}</span>}
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>

              {/* Fecha */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha emisión</label>
                <input type="date" value={form.date} onChange={e => setForm(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
              </div>

              {/* Válido hasta */}
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Válido hasta</label>
                <input type="date" value={form.validUntil} onChange={e => setForm(f => ({ ...f, validUntil: e.target.value }))} style={inputStyle} />
              </div>
            </div>

            {/* Items section */}
            <div style={{ background: COLORS.bg, borderRadius: 12, padding: 16, marginBottom: 14 }}>
              <div style={{ fontWeight: 700, color: COLORS.text, fontSize: 13, marginBottom: 12 }}>🦷 Procedimientos</div>

              {/* Existing items */}
              {form.items.length > 0 && (
                <div style={{ marginBottom: 12 }}>
                  <BudgetItemRows items={form.items} onChange={items => setForm(f => ({ ...f, items }))} />
                  <div style={{ textAlign: "right", marginTop: 8, fontSize: 13 }}>
                    <span style={{ color: COLORS.textMuted }}>Subtotal: </span>
                    <span style={{ fontWeight: 700, color: COLORS.text }}>{formatCLP(calcSubtotal(form.items))}</span>
                  </div>
                </div>
              )}

              {/* Add item row */}
              <div style={{ display: "grid", gridTemplateColumns: "1fr 80px 52px 110px auto", gap: 6, alignItems: "end" }}>
                <div>
                  <label style={{ fontSize: 10, color: COLORS.textMuted, display: "block", marginBottom: 3 }}>Procedimiento</label>
                  <select value={newItem.procedure} onChange={e => setNewItem(i => ({ ...i, procedure: e.target.value }))}
                    style={{ ...inputStyle, fontSize: 12, padding: "7px 8px" }}>
                    {treatmentCatalog.map(t => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
                <div>
                  <label style={{ fontSize: 10, color: COLORS.textMuted, display: "block", marginBottom: 3 }}>Pieza FDI</label>
                  <input value={newItem.tooth === "-" ? "" : newItem.tooth} onChange={e => setNewItem(i => ({ ...i, tooth: e.target.value || "-" }))}
                    placeholder="ej: 11" style={{ ...inputStyle, fontSize: 12, padding: "7px 8px" }} />
                </div>
                <div>
                  <label style={{ fontSize: 10, color: COLORS.textMuted, display: "block", marginBottom: 3 }}>Cant.</label>
                  <input type="number" min={1} value={newItem.quantity} onChange={e => setNewItem(i => ({ ...i, quantity: Math.max(1, Number(e.target.value)) }))}
                    style={{ ...inputStyle, fontSize: 12, padding: "7px 8px", textAlign: "center" }} />
                </div>
                <div>
                  <label style={{ fontSize: 10, color: COLORS.textMuted, display: "block", marginBottom: 3 }}>Precio unit. ($)</label>
                  <input type="number" value={newItem.unitPrice} onChange={e => setNewItem(i => ({ ...i, unitPrice: e.target.value }))}
                    placeholder="0" style={{ ...inputStyle, fontSize: 12, padding: "7px 8px" }} />
                </div>
                <button onClick={addItem}
                  style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "8px 12px", fontWeight: 700, cursor: "pointer", fontSize: 14, alignSelf: "end" }}>+</button>
              </div>
            </div>

            {/* Discount + status + notes */}
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginBottom: 14 }}>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Descuento (%)</label>
                <input type="number" min={0} max={100} value={form.discount} onChange={e => setForm(f => ({ ...f, discount: e.target.value }))}
                  placeholder="0" style={inputStyle} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Estado</label>
                <select value={form.status} onChange={e => setForm(f => ({ ...f, status: e.target.value }))} style={inputStyle}>
                  {Object.entries(BUDGET_STATUS).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
                </select>
              </div>
              <div style={{ gridColumn: "1 / -1" }}>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Notas / Condiciones</label>
                <textarea value={form.notes} onChange={e => setForm(f => ({ ...f, notes: e.target.value }))}
                  placeholder="Condiciones del presupuesto, formas de pago, observaciones…"
                  rows={3} style={{ ...inputStyle, resize: "vertical", fontFamily: "inherit" }} />
              </div>
            </div>

            {/* Total preview */}
            {form.items.length > 0 && (
              <div style={{ background: COLORS.bg, borderRadius: 10, padding: "12px 16px", marginBottom: 18, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <div style={{ fontSize: 13, color: COLORS.textMuted }}>
                  {form.discount > 0 && <div>Subtotal: <strong>{formatCLP(calcSubtotal(form.items))}</strong> · Descuento: <span style={{ color: COLORS.success }}>-{formatCLP(calcDiscount(form.items, Number(form.discount)))}</span></div>}
                </div>
                <div style={{ fontSize: 20, fontWeight: 800, color: COLORS.accent }}>TOTAL: {formatCLP(calcTotal(form.items, Number(form.discount)))}</div>
              </div>
            )}

            <div style={{ display: "flex", gap: 10 }}>
              <button onClick={saveBudget} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "12px", fontWeight: 700, cursor: "pointer", fontSize: 15 }}>
                ✓ Guardar presupuesto
              </button>
              <button onClick={() => { setShowForm(false); resetForm(); }} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "12px", cursor: "pointer" }}>
                Cancelar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ── MODAL EDITAR PRESUPUESTO ─────────────────────────────── */}
      {showEditForm && (
        <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 18, padding: 28, width: "100%", maxWidth: 620, maxHeight: "92vh", overflowY: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
              <h3 style={{ color: COLORS.text, margin: 0 }}>✏️ Editar Presupuesto <span style={{ color: COLORS.textMuted, fontSize: 14, fontWeight: 400 }}>#{String(editId).padStart(4,"0")}</span></h3>
              <button onClick={() => setShowEditForm(false)} style={{ background: "none", border: "none", color: COLORS.textMuted, cursor: "pointer", fontSize: 22 }}>×</button>
            </div>

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginBottom: 14 }}>
              {/* Paciente */}
              <div style={{ gridColumn: "1 / -1" }}>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Paciente *</label>
                <div style={{ position: "relative" }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8, background: COLORS.bg, border: `1px solid ${editForm.patientId ? COLORS.accent : COLORS.border}`, borderRadius: 8, padding: "8px 12px" }}>
                    <span>👤</span>
                    <input value={editPatSearch} onChange={e => handleEditPatSearch(e.target.value)}
                      placeholder="Buscar por nombre o RUT…"
                      style={{ flex: 1, border: "none", background: "transparent", outline: "none", fontSize: 13, color: COLORS.text }} />
                    {editForm.patientId && <span style={{ fontSize: 11, color: COLORS.success, fontWeight: 700 }}>✓</span>}
                  </div>
                  {editPatSugg.length > 0 && (
                    <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, zIndex: 300, boxShadow: "0 8px 24px rgba(0,0,0,0.12)" }}>
                      {editPatSugg.map(p => (
                        <div key={p.id}
                          onMouseDown={e => { e.preventDefault(); setEditPatSearch(p.name); setEditForm(f => ({ ...f, patientId: String(p.id) })); setEditPatSugg([]); }}
                          style={{ padding: "10px 14px", cursor: "pointer", display: "flex", justifyContent: "space-between", borderBottom: `1px solid ${COLORS.border}` }}
                          onMouseEnter={e => e.currentTarget.style.background = COLORS.bg}
                          onMouseLeave={e => e.currentTarget.style.background = ""}>
                          <span style={{ fontWeight: 600, color: COLORS.text }}>{p.name}</span>
                          {p.rut && <span style={{ color: COLORS.textMuted, fontSize: 12 }}>{p.rut}</span>}
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha emisión</label>
                <input type="date" value={editForm.date} onChange={e => setEditForm(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Válido hasta</label>
                <input type="date" value={editForm.validUntil} onChange={e => setEditForm(f => ({ ...f, validUntil: e.target.value }))} style={inputStyle} />
              </div>
            </div>

            {/* Items */}
            <div style={{ background: COLORS.bg, borderRadius: 12, padding: 16, marginBottom: 14 }}>
              <div style={{ fontWeight: 700, color: COLORS.text, fontSize: 13, marginBottom: 12 }}>🦷 Procedimientos</div>
              {editForm.items.length > 0 && (
                <div style={{ marginBottom: 12 }}>
                  <BudgetItemRows items={editForm.items} onChange={items => setEditForm(f => ({ ...f, items }))} />
                  <div style={{ textAlign: "right", marginTop: 8, fontSize: 13 }}>
                    <span style={{ color: COLORS.textMuted }}>Subtotal: </span>
                    <span style={{ fontWeight: 700, color: COLORS.text }}>{formatCLP(calcSubtotal(editForm.items))}</span>
                  </div>
                </div>
              )}
              {/* Add item row */}
              <div style={{ display: "grid", gridTemplateColumns: "1fr 80px 52px 110px auto", gap: 6, alignItems: "end" }}>
                <div>
                  <label style={{ fontSize: 10, color: COLORS.textMuted, display: "block", marginBottom: 3 }}>Procedimiento</label>
                  <select value={editNewItem.procedure} onChange={e => setEditNewItem(i => ({ ...i, procedure: e.target.value }))} style={{ ...inputStyle, fontSize: 12, padding: "7px 8px" }}>
                    {treatmentCatalog.map(t => <option key={t} value={t}>{t}</option>)}
                  </select>
                </div>
                <div>
                  <label style={{ fontSize: 10, color: COLORS.textMuted, display: "block", marginBottom: 3 }}>Pieza FDI</label>
                  <input value={editNewItem.tooth === "-" ? "" : editNewItem.tooth} onChange={e => setEditNewItem(i => ({ ...i, tooth: e.target.value || "-" }))}
                    placeholder="ej: 11" style={{ ...inputStyle, fontSize: 12, padding: "7px 8px" }} />
                </div>
                <div>
                  <label style={{ fontSize: 10, color: COLORS.textMuted, display: "block", marginBottom: 3 }}>Cant.</label>
                  <input type="number" min={1} value={editNewItem.quantity} onChange={e => setEditNewItem(i => ({ ...i, quantity: Math.max(1, Number(e.target.value)) }))}
                    style={{ ...inputStyle, fontSize: 12, padding: "7px 8px", textAlign: "center" }} />
                </div>
                <div>
                  <label style={{ fontSize: 10, color: COLORS.textMuted, display: "block", marginBottom: 3 }}>Precio unit. ($)</label>
                  <input type="number" value={editNewItem.unitPrice} onChange={e => setEditNewItem(i => ({ ...i, unitPrice: e.target.value }))}
                    placeholder="0" style={{ ...inputStyle, fontSize: 12, padding: "7px 8px" }} />
                </div>
                <button onClick={addEditItem}
                  style={{ background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "8px 12px", fontWeight: 700, cursor: "pointer", fontSize: 14, alignSelf: "end" }}>+</button>
              </div>
            </div>

            {/* Discount + status + notes */}
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginBottom: 14 }}>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Descuento (%)</label>
                <input type="number" min={0} max={100} value={editForm.discount} onChange={e => setEditForm(f => ({ ...f, discount: e.target.value }))} placeholder="0" style={inputStyle} />
              </div>
              <div>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Estado</label>
                <select value={editForm.status} onChange={e => setEditForm(f => ({ ...f, status: e.target.value }))} style={inputStyle}>
                  {Object.entries(BUDGET_STATUS).map(([k, v]) => <option key={k} value={k}>{v.label}</option>)}
                </select>
              </div>
              <div style={{ gridColumn: "1 / -1" }}>
                <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Notas / Condiciones</label>
                <textarea value={editForm.notes} onChange={e => setEditForm(f => ({ ...f, notes: e.target.value }))}
                  placeholder="Condiciones, formas de pago, observaciones…"
                  rows={3} style={{ ...inputStyle, resize: "vertical", fontFamily: "inherit" }} />
              </div>
            </div>

            {/* Total preview */}
            {editForm.items.length > 0 && (
              <div style={{ background: COLORS.bg, borderRadius: 10, padding: "12px 16px", marginBottom: 18, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <div style={{ fontSize: 13, color: COLORS.textMuted }}>
                  {editForm.discount > 0 && <div>Subtotal: <strong>{formatCLP(calcSubtotal(editForm.items))}</strong> · Descuento: <span style={{ color: COLORS.success }}>-{formatCLP(calcDiscount(editForm.items, Number(editForm.discount)))}</span></div>}
                </div>
                <div style={{ fontSize: 20, fontWeight: 800, color: COLORS.accent }}>TOTAL: {formatCLP(calcTotal(editForm.items, Number(editForm.discount)))}</div>
              </div>
            )}

            <div style={{ display: "flex", gap: 10 }}>
              <button onClick={saveEdit} style={{ flex: 1, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "12px", fontWeight: 700, cursor: "pointer", fontSize: 15 }}>
                ✓ Guardar cambios
              </button>
              <button onClick={() => setShowEditForm(false)} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "12px", cursor: "pointer" }}>
                Cancelar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ── MODAL PREVIEW / PDF ──────────────────────────────────── */}
      {preview && (
        <div style={{ position: "fixed", inset: 0, background: "#00000099", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 18, padding: 0, width: "100%", maxWidth: 640, maxHeight: "92vh", overflowY: "auto" }}>

            {/* Preview header */}
            <div style={{ background: COLORS.sidebar, borderRadius: "18px 18px 0 0", padding: "20px 24px", display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
              <div>
                <div style={{ color: "#fff", fontWeight: 800, fontSize: 18 }}>Clínica Olimpia</div>
                <div style={{ color: COLORS.sidebarText, fontSize: 11, marginTop: 3 }}>Arturo Prat 350, Of. 506 · Temuco</div>
                <div style={{ color: COLORS.sidebarText, fontSize: 11 }}>Dra. María Florencia Muñoz · Cirujano Dentista</div>
              </div>
              <button onClick={() => setPreview(null)} style={{ background: "#ffffff22", border: "none", color: "#fff", borderRadius: 8, padding: "6px 12px", cursor: "pointer", fontSize: 16 }}>×</button>
            </div>

            {/* Preview body */}
            <div style={{ padding: "24px 28px" }}>
              {/* Title + meta */}
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 20 }}>
                <div>
                  <div style={{ fontWeight: 800, fontSize: 20, color: COLORS.text }}>PRESUPUESTO DENTAL</div>
                  <BudgetStatusBadge status={preview.status} />
                </div>
                <div style={{ textAlign: "right", fontSize: 12, color: COLORS.textMuted }}>
                  <div style={{ fontWeight: 700, fontSize: 16, color: COLORS.accent }}>#{String(preview.id).padStart(4, "0")}</div>
                  <div>Fecha: {formatDate(preview.date)}</div>
                  {preview.valid_until && <div>Vence: {formatDate(preview.valid_until)}</div>}
                </div>
              </div>

              {/* Patient info */}
              {(() => { const p = getPatient(preview.patientId); return (
                <div style={{ background: COLORS.bg, borderRadius: 10, padding: "12px 16px", marginBottom: 20 }}>
                  <div style={{ fontSize: 10, fontWeight: 700, color: COLORS.textMuted, marginBottom: 4 }}>PACIENTE</div>
                  <div style={{ fontWeight: 700, color: COLORS.text, fontSize: 15 }}>{p?.name || "—"}</div>
                  <div style={{ color: COLORS.textMuted, fontSize: 12, marginTop: 3 }}>
                    {[p?.rut && `🪪 ${p.rut}`, p?.phone && `📱 ${p.phone}`, p?.email && `✉️ ${p.email}`].filter(Boolean).join("  ·  ")}
                  </div>
                </div>
              ); })()}

              {/* Items table */}
              <div style={{ marginBottom: 16 }}>
                <div style={{ display: "grid", gridTemplateColumns: "32px 1fr 70px 50px 90px 90px", gap: 4, padding: "8px 10px", background: COLORS.accent, borderRadius: "8px 8px 0 0" }}>
                  {["N°", "Procedimiento", "Pieza FDI", "Cant.", "Precio Unit.", "Subtotal"].map(h => (
                    <div key={h} style={{ fontSize: 11, fontWeight: 700, color: "#fff", textAlign: h === "Subtotal" || h === "Precio Unit." ? "right" : h === "Cant." ? "center" : "left" }}>{h}</div>
                  ))}
                </div>
                {(preview.items || []).map((it, i) => (
                  <div key={i} style={{ display: "grid", gridTemplateColumns: "32px 1fr 70px 50px 90px 90px", gap: 4, padding: "9px 10px", background: i % 2 === 0 ? "#fff" : COLORS.bg, borderBottom: `1px solid ${COLORS.border}` }}>
                    <div style={{ fontSize: 12, color: COLORS.textMuted, textAlign: "center" }}>{i + 1}</div>
                    <div style={{ fontSize: 12, fontWeight: 600, color: COLORS.text }}>{it.procedure}</div>
                    <div style={{ fontSize: 12, color: COLORS.textMuted, textAlign: "center" }}>{it.tooth !== "-" ? `FDI ${it.tooth}` : "—"}</div>
                    <div style={{ fontSize: 12, color: COLORS.text, textAlign: "center" }}>{it.quantity}</div>
                    <div style={{ fontSize: 12, color: COLORS.text, textAlign: "right" }}>{formatCLP(it.unitPrice)}</div>
                    <div style={{ fontSize: 12, fontWeight: 700, color: COLORS.text, textAlign: "right" }}>{formatCLP(it.quantity * it.unitPrice)}</div>
                  </div>
                ))}
              </div>

              {/* Totals */}
              <div style={{ display: "flex", justifyContent: "flex-end", marginBottom: 16 }}>
                <div style={{ minWidth: 240 }}>
                  <div style={{ display: "flex", justifyContent: "space-between", padding: "6px 0", borderBottom: `1px solid ${COLORS.border}`, fontSize: 13 }}>
                    <span style={{ color: COLORS.textMuted }}>Subtotal</span>
                    <span style={{ fontWeight: 600 }}>{formatCLP(calcSubtotal(preview.items || []))}</span>
                  </div>
                  {preview.discount > 0 && (
                    <div style={{ display: "flex", justifyContent: "space-between", padding: "6px 0", borderBottom: `1px solid ${COLORS.border}`, fontSize: 13 }}>
                      <span style={{ color: COLORS.textMuted }}>Descuento ({preview.discount}%)</span>
                      <span style={{ color: COLORS.success, fontWeight: 600 }}>-{formatCLP(calcDiscount(preview.items || [], preview.discount))}</span>
                    </div>
                  )}
                  <div style={{ display: "flex", justifyContent: "space-between", padding: "10px 14px", background: COLORS.accent, borderRadius: 8, marginTop: 6 }}>
                    <span style={{ color: "#fff", fontWeight: 700, fontSize: 14 }}>TOTAL</span>
                    <span style={{ color: "#fff", fontWeight: 800, fontSize: 16 }}>{formatCLP(calcTotal(preview.items || [], preview.discount || 0))}</span>
                  </div>
                </div>
              </div>

              {/* Notes */}
              {preview.notes && (
                <div style={{ background: "#fffbeb", border: "1px solid #fde68a", borderRadius: 10, padding: "10px 14px", marginBottom: 16 }}>
                  <div style={{ fontWeight: 700, fontSize: 11, color: COLORS.warning, marginBottom: 4 }}>OBSERVACIONES</div>
                  <div style={{ fontSize: 13, color: COLORS.text }}>{preview.notes}</div>
                </div>
              )}

              {/* Footer note */}
              <div style={{ textAlign: "center", fontSize: 11, color: COLORS.textMuted, borderTop: `1px solid ${COLORS.border}`, paddingTop: 12, marginBottom: 20 }}>
                Este presupuesto tiene validez de 30 días desde su emisión · Precios sujetos a cambio sin previo aviso
              </div>

              {/* Action buttons */}
              <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
                <button onClick={() => exportPDF(preview)}
                  style={{ flex: 1, minWidth: 160, background: COLORS.accent, color: "#fff", border: "none", borderRadius: 8, padding: "11px 16px", fontWeight: 700, cursor: "pointer", fontSize: 14, display: "flex", alignItems: "center", justifyContent: "center", gap: 6 }}>
                  📄 Descargar PDF
                </button>
                <button onClick={() => sendBudgetEmail(preview)}
                  title={getPatient(preview.patientId)?.email ? `Enviar a ${getPatient(preview.patientId).email}` : "Sin correo registrado"}
                  style={{ flex: 1, minWidth: 160, background: "#eff6ff", color: COLORS.accent, border: `1.5px solid ${COLORS.accent}44`, borderRadius: 8, padding: "11px 16px", fontWeight: 700, cursor: "pointer", fontSize: 14, display: "flex", alignItems: "center", justifyContent: "center", gap: 6 }}>
                  ✉️ Enviar por correo
                </button>
                <button onClick={() => openReceipt(preview)}
                  style={{ flex: 1, minWidth: 160, background: "#f5f3ff", color: "#7c3aed", border: "1.5px solid #7c3aed44", borderRadius: 8, padding: "11px 16px", fontWeight: 700, cursor: "pointer", fontSize: 14, display: "flex", alignItems: "center", justifyContent: "center", gap: 6 }}>
                  🧾 Certificado de pago
                </button>
                <button onClick={() => { setPreview(null); openEdit(preview); }}
                  style={{ background: COLORS.warning + "15", color: COLORS.warning, border: `1px solid ${COLORS.warning}44`, borderRadius: 8, padding: "11px 16px", fontWeight: 700, cursor: "pointer", fontSize: 14 }}>
                  ✏️ Editar
                </button>
                <button onClick={() => createTreatmentsFromBudget(preview)}
                  style={{ flex: 1, minWidth: 180, background: "#f0fdf4", color: COLORS.success, border: `1.5px solid ${COLORS.success}55`, borderRadius: 8, padding: "11px 16px", fontWeight: 700, cursor: "pointer", fontSize: 14, display: "flex", alignItems: "center", justifyContent: "center", gap: 6 }}>
                  🦷 Agregar al historial clínico
                </button>
                {preview.status !== "aceptado" && (
                  <button onClick={() => updateStatus(preview.id, "aceptado")}
                    style={{ flex: 1, minWidth: 140, background: COLORS.success + "15", color: COLORS.success, border: `1px solid ${COLORS.success}44`, borderRadius: 8, padding: "11px 16px", fontWeight: 700, cursor: "pointer", fontSize: 14 }}>
                    ✓ Aceptar presupuesto
                  </button>
                )}
                {preview.status !== "rechazado" && preview.status !== "aceptado" && (
                  <button onClick={() => updateStatus(preview.id, "rechazado")}
                    style={{ background: COLORS.danger + "12", color: COLORS.danger, border: `1px solid ${COLORS.danger}33`, borderRadius: 8, padding: "11px 16px", fontWeight: 600, cursor: "pointer", fontSize: 13 }}>
                    ✕ Rechazar
                  </button>
                )}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* ── MODAL CERTIFICADO DE RECEPCIÓN DE DINERO ─────────────── */}
      {receiptBudget && (() => {
        const p = getPatient(receiptBudget.patientId);
        return (
          <div style={{ position: "fixed", inset: 0, background: "#00000088", zIndex: 210, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
            <div style={{ background: COLORS.surface, border: `1px solid ${COLORS.border}`, borderRadius: 18, padding: 28, width: "100%", maxWidth: 480, maxHeight: "92vh", overflowY: "auto" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 18 }}>
                <h3 style={{ color: COLORS.text, margin: 0 }}>🧾 Certificado de Recepción de Dinero</h3>
                <button onClick={() => setReceiptBudget(null)} style={{ background: "none", border: "none", color: COLORS.textMuted, cursor: "pointer", fontSize: 22 }}>×</button>
              </div>

              {/* Paciente */}
              <div style={{ background: "#f5f3ff", border: "1px solid #7c3aed33", borderRadius: 10, padding: "10px 14px", marginBottom: 16, display: "flex", alignItems: "center", gap: 10 }}>
                <span style={{ fontSize: 18 }}>👤</span>
                <div>
                  <div style={{ color: "#7c3aed", fontSize: 11, fontWeight: 700 }}>PACIENTE</div>
                  <div style={{ color: COLORS.text, fontWeight: 700, fontSize: 14 }}>{p?.name || "—"}</div>
                  {p?.rut && <div style={{ color: COLORS.textMuted, fontSize: 12 }}>{p.rut}</div>}
                </div>
              </div>

              <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Fecha</label>
                  <input type="date" value={receiptForm.date} onChange={e => setReceiptForm(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Monto recibido ($) *</label>
                  <input type="number" value={receiptForm.amount} onChange={e => setReceiptForm(f => ({ ...f, amount: e.target.value }))} placeholder="0" style={inputStyle} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Medio de pago *</label>
                  <select value={receiptForm.paymentMethod} onChange={e => setReceiptForm(f => ({ ...f, paymentMethod: e.target.value }))} style={inputStyle}>
                    <option value="efectivo">💵 Efectivo</option>
                    <option value="debito">💳 Tarjeta de Débito</option>
                    <option value="credito">💳 Tarjeta de Crédito</option>
                  </select>
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>N° de boleta asociado *</label>
                  <input value={receiptForm.receiptNumber} onChange={e => setReceiptForm(f => ({ ...f, receiptNumber: e.target.value }))} placeholder="Ej: 1024" style={inputStyle} />
                </div>
                <div>
                  <label style={{ color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 }}>Concepto</label>
                  <textarea value={receiptForm.concept} onChange={e => setReceiptForm(f => ({ ...f, concept: e.target.value }))}
                    rows={2} style={{ ...inputStyle, resize: "vertical", fontFamily: "inherit" }} />
                </div>
              </div>

              <div style={{ background: COLORS.bg, border: `1px dashed ${COLORS.border}`, borderRadius: 8, padding: "8px 12px", marginTop: 14, fontSize: 11, color: COLORS.textDim }}>
                El PDF incluye la <strong>firma y timbre</strong> de la Dra. y un QR de verificación.
              </div>

              <div style={{ display: "flex", gap: 10, marginTop: 20 }}>
                <button onClick={exportReceiptPDF} style={{ flex: 1, background: "#7c3aed", color: "#fff", border: "none", borderRadius: 8, padding: "12px", fontWeight: 700, cursor: "pointer", fontSize: 15 }}>
                  📄 Generar certificado PDF
                </button>
                <button onClick={() => setReceiptBudget(null)} style={{ flex: 1, background: COLORS.card, color: COLORS.textMuted, border: `1px solid ${COLORS.border}`, borderRadius: 8, padding: "12px", cursor: "pointer" }}>
                  Cancelar
                </button>
              </div>
            </div>
          </div>
        );
      })()}
    </div>
  );
}

// ── Módulo Certificados de atención dental ─────────────────────────
function AttendanceCertView({ patients }) {
  const defaultForm = { name: "", rut: "", organization: "", date: today(), timeFrom: "", timeTo: "", reason: "atención dental" };
  const [form, setForm] = useState(defaultForm);
  const [sugg, setSugg] = useState([]);

  const inputStyle = { width: "100%", padding: "9px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 14, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" };
  const labelStyle = { color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 };

  const handleName = (val) => {
    setForm(f => ({ ...f, name: val }));
    const q = val.trim().toLowerCase();
    if (!q) { setSugg([]); return; }
    setSugg(patients.filter(p => p.name?.toLowerCase().includes(q)).slice(0, 6));
  };

  const longDate = (d) => new Date(d + "T00:00:00").toLocaleDateString("es-CL", { day: "numeric", month: "long", year: "numeric" });
  const canGenerate = form.name.trim() && form.organization.trim() && form.date;

  const generatePDF = () => {
    if (!canGenerate) return;
    const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });

    // Header
    doc.setFillColor(30, 58, 110);
    doc.rect(0, 0, 210, 34, "F");
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(20);
    doc.setFont("helvetica", "bold");
    doc.text("Clínica Olimpia", 14, 15);
    doc.setFontSize(9);
    doc.setFont("helvetica", "normal");
    doc.text("Arturo Prat 350, Of. 506 · Temuco, La Araucanía", 14, 22);
    doc.text("Dra. María Florencia Muñoz · Cirujano Dentista", 14, 28);

    // Título
    doc.setTextColor(30, 58, 110);
    doc.setFontSize(17);
    doc.setFont("helvetica", "bold");
    doc.text("CERTIFICADO DE ATENCIÓN DENTAL", 105, 48, { align: "center" });
    doc.setDrawColor(37, 99, 235);
    doc.setLineWidth(0.6);
    doc.line(45, 52, 165, 52);

    doc.setFontSize(9);
    doc.setFont("helvetica", "normal");
    doc.setTextColor(100, 116, 139);
    doc.text(`Temuco, ${longDate(form.date)}`, 196, 62, { align: "right" });

    // Cuerpo
    doc.setFontSize(12);
    doc.setTextColor(30, 41, 59);
    let y = 80;
    const paragraph = (text) => {
      const lines = doc.splitTextToSize(text, 170);
      doc.text(lines, 20, y, { lineHeightFactor: 1.6 });
      y += lines.length * 8 + 6;
    };

    const rutPart = form.rut.trim() ? `, RUT ${form.rut.trim()}` : "";
    const timePart = form.timeFrom && form.timeTo
      ? `, entre las ${form.timeFrom} y las ${form.timeTo} hrs`
      : form.timeFrom ? `, a partir de las ${form.timeFrom} hrs` : "";
    const reason = form.reason.trim() || "atención dental";

    paragraph("La Dra. María Florencia Muñoz, Cirujano Dentista, certifica que:");

    doc.setFont("helvetica", "bold");
    doc.setFontSize(14);
    doc.text(`${form.name.trim().toUpperCase()}${rutPart}`, 105, y, { align: "center", maxWidth: 170 });
    y += 12;

    doc.setFont("helvetica", "normal");
    doc.setFontSize(12);
    paragraph(`perteneciente a ${form.organization.trim()}, asistió a ${reason} en Clínica Olimpia, ubicada en Arturo Prat 350, Of. 506, Temuco, el día ${longDate(form.date)}${timePart}.`);
    paragraph(`Se extiende el presente certificado a solicitud del interesado(a), para ser presentado en ${form.organization.trim()}.`);

    // Firma y timbre de la Dra.
    const boxY = 190;
    const sigW = 50, sigH = sigW / FIRMA_TIMBRE_RATIO;
    doc.addImage(FIRMA_TIMBRE, "PNG", 105 - sigW / 2, boxY, sigW, sigH);

    // Footer
    doc.setFillColor(240, 244, 248);
    doc.rect(0, 282, 210, 15, "F");
    doc.setFontSize(8);
    doc.setFont("helvetica", "italic");
    doc.setTextColor(148, 163, 184);
    doc.text("Clínica Estética y Dental Olimpia · Arturo Prat 350, Of. 506, Temuco", 105, 291, { align: "center" });

    doc.save(`Certificado_Atencion_${form.name.trim().replace(/\s+/g, "_")}_${form.date}.pdf`);
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16, maxWidth: 560 }}>
      <div>
        <h2 style={{ margin: 0, color: COLORS.text, fontSize: 20 }}>📄 Certificados de atención dental</h2>
        <p style={{ margin: "4px 0 0", color: COLORS.textMuted, fontSize: 13 }}>Genera un certificado en PDF para presentar en la empresa o colegio.</p>
      </div>

      <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 14, padding: 20, display: "flex", flexDirection: "column", gap: 14 }}>
        <div style={{ position: "relative" }}>
          <label style={labelStyle}>Nombre del trabajador / alumno *</label>
          <input value={form.name} onChange={e => handleName(e.target.value)} placeholder="Escribe un nombre o busca un paciente..." style={inputStyle} />
          {sugg.length > 0 && (
            <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, zIndex: 300, boxShadow: "0 8px 24px rgba(0,0,0,0.12)", marginTop: 4 }}>
              {sugg.map(p => (
                <div key={p.id} onClick={() => { setForm(f => ({ ...f, name: p.name, rut: p.rut || f.rut })); setSugg([]); }}
                  style={{ padding: "10px 14px", cursor: "pointer", display: "flex", justifyContent: "space-between", borderBottom: `1px solid ${COLORS.border}` }}
                  onMouseEnter={e => e.currentTarget.style.background = COLORS.bg}
                  onMouseLeave={e => e.currentTarget.style.background = ""}>
                  <span style={{ fontWeight: 600 }}>{p.name}</span>
                  {p.rut && <span style={{ color: COLORS.textMuted, fontSize: 12 }}>{p.rut}</span>}
                </div>
              ))}
            </div>
          )}
        </div>

        <div>
          <label style={labelStyle}>RUT (opcional)</label>
          <input value={form.rut} onChange={e => setForm(f => ({ ...f, rut: e.target.value }))} placeholder="12.345.678-9" style={inputStyle} />
        </div>

        <div>
          <label style={labelStyle}>Nombre de la empresa o colegio *</label>
          <input value={form.organization} onChange={e => setForm(f => ({ ...f, organization: e.target.value }))} placeholder="Ej: Colegio Centenario / Empresa XYZ" style={inputStyle} />
        </div>

        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(140px, 1fr))", gap: 12 }}>
          <div>
            <label style={labelStyle}>Fecha de atención *</label>
            <input type="date" value={form.date} onChange={e => setForm(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
          </div>
          <div>
            <label style={labelStyle}>Hora desde (opcional)</label>
            <input type="time" value={form.timeFrom} onChange={e => setForm(f => ({ ...f, timeFrom: e.target.value }))} style={inputStyle} />
          </div>
          <div>
            <label style={labelStyle}>Hora hasta (opcional)</label>
            <input type="time" value={form.timeTo} onChange={e => setForm(f => ({ ...f, timeTo: e.target.value }))} style={inputStyle} />
          </div>
        </div>

        <div>
          <label style={labelStyle}>Motivo</label>
          <input value={form.reason} onChange={e => setForm(f => ({ ...f, reason: e.target.value }))} placeholder="atención dental" style={inputStyle} />
        </div>

        <button onClick={generatePDF} disabled={!canGenerate}
          style={{ background: canGenerate ? "#7c3aed" : COLORS.textDim, color: "#fff", border: "none", borderRadius: 10, padding: "12px", fontWeight: 700, cursor: canGenerate ? "pointer" : "not-allowed", fontSize: 15 }}>
          📄 Generar certificado PDF
        </button>
      </div>
    </div>
  );
}

// ── Módulo Órdenes médicas ─────────────────────────────────────────
function MedicalOrderView({ patients }) {
  const defaultForm = { name: "", rut: "", treatment: "", rp: "", date: today(), city: "Temuco" };
  const [form, setForm] = useState(defaultForm);
  const [sugg, setSugg] = useState([]);
  const [rpEdited, setRpEdited] = useState(false);

  const inputStyle = { width: "100%", padding: "9px 12px", border: `1px solid ${COLORS.border}`, borderRadius: 8, fontSize: 14, color: COLORS.text, background: COLORS.bg, boxSizing: "border-box" };
  const labelStyle = { color: COLORS.textMuted, fontSize: 12, display: "block", marginBottom: 4 };

  const handleName = (val) => {
    setForm(f => ({ ...f, name: val }));
    const q = val.trim().toLowerCase();
    if (!q) { setSugg([]); return; }
    setSugg(patients.filter(p => p.name?.toLowerCase().includes(q)).slice(0, 6));
  };
  const handleTreatment = (val) => setForm(f => ({ ...f, treatment: val, rp: rpEdited ? f.rp : val }));

  const longDate = (d) => new Date(d + "T00:00:00").toLocaleDateString("es-CL", { day: "numeric", month: "long", year: "numeric" });
  const canGenerate = form.name.trim() && form.rp.trim() && form.date;

  const generatePDF = () => {
    if (!canGenerate) return;
    const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });

    // Header
    doc.setFillColor(30, 58, 110);
    doc.rect(0, 0, 210, 34, "F");
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(20);
    doc.setFont("helvetica", "bold");
    doc.text("Clínica Olimpia", 14, 15);
    doc.setFontSize(9);
    doc.setFont("helvetica", "normal");
    doc.text("Arturo Prat 350, Of. 506 · Temuco, La Araucanía", 14, 22);
    doc.text("Dra. María Florencia Muñoz · Cirujano Dentista", 14, 28);

    // Título
    doc.setTextColor(30, 58, 110);
    doc.setFontSize(17);
    doc.setFont("helvetica", "bold");
    doc.text("ORDEN MÉDICA", 105, 48, { align: "center" });
    doc.setDrawColor(37, 99, 235);
    doc.setLineWidth(0.6);
    doc.line(75, 52, 135, 52);

    doc.setFontSize(10);
    doc.setFont("helvetica", "normal");
    doc.setTextColor(100, 116, 139);
    doc.text(`${form.city.trim() || "Temuco"}, ${longDate(form.date)}`, 196, 62, { align: "right" });

    // Datos del paciente
    let y = 76;
    doc.setFontSize(12);
    doc.setTextColor(30, 41, 59);
    const field = (label, value) => {
      doc.setFont("helvetica", "bold");
      doc.text(label, 20, y);
      const w = doc.getTextWidth(label);
      doc.setFont("helvetica", "normal");
      doc.text(value, 20 + w + 2, y);
      y += 9;
    };
    field("Paciente:", form.name.trim());
    if (form.rut.trim()) field("RUT:", form.rut.trim());

    // Rp.
    y += 8;
    doc.setFont("helvetica", "bolditalic");
    doc.setFontSize(20);
    doc.setTextColor(30, 58, 110);
    doc.text("Rp.", 20, y);
    y += 10;
    doc.setFont("helvetica", "normal");
    doc.setFontSize(13);
    doc.setTextColor(30, 41, 59);
    const rpLines = doc.splitTextToSize(form.rp.trim(), 160);
    doc.text(rpLines, 30, y, { lineHeightFactor: 1.6 });
    y += rpLines.length * 8 + 6;

    // Firma y timbre de la Dra.
    const sigW = 50, sigH = sigW / FIRMA_TIMBRE_RATIO;
    const sigY = Math.min(Math.max(y + 24, 190), 282 - sigH - 6);
    doc.addImage(FIRMA_TIMBRE, "PNG", 105 - sigW / 2, sigY, sigW, sigH);

    // Footer
    doc.setFillColor(240, 244, 248);
    doc.rect(0, 282, 210, 15, "F");
    doc.setFontSize(8);
    doc.setFont("helvetica", "italic");
    doc.setTextColor(148, 163, 184);
    doc.text("Clínica Estética y Dental Olimpia · Arturo Prat 350, Of. 506, Temuco", 105, 291, { align: "center" });

    doc.save(`Orden_Medica_${form.name.trim().replace(/\s+/g, "_")}_${form.date}.pdf`);
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16, maxWidth: 560 }}>
      <div>
        <h2 style={{ margin: 0, color: COLORS.text, fontSize: 20 }}>📝 Órdenes médicas</h2>
        <p style={{ margin: "4px 0 0", color: COLORS.textMuted, fontSize: 13 }}>Genera una orden en PDF con la indicación (Rp.), firma y timbre de la Dra.</p>
      </div>

      <div style={{ background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 14, padding: 20, display: "flex", flexDirection: "column", gap: 14 }}>
        <div style={{ position: "relative" }}>
          <label style={labelStyle}>Paciente *</label>
          <input value={form.name} onChange={e => handleName(e.target.value)} placeholder="Escribe un nombre o busca un paciente..." style={inputStyle} />
          {sugg.length > 0 && (
            <div style={{ position: "absolute", top: "100%", left: 0, right: 0, background: COLORS.card, border: `1px solid ${COLORS.border}`, borderRadius: 10, zIndex: 300, boxShadow: "0 8px 24px rgba(0,0,0,0.12)", marginTop: 4 }}>
              {sugg.map(p => (
                <div key={p.id} onClick={() => { setForm(f => ({ ...f, name: p.name, rut: p.rut || f.rut })); setSugg([]); }}
                  style={{ padding: "10px 14px", cursor: "pointer", display: "flex", justifyContent: "space-between", borderBottom: `1px solid ${COLORS.border}` }}
                  onMouseEnter={e => e.currentTarget.style.background = COLORS.bg}
                  onMouseLeave={e => e.currentTarget.style.background = ""}>
                  <span style={{ fontWeight: 600 }}>{p.name}</span>
                  {p.rut && <span style={{ color: COLORS.textMuted, fontSize: 12 }}>{p.rut}</span>}
                </div>
              ))}
            </div>
          )}
        </div>

        <div>
          <label style={labelStyle}>RUT</label>
          <input value={form.rut} onChange={e => setForm(f => ({ ...f, rut: e.target.value }))} placeholder="12.345.678-9" style={inputStyle} />
        </div>

        <div>
          <label style={labelStyle}>Tratamiento</label>
          <input list="order-treatments" value={form.treatment} onChange={e => handleTreatment(e.target.value)} placeholder="Elige de la lista o escribe uno" style={inputStyle} />
          <datalist id="order-treatments">
            {treatmentCatalog.map(t => <option key={t} value={t} />)}
          </datalist>
        </div>

        <div>
          <label style={labelStyle}>Rp. (indicación) *</label>
          <textarea value={form.rp} onChange={e => { setRpEdited(true); setForm(f => ({ ...f, rp: e.target.value })); }} rows={4}
            placeholder="Ej: Rehabilitación con base metálica superior" style={{ ...inputStyle, resize: "vertical", fontFamily: "inherit" }} />
          <div style={{ color: COLORS.textDim, fontSize: 11, marginTop: 4 }}>Al elegir un tratamiento se copia aquí; puedes editarlo o agregar más detalle.</div>
        </div>

        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: 12 }}>
          <div>
            <label style={labelStyle}>Ciudad</label>
            <input value={form.city} onChange={e => setForm(f => ({ ...f, city: e.target.value }))} style={inputStyle} />
          </div>
          <div>
            <label style={labelStyle}>Fecha *</label>
            <input type="date" value={form.date} onChange={e => setForm(f => ({ ...f, date: e.target.value }))} style={inputStyle} />
          </div>
        </div>

        <button onClick={generatePDF} disabled={!canGenerate}
          style={{ background: canGenerate ? "#7c3aed" : COLORS.textDim, color: "#fff", border: "none", borderRadius: 10, padding: "12px", fontWeight: 700, cursor: canGenerate ? "pointer" : "not-allowed", fontSize: 15 }}>
          📝 Generar orden PDF
        </button>
      </div>
    </div>
  );
}

export default function App() {
  // Mostrar formulario público si la URL tiene #registro
  if (window.location.hash === "#registro") return <RegistroView />;
  // Mostrar verificación pública de certificados si la URL tiene #verificar=CODIGO
  if (window.location.hash.startsWith("#verificar=")) return <VerificarView />;

  const [view, setView] = useState("dashboard");
  const [patients, setPatients] = useState([]);
  const [appointments, setAppointments] = useState([]);
  const [treatments, setTreatments] = useState([]);
  const [budgets, setBudgets] = useState([]);
  const [aestheticCases, setAestheticCases] = useState([]);
  const [orthodonticsCases, setOrthodonticsCases] = useState([]);
  const [implantologyCases, setImplantologyCases] = useState([]);
  const [endodonticsCases, setEndodonticsCases]   = useState([]);
  const [selectedPatient, setSelectedPatient] = useState(null);
  const [loading, setLoading] = useState(true);
  const [session, setSession] = useState(null);
  const [role, setRole] = useState("admin");
  const [copied, setCopied] = useState(false);
  const [agendaConfig, setAgendaConfig] = useState({ filter: "", date: today() });
  const [gcalConnected, setGcalConnected] = useState(false);
  const [gcalSyncing, setGcalSyncing] = useState(false);

  const shareLink = `${window.location.origin}${window.location.pathname}registro/`;
  const copyLink = () => {
    navigator.clipboard.writeText(shareLink);
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  const loadRole = async (session) => {
    if (!session) { setRole("admin"); return; }
    const { data } = await supabase.from("profiles").select("role").eq("id", session.user.id).maybeSingle();
    setRole(data?.role || "admin");
    if (data?.role === "orthodontics") setView("orthodontics");
  };

  useEffect(() => {
    supabase.auth.getSession().then(({ data: { session } }) => {
      setSession(session);
      if (session) { loadRole(session); loadData(); }
      else setLoading(false);
    });
    const { data: { subscription } } = supabase.auth.onAuthStateChange((_e, session) => {
      setSession(session);
      if (session) { loadRole(session); loadData(); }
    });
    return () => subscription.unsubscribe();
  }, []);

  const loadData = () => {
    setLoading(true);
    Promise.all([
      supabase.from("patients").select("*").order("name"),
      supabase.from("appointments").select("*").order("date"),
      supabase.from("treatments").select("*").order("date", { ascending: false }),
      supabase.from("budgets").select("*").order("id", { ascending: false }).then(r => r).catch(() => ({ data: [] })),
      supabase.from("aesthetic_cases").select("*").order("id", { ascending: false }).then(r => r).catch(() => ({ data: [] })),
      supabase.from("orthodontics").select("*").order("id", { ascending: false }).then(r => r).catch(() => ({ data: [] })),
      supabase.from("implantology").select("*").order("id", { ascending: false }).then(r => r).catch(() => ({ data: [] })),
      supabase.from("endodontics").select("*").order("id", { ascending: false }).then(r => r).catch(() => ({ data: [] })),
    ]).then(([p, a, t, b, ac, orth, impl, endo]) => {
      setPatients(p.data || []);
      setAppointments((a.data || []).map(toAppt));
      setTreatments((t.data || []).map(toTreat));
      setBudgets(((b && b.data) || []).map(toBudget));
      setAestheticCases(((ac && ac.data) || []).map(toAesthetic));
      setOrthodonticsCases(((orth && orth.data) || []).map(r => ({ ...r, patientId: r.patient_id, controls: r.controls || [], payments: r.payments || [] })));
      setImplantologyCases(((impl && impl.data) || []).map(r => ({ ...r, patientId: r.patient_id, phases: r.phases || [] })));
      setEndodonticsCases(((endo && endo.data) || []).map(r => ({ ...r, patientId: r.patient_id, sessions: r.sessions || [] })));
      setLoading(false);
    });
  };

  const handleLogout = async () => {
    await supabase.auth.signOut();
    setRole("admin");
    setPatients([]); setAppointments([]); setTreatments([]); setBudgets([]); setAestheticCases([]); setOrthodonticsCases([]); setImplantologyCases([]); setEndodonticsCases([]);
  };

  // ── Google Calendar ────────────────────────────────────────────────
  useEffect(() => {
    // Detectar retorno exitoso de OAuth
    if (window.location.hash === "#gcal=ok") {
      setGcalConnected(true);
      window.history.replaceState(null, "", window.location.pathname);
      alert("✅ Google Calendar conectado correctamente. Las citas se sincronizarán automáticamente.");
    }
    // Verificar si ya está conectado
    supabase.functions.invoke("google-calendar", {
      headers: { "x-action": "check" },
    }).then(({ data }) => {
      if (data?.connected) setGcalConnected(true);
    }).catch(() => {});

    fetch(`https://fiqxqmuczsmtsfwgggvj.supabase.co/functions/v1/google-calendar?action=check`, {
      headers: {
        apikey: "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImZpcXhxbXVjenNtdHNmd2dnZ3ZqIiwicm9sZSI6ImFub24iLCJpYXQiOjE3Nzg3ODcxNDYsImV4cCI6MjA5NDM2MzE0Nn0.TF8lCdD5MysSbi_pCTe6ICoBx_qpHIe2kAejDTzi9Gg",
      }
    }).then(r => r.json()).then(d => { if (d.connected) setGcalConnected(true); }).catch(() => {});
  }, []);

  const connectGCal = async () => {
    const res = await fetch(
      "https://fiqxqmuczsmtsfwgggvj.supabase.co/functions/v1/google-calendar?action=auth_url",
      { headers: { apikey: "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImZpcXhxbXVjenNtdHNmd2dnZ3ZqIiwicm9sZSI6ImFub24iLCJpYXQiOjE3Nzg3ODcxNDYsImV4cCI6MjA5NDM2MzE0Nn0.TF8lCdD5MysSbi_pCTe6ICoBx_qpHIe2kAejDTzi9Gg" } }
    );
    const { url, error } = await res.json();
    if (error) { alert("Error: " + error); return; }
    window.open(url, "_self");
  };

  const syncGCal = async (action, appointment) => {
    if (!gcalConnected) return;
    setGcalSyncing(true);
    try {
      await supabase.functions.invoke("google-calendar", {
        body: { action, appointment },
      });
    } catch (e) { console.error("GCal sync error:", e); }
    setGcalSyncing(false);
  };

  const exportarExcel = () => {
    const wb = XLSX.utils.book_new();

    // Hoja 1: Pacientes
    const pacientesData = patients.map(p => ({
      "Nombre": p.name,
      "RUT": p.rut || "",
      "Teléfono": p.phone || "",
      "Email": p.email || "",
      "Fecha Nacimiento": p.dob ? formatDate(p.dob) : "",
      "Dirección": p.address || "",
      "Alertas/Alergias": p.notes || "",
      "Fecha Registro": p.created_at ? new Date(p.created_at).toLocaleDateString("es-CL") : "",
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(pacientesData), "Pacientes");

    // Hoja 2: Citas
    const citasData = appointments.map(a => {
      const p = patients.find(pt => pt.id === a.patientId);
      return {
        "Fecha": formatDate(a.date),
        "Hora": a.time,
        "Paciente": p?.name || "",
        "RUT": p?.rut || "",
        "Teléfono": p?.phone || "",
        "Tratamiento": a.treatment,
        "Dentista": a.dentist || "",
        "Estado": a.status,
        "Duración (min)": a.duration || 60,
        "Notas": a.notes || "",
      };
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(citasData), "Citas");

    // Hoja 3: Historial Clínico
    const clinicaData = treatments.map(t => {
      const p = patients.find(pt => pt.id === t.patientId);
      return {
        "Fecha": formatDate(t.date),
        "Paciente": p?.name || "",
        "RUT": p?.rut || "",
        "Procedimiento": t.procedure || "",
        "Pieza Dental": t.tooth || "",
        "Costo": t.cost || 0,
        "Pagado": t.paid || 0,
        "Saldo": (t.cost || 0) - (t.paid || 0),
        "Estado": t.status || "",
        "Notas": t.notes || "",
      };
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(clinicaData), "Historial Clínico");

    const fecha = new Date().toISOString().split("T")[0];
    XLSX.writeFile(wb, `Clinica_Olimpia_${fecha}.xlsx`);
  };

  const isOrtho = role === "orthodontics";

  const navItems = isOrtho
    ? [{ id: "orthodontics", label: "Ortodoncia", icon: "🔧" }]
    : [
        { id: "dashboard",      label: "Inicio",           icon: "⊞" },
        { id: "agenda",         label: "Agenda",            icon: "📅" },
        { id: "patients",       label: "Pacientes",         icon: "👥" },
        { id: "treatments",     label: "Historial Clínico", icon: "🦷" },
        { id: "budgets",        label: "Presupuestos",      icon: "📋" },
        { id: "certificates",   label: "Certificados",      icon: "📄" },
        { id: "orders",         label: "Órdenes médicas",   icon: "📝" },
        { id: "aesthetic",      label: "Estética Dental",   icon: "✨" },
        { id: "endodontics",    label: "Endodoncia",        icon: "🦷" },
        { id: "orthodontics",   label: "Ortodoncia",        icon: "🔧" },
        { id: "implantology",   label: "Implantología",     icon: "⚙️" },
        { id: "performance",    label: "Rendimiento",       icon: "📊" },
      ];

  if (loading) return (
    <div style={{ minHeight: "100vh", background: COLORS.bg, display: "flex", alignItems: "center", justifyContent: "center", flexDirection: "column", gap: 16 }}>
      <div style={{ fontSize: 44, marginBottom: 4 }}>🦷</div>
      <div style={{ color: COLORS.textMuted, fontSize: 14, fontFamily: "'Segoe UI', system-ui, sans-serif" }}>Cargando Clínica Olimpia...</div>
    </div>
  );

  if (!session) return <LoginView onLogin={loadData} />;

  const SIDEBAR_W = 220;

  return (
    <div style={{ minHeight: "100vh", background: COLORS.bg, fontFamily: "'Segoe UI', system-ui, sans-serif", color: COLORS.text, display: "flex" }}>

      {/* SIDEBAR — visible solo en pantallas anchas */}
      <aside style={{ width: SIDEBAR_W, minHeight: "100vh", background: COLORS.sidebar, display: "flex", flexDirection: "column", position: "fixed", top: 0, left: 0, bottom: 0, zIndex: 50 }}
        className="sidebar-desktop">
        {/* Logo */}
        <div style={{ padding: "24px 20px 20px", borderBottom: "1px solid #2a4f8844" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
            <div style={{ background: COLORS.accent, borderRadius: 10, width: 36, height: 36, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20 }}>🦷</div>
            <div>
              <div style={{ color: "#fff", fontWeight: 800, fontSize: 14, letterSpacing: -0.3 }}>Clínica Olimpia</div>
              <div style={{ color: COLORS.sidebarText, fontSize: 10, opacity: 0.7 }}>Temuco</div>
            </div>
          </div>
        </div>

        {/* Nav items */}
        <nav style={{ flex: 1, padding: "16px 12px", display: "flex", flexDirection: "column", gap: 4 }}>
          {navItems.map(item => {
            const active = view === item.id;
            return (
              <button key={item.id} onClick={() => setView(item.id)}
                style={{ display: "flex", alignItems: "center", gap: 12, padding: "10px 14px", borderRadius: 10, border: "none", background: active ? COLORS.sidebarActive : "transparent", color: active ? "#fff" : COLORS.sidebarText, cursor: "pointer", fontSize: 13, fontWeight: active ? 700 : 400, textAlign: "left", width: "100%", transition: "background 0.15s" }}
                onMouseEnter={e => { if (!active) e.currentTarget.style.background = "#2a4f9644"; }}
                onMouseLeave={e => { if (!active) e.currentTarget.style.background = "transparent"; }}>
                <span style={{ fontSize: 16 }}>{item.icon}</span>
                {item.label}
              </button>
            );
          })}
        </nav>

        {/* Footer sidebar */}
        <div style={{ padding: "16px 12px", borderTop: "1px solid #2a4f8844", display: "flex", flexDirection: "column", gap: 8 }}>
          {!isOrtho && <button onClick={gcalConnected ? null : connectGCal}
            style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 14px", borderRadius: 10, border: "none", background: gcalConnected ? "#16423044" : "transparent", color: gcalConnected ? "#34d399" : COLORS.sidebarText, cursor: gcalConnected ? "default" : "pointer", fontSize: 12, textAlign: "left", width: "100%" }}
            onMouseEnter={e => { if (!gcalConnected) e.currentTarget.style.background = "#2a4f9644"; }}
            onMouseLeave={e => { if (!gcalConnected) e.currentTarget.style.background = "transparent"; }}>
            <span>{gcalConnected ? "✅" : "📆"}</span>
            {gcalConnected ? "Google Cal conectado" : gcalSyncing ? "Sincronizando…" : "Conectar Google Cal"}
          </button>}
          {!isOrtho && <button onClick={exportarExcel}
            style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 14px", borderRadius: 10, border: "none", background: "transparent", color: COLORS.sidebarText, cursor: "pointer", fontSize: 12, textAlign: "left", width: "100%" }}
            onMouseEnter={e => e.currentTarget.style.background = "#2a4f9644"}
            onMouseLeave={e => e.currentTarget.style.background = "transparent"}>
            <span>📥</span> Exportar Excel
          </button>}
          {!isOrtho && <button onClick={copyLink}
            style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 14px", borderRadius: 10, border: "none", background: "transparent", color: copied ? "#34d399" : COLORS.sidebarText, cursor: "pointer", fontSize: 12, textAlign: "left", width: "100%" }}
            onMouseEnter={e => e.currentTarget.style.background = "#2a4f9644"}
            onMouseLeave={e => e.currentTarget.style.background = "transparent"}>
            <span>{copied ? "✓" : "🔗"}</span> {copied ? "¡Copiado!" : "Compartir registro"}
          </button>}
          <button onClick={handleLogout}
            style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 14px", borderRadius: 10, border: "none", background: "transparent", color: "#fca5a5", cursor: "pointer", fontSize: 12, textAlign: "left", width: "100%" }}
            onMouseEnter={e => e.currentTarget.style.background = "#7f1d1d44"}
            onMouseLeave={e => e.currentTarget.style.background = "transparent"}>
            <span>⎋</span> Cerrar sesión
          </button>
        </div>
      </aside>

      {/* CONTENIDO PRINCIPAL */}
      <main style={{ flex: 1, marginLeft: SIDEBAR_W, minHeight: "100vh", display: "flex", flexDirection: "column" }}
        className="main-content">

        {/* Top bar */}
        <header style={{ background: COLORS.surface, borderBottom: `1px solid ${COLORS.border}`, padding: "14px 28px", display: "flex", justifyContent: "space-between", alignItems: "center", boxShadow: "0 1px 3px rgba(0,0,0,0.06)", position: "sticky", top: 0, zIndex: 40 }}>
          <div>
            <div style={{ fontWeight: 700, fontSize: 18, color: COLORS.text }}>
              {navItems.find(n => n.id === view)?.icon} {navItems.find(n => n.id === view)?.label}
            </div>
            <div style={{ fontSize: 12, color: COLORS.textMuted }}>Arturo Prat 350, Of. 506 · Temuco</div>
          </div>
          <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
            <div style={{ fontSize: 12, color: COLORS.textMuted, background: COLORS.bg, padding: "6px 14px", borderRadius: 20, border: `1px solid ${COLORS.border}` }}>
              {new Date().toLocaleDateString("es-CL", { weekday: "long", day: "numeric", month: "long" })}
            </div>
            {!isOrtho && <button onClick={exportarExcel} style={{ display: "flex", alignItems: "center", gap: 6, background: "#f0fdf4", color: COLORS.success, border: `1.5px solid #86efac`, borderRadius: 8, cursor: "pointer", fontSize: 12, padding: "6px 14px", fontWeight: 700 }}>
              📥 Exportar Excel
            </button>}
            {!isOrtho && <button onClick={copyLink} style={{ display: "flex", alignItems: "center", gap: 6, background: copied ? "#f0fdf4" : "#eff6ff", color: copied ? COLORS.success : COLORS.accent, border: `1.5px solid ${copied ? "#86efac" : "#93c5fd"}`, borderRadius: 8, cursor: "pointer", fontSize: 12, padding: "6px 14px", fontWeight: 700 }}>
              {copied ? "✓ Copiado" : "🔗 Registro paciente"}
            </button>}
          </div>
        </header>

        {/* Vistas */}
        <div style={{ padding: "28px 28px", flex: 1, maxWidth: 900, width: "100%" }}>
          {isOrtho
            ? <OrtodonciaView cases={orthodonticsCases} setCases={setOrthodonticsCases} patients={patients} setPatients={setPatients} />
            : <>
                {view === "dashboard"   && <DashboardView appointments={appointments} treatments={treatments} patients={patients} orthodonticsCases={orthodonticsCases} implantologyCases={implantologyCases} endodonticsCases={endodonticsCases} setView={setView} setAgendaConfig={setAgendaConfig} />}
                {view === "agenda"      && <AgendaView key={agendaConfig.date + agendaConfig.filter} appointments={appointments} patients={patients} setAppointments={setAppointments} setView={setView} setSelectedPatient={setSelectedPatient} initialDate={agendaConfig.date} initialFilter={agendaConfig.filter} syncGCal={syncGCal} gcalConnected={gcalConnected} connectGCal={connectGCal} />}
                {view === "patients"    && <PatientsView patients={patients} setPatients={setPatients} appointments={appointments} treatments={treatments} setTreatments={setTreatments} selectedPatient={selectedPatient} setSelectedPatient={setSelectedPatient} />}
                {view === "treatments"  && <TreatmentsView treatments={treatments} setTreatments={setTreatments} patients={patients} />}
                {view === "budgets"     && <BudgetView budgets={budgets} setBudgets={setBudgets} patients={patients} treatments={treatments} setTreatments={setTreatments} />}
                {view === "certificates" && <AttendanceCertView patients={patients} />}
                {view === "orders"       && <MedicalOrderView patients={patients} />}
                {view === "aesthetic"    && <AestheticView aestheticCases={aestheticCases} setAestheticCases={setAestheticCases} patients={patients} />}
                {view === "endodontics"  && <EndodonciaView cases={endodonticsCases} setCases={setEndodonticsCases} patients={patients} />}
                {view === "orthodontics" && <OrtodonciaView cases={orthodonticsCases} setCases={setOrthodonticsCases} patients={patients} setPatients={setPatients} />}
                {view === "implantology" && <ImplantologiaView cases={implantologyCases} setCases={setImplantologyCases} patients={patients} />}
                {view === "performance"  && <PerformanceView appointments={appointments} treatments={treatments} patients={patients} orthodonticsCases={orthodonticsCases} implantologyCases={implantologyCases} endodonticsCases={endodonticsCases} />}
              </>
          }
        </div>
      </main>

      {/* BOTTOM NAV — solo en móvil */}
      <nav style={{ position: "fixed", bottom: 0, left: 0, right: 0, background: COLORS.sidebar, borderTop: "1px solid #2a4f8844", display: "flex", justifyContent: "space-around", padding: "8px 0 12px", zIndex: 50 }}
        className="bottom-nav-mobile">
        {navItems.map(t => (
          <button key={t.id} onClick={() => setView(t.id)}
            style={{ background: "none", border: "none", color: view === t.id ? "#60a5fa" : COLORS.sidebarText, cursor: "pointer", display: "flex", flexDirection: "column", alignItems: "center", gap: 3, padding: "4px 12px" }}>
            <span style={{ fontSize: 20 }}>{t.icon}</span>
            <span style={{ fontSize: 9, fontWeight: view === t.id ? 700 : 400 }}>{t.label.split(" ")[0]}</span>
          </button>
        ))}
      </nav>

      <style>{`
        @media (min-width: 768px) {
          .bottom-nav-mobile { display: none !important; }
          .sidebar-desktop { display: flex !important; }
          .main-content { margin-left: ${SIDEBAR_W}px !important; padding-bottom: 0 !important; }
        }
        @media (max-width: 767px) {
          .sidebar-desktop { display: none !important; }
          .main-content { margin-left: 0 !important; padding-bottom: 70px; }
        }
      `}</style>
    </div>
  );
}

function _unused() {
  return (
    <>
      <section id="center">
        <div className="hero">
          <img src={heroImg} className="base" width="170" height="179" alt="" />
          <img src={reactLogo} className="framework" alt="React logo" />
          <img src={viteLogo} className="vite" alt="Vite logo" />
        </div>
        <div>
          <h1>Get started</h1>
          <p>
            Edit <code>src/App.jsx</code> and save to test <code>HMR</code>
          </p>
        </div>
        <button
          type="button"
          className="counter"
          onClick={() => setCount((count) => count + 1)}
        >
          Count is {count}
        </button>
      </section>

      <div className="ticks"></div>

      <section id="next-steps">
        <div id="docs">
          <svg className="icon" role="presentation" aria-hidden="true">
            <use href="/icons.svg#documentation-icon"></use>
          </svg>
          <h2>Documentation</h2>
          <p>Your questions, answered</p>
          <ul>
            <li>
              <a href="https://vite.dev/" target="_blank">
                <img className="logo" src={viteLogo} alt="" />
                Explore Vite
              </a>
            </li>
            <li>
              <a href="https://react.dev/" target="_blank">
                <img className="button-icon" src={reactLogo} alt="" />
                Learn more
              </a>
            </li>
          </ul>
        </div>
        <div id="social">
          <svg className="icon" role="presentation" aria-hidden="true">
            <use href="/icons.svg#social-icon"></use>
          </svg>
          <h2>Connect with us</h2>
          <p>Join the Vite community</p>
          <ul>
            <li>
              <a href="https://github.com/vitejs/vite" target="_blank">
                <svg
                  className="button-icon"
                  role="presentation"
                  aria-hidden="true"
                >
                  <use href="/icons.svg#github-icon"></use>
                </svg>
                GitHub
              </a>
            </li>
            <li>
              <a href="https://chat.vite.dev/" target="_blank">
                <svg
                  className="button-icon"
                  role="presentation"
                  aria-hidden="true"
                >
                  <use href="/icons.svg#discord-icon"></use>
                </svg>
                Discord
              </a>
            </li>
            <li>
              <a href="https://x.com/vite_js" target="_blank">
                <svg
                  className="button-icon"
                  role="presentation"
                  aria-hidden="true"
                >
                  <use href="/icons.svg#x-icon"></use>
                </svg>
                X.com
              </a>
            </li>
            <li>
              <a href="https://bsky.app/profile/vite.dev" target="_blank">
                <svg
                  className="button-icon"
                  role="presentation"
                  aria-hidden="true"
                >
                  <use href="/icons.svg#bluesky-icon"></use>
                </svg>
                Bluesky
              </a>
            </li>
          </ul>
        </div>
      </section>

    </>
  )
}
