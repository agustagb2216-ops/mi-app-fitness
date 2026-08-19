import { useState, useEffect, useRef } from "react";
import { LineChart, Line, XAxis, YAxis, Tooltip, ResponsiveContainer, CartesianGrid } from "recharts";
import Papa from "papaparse";
import * as XLSX from "xlsx";

const ACHIEVEMENTS = [
  { id: "first-session", label: "Primera sesión", icon: "🏁", check: (ctx) => ctx.sessions.length >= 1 },
  { id: "streak-3", label: "Racha de 3 días", icon: "🔥", check: (ctx) => ctx.streak >= 3 },
  { id: "streak-7", label: "Racha de 7 días", icon: "🔥", check: (ctx) => ctx.streak >= 7 },
  { id: "streak-30", label: "Racha de 30 días", icon: "🔥", check: (ctx) => ctx.streak >= 30 },
  { id: "sessions-10", label: "10 sesiones", icon: "💪", check: (ctx) => ctx.sessions.length >= 10 },
  { id: "sessions-25", label: "25 sesiones", icon: "💪", check: (ctx) => ctx.sessions.length >= 25 },
  { id: "sessions-50", label: "50 sesiones", icon: "🏆", check: (ctx) => ctx.sessions.length >= 50 },
  { id: "first-pr", label: "Primer PR registrado", icon: "⚡", check: (ctx) => ctx.hasPR },
];

function computeHasPR(sessions) {
  const sorted = [...sessions].sort((a, b) => (a.date > b.date ? 1 : -1));
  const maxByExercise = {};
  let found = false;
  for (const s of sorted) {
    for (const e of s.exercises) {
      const w = parseFloat(String(e.weightUsed).replace(",", "."));
      if (!e.checked || !w || w <= 0) continue;
      const prevMax = maxByExercise[e.name];
      if (prevMax !== undefined && w > prevMax) found = true;
      maxByExercise[e.name] = Math.max(prevMax || 0, w);
    }
  }
  return found;
}

function getWeekRange(dateStr) {
  const d = new Date(dateStr + "T00:00:00");
  const idx = (d.getDay() + 6) % 7; // Monday-first
  const monday = new Date(d);
  monday.setDate(d.getDate() - idx);
  const sunday = new Date(monday);
  sunday.setDate(monday.getDate() + 6);
  return [monday.toISOString().slice(0, 10), sunday.toISOString().slice(0, 10)];
}

function countInRange(sessions, start, end) {
  return sessions.filter((s) => s.date >= start && s.date <= end).length;
}

async function fetchDailyQuote() {
  const prompt = `Dame una frase corta y motivadora en español para alguien que va a entrenar hoy en el gimnasio. Sin comillas, sin emojis, máximo 14 palabras. Respondé SOLO la frase, nada más.`;
  const response = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      model: "claude-sonnet-4-6",
      max_tokens: 60,
      messages: [{ role: "user", content: prompt }],
    }),
  });
  const data = await response.json();
  const text = (data.content || []).map((b) => b.text || "").join(" ").trim();
  return text.replace(/^"|"$/g, "");
}

function computeStreak(sessions) {
  const trainedDates = new Set(sessions.map((s) => s.date));
  if (trainedDates.size === 0) return 0;
  let streak = 0;
  let cursor = new Date(todayStr() + "T00:00:00");
  if (!trainedDates.has(todayStr())) cursor.setDate(cursor.getDate() - 1);
  while (trainedDates.has(cursor.toISOString().slice(0, 10))) {
    streak += 1;
    cursor.setDate(cursor.getDate() - 1);
  }
  return streak;
}

const uid = () => Math.random().toString(36).slice(2, 10);
const todayStr = () => new Date().toISOString().slice(0, 10);
const monthStr = () => new Date().toISOString().slice(0, 7);
const fmtDate = (d) =>
  new Date(d + "T00:00:00").toLocaleDateString("es-AR", { day: "2-digit", month: "short" });

const PLANS = [
  { id: "gratis", name: "Gratis", price: "$0", tag: "Para empezar", perks: ["1 rutina activa", "Registro de peso", "Historial 30 días"] },
  { id: "mensual", name: "Premium mensual", price: "$4.999/mes", tag: "Más elegido", perks: ["Rutinas ilimitadas", "Historial completo", "Recordatorios de check-in", "Estadísticas de progreso"] },
  { id: "anual", name: "Premium anual", price: "$39.999/año", tag: "2 meses gratis", perks: ["Todo lo de mensual", "Exportar historial", "Soporte prioritario"] },
];

const HEADER_MAP = {
  rutina: "routine", rutinas: "routine", routine: "routine", nombre: "routine",
  ejercicio: "name", exercise: "name", nombreejercicio: "name",
  series: "sets", sets: "sets",
  reps: "reps", repeticiones: "reps",
  pesoobjetivo: "targetWeight", peso: "targetWeight", targetweight: "targetWeight", kg: "targetWeight",
};

function normalizeHeader(h) {
  return String(h || "").trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[\s_]/g, "");
}

function rowsToRoutine(rows) {
  const exercises = [];
  let routineName = "";
  for (const rawRow of rows) {
    const row = {};
    for (const key of Object.keys(rawRow)) {
      const mapped = HEADER_MAP[normalizeHeader(key)];
      if (mapped) row[mapped] = String(rawRow[key] ?? "").trim();
    }
    if (!row.name) continue;
    if (!routineName && row.routine) routineName = row.routine;
    exercises.push({
      id: uid(),
      name: row.name,
      sets: row.sets || "3",
      reps: row.reps || "10",
      targetWeight: row.targetWeight || "",
    });
  }
  if (exercises.length === 0) return null;
  return { id: uid(), name: routineName || "Rutina importada", exercises };
}

function downloadTemplate() {
  const csv = "ejercicio,series,reps,peso objetivo\nPress banca,4,8,60\nPress militar,3,10,30\nDominadas,4,8,\nRemo con barra,3,10,50\nSentadilla,4,6,80\n";
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "plantilla-rutinas.csv";
  a.click();
  URL.revokeObjectURL(url);
}

async function loadKey(key, fallback) {
  try {
    const res = await window.storage.get(key, false);
    return res ? JSON.parse(res.value) : fallback;
  } catch {
    return fallback;
  }
}
async function saveKey(key, value) {
  try {
    await window.storage.set(key, JSON.stringify(value), false);
  } catch (e) {
    console.error("storage error", e);
  }
}

export default function FitnessApp() {
  const [tab, setTab] = useState("calendario");
  const [loading, setLoading] = useState(true);

  const [routines, setRoutines] = useState([]);
  const [sessions, setSessions] = useState([]);
  const [plan, setPlan] = useState("gratis");
  const [planned, setPlanned] = useState({});
  const [weeklyPlan, setWeeklyPlan] = useState({});
  const [unlocked, setUnlocked] = useState({});
  const [newAchievement, setNewAchievement] = useState(null);
  const [dailyQuote, setDailyQuote] = useState("");

  const [activeSession, setActiveSession] = useState(null);
  const [showNewRoutine, setShowNewRoutine] = useState(false);
  const [newRoutineName, setNewRoutineName] = useState("");
  const [newExercises, setNewExercises] = useState([{ id: uid(), name: "", sets: "3", reps: "10", targetWeight: "" }]);

  const [uploadMessage, setUploadMessage] = useState(null);
  const fileInputRef = useRef(null);

  useEffect(() => {
    (async () => {
      const [r, s, p, pl, wp] = await Promise.all([
        loadKey("routines", []),
        loadKey("sessions", []),
        loadKey("subscription-plan", "gratis"),
        loadKey("planned-days", {}),
        loadKey("weekly-plan", {}),
      ]);
      setRoutines(r);
      setSessions(s);
      setPlan(p);
      setPlanned(pl);
      setWeeklyPlan(wp);

      const [unl, q] = await Promise.all([
        loadKey("unlocked-achievements", {}),
        loadKey("daily-quote", null),
      ]);
      setUnlocked(unl);
      if (q && q.date === todayStr()) {
        setDailyQuote(q.text);
      } else {
        fetchDailyQuote()
          .then(async (text) => {
            if (text) {
              setDailyQuote(text);
              await saveKey("daily-quote", { date: todayStr(), text });
            }
          })
          .catch(() => {});
      }

      setLoading(false);
    })();
  }, []);

  // Chequea logros nuevos cada vez que cambian las sesiones o la racha
  useEffect(() => {
    if (loading) return;
    const streakNow = computeStreak(sessions);
    const ctx = { sessions, streak: streakNow, hasPR: computeHasPR(sessions) };
    const toUnlock = ACHIEVEMENTS.filter((a) => !unlocked[a.id] && a.check(ctx));
    if (toUnlock.length === 0) return;
    (async () => {
      const updated = { ...unlocked };
      toUnlock.forEach((a) => { updated[a.id] = todayStr(); });
      setUnlocked(updated);
      await saveKey("unlocked-achievements", updated);
      setNewAchievement(toUnlock[toUnlock.length - 1]);
    })();
    // eslint-disable-next-line
  }, [sessions.length, loading]);

  const trainedToday = sessions.some((s) => s.date === todayStr());
  const streak = computeStreak(sessions);

  const [thisWeekStart, thisWeekEnd] = getWeekRange(todayStr());
  const lastWeekEnd = new Date(new Date(thisWeekStart + "T00:00:00").getTime() - 86400000).toISOString().slice(0, 10);
  const lastWeekStart = new Date(new Date(thisWeekStart + "T00:00:00").getTime() - 7 * 86400000).toISOString().slice(0, 10);
  const sessionsThisWeek = countInRange(sessions, thisWeekStart, thisWeekEnd);
  const sessionsLastWeek = countInRange(sessions, lastWeekStart, lastWeekEnd);

  const thisMonth = monthStr();
  const lastMonthDate = new Date(); lastMonthDate.setMonth(lastMonthDate.getMonth() - 1);
  const lastMonth = lastMonthDate.toISOString().slice(0, 7);
  const sessionsThisMonth = sessions.filter((s) => s.date.startsWith(thisMonth)).length;
  const sessionsLastMonth = sessions.filter((s) => s.date.startsWith(lastMonth)).length;

  function addExerciseRow() {
    setNewExercises((prev) => [...prev, { id: uid(), name: "", sets: "3", reps: "10", targetWeight: "" }]);
  }
  function updateExerciseRow(id, field, value) {
    setNewExercises((prev) => prev.map((e) => (e.id === id ? { ...e, [field]: value } : e)));
  }
  function removeExerciseRow(id) {
    setNewExercises((prev) => (prev.length > 1 ? prev.filter((e) => e.id !== id) : prev));
  }

  async function saveRoutine() {
    if (!newRoutineName.trim()) return;
    const clean = newExercises.filter((e) => e.name.trim());
    if (clean.length === 0) return;
    const routine = { id: uid(), name: newRoutineName.trim(), exercises: clean };
    const updated = [...routines, routine];
    setRoutines(updated);
    await saveKey("routines", updated);
    setNewRoutineName("");
    setNewExercises([{ id: uid(), name: "", sets: "3", reps: "10", targetWeight: "" }]);
    setShowNewRoutine(false);
  }

  async function handleFile(e) {
    const file = e.target.files[0];
    if (!file) return;
    const ext = file.name.split(".").pop().toLowerCase();

    const applyRows = async (rows) => {
      const routine = rowsToRoutine(rows);
      if (!routine) {
        setUploadMessage({ ok: false, text: "No encontré filas válidas. Revisá que tenga columna 'ejercicio'." });
        return;
      }
      const updated = [...routines, routine];
      setRoutines(updated);
      await saveKey("routines", updated);
      setUploadMessage({ ok: true, text: `Se importó "${routine.name}" con ${routine.exercises.length} ejercicio(s), en el orden del archivo.` });
    };

    if (ext === "csv") {
      Papa.parse(file, {
        header: true,
        skipEmptyLines: true,
        complete: (results) => applyRows(results.data),
        error: () => setUploadMessage({ ok: false, text: "No pude leer el archivo CSV." }),
      });
    } else if (ext === "xlsx" || ext === "xls") {
      try {
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(buf, { type: "array" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
        await applyRows(rows);
      } catch {
        setUploadMessage({ ok: false, text: "No pude leer el archivo Excel." });
      }
    } else {
      setUploadMessage({ ok: false, text: "Formato no soportado. Usá .csv, .xlsx o .xls." });
    }
    e.target.value = "";
  }

  async function deleteRoutine(id) {
    const updated = routines.filter((r) => r.id !== id);
    setRoutines(updated);
    await saveKey("routines", updated);
  }

  function startSession(routine, date = todayStr()) {
    setActiveSession({
      routineId: routine.id,
      routineName: routine.name,
      date,
      exercises: routine.exercises.map((e) => ({ name: e.name, target: e.targetWeight, checked: false, weightUsed: "" })),
    });
  }

  function toggleExercise(idx) {
    setActiveSession((prev) => {
      const exercises = prev.exercises.map((e, i) => (i === idx ? { ...e, checked: !e.checked } : e));
      return { ...prev, exercises };
    });
  }
  function setExerciseWeight(idx, value) {
    setActiveSession((prev) => {
      const exercises = prev.exercises.map((e, i) => (i === idx ? { ...e, weightUsed: value } : e));
      return { ...prev, exercises };
    });
  }

  async function finishSession() {
    const session = { id: uid(), ...activeSession };
    const updated = [session, ...sessions];
    setSessions(updated);
    await saveKey("sessions", updated);
    setActiveSession(null);
  }

  async function choosePlan(id) {
    setPlan(id);
    await saveKey("subscription-plan", id);
  }

  async function planDay(date, routineId) {
    const updated = { ...planned, [date]: routineId };
    setPlanned(updated);
    await saveKey("planned-days", updated);
  }
  async function unplanDay(date) {
    const updated = { ...planned };
    delete updated[date];
    setPlanned(updated);
    await saveKey("planned-days", updated);
  }
  async function setWeeklyPlanDay(weekday, routineId) {
    const updated = { ...weeklyPlan };
    if (routineId) updated[weekday] = routineId;
    else delete updated[weekday];
    setWeeklyPlan(updated);
    await saveKey("weekly-plan", updated);
  }

  if (loading) {
    return (
      <div style={{ background: "var(--bg)" }} className="min-h-[600px] flex items-center justify-center">
        <Root>
          <div className="text-center py-20" style={{ color: "var(--chalk-dim)", fontFamily: "var(--font-body)" }}>
            Cargando tu progreso…
          </div>
        </Root>
      </div>
    );
  }

  return (
    <Root>
      <div className="min-h-screen flex items-center justify-center py-0 md:py-10 px-0 md:px-4" style={{ background: "#000" }}>
      <div
        className="w-full max-w-md md:max-w-2xl lg:max-w-3xl min-h-[640px] md:min-h-[720px] flex flex-col md:rounded-2xl md:border overflow-hidden"
        style={{ background: "var(--bg)", borderColor: "var(--line)" }}
      >
        {/* Header */}
        <div className="px-5 md:px-8 pt-6 pb-4" style={{ borderBottom: "1px dashed var(--line)" }}>
          <div className="flex items-center justify-between">
            <h1 style={{ fontFamily: "var(--font-display)", color: "var(--chalk)", fontSize: "34px", letterSpacing: "0.5px", lineHeight: 1 }}>
              PIZARRA
            </h1>
            <span
              className="px-2.5 py-1 rounded text-[11px] uppercase tracking-wider"
              style={{ background: "var(--bg-card)", color: "var(--amber)", fontFamily: "var(--font-body)", fontWeight: 600 }}
            >
              {PLANS.find((p) => p.id === plan)?.name}
            </span>
          </div>
          {streak > 0 && (
            <div className="flex items-center gap-1.5 mt-2">
              <span style={{ fontSize: "13px" }}>🔥</span>
              <span style={{ fontFamily: "var(--font-body)", fontSize: "12.5px", color: "var(--amber)", fontWeight: 600 }}>
                {streak} día{streak !== 1 ? "s" : ""} seguidos entrenando
              </span>
            </div>
          )}
          {dailyQuote && (
            <p style={{ color: "var(--chalk)", fontFamily: "var(--font-body)", fontSize: "12.5px", marginTop: "6px", fontStyle: "italic" }}>
              "{dailyQuote}"
            </p>
          )}
        </div>

        {/* New achievement toast */}
        {newAchievement && (
          <div className="mx-5 mt-4 px-4 py-3 rounded-md flex items-center justify-between gap-3" style={{ background: "var(--bg-card)", border: "1px solid var(--amber)" }}>
            <div className="flex items-center gap-2.5">
              <span style={{ fontSize: "22px" }}>{newAchievement.icon}</span>
              <div>
                <div style={{ fontFamily: "var(--font-body)", fontSize: "10.5px", color: "var(--chalk-dim)", textTransform: "uppercase", letterSpacing: "0.05em" }}>
                  Nuevo logro
                </div>
                <div style={{ fontFamily: "var(--font-display)", fontSize: "16px", color: "var(--amber)" }}>{newAchievement.label}</div>
              </div>
            </div>
            <button onClick={() => setNewAchievement(null)} style={{ color: "var(--chalk-dim)", fontFamily: "var(--font-body)" }} className="text-xs">✕</button>
          </div>
        )}

        {/* Reminder banner */}
        {!trainedToday && (
          <div className="mx-5 mt-4 px-4 py-3 rounded-md flex items-start gap-3" style={{ background: "var(--bg-card)", border: "1px solid var(--line)" }}>
            <div className="w-2 h-2 rounded-full mt-1.5 shrink-0" style={{ background: "var(--amber)" }} />
            <div style={{ fontFamily: "var(--font-body)", fontSize: "13px", color: "var(--chalk)" }}>
              Todavía no marcaste ningún entrenamiento hoy.
            </div>
          </div>
        )}

        {/* Body */}
        <div className="flex-1 overflow-y-auto px-5 md:px-8 py-4">
          {activeSession ? (
            <SessionTab session={activeSession} toggleExercise={toggleExercise} setExerciseWeight={setExerciseWeight} finishSession={finishSession} cancel={() => setActiveSession(null)} />
          ) : tab === "calendario" ? (
            <CalendarioTab
              routines={routines}
              sessions={sessions}
              planned={planned}
              planDay={planDay}
              unplanDay={unplanDay}
              weeklyPlan={weeklyPlan}
              setWeeklyPlanDay={setWeeklyPlanDay}
              startSession={startSession}
              sessionsThisWeek={sessionsThisWeek}
              sessionsLastWeek={sessionsLastWeek}
              sessionsThisMonth={sessionsThisMonth}
              sessionsLastMonth={sessionsLastMonth}
            />
          ) : tab === "rutinas" ? (
            <RutinasTab
              routines={routines}
              sessions={sessions}
              showNewRoutine={showNewRoutine}
              setShowNewRoutine={setShowNewRoutine}
              newRoutineName={newRoutineName}
              setNewRoutineName={setNewRoutineName}
              newExercises={newExercises}
              addExerciseRow={addExerciseRow}
              updateExerciseRow={updateExerciseRow}
              removeExerciseRow={removeExerciseRow}
              saveRoutine={saveRoutine}
              deleteRoutine={deleteRoutine}
              startSession={startSession}
              handleFile={handleFile}
              fileInputRef={fileInputRef}
              uploadMessage={uploadMessage}
            />
          ) : tab === "peso" ? (
            <PesoTab sessions={sessions} />
          ) : (
            <CuentaTab plan={plan} choosePlan={choosePlan} unlocked={unlocked} />
          )}
        </div>


        {/* Tab bar */}
        <div className="flex" style={{ borderTop: "1px solid var(--line)", background: "var(--bg-card)" }}>
          {[
            { id: "calendario", label: "Calendario" },
            { id: "rutinas", label: "Rutinas" },
            { id: "peso", label: "Progreso" },
            { id: "cuenta", label: "Cuenta" },
          ].map((t) => (
            <button
              key={t.id}
              onClick={() => {
                setTab(t.id);
                setActiveSession(null);
              }}
              className="flex-1 py-3.5 text-center transition-colors"
              style={{
                fontFamily: "var(--font-body)",
                fontSize: "11px",
                fontWeight: 600,
                letterSpacing: "0.03em",
                textTransform: "uppercase",
                color: tab === t.id ? "var(--amber)" : "var(--chalk-dim)",
                borderTop: tab === t.id ? "2px solid var(--amber)" : "2px solid transparent",
                marginTop: "-1px",
              }}
            >
              {t.label}
            </button>
          ))}
        </div>
      </div>
      </div>
    </Root>
  );
}

function Root({ children }) {
  return (
    <div style={{ "--wrap": 1 }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Bebas+Neue&family=Inter:wght@400;500;600;700&display=swap');
        :root {
          --bg: #0A0A0B;
          --bg-card: #161616;
          --bg-card-hover: #212121;
          --chalk: #F5F5F0;
          --chalk-dim: #8C8C8C;
          --amber: #E8FF33;
          --amber-dim: #C4D900;
          --rust: #FF4136;
          --line: #2A2A2A;
          --font-display: 'Bebas Neue', 'Arial Narrow', sans-serif;
          --font-body: 'Inter', system-ui, sans-serif;
        }
        input, button { font-family: var(--font-body); }
        input::placeholder { color: #6E8072; }
        * { box-sizing: border-box; }
        html, body { background: #000; margin: 0; min-height: 100%; }
      `}</style>
      {children}
    </div>
  );
}

/* ---------- Plate progress bar (signature element) ---------- */
function PlateBar({ total, done }) {
  return (
    <div className="flex items-center gap-1.5 my-3">
      <div className="h-[3px] flex-1 rounded" style={{ background: "var(--line)" }} />
      {Array.from({ length: total }).map((_, i) => (
        <div
          key={i}
          className="rounded-sm transition-colors"
          style={{
            width: "10px",
            height: i < done ? "26px" : "18px",
            background: i < done ? "var(--amber)" : "var(--bg-card-hover)",
            border: `1px solid ${i < done ? "var(--amber-dim)" : "var(--line)"}`,
          }}
        />
      ))}
      <div className="h-[3px] flex-1 rounded" style={{ background: "var(--line)" }} />
    </div>
  );
}

/* ---------- Calendario Tab ---------- */
const WEEKDAY_LABELS = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"];
const MONTH_LABELS = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"];

function pad2(n) {
  return String(n).padStart(2, "0");
}
function toDateStr(year, monthIdx, day) {
  return `${year}-${pad2(monthIdx + 1)}-${pad2(day)}`;
}

function weekdayIdx(dateStr) {
  return (new Date(dateStr + "T00:00:00").getDay() + 6) % 7; // 0=Lun ... 6=Dom
}

function StatBox({ label, value, prev, prevLabel }) {
  const delta = value - prev;
  return (
    <div className="rounded-md p-3" style={{ background: "var(--bg-card)", border: "1px solid var(--line)" }}>
      <div style={{ fontFamily: "var(--font-body)", fontSize: "10.5px", color: "var(--chalk-dim)", textTransform: "uppercase", letterSpacing: "0.05em" }}>
        {label}
      </div>
      <div style={{ fontFamily: "var(--font-display)", fontSize: "26px", color: "var(--amber)", lineHeight: 1.1 }}>
        {value}
      </div>
      <div style={{ fontFamily: "var(--font-body)", fontSize: "10.5px", color: "var(--chalk-dim)" }}>
        {prev} {prevLabel} {delta !== 0 && <span style={{ color: delta > 0 ? "var(--amber)" : "var(--rust)" }}>({delta > 0 ? "+" : ""}{delta})</span>}
      </div>
    </div>
  );
}

function CalendarioTab({
  routines, sessions, planned, planDay, unplanDay, weeklyPlan, setWeeklyPlanDay, startSession,
  sessionsThisWeek, sessionsLastWeek, sessionsThisMonth, sessionsLastMonth,
}) {
  const today = new Date();
  const [viewYear, setViewYear] = useState(today.getFullYear());
  const [viewMonth, setViewMonth] = useState(today.getMonth());
  const [selectedDate, setSelectedDate] = useState(todayStr());
  const [showWeekly, setShowWeekly] = useState(false);

  const firstOfMonth = new Date(viewYear, viewMonth, 1);
  const daysInMonth = new Date(viewYear, viewMonth + 1, 0).getDate();
  const leadingBlanks = (firstOfMonth.getDay() + 6) % 7; // Monday-first

  const cells = [];
  for (let i = 0; i < leadingBlanks; i++) cells.push(null);
  for (let d = 1; d <= daysInMonth; d++) cells.push(d);

  function changeMonth(delta) {
    let m = viewMonth + delta;
    let y = viewYear;
    if (m < 0) { m = 11; y -= 1; }
    if (m > 11) { m = 0; y += 1; }
    setViewMonth(m);
    setViewYear(y);
  }

  const sessionForSelected = sessions.find((s) => s.date === selectedDate);
  const isOverride = Boolean(planned[selectedDate]);
  const recurringRoutineId = weeklyPlan[weekdayIdx(selectedDate)];
  const effectiveRoutineId = planned[selectedDate] || recurringRoutineId;
  const plannedRoutine = routines.find((r) => r.id === effectiveRoutineId);

  return (
    <div>
      <div className="grid grid-cols-2 gap-2 mb-4">
        <StatBox label="Esta semana" value={sessionsThisWeek} prev={sessionsLastWeek} prevLabel="semana pasada" />
        <StatBox label="Este mes" value={sessionsThisMonth} prev={sessionsLastMonth} prevLabel="mes pasado" />
      </div>

      <div className="flex items-center justify-between mb-3">
        <h2 style={{ fontFamily: "var(--font-display)", color: "var(--chalk)", fontSize: "22px" }}>Calendario</h2>
        <div className="flex items-center gap-2">
          <button onClick={() => changeMonth(-1)} className="w-6 h-6 rounded flex items-center justify-center" style={{ background: "var(--bg-card)", color: "var(--chalk)", border: "1px solid var(--line)" }}>‹</button>
          <span style={{ fontFamily: "var(--font-body)", fontSize: "12.5px", color: "var(--chalk)", minWidth: "92px", textAlign: "center" }}>
            {MONTH_LABELS[viewMonth]} {viewYear}
          </span>
          <button onClick={() => changeMonth(1)} className="w-6 h-6 rounded flex items-center justify-center" style={{ background: "var(--bg-card)", color: "var(--chalk)", border: "1px solid var(--line)" }}>›</button>
        </div>
      </div>

      <button
        onClick={() => setShowWeekly((v) => !v)}
        className="w-full mb-3 px-3 py-2 rounded text-xs font-semibold text-left flex justify-between items-center"
        style={{ background: "var(--bg-card)", border: "1px solid var(--line)", color: "var(--chalk)" }}
      >
        <span>Plan semanal recurrente</span>
        <span style={{ color: "var(--amber)" }}>{showWeekly ? "Ocultar" : "Editar"}</span>
      </button>

      {showWeekly && (
        <div className="rounded-md p-3 mb-4" style={{ background: "var(--bg-card)", border: "1px solid var(--line)" }}>
          {routines.length === 0 ? (
            <div style={{ fontFamily: "var(--font-body)", fontSize: "12px", color: "var(--chalk-dim)" }}>
              Creá al menos una rutina para poder asignarla a un día fijo de la semana.
            </div>
          ) : (
            <div className="flex flex-col gap-2">
              {WEEKDAY_LABELS.map((label, idx) => (
                <div key={idx} className="flex items-center gap-2">
                  <span style={{ fontFamily: "var(--font-body)", fontSize: "12px", color: "var(--chalk-dim)", width: "32px" }}>{label}</span>
                  <select
                    value={weeklyPlan[idx] || ""}
                    onChange={(e) => setWeeklyPlanDay(idx, e.target.value)}
                    className="flex-1 px-2 py-1.5 rounded text-xs outline-none"
                    style={{ background: "var(--bg)", color: "var(--chalk)", border: "1px solid var(--line)" }}
                  >
                    <option value="">Descanso</option>
                    {routines.map((r) => (
                      <option key={r.id} value={r.id}>{r.name}</option>
                    ))}
                  </select>
                </div>
              ))}
              <div style={{ fontFamily: "var(--font-body)", fontSize: "11px", color: "var(--chalk-dim)" }}>
                Se repite todas las semanas. Podés cambiar un día puntual desde el calendario sin afectar el resto.
              </div>
            </div>
          )}
        </div>
      )}

      <div className="grid grid-cols-7 gap-1 mb-1">
        {WEEKDAY_LABELS.map((w) => (
          <div key={w} className="text-center" style={{ fontFamily: "var(--font-body)", fontSize: "10px", color: "var(--chalk-dim)", fontWeight: 600 }}>
            {w}
          </div>
        ))}
      </div>

      <div className="grid grid-cols-7 gap-1 mb-4">
        {cells.map((d, i) => {
          if (d === null) return <div key={`b${i}`} />;
          const dateStr = toDateStr(viewYear, viewMonth, d);
          const hasSession = sessions.some((s) => s.date === dateStr);
          const hasPlan = Boolean(planned[dateStr]) || Boolean(weeklyPlan[weekdayIdx(dateStr)]);
          const isSelected = dateStr === selectedDate;
          const isToday = dateStr === todayStr();
          return (
            <button
              key={dateStr}
              onClick={() => setSelectedDate(dateStr)}
              className="aspect-square rounded flex flex-col items-center justify-center relative"
              style={{
                background: isSelected ? "var(--bg-card-hover)" : "var(--bg-card)",
                border: isSelected ? "1px solid var(--amber)" : isToday ? "1px solid var(--chalk-dim)" : "1px solid var(--line)",
              }}
            >
              <span style={{ fontFamily: "var(--font-body)", fontSize: "12px", color: "var(--chalk)" }}>{d}</span>
              <div className="flex gap-0.5 mt-0.5">
                {hasPlan && (
                  <span className="w-1.5 h-1.5 rounded-full" style={{ background: hasSession ? "var(--amber)" : "transparent", border: "1px solid var(--amber)" }} />
                )}
                {hasSession && <span className="w-1.5 h-1.5 rounded-full" style={{ background: "var(--amber)" }} />}
              </div>
            </button>
          );
        })}
      </div>

      {/* Detail panel */}
      <div className="rounded-md p-4" style={{ background: "var(--bg-card)", border: "1px solid var(--line)" }}>
        <div style={{ fontFamily: "var(--font-display)", color: "var(--chalk)", fontSize: "17px", marginBottom: "8px" }}>
          {new Date(selectedDate + "T00:00:00").toLocaleDateString("es-AR", { weekday: "long", day: "numeric", month: "long" })}
        </div>

        {sessionForSelected ? (
          <div>
            <div style={{ fontFamily: "var(--font-body)", fontSize: "12.5px", color: "var(--amber)", fontWeight: 600, marginBottom: "6px" }}>
              Completado · {sessionForSelected.routineName}
            </div>
            <ul className="flex flex-col gap-1">
              {sessionForSelected.exercises.map((e, i) => (
                <li key={i} className="flex justify-between" style={{ fontFamily: "var(--font-body)", fontSize: "12.5px" }}>
                  <span style={{ color: e.checked ? "var(--chalk)" : "var(--chalk-dim)" }}>{e.checked ? "✓" : "·"} {e.name}</span>
                  <span style={{ color: "var(--chalk-dim)" }}>{e.weightUsed ? `${e.weightUsed}kg` : ""}</span>
                </li>
              ))}
            </ul>
          </div>
        ) : (
          <div>
            {routines.length === 0 ? (
              <div style={{ fontFamily: "var(--font-body)", fontSize: "12.5px", color: "var(--chalk-dim)" }}>
                Todavía no tenés rutinas creadas para planificar este día.
              </div>
            ) : (
              <div>
                <div className="flex items-center justify-between">
                  <label style={{ fontFamily: "var(--font-body)", fontSize: "11.5px", color: "var(--chalk-dim)" }}>Rutina planificada</label>
                  {!isOverride && recurringRoutineId && (
                    <span style={{ fontFamily: "var(--font-body)", fontSize: "10.5px", color: "var(--chalk-dim)" }}>de tu plan semanal</span>
                  )}
                  {isOverride && (
                    <button onClick={() => unplanDay(selectedDate)} style={{ fontFamily: "var(--font-body)", fontSize: "10.5px", color: "var(--rust)" }}>
                      Quitar excepción
                    </button>
                  )}
                </div>
                <select
                  value={effectiveRoutineId || ""}
                  onChange={(e) => (e.target.value ? planDay(selectedDate, e.target.value) : unplanDay(selectedDate))}
                  className="w-full mt-1 px-2 py-2 rounded text-xs outline-none"
                  style={{ background: "var(--bg)", color: "var(--chalk)", border: "1px solid var(--line)" }}
                >
                  <option value="">Sin planificar</option>
                  {routines.map((r) => (
                    <option key={r.id} value={r.id}>{r.name}</option>
                  ))}
                </select>

                {plannedRoutine && (
                  <button
                    onClick={() => startSession(plannedRoutine, selectedDate)}
                    className="w-full mt-3 py-2 rounded text-xs font-semibold"
                    style={{ background: "var(--amber)", color: "#0A0A0B" }}
                  >
                    Empezar sesión
                  </button>
                )}
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
}

/* ---------- Rutinas Tab ---------- */
function RutinasTab(props) {
  const {
    routines, sessions, showNewRoutine, setShowNewRoutine,
    newRoutineName, setNewRoutineName, newExercises,
    addExerciseRow, updateExerciseRow, removeExerciseRow,
    saveRoutine, deleteRoutine, startSession,
    handleFile, fileInputRef, uploadMessage,
  } = props;

  return (
    <div>
      <div className="flex items-center justify-between mb-3">
        <h2 style={{ fontFamily: "var(--font-display)", color: "var(--chalk)", fontSize: "22px", letterSpacing: "0.5px" }}>
          Tus rutinas
        </h2>
        <div className="flex gap-2">
          <button
            onClick={() => fileInputRef.current?.click()}
            className="px-3 py-1.5 rounded text-[12px] font-semibold"
            style={{ background: "var(--bg-card-hover)", color: "var(--chalk)", border: "1px solid var(--line)" }}
          >
            Subir archivo
          </button>
          <input ref={fileInputRef} type="file" accept=".csv,.xlsx,.xls" onChange={handleFile} className="hidden" />
          <button
            onClick={() => setShowNewRoutine((v) => !v)}
            className="px-3 py-1.5 rounded text-[12px] font-semibold"
            style={{ background: "var(--amber)", color: "#0A0A0B" }}
          >
            {showNewRoutine ? "Cancelar" : "+ Nueva"}
          </button>
        </div>
      </div>

      <div className="flex items-center justify-between mb-4">
        <button onClick={downloadTemplate} style={{ color: "var(--amber)", fontFamily: "var(--font-body)", fontSize: "11.5px" }}>
          Descargar plantilla CSV
        </button>
        <span style={{ color: "var(--chalk-dim)", fontFamily: "var(--font-body)", fontSize: "11px" }}>.csv · .xlsx · .xls</span>
      </div>

      {uploadMessage && (
        <div
          className="mb-4 px-3 py-2 rounded text-xs"
          style={{
            fontFamily: "var(--font-body)",
            background: "var(--bg-card)",
            border: `1px solid ${uploadMessage.ok ? "var(--amber)" : "var(--rust)"}`,
            color: uploadMessage.ok ? "var(--amber)" : "var(--rust)",
          }}
        >
          {uploadMessage.text}
        </div>
      )}

      {showNewRoutine && (
        <div className="rounded-md p-4 mb-4" style={{ background: "var(--bg-card)", border: "1px solid var(--line)" }}>
          <input
            value={newRoutineName}
            onChange={(e) => setNewRoutineName(e.target.value)}
            placeholder="Nombre de la rutina (ej: Empuje A)"
            className="w-full mb-3 px-3 py-2 rounded text-sm outline-none"
            style={{ background: "var(--bg)", color: "var(--chalk)", border: "1px solid var(--line)" }}
          />
          {newExercises.map((ex, i) => (
            <div key={ex.id} className="flex gap-1.5 mb-2 items-center">
              <input
                value={ex.name}
                onChange={(e) => updateExerciseRow(ex.id, "name", e.target.value)}
                placeholder={`Ejercicio ${i + 1}`}
                className="flex-1 px-2 py-1.5 rounded text-xs outline-none min-w-0"
                style={{ background: "var(--bg)", color: "var(--chalk)", border: "1px solid var(--line)" }}
              />
              <input
                value={ex.sets}
                onChange={(e) => updateExerciseRow(ex.id, "sets", e.target.value)}
                placeholder="Series"
                className="w-12 px-1.5 py-1.5 rounded text-xs outline-none text-center"
                style={{ background: "var(--bg)", color: "var(--chalk)", border: "1px solid var(--line)" }}
              />
              <input
                value={ex.reps}
                onChange={(e) => updateExerciseRow(ex.id, "reps", e.target.value)}
                placeholder="Reps"
                className="w-12 px-1.5 py-1.5 rounded text-xs outline-none text-center"
                style={{ background: "var(--bg)", color: "var(--chalk)", border: "1px solid var(--line)" }}
              />
              <button onClick={() => removeExerciseRow(ex.id)} style={{ color: "var(--rust)" }} className="text-lg leading-none px-1">
                ×
              </button>
            </div>
          ))}
          <div className="flex justify-between items-center mt-2">
            <button onClick={addExerciseRow} style={{ color: "var(--amber)" }} className="text-xs font-semibold">
              + Agregar ejercicio
            </button>
            <button
              onClick={saveRoutine}
              className="px-4 py-1.5 rounded text-xs font-semibold"
              style={{ background: "var(--amber)", color: "#0A0A0B" }}
            >
              Guardar rutina
            </button>
          </div>
        </div>
      )}

      {routines.length === 0 && !showNewRoutine && (
        <div className="text-center py-10" style={{ color: "var(--chalk-dim)", fontFamily: "var(--font-body)", fontSize: "13px" }}>
          Todavía no cargaste ninguna rutina.
        </div>
      )}

      <div className="flex flex-col gap-3">
        {routines.map((r) => (
          <div key={r.id} className="rounded-md p-4" style={{ background: "var(--bg-card)", border: "1px solid var(--line)" }}>
            <div className="flex justify-between items-start">
              <div>
                <div style={{ fontFamily: "var(--font-display)", color: "var(--chalk)", fontSize: "19px", letterSpacing: "0.3px" }}>
                  {r.name}
                </div>
                <div style={{ color: "var(--chalk-dim)", fontFamily: "var(--font-body)", fontSize: "12px" }}>
                  {r.exercises.length} ejercicio{r.exercises.length !== 1 ? "s" : ""}
                </div>
              </div>
              <button onClick={() => deleteRoutine(r.id)} style={{ color: "var(--rust)", fontFamily: "var(--font-body)" }} className="text-xs">
                Eliminar
              </button>
            </div>
            <ul className="mt-2 mb-3" style={{ fontFamily: "var(--font-body)", fontSize: "12.5px", color: "var(--chalk-dim)" }}>
              {r.exercises.map((e, i) => (
                <li key={i}>
                  {e.name} — {e.sets}x{e.reps}{e.targetWeight ? ` @ ${e.targetWeight}kg` : ""}
                </li>
              ))}
            </ul>
            <div className="flex gap-2">
              <button
                onClick={() => startSession(r)}
                className="flex-1 py-2 rounded text-xs font-semibold"
                style={{ background: "var(--amber)", color: "#0A0A0B" }}
              >
                Empezar sesión de hoy
              </button>
            </div>
          </div>
        ))}
      </div>

      {sessions.length > 0 && (
        <div className="mt-6">
          <div style={{ fontFamily: "var(--font-body)", color: "var(--chalk-dim)", fontSize: "12px", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.05em" }}>
            Historial reciente
          </div>
          <div className="mt-2 flex flex-col gap-1.5">
            {sessions.slice(0, 5).map((s) => (
              <div key={s.id} className="flex justify-between px-3 py-2 rounded" style={{ background: "var(--bg-card)", fontFamily: "var(--font-body)", fontSize: "12.5px" }}>
                <span style={{ color: "var(--chalk)" }}>{s.routineName}</span>
                <span style={{ color: "var(--chalk-dim)" }}>{fmtDate(s.date)} · {s.exercises.filter((e) => e.checked).length}/{s.exercises.length}</span>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

/* ---------- Progreso por ejercicio ---------- */
function ExerciseProgress({ sessions }) {
  const dataByExercise = {};
  for (const s of sessions) {
    for (const e of s.exercises) {
      const w = parseFloat(String(e.weightUsed).replace(",", "."));
      if (!e.checked || !w || w <= 0) continue;
      if (!dataByExercise[e.name]) dataByExercise[e.name] = [];
      dataByExercise[e.name].push({ date: s.date, weight: w });
    }
  }
  const exerciseNames = Object.keys(dataByExercise).sort();
  const [selected, setSelected] = useState(exerciseNames[0] || "");

  useEffect(() => {
    if (!exerciseNames.includes(selected) && exerciseNames.length > 0) setSelected(exerciseNames[0]);
  }, [exerciseNames.join("|")]);

  if (exerciseNames.length === 0) return null;

  const points = (dataByExercise[selected] || [])
    .sort((a, b) => (a.date > b.date ? 1 : -1))
    .map((p) => ({ date: fmtDate(p.date), peso: p.weight }));

  return (
    <div className="mt-6">
      <div className="flex items-center justify-between mb-2">
        <div style={{ fontFamily: "var(--font-body)", color: "var(--chalk-dim)", fontSize: "12px", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.05em" }}>
          Progreso por ejercicio
        </div>
        <select
          value={selected}
          onChange={(e) => setSelected(e.target.value)}
          className="px-2 py-1 rounded text-xs outline-none"
          style={{ background: "var(--bg-card)", color: "var(--chalk)", border: "1px solid var(--line)" }}
        >
          {exerciseNames.map((n) => (
            <option key={n} value={n}>{n}</option>
          ))}
        </select>
      </div>
      {points.length > 1 ? (
        <div className="rounded-md p-3" style={{ background: "var(--bg-card)", border: "1px solid var(--line)", height: "170px" }}>
          <ResponsiveContainer width="100%" height="100%">
            <LineChart data={points}>
              <CartesianGrid stroke="var(--line)" strokeDasharray="3 3" vertical={false} />
              <XAxis dataKey="date" stroke="#8C8C8C" fontSize={10} tickLine={false} axisLine={{ stroke: "var(--line)" }} />
              <YAxis stroke="#8C8C8C" fontSize={10} tickLine={false} axisLine={false} domain={["auto", "auto"]} width={32} />
              <Tooltip contentStyle={{ background: "#0A0A0B", border: "1px solid #2A2A2A", fontSize: "12px" }} labelStyle={{ color: "#F5F5F0" }} />
              <Line type="monotone" dataKey="peso" stroke="#E4A83B" strokeWidth={2} dot={{ r: 3, fill: "#E4A83B" }} />
            </LineChart>
          </ResponsiveContainer>
        </div>
      ) : (
        <div className="rounded-md p-4 text-center" style={{ background: "var(--bg-card)", border: "1px solid var(--line)", color: "var(--chalk-dim)", fontFamily: "var(--font-body)", fontSize: "12px" }}>
          Necesitás al menos 2 sesiones con peso cargado en "{selected}" para ver la evolución.
        </div>
      )}
    </div>
  );
}

function playBeep() {
  try {
    const ctx = new (window.AudioContext || window.webkitAudioContext)();
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.frequency.value = 880;
    osc.connect(gain);
    gain.connect(ctx.destination);
    gain.gain.setValueAtTime(0.16, ctx.currentTime);
    osc.start();
    gain.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + 0.4);
    osc.stop(ctx.currentTime + 0.4);
  } catch {
    /* audio not available */
  }
}

function fmtClock(sec) {
  const m = Math.floor(sec / 60);
  const s = sec % 60;
  return `${m}:${String(s).padStart(2, "0")}`;
}

const REST_PRESETS = [60, 90, 120];

function RestTimer({ trigger }) {
  const [duration, setDuration] = useState(90);
  const [remaining, setRemaining] = useState(0);
  const [running, setRunning] = useState(false);
  const mounted = useRef(false);

  useEffect(() => {
    if (!mounted.current) {
      mounted.current = true;
      return;
    }
    setRemaining(duration);
    setRunning(true);
  }, [trigger]);

  useEffect(() => {
    if (!running) return;
    if (remaining <= 0) {
      setRunning(false);
      playBeep();
      return;
    }
    const t = setTimeout(() => setRemaining((r) => r - 1), 1000);
    return () => clearTimeout(t);
  }, [running, remaining]);

  function start(seconds) {
    setDuration(seconds);
    setRemaining(seconds);
    setRunning(true);
  }
  function adjust(delta) {
    setRemaining((r) => Math.max(0, r + delta));
  }
  function toggleRun() {
    if (remaining > 0) setRunning((v) => !v);
  }
  function skip() {
    setRemaining(0);
    setRunning(false);
  }

  const active = remaining > 0;

  return (
    <div className="rounded-md p-3 mb-3" style={{ background: "var(--bg-card)", border: "1px solid var(--line)" }}>
      {active ? (
        <div className="flex items-center justify-between">
          <div>
            <div style={{ fontFamily: "var(--font-body)", fontSize: "10.5px", color: "var(--chalk-dim)", textTransform: "uppercase", letterSpacing: "0.05em" }}>
              Descanso
            </div>
            <div style={{ fontFamily: "var(--font-display)", fontSize: "26px", color: "var(--amber)", letterSpacing: "0.5px" }}>
              {fmtClock(remaining)}
            </div>
          </div>
          <div className="flex items-center gap-1.5">
            <button onClick={() => adjust(-15)} className="w-7 h-7 rounded text-xs" style={{ background: "var(--bg-card-hover)", color: "var(--chalk)", border: "1px solid var(--line)" }}>-15</button>
            <button onClick={toggleRun} className="w-9 h-7 rounded text-xs font-semibold" style={{ background: "var(--amber)", color: "#0A0A0B" }}>
              {running ? "Pausa" : "Sigue"}
            </button>
            <button onClick={() => adjust(15)} className="w-7 h-7 rounded text-xs" style={{ background: "var(--bg-card-hover)", color: "var(--chalk)", border: "1px solid var(--line)" }}>+15</button>
            <button onClick={skip} style={{ color: "var(--chalk-dim)", fontFamily: "var(--font-body)" }} className="text-[11px] ml-1">Saltar</button>
          </div>
        </div>
      ) : (
        <div className="flex items-center justify-between">
          <span style={{ fontFamily: "var(--font-body)", fontSize: "11.5px", color: "var(--chalk-dim)" }}>
            El descanso arranca solo al tildar un ejercicio
          </span>
          <div className="flex gap-1.5">
            {REST_PRESETS.map((p) => (
              <button
                key={p}
                onClick={() => start(p)}
                className="px-2 py-1 rounded text-[11px]"
                style={{ background: duration === p ? "var(--amber)" : "var(--bg-card-hover)", color: duration === p ? "#0A0A0B" : "var(--chalk)", border: "1px solid var(--line)" }}
              >
                {p}s
              </button>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

/* ---------- Session (checklist) ---------- */
function SessionTab({ session, toggleExercise, setExerciseWeight, finishSession, cancel }) {
  const done = session.exercises.filter((e) => e.checked).length;
  const [restTrigger, setRestTrigger] = useState(0);

  function handleToggle(i) {
    const wasChecked = session.exercises[i].checked;
    toggleExercise(i);
    if (!wasChecked) setRestTrigger((t) => t + 1);
  }

  return (
    <div>
      <div className="flex justify-between items-center mb-1">
        <h2 style={{ fontFamily: "var(--font-display)", color: "var(--chalk)", fontSize: "22px" }}>{session.routineName}</h2>
        <button onClick={cancel} style={{ color: "var(--chalk-dim)", fontFamily: "var(--font-body)" }} className="text-xs">
          Cancelar
        </button>
      </div>
      <div style={{ color: "var(--chalk-dim)", fontFamily: "var(--font-body)", fontSize: "12px" }}>
        {done}/{session.exercises.length} ejercicios completados
      </div>
      <PlateBar total={session.exercises.length} done={done} />

      <RestTimer trigger={restTrigger} />

      <div className="flex flex-col gap-2 mt-2">
        {session.exercises.map((e, i) => (
          <div
            key={i}
            className="flex items-center gap-3 px-3 py-2.5 rounded-md"
            style={{ background: e.checked ? "var(--bg-card-hover)" : "var(--bg-card)", border: "1px solid var(--line)" }}
          >
            <button
              onClick={() => handleToggle(i)}
              className="shrink-0 w-6 h-6 rounded flex items-center justify-center"
              style={{ background: e.checked ? "var(--amber)" : "transparent", border: `1px solid ${e.checked ? "var(--amber)" : "var(--line)"}` }}
            >
              {e.checked && <span style={{ color: "#0A0A0B", fontSize: "13px", fontWeight: 700 }}>✓</span>}
            </button>
            <div className="flex-1 min-w-0">
              <div style={{ color: "var(--chalk)", fontFamily: "var(--font-body)", fontSize: "13.5px", fontWeight: 500 }}>{e.name}</div>
              {e.target && (
                <div style={{ color: "var(--chalk-dim)", fontFamily: "var(--font-body)", fontSize: "11px" }}>Objetivo: {e.target}kg</div>
              )}
            </div>
            <input
              value={e.weightUsed}
              onChange={(ev) => setExerciseWeight(i, ev.target.value)}
              placeholder="kg"
              className="w-14 px-2 py-1.5 rounded text-xs text-center outline-none"
              style={{ background: "var(--bg)", color: "var(--chalk)", border: "1px solid var(--line)" }}
            />
          </div>
        ))}
      </div>

      <button
        onClick={finishSession}
        className="w-full mt-4 py-2.5 rounded text-sm font-semibold"
        style={{ background: "var(--amber)", color: "#0A0A0B" }}
      >
        Guardar sesión
      </button>
    </div>
  );
}

/* ---------- Peso Tab ---------- */
function PesoTab({ sessions }) {
  return (
    <div>
      <h2 style={{ fontFamily: "var(--font-display)", color: "var(--chalk)", fontSize: "22px", marginBottom: "12px" }}>
        Progreso
      </h2>

      {sessions && sessions.length > 0 ? (
        <ExerciseProgress sessions={sessions} />
      ) : (
        <div className="text-center py-10" style={{ color: "var(--chalk-dim)", fontFamily: "var(--font-body)", fontSize: "13px" }}>
          Completá alguna sesión marcando pesos para empezar a ver tu progreso acá.
        </div>
      )}
    </div>
  );
}

/* ---------- Cuenta / Subscription Tab ---------- */
function CuentaTab({ plan, choosePlan, unlocked }) {
  return (
    <div>
      <h2 style={{ fontFamily: "var(--font-display)", color: "var(--chalk)", fontSize: "22px", marginBottom: "10px" }}>
        Tus logros
      </h2>
      <div className="grid grid-cols-4 gap-2 mb-6">
        {ACHIEVEMENTS.map((a) => {
          const done = Boolean(unlocked[a.id]);
          return (
            <div
              key={a.id}
              className="rounded-md p-2 flex flex-col items-center text-center"
              style={{ background: "var(--bg-card)", border: `1px solid ${done ? "var(--amber)" : "var(--line)"}`, opacity: done ? 1 : 0.4 }}
            >
              <span style={{ fontSize: "20px" }}>{a.icon}</span>
              <span style={{ fontFamily: "var(--font-body)", fontSize: "9px", color: "var(--chalk)", marginTop: "2px", lineHeight: 1.2 }}>
                {a.label}
              </span>
            </div>
          );
        })}
      </div>

      <h2 style={{ fontFamily: "var(--font-display)", color: "var(--chalk)", fontSize: "22px", marginBottom: "4px" }}>
        Tu suscripción
      </h2>
      <p style={{ color: "var(--chalk-dim)", fontFamily: "var(--font-body)", fontSize: "12px", marginBottom: "14px" }}>
        Elegí tu plan. (Simulado — sin cobro real en este prototipo)
      </p>
      <div className="flex flex-col gap-3">
        {PLANS.map((p) => {
          const active = plan === p.id;
          return (
            <div
              key={p.id}
              className="rounded-md p-4"
              style={{ background: active ? "var(--bg-card-hover)" : "var(--bg-card)", border: `1px solid ${active ? "var(--amber)" : "var(--line)"}` }}
            >
              <div className="flex justify-between items-start">
                <div>
                  <div style={{ fontFamily: "var(--font-display)", color: "var(--chalk)", fontSize: "18px" }}>{p.name}</div>
                  <div style={{ color: "var(--amber)", fontFamily: "var(--font-body)", fontSize: "11px", fontWeight: 600, textTransform: "uppercase" }}>
                    {p.tag}
                  </div>
                </div>
                <div style={{ color: "var(--chalk)", fontFamily: "var(--font-body)", fontWeight: 700, fontSize: "14px" }}>{p.price}</div>
              </div>
              <ul className="mt-2 mb-3" style={{ fontFamily: "var(--font-body)", fontSize: "12px", color: "var(--chalk-dim)" }}>
                {p.perks.map((perk, i) => (
                  <li key={i}>· {perk}</li>
                ))}
              </ul>
              <button
                onClick={() => choosePlan(p.id)}
                disabled={active}
                className="w-full py-2 rounded text-xs font-semibold"
                style={{
                  background: active ? "transparent" : "var(--amber)",
                  color: active ? "var(--amber)" : "#0A0A0B",
                  border: active ? "1px solid var(--amber)" : "none",
                }}
              >
                {active ? "Plan actual" : "Elegir plan"}
              </button>
            </div>
          );
        })}
      </div>
    </div>
  );
}
