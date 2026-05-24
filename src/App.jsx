import { useState, useEffect, useRef, useCallback, useMemo } from "react";
import * as XLSX from "xlsx";

// ─── Google Fonts injection ──────────────────────────────────────────────────
const fontLink = document.createElement("link");
fontLink.rel = "stylesheet";
fontLink.href = "https://fonts.googleapis.com/css2?family=Cormorant+Garamond:ital,wght@0,300;0,400;0,500;0,600;1,300;1,400;1,600&family=DM+Mono:ital,wght@0,300;0,400;0,500;1,300&family=Jost:wght@300;400;500;600&display=swap";
if (!document.querySelector('link[href*="Cormorant"]')) document.head.appendChild(fontLink);

// ─── Constants ───────────────────────────────────────────────────────────────
const DAYS = ["MON","TUE","WED","THU","FRI","SAT","SUN"];
const DAY_NAMES = { MON:"Monday",TUE:"Tuesday",WED:"Wednesday",THU:"Thursday",FRI:"Friday",SAT:"Saturday",SUN:"Sunday",NEXTWEEK:"Next Week" };
const DAY_SHORT = { MON:"Mon",TUE:"Tue",WED:"Wed",THU:"Thu",FRI:"Fri",SAT:"Sat",SUN:"Sun",NEXTWEEK:"Next Wk" };
const HOURS = Array.from({length:13},(_,i)=>i+7); // 7am–7pm
const TAG_COLORS = {
  action:   { bg:"#f0eef8", color:"#7b6aa8", label:"Action" },
  followup: { bg:"#fef3e8", color:"#b07840", label:"Follow-up" },
  meeting:  { bg:"#eef4f0", color:"#5a8a6d", label:"Meeting" },
  personal: { bg:"#fce8f0", color:"#a0587a", label:"Personal" },
};
const PRIORITY_COLORS = { high:"#c46d6d", medium:"#c4a96d", low:"#8fae9b" };

// ─── useLocalStorage hook ────────────────────────────────────────────────────
function useLocalStorage(key, initial) {
  const [val, setVal] = useState(() => {
    try {
      const stored = localStorage.getItem(key);
      return stored ? JSON.parse(stored) : initial;
    } catch { return initial; }
  });
  useEffect(() => {
    try { localStorage.setItem(key, JSON.stringify(val)); } catch {}
  }, [key, val]);
  return [val, setVal];
}

// ─── Date utilities ──────────────────────────────────────────────────────────
function getMonday(offset = 0) {
  const now = new Date();
  const day = now.getDay();
  const diff = now.getDate() - day + (day === 0 ? -6 : 1);
  const mon = new Date(now);
  mon.setDate(diff + offset * 7);
  mon.setHours(0,0,0,0);
  return mon;
}
function weekDates(offset = 0) {
  const mon = getMonday(offset);
  return DAYS.map((d, i) => {
    const dt = new Date(mon);
    dt.setDate(mon.getDate() + i);
    return { key: d, date: dt };
  });
}
function fmtShort(dt) {
  return dt.toLocaleDateString("en-US", { month:"short", day:"numeric" });
}
function fmtFull(dt) {
  return dt.toLocaleDateString("en-US", { weekday:"long", month:"long", day:"numeric", year:"numeric" });
}
function weekKey(offset) {
  const mon = getMonday(offset);
  return `${mon.getFullYear()}-W${String(Math.ceil((mon.getDate() - mon.getDay() + 10) / 7)).padStart(2,"0")}`;
}
function isoDate(dt) {
  return dt.toISOString().split("T")[0];
}

// ─── Export utilities ────────────────────────────────────────────────────────
function exportData(allTasks, meetings, format = "xlsx") {
  const now = new Date().toLocaleDateString("en-US",{month:"short",day:"numeric",year:"numeric"});

  // Tasks sheet
  const taskRows = [];
  Object.entries(allTasks).forEach(([wkey, weekData]) => {
    Object.entries(weekData).forEach(([day, dayTasks]) => {
      (dayTasks || []).forEach(t => {
        taskRows.push({
          "Week Key": wkey,
          "Day": DAY_NAMES[day] || day,
          "Task": t.text,
          "Status": t.done ? "Complete" : "Pending",
          "Type": t.tag ? TAG_COLORS[t.tag]?.label || t.tag : "",
          "Priority": t.priority || "",
          "Added": t.createdAt ? new Date(t.createdAt).toLocaleDateString() : "",
          "Source": t.source || "manual",
        });
      });
    });
  });

  // Meetings sheet
  const meetingRows = meetings.map(m => ({
    "Date": m.date,
    "Title": m.title,
    "Tasks Extracted": m.taskCount,
    "Notes": m.notes,
    "Source": m.source || "text",
  }));

  if (format === "csv") {
    // Export tasks as CSV
    const headers = Object.keys(taskRows[0] || { Task:"" });
    const csv = [
      headers.join(","),
      ...taskRows.map(r => headers.map(h => `"${(r[h]||"").toString().replace(/"/g,'""')}"`).join(","))
    ].join("\n");
    const blob = new Blob([csv], { type:"text/csv" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `day-designer-tasks-${now.replace(/ /g,"-")}.csv`;
    a.click();
    return;
  }

  // XLSX multi-sheet
  const wb = XLSX.utils.book_new();

  if (taskRows.length) {
    const ws = XLSX.utils.json_to_sheet(taskRows);
    ws["!cols"] = [10,12,50,12,14,10,14,10].map(w=>({wch:w}));
    XLSX.utils.book_append_sheet(wb, ws, "Tasks");
  }

  if (meetingRows.length) {
    const ws2 = XLSX.utils.json_to_sheet(meetingRows);
    ws2["!cols"] = [14,30,16,60,10].map(w=>({wch:w}));
    XLSX.utils.book_append_sheet(wb, ws2, "Meetings");
  }

  // Summary sheet
  const complete = taskRows.filter(r=>r.Status==="Complete").length;
  const pending = taskRows.filter(r=>r.Status==="Pending").length;
  const summaryRows = [
    { "Metric":"Total Tasks", "Value": taskRows.length },
    { "Metric":"Complete", "Value": complete },
    { "Metric":"Pending", "Value": pending },
    { "Metric":"Completion Rate", "Value": taskRows.length ? `${Math.round(complete/taskRows.length*100)}%` : "0%" },
    { "Metric":"Total Meetings", "Value": meetingRows.length },
    { "Metric":"Export Date", "Value": now },
  ];
  const ws3 = XLSX.utils.json_to_sheet(summaryRows);
  ws3["!cols"] = [{wch:22},{wch:16}];
  XLSX.utils.book_append_sheet(wb, ws3, "Summary");

  XLSX.writeFile(wb, `day-designer-${now.replace(/ /g,"-")}.xlsx`);
}

// ─── AI Extraction ───────────────────────────────────────────────────────────
function getApiKey() {
  try { return JSON.parse(localStorage.getItem("dd_api_key") || '""'); } catch { return ""; }
}

async function callAI(prompt) {
  const key = getApiKey();
  if (!key) throw new Error("NO_KEY");
  const res = await fetch(
    `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=${key}`,
    {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { maxOutputTokens: 1000, temperature: 0.2 },
      }),
    }
  );
  if (!res.ok) {
    const err = await res.json().catch(()=>({}));
    throw new Error(err?.error?.message || "HTTP " + res.status);
  }
  const data = await res.json();
  return data.candidates?.[0]?.content?.parts?.[0]?.text || "";
}

function buildPrompt(text, defaultDay = "MON") {
  const now = new Date();
  const todayIdx = now.getDay() === 0 ? 6 : now.getDay() - 1; // 0=Mon..6=Sun
  const dayKeys = ["MON","TUE","WED","THU","FRI","SAT","SUN"];
  const todayKey = dayKeys[todayIdx];
  const tomorrowKey = dayKeys[(todayIdx + 1) % 7];
  const dayOfWeek = now.toLocaleDateString("en-US", { weekday: "long" });
  const dateStr = now.toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" });

  return `You are a meeting assistant and task extractor. Today is ${dayOfWeek}, ${dateStr}.

Day mapping for this week:
- "today" = ${todayKey} (${dayOfWeek})
- "tomorrow" = ${tomorrowKey}
- "this week" = ${todayKey} or the most relevant day
- "next week" = NEXTWEEK
- "Monday/Tuesday/Wednesday/Thursday/Friday/Saturday/Sunday" = the literal day key
- "end of week" or "Friday" = FRI
- "beginning of week" or "Monday" = MON
- If no time indicator is mentioned, use default: ${defaultDay}

Extract ALL action items, tasks, assignments, follow-ups, and deadlines from the text below.
Pay special attention to: time words (today, tomorrow, this week, next week, by Friday, end of day, EOD, ASAP), ownership words (I will, we need to, someone should, assigned to), and urgency words (urgent, ASAP, immediately, critical, high priority).

For each task return:
- task: clear, concise action description (include who if mentioned)
- day: one of MON,TUE,WED,THU,FRI,SAT,SUN,NEXTWEEK
- priority: "high" (urgent/ASAP/critical/today), "medium" (this week/soon), or "low" (next week/someday)
- type: "action" (something to do), "followup" (check back/follow up), or "meeting" (schedule/attend)

Return ONLY a valid JSON array, no markdown fences, no preamble, no explanation.
Example: [{"task":"Send budget report to Sarah","day":"FRI","priority":"high","type":"followup"}]

Text to extract from:
${text}`;
}

// ─── Styles ──────────────────────────────────────────────────────────────────
const S = {
  // CSS string injected once
  css: `
    *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
    :root {
      --sage: #6b9a7e;
      --sage-l: #c8dace;
      --sage-p: #eef4f0;
      --cream: #faf8f4;
      --warm: #f4f1eb;
      --blush: #e8d5c4;
      --ink: #1e1e1e;
      --ink-m: #4a4a4a;
      --ink-l: #8a8a8a;
      --rule: #ddd8d0;
      --gold: #c4a96d;
      --red: #c46d6d;
      --shadow: rgba(30,30,30,0.07);
      --shadow-m: rgba(30,30,30,0.13);
    }
    html, body, #root { height: 100%; }
    body {
      font-family: 'Jost', sans-serif;
      background: var(--warm);
      color: var(--ink);
      font-size: 13px;
      letter-spacing: 0.02em;
      -webkit-font-smoothing: antialiased;
    }
    input, textarea, select, button { font-family: inherit; }
    ::-webkit-scrollbar { width: 4px; height: 4px; }
    ::-webkit-scrollbar-track { background: transparent; }
    ::-webkit-scrollbar-thumb { background: var(--rule); border-radius: 2px; }
    .mono { font-family: 'DM Mono', monospace; }
    .serif { font-family: 'Cormorant Garamond', serif; }
    @keyframes fadeUp { from { opacity:0; transform:translateY(10px); } to { opacity:1; transform:translateY(0); } }
    @keyframes spin { to { transform: rotate(360deg); } }
    @keyframes ripple { 0% { transform:scale(0.9); opacity:0.8; } 100% { transform:scale(1.7); opacity:0; } }
    @keyframes wave0 { 0%,100%{height:3px} 50%{height:16px} }
    @keyframes wave1 { 0%,100%{height:3px} 50%{height:20px} }
    @keyframes wave2 { 0%,100%{height:3px} 50%{height:12px} }
    @keyframes wave3 { 0%,100%{height:3px} 50%{height:18px} }
    .pulse-ring { animation: ripple 1.4s ease-out infinite; }
    .wave-bar-0 { animation: wave0 0.9s ease-in-out infinite 0.0s; }
    .wave-bar-1 { animation: wave1 0.9s ease-in-out infinite 0.15s; }
    .wave-bar-2 { animation: wave2 0.9s ease-in-out infinite 0.3s; }
    .wave-bar-3 { animation: wave1 0.9s ease-in-out infinite 0.1s; }
    .wave-bar-4 { animation: wave0 0.9s ease-in-out infinite 0.25s; }
    .wave-bar-5 { animation: wave2 0.9s ease-in-out infinite 0.05s; }
    .wave-bar-6 { animation: wave3 0.9s ease-in-out infinite 0.2s; }
    .fade-up { animation: fadeUp 0.3s ease both; }
  `,
};

// ─── Tiny UI components ───────────────────────────────────────────────────────
function Spinner({ size=14, color="white" }) {
  return <div style={{ width:size, height:size, border:`2px solid ${color}44`, borderTopColor:color, borderRadius:"50%", animation:"spin 0.7s linear infinite", flexShrink:0 }} />;
}

function Tag({ type }) {
  if (!type || !TAG_COLORS[type]) return null;
  const { bg, color, label } = TAG_COLORS[type];
  return <span style={{ background:bg, color, fontSize:9, padding:"2px 7px", borderRadius:10, fontWeight:600, letterSpacing:"0.08em", textTransform:"uppercase", flexShrink:0 }}>{label}</span>;
}

function PriorityDot({ priority }) {
  if (!priority) return null;
  return <span style={{ width:7, height:7, borderRadius:"50%", background:PRIORITY_COLORS[priority]||"#ccc", display:"inline-block", flexShrink:0 }} title={priority} />;
}

function Toast({ msg, show }) {
  return (
    <div style={{
      position:"fixed", bottom:28, left:"50%",
      transform:`translateX(-50%) translateY(${show?0:80}px)`,
      background:show?"var(--ink)":"transparent",
      color:"white", padding:"11px 22px", borderRadius:4,
      fontSize:12, letterSpacing:"0.08em", zIndex:9999,
      transition:"transform 0.3s ease, background 0.1s",
      pointerEvents:"none", whiteSpace:"nowrap",
    }}>{msg}</div>
  );
}

// ─── Task Row ────────────────────────────────────────────────────────────────
function TaskRow({ task, onToggle, onEdit, onDelete, autoFocus=false }) {
  const [editing, setEditing] = useState(autoFocus || task.text === "");
  const [text, setText] = useState(task.text);
  const ref = useRef();

  useEffect(() => { if (editing) ref.current?.focus(); }, [editing]);

  const commit = () => {
    setEditing(false);
    if (text.trim()) onEdit(text.trim());
    else onDelete();
  };

  return (
    <div style={{ display:"flex", alignItems:"flex-start", gap:8, padding:"4px 0" }}>
      <button onClick={onToggle} style={{
        width:13, height:13, borderRadius:2, border:"1px solid",
        borderColor: task.done ? "var(--sage)" : "var(--rule)",
        background: task.done ? "var(--sage)" : "white",
        cursor:"pointer", flexShrink:0, marginTop:1,
        display:"flex", alignItems:"center", justifyContent:"center",
        transition:"all 0.15s",
      }}>
        {task.done && <svg width="7" height="6" viewBox="0 0 7 6" fill="none"><path d="M1 3l2 2 3-4" stroke="white" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"/></svg>}
      </button>

      {editing ? (
        <input
          ref={ref}
          value={text}
          onChange={e=>setText(e.target.value)}
          onBlur={commit}
          onKeyDown={e=>{ if(e.key==="Enter") commit(); if(e.key==="Escape"){ setText(task.text); setEditing(false); } }}
          style={{ flex:1, border:"none", borderBottom:"1px solid var(--sage)", background:"none", fontSize:12, color:"var(--ink)", outline:"none", padding:"1px 0" }}
        />
      ) : (
        <span
          onClick={()=>setEditing(true)}
          style={{
            flex:1, fontSize:12, color: task.done?"var(--ink-l)":"var(--ink-m)",
            textDecoration: task.done?"line-through":"none",
            lineHeight:1.5, cursor:"text", wordBreak:"break-word",
          }}
        >{task.text}</span>
      )}

      <PriorityDot priority={task.priority} />
      <Tag type={task.tag} />
    </div>
  );
}

// ─── Day Block ───────────────────────────────────────────────────────────────
function DayBlock({ dayKey, date, tasks, onAddTask, onToggleTask, onEditTask, onDeleteTask, compact=false }) {
  const [hovering, setHovering] = useState(false);
  const dateObj = date;
  const today = new Date(); today.setHours(0,0,0,0);
  const isToday = dateObj && isoDate(dateObj) === isoDate(today);

  return (
    <div
      onMouseEnter={()=>setHovering(true)}
      onMouseLeave={()=>setHovering(false)}
      style={{
        padding: compact ? "10px 14px 12px" : "12px 16px 14px",
        borderBottom:"1px solid var(--rule)",
        background: isToday ? "#f5faf7" : "transparent",
        flex:1,
      }}
    >
      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:10 }}>
        <span style={{ fontSize:9, letterSpacing:"0.2em", textTransform:"uppercase", color:"var(--ink-l)", fontWeight:600 }}>
          {DAY_NAMES[dayKey]}
        </span>
        <div style={{ display:"flex", alignItems:"center", gap:6 }}>
          {isToday && <span style={{ fontSize:8, background:"var(--sage)", color:"white", padding:"1px 6px", borderRadius:8, letterSpacing:"0.1em", textTransform:"uppercase", fontWeight:600 }}>Today</span>}
          {dateObj && <span className="serif" style={{ fontSize:17, fontWeight:300, color:"var(--ink-m)" }}>{dateObj.getDate()}</span>}
        </div>
      </div>

      <div style={{ display:"flex", flexDirection:"column" }}>
        {tasks.map((t, i) => (
          <TaskRow
            key={t.id}
            task={t}
            autoFocus={i === tasks.length - 1 && t.text === ""}
            onToggle={()=>onToggleTask(dayKey, t.id)}
            onEdit={text=>onEditTask(dayKey, t.id, text)}
            onDelete={()=>onDeleteTask(dayKey, t.id)}
          />
        ))}
        <button
          onClick={()=>onAddTask(dayKey)}
          style={{
            display:"flex", alignItems:"center", gap:6, marginTop:6,
            background:"none", border:"none", cursor:"pointer",
            fontSize:11, color:"var(--sage)", letterSpacing:"0.08em",
            opacity: hovering || tasks.length===0 ? 1 : 0,
            transition:"opacity 0.2s", padding:"2px 0",
          }}
        >
          <span style={{ fontSize:14, lineHeight:1 }}>+</span> Add task
        </button>
      </div>
    </div>
  );
}

// ─── Extracted Task Item ─────────────────────────────────────────────────────
function ExtractedItem({ item, index, dark=false }) {
  const [checked, setChecked] = useState(true);
  const [day, setDay] = useState(item.day || "MON");
  item._checked = checked;
  item._day = day;

  const bg = dark ? "rgba(255,255,255,0.05)" : "white";
  const border = dark ? "rgba(143,174,155,0.15)" : "var(--rule)";
  const textColor = dark ? "#c8dace" : "var(--ink)";

  return (
    <div style={{
      display:"flex", alignItems:"flex-start", gap:10,
      padding:"10px 12px", background:bg,
      border:`1px solid ${border}`, borderRadius:4, marginBottom:8,
      animation:"fadeUp 0.25s ease both",
    }}>
      <input type="checkbox" checked={checked} onChange={e=>setChecked(e.target.checked)}
        style={{ marginTop:2, accentColor:"var(--sage)", cursor:"pointer", flexShrink:0, width:13, height:13 }} />
      <div style={{ flex:1 }}>
        <div style={{ fontSize:13, color:textColor, marginBottom:5, lineHeight:1.4 }}>{item.task}</div>
        <div style={{ display:"flex", gap:6, flexWrap:"wrap", alignItems:"center" }}>
          <select
            value={day}
            onChange={e=>{ setDay(e.target.value); item._day=e.target.value; }}
            style={{
              fontSize:10, padding:"2px 6px", border:`1px solid ${border}`,
              borderRadius:3, background:dark?"rgba(143,174,155,0.1)":"var(--sage-p)",
              color:dark?"#8fae9b":"var(--sage)", outline:"none", cursor:"pointer",
              fontFamily:"'Jost', sans-serif",
            }}
          >
            {[...DAYS,"NEXTWEEK"].map(d=><option key={d} value={d} style={{ background:dark?"#1a2420":"white" }}>{DAY_NAMES[d]}</option>)}
          </select>
          {item.priority && <PriorityDot priority={item.priority} />}
          {item.type && <Tag type={item.type} />}
        </div>
      </div>
    </div>
  );
}

// ─── Weekly View ─────────────────────────────────────────────────────────────
function WeeklyView({ weekOffset, weekTasksMap, priorities, notes, onAddTask, onToggleTask, onEditTask, onDeleteTask, onPriorityChange, onNotesChange }) {
  const dates = weekDates(weekOffset);

  return (
    <div style={{
      display:"grid", gridTemplateColumns:"1fr 1fr 210px",
      background:"var(--cream)", border:"1px solid var(--rule)",
      borderRadius:6, overflow:"hidden", boxShadow:"0 2px 24px var(--shadow)",
    }}>
      {/* Col 1 */}
      <div style={{ borderRight:"1px solid var(--rule)" }}>
        <div style={{ padding:"12px 16px 10px", borderBottom:"1px solid var(--rule)", background:"var(--sage-p)", fontSize:9, letterSpacing:"0.22em", textTransform:"uppercase", color:"var(--sage)", fontWeight:600 }}>Monday — Wednesday</div>
        {["MON","TUE","WED"].map(d => {
          const found = dates.find(x=>x.key===d);
          return <DayBlock key={d} dayKey={d} date={found?.date} tasks={weekTasksMap[d]||[]} onAddTask={onAddTask} onToggleTask={onToggleTask} onEditTask={onEditTask} onDeleteTask={onDeleteTask} />;
        })}
      </div>

      {/* Col 2 */}
      <div style={{ borderRight:"1px solid var(--rule)" }}>
        <div style={{ padding:"12px 16px 10px", borderBottom:"1px solid var(--rule)", background:"var(--sage-p)", fontSize:9, letterSpacing:"0.22em", textTransform:"uppercase", color:"var(--sage)", fontWeight:600 }}>Thursday — Sunday</div>
        {["THU","FRI","SAT","SUN"].map(d => {
          const found = dates.find(x=>x.key===d);
          return <DayBlock key={d} dayKey={d} date={found?.date} tasks={weekTasksMap[d]||[]} onAddTask={onAddTask} onToggleTask={onToggleTask} onEditTask={onEditTask} onDeleteTask={onDeleteTask} />;
        })}
        <div style={{ padding:"10px 16px 12px", borderTop:"1px solid var(--rule)" }}>
          <div style={{ fontSize:9, letterSpacing:"0.2em", textTransform:"uppercase", color:"var(--ink-l)", fontWeight:600, marginBottom:10 }}>Next Week</div>
          <DayBlock dayKey="NEXTWEEK" tasks={weekTasksMap["NEXTWEEK"]||[]} onAddTask={onAddTask} onToggleTask={onToggleTask} onEditTask={onEditTask} onDeleteTask={onDeleteTask} compact />
        </div>
      </div>

      {/* Sidebar */}
      <div style={{ display:"flex", flexDirection:"column" }}>
        <div style={{ padding:"12px 16px 10px", borderBottom:"1px solid var(--rule)", background:"var(--sage-p)", fontSize:9, letterSpacing:"0.22em", textTransform:"uppercase", color:"var(--sage)", fontWeight:600 }}>Priorities & Notes</div>
        <div style={{ padding:"14px 16px", borderBottom:"1px solid var(--rule)" }}>
          <div style={{ fontSize:9, letterSpacing:"0.18em", textTransform:"uppercase", color:"var(--sage)", fontWeight:600, marginBottom:10 }}>Top Three</div>
          {[0,1,2].map(i => (
            <div key={i} style={{ display:"flex", alignItems:"center", gap:8, marginBottom:8 }}>
              <span className="serif" style={{ width:18, height:18, borderRadius:"50%", border:"1px solid var(--rule)", display:"flex", alignItems:"center", justifyContent:"center", fontSize:11, color:"var(--ink-l)", flexShrink:0 }}>{i+1}</span>
              <input
                value={priorities[i]||""}
                onChange={e=>onPriorityChange(i, e.target.value)}
                placeholder={i===0?"Most important…":""}
                style={{ flex:1, border:"none", borderBottom:"1px dotted var(--rule)", background:"none", fontSize:12, color:"var(--ink)", padding:"2px 0", outline:"none" }}
              />
            </div>
          ))}
        </div>
        <div style={{ flex:1, padding:"14px 16px", display:"flex", flexDirection:"column" }}>
          <div style={{ fontSize:9, letterSpacing:"0.18em", textTransform:"uppercase", color:"var(--sage)", fontWeight:600, marginBottom:8 }}>Notes</div>
          <textarea
            value={notes}
            onChange={e=>onNotesChange(e.target.value)}
            placeholder="Weekly notes…"
            style={{
              flex:1, border:"none", background:"none", resize:"none", outline:"none",
              fontFamily:"'Jost',sans-serif", fontSize:12, color:"var(--ink)", lineHeight:1.8,
              backgroundImage:"repeating-linear-gradient(transparent,transparent 27px,var(--rule) 27px,var(--rule) 28px)",
              minHeight:120,
            }}
          />
        </div>
      </div>
    </div>
  );
}

// ─── Daily View ───────────────────────────────────────────────────────────────
function DailyView({ weekOffset, weekTasksMap, scheduleMap, onAddTask, onToggleTask, onEditTask, onDeleteTask, onScheduleChange }) {
  const dates = weekDates(weekOffset);
  const today = new Date(); today.setHours(0,0,0,0);
  const todayKey = DAYS.find(d => { const found=dates.find(x=>x.key===d); return found && isoDate(found.date)===isoDate(today); }) || "MON";
  const [selDay, setSelDay] = useState(todayKey);

  const found = dates.find(x=>x.key===selDay);
  const dayTasks = weekTasksMap[selDay] || [];

  return (
    <div style={{ display:"grid", gridTemplateColumns:"240px 1fr", background:"var(--cream)", border:"1px solid var(--rule)", borderRadius:6, overflow:"hidden", boxShadow:"0 2px 24px var(--shadow)", minHeight:600 }}>
      {/* Sidebar */}
      <div style={{ borderRight:"1px solid var(--rule)", padding:"22px 18px", display:"flex", flexDirection:"column" }}>
        <div style={{ fontSize:9, letterSpacing:"0.22em", textTransform:"uppercase", color:"var(--sage)", fontWeight:600, marginBottom:6 }}>Day of</div>
        <div className="serif" style={{ fontSize:34, fontWeight:300, letterSpacing:"0.02em", marginBottom:2 }}>{DAY_NAMES[selDay]}</div>
        <div style={{ fontSize:11, color:"var(--ink-l)", marginBottom:14, letterSpacing:"0.06em" }}>{found ? fmtShort(found.date) : ""}</div>

        <select value={selDay} onChange={e=>setSelDay(e.target.value)} style={{ marginBottom:18, width:"100%", border:"1px solid var(--rule)", borderRadius:4, background:"white", padding:"8px 10px", fontSize:11, color:"var(--ink)", outline:"none", cursor:"pointer" }}>
          {DAYS.map(d=><option key={d} value={d}>{DAY_NAMES[d]}</option>)}
        </select>

        <div style={{ height:1, background:"var(--rule)", margin:"0 0 16px" }} />
        <div style={{ fontSize:9, letterSpacing:"0.18em", textTransform:"uppercase", color:"var(--sage)", fontWeight:600, marginBottom:8 }}>Tasks</div>
        <div style={{ flex:1, overflowY:"auto" }}>
          {dayTasks.map((t,i) => (
            <TaskRow key={t.id} task={t}
              autoFocus={i === dayTasks.length - 1 && t.text === ""}
              onToggle={()=>onToggleTask(selDay,t.id)}
              onEdit={text=>onEditTask(selDay,t.id,text)}
              onDelete={()=>onDeleteTask(selDay,t.id)}
            />
          ))}
          <button onClick={()=>onAddTask(selDay)} style={{ fontSize:11, color:"var(--sage)", background:"none", border:"none", cursor:"pointer", padding:"4px 0", letterSpacing:"0.08em" }}>+ Add task</button>
        </div>
      </div>

      {/* Schedule */}
      <div style={{ padding:"22px 26px" }}>
        <div style={{ fontSize:9, letterSpacing:"0.22em", textTransform:"uppercase", color:"var(--sage)", fontWeight:600, marginBottom:18 }}>Schedule</div>
        {HOURS.map(h => {
          const label = h < 12 ? `${h} AM` : h === 12 ? "12 PM" : `${h-12} PM`;
          const key = `${selDay}_${h}`;
          return (
            <div key={h} style={{ display:"grid", gridTemplateColumns:"52px 1fr", borderBottom:"1px solid var(--rule)", minHeight:42, alignItems:"stretch" }}>
              <div className="mono" style={{ fontSize:10, color:"var(--ink-l)", padding:"12px 8px 12px 0", textAlign:"right", borderRight:"1px solid var(--rule)" }}>{label}</div>
              <input
                value={scheduleMap[key]||""}
                onChange={e=>onScheduleChange(key, e.target.value)}
                placeholder=""
                style={{ border:"none", background:"none", fontFamily:"'Jost',sans-serif", fontSize:12, color:"var(--ink)", outline:"none", padding:"8px 12px" }}
              />
            </div>
          );
        })}
      </div>
    </div>
  );
}

// ─── API Key Modal ────────────────────────────────────────────────────────────
function ApiKeyModal({ open, onClose, onSave }) {
  const [key, setKey] = useState("");
  const [show, setShow] = useState(false);
  const [testing, setTesting] = useState(false);
  const [status, setStatus] = useState(null); // null | "ok" | "err"

  useEffect(() => {
    if (open) {
      const stored = getApiKey();
      setKey(stored || "");
      setStatus(null);
    }
  }, [open]);

  const testKey = async () => {
    if (!key.trim()) return;
    setTesting(true); setStatus(null);
    try {
      const res = await fetch(
        `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=${key.trim()}`,
        {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ contents: [{ parts: [{ text: "hi" }] }], generationConfig: { maxOutputTokens: 5 } }),
        }
      );
      setStatus(res.ok ? "ok" : "err");
    } catch { setStatus("err"); }
    setTesting(false);
  };

  const save = () => {
    localStorage.setItem("dd_api_key", JSON.stringify(key.trim()));
    onSave(key.trim());
    onClose();
  };

  if (!open) return null;
  return (
    <div onClick={e=>e.target===e.currentTarget&&onClose()} style={{ position:"fixed",inset:0,background:"rgba(30,30,30,0.55)",zIndex:400,display:"flex",alignItems:"center",justifyContent:"center",backdropFilter:"blur(3px)" }}>
      <div style={{ width:480,maxWidth:"95vw",background:"var(--cream)",borderRadius:8,boxShadow:"0 8px 48px rgba(30,30,30,0.22)",animation:"fadeUp 0.25s ease",overflow:"hidden" }}>

        <div style={{ padding:"22px 26px 18px",borderBottom:"1px solid var(--rule)",display:"flex",alignItems:"center",justifyContent:"space-between" }}>
          <div>
            <div className="serif" style={{ fontSize:22,fontWeight:300,letterSpacing:"0.04em" }}>API <em style={{ fontStyle:"italic",color:"var(--sage)" }}>Key</em></div>
            <div style={{ fontSize:11,color:"var(--ink-l)",marginTop:3 }}>Required for AI task extraction</div>
          </div>
          <button onClick={onClose} style={{ background:"none",border:"none",fontSize:22,cursor:"pointer",color:"var(--ink-l)",lineHeight:1 }}>×</button>
        </div>

        <div style={{ padding:"22px 26px" }}>
          <div style={{ fontSize:11,color:"var(--ink-m)",lineHeight:1.7,marginBottom:18,padding:"12px 14px",background:"var(--sage-p)",borderRadius:4 }}>
            <strong style={{ color:"var(--sage)" }}>How to get your free Gemini key:</strong><br/>
            1. Go to <a href="https://aistudio.google.com" target="_blank" rel="noreferrer" style={{ color:"var(--sage)" }}>aistudio.google.com</a><br/>
            2. Sign in with your Google account<br/>
            3. Click <strong>Get API Key</strong> → <strong>Create API key</strong>, paste below
          </div>

          <div style={{ fontSize:9,letterSpacing:"0.2em",textTransform:"uppercase",color:"var(--sage)",fontWeight:600,marginBottom:8 }}>Your API Key</div>
          <div style={{ display:"flex",gap:8,marginBottom:10 }}>
            <div style={{ flex:1,position:"relative" }}>
              <input
                type={show?"text":"password"}
                value={key}
                onChange={e=>{setKey(e.target.value);setStatus(null);}}
                placeholder="AIza…"
                style={{ width:"100%",border:"1px solid var(--rule)",borderRadius:4,padding:"10px 36px 10px 12px",fontSize:13,fontFamily:"'DM Mono',monospace",color:"var(--ink)",outline:"none",letterSpacing:"0.04em",transition:"border-color 0.2s" }}
                onFocus={e=>e.target.style.borderColor="var(--sage)"}
                onBlur={e=>e.target.style.borderColor="var(--rule)"}
              />
              <button onClick={()=>setShow(s=>!s)} style={{ position:"absolute",right:10,top:"50%",transform:"translateY(-50%)",background:"none",border:"none",cursor:"pointer",color:"var(--ink-l)",fontSize:14,lineHeight:1 }}>{show?"🙈":"👁"}</button>
            </div>
            <button onClick={testKey} disabled={testing||!key.trim()} style={{ padding:"10px 14px",border:"1px solid var(--rule)",borderRadius:4,background:"white",cursor:testing||!key.trim()?"not-allowed":"pointer",fontSize:11,color:"var(--ink-m)",letterSpacing:"0.1em",textTransform:"uppercase",opacity:testing||!key.trim()?0.5:1,display:"flex",alignItems:"center",gap:6,whiteSpace:"nowrap" }}>
              {testing?<Spinner size={12} color="var(--ink-m)" />:"Test"}
            </button>
          </div>

          {status=="ok" && <div style={{ fontSize:11,color:"var(--sage)",marginBottom:12,padding:"8px 12px",background:"#eef4f0",borderRadius:4 }}>✓ Key is valid and working!</div>}
          {status=="err" && <div style={{ fontSize:11,color:"#c46d6d",marginBottom:12,padding:"8px 12px",background:"#fdf0f0",borderRadius:4 }}>✗ Invalid key or connection error. Double-check and try again.</div>}

          <div style={{ fontSize:10,color:"var(--ink-l)",marginBottom:18,lineHeight:1.6 }}>
            🔒 Your key is saved only in your browser's localStorage — never sent anywhere except directly to Google's Gemini API.
          </div>

          <div style={{ display:"flex",gap:10 }}>
            <button onClick={save} disabled={!key.trim()} style={{ flex:1,background:key.trim()?"var(--ink)":"var(--rule)",color:"white",border:"none",padding:"12px",borderRadius:4,fontSize:11,letterSpacing:"0.14em",textTransform:"uppercase",cursor:key.trim()?"pointer":"not-allowed",fontWeight:500,transition:"all 0.2s" }}>
              Save Key
            </button>
            {getApiKey() && (
              <button onClick={()=>{localStorage.removeItem("dd_api_key");setKey("");onSave("");}} style={{ padding:"12px 16px",background:"none",border:"1px solid var(--rule)",borderRadius:4,fontSize:11,letterSpacing:"0.1em",textTransform:"uppercase",cursor:"pointer",color:"#c46d6d",transition:"all 0.2s" }}>
                Remove
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── Import Modal (text) ──────────────────────────────────────────────────────
function ImportModal({ open, onClose, onImport }) {
  const [notes, setNotes] = useState("");
  const [title, setTitle] = useState("");
  const [defaultDay, setDefaultDay] = useState("MON");
  const [loading, setLoading] = useState(false);
  const [extracted, setExtracted] = useState(null);
  const extractedRef = useRef([]);

  const reset = () => { setNotes(""); setTitle(""); setExtracted(null); extractedRef.current=[]; };

  const extract = async () => {
    if (!notes.trim()) return;
    setLoading(true);
    try {
      const raw = await callAI(buildPrompt(notes, defaultDay));
      const clean = raw.replace(/```json|```/g,"").trim();
      const items = JSON.parse(clean);
      extractedRef.current = items;
      setExtracted(items);
    } catch(e) {
      if (e.message==="NO_KEY") alert("No API key set. Click the 🔑 key icon in the header to add your Gemini API key.");
      else alert("Extraction failed: " + e.message);
    }
    setLoading(false);
  };

  const add = () => {
    const tasks = extractedRef.current.filter(i=>i._checked!==false).map(i=>({
      id: Date.now()+Math.random(),
      text: i.task, done:false, tag: i.type||"action",
      priority: i.priority||"medium", source:"import",
      createdAt: Date.now(),
      _day: i._day||defaultDay,
    }));
    onImport(title||"Untitled Meeting", notes, tasks, defaultDay);
    onClose(); reset();
  };

  if (!open) return null;

  return (
    <div onClick={e=>e.target===e.currentTarget&&(onClose(),reset())} style={{ position:"fixed",inset:0,background:"rgba(30,30,30,0.5)",zIndex:200,display:"flex",alignItems:"center",justifyContent:"center",backdropFilter:"blur(3px)" }}>
      <div style={{ width:600,maxWidth:"95vw",maxHeight:"88vh",overflowY:"auto",background:"var(--cream)",borderRadius:8,boxShadow:"0 8px 48px rgba(30,30,30,0.22)",animation:"fadeUp 0.25s ease" }}>
        <div style={{ padding:"22px 26px 18px",borderBottom:"1px solid var(--rule)",display:"flex",alignItems:"center",justifyContent:"space-between" }}>
          <div className="serif" style={{ fontSize:24,fontWeight:300,letterSpacing:"0.04em" }}>Import <em style={{ fontStyle:"italic",color:"var(--sage)" }}>Notes</em></div>
          <button onClick={()=>{onClose();reset();}} style={{ width:32,height:32,background:"none",border:"none",cursor:"pointer",fontSize:20,color:"var(--ink-l)",borderRadius:4 }}>×</button>
        </div>
        <div style={{ padding:"22px 26px" }}>
          <div style={{ fontSize:9,letterSpacing:"0.2em",textTransform:"uppercase",color:"var(--sage)",fontWeight:600,marginBottom:8 }}>Meeting Notes / Transcript</div>
          <textarea
            value={notes} onChange={e=>setNotes(e.target.value)}
            placeholder="Paste meeting notes, transcript, or any text with action items…"
            style={{ width:"100%",minHeight:150,border:"1px solid var(--rule)",borderRadius:4,background:"white",padding:"12px 14px",fontFamily:"'Jost',sans-serif",fontSize:13,color:"var(--ink)",lineHeight:1.7,resize:"vertical",outline:"none",transition:"border-color 0.2s" }}
            onFocus={e=>e.target.style.borderColor="var(--sage)"}
            onBlur={e=>e.target.style.borderColor="var(--rule)"}
          />
          <div style={{ display:"grid",gridTemplateColumns:"1fr 1fr",gap:14,marginTop:14 }}>
            <div>
              <div style={{ fontSize:9,letterSpacing:"0.2em",textTransform:"uppercase",color:"var(--sage)",fontWeight:600,marginBottom:6 }}>Meeting Title</div>
              <input value={title} onChange={e=>setTitle(e.target.value)} placeholder="e.g. Team Standup"
                style={{ width:"100%",border:"1px solid var(--rule)",borderRadius:4,background:"white",padding:"9px 12px",fontSize:12,color:"var(--ink)",outline:"none" }}
                onFocus={e=>e.target.style.borderColor="var(--sage)"}
                onBlur={e=>e.target.style.borderColor="var(--rule)"}
              />
            </div>
            <div>
              <div style={{ fontSize:9,letterSpacing:"0.2em",textTransform:"uppercase",color:"var(--sage)",fontWeight:600,marginBottom:6 }}>Default Day</div>
              <select value={defaultDay} onChange={e=>setDefaultDay(e.target.value)}
                style={{ width:"100%",border:"1px solid var(--rule)",borderRadius:4,background:"white",padding:"9px 12px",fontSize:12,color:"var(--ink)",outline:"none",cursor:"pointer" }}>
                {[...DAYS,"NEXTWEEK"].map(d=><option key={d} value={d}>{DAY_NAMES[d]}</option>)}
              </select>
            </div>
          </div>

          <button onClick={extract} disabled={loading||!notes.trim()} style={{
            width:"100%",marginTop:16,background:"var(--sage)",color:"white",border:"none",
            padding:13,borderRadius:4,fontSize:11,letterSpacing:"0.14em",textTransform:"uppercase",
            cursor:loading||!notes.trim()?"not-allowed":"pointer",fontWeight:500,
            display:"flex",alignItems:"center",justifyContent:"center",gap:8,
            opacity:loading||!notes.trim()?0.65:1, transition:"all 0.2s",
          }}>
            {loading ? <><Spinner/> Extracting…</> : "✦ Extract Tasks with AI"}
          </button>

          {extracted && (
            <div style={{ marginTop:22,borderTop:"1px solid var(--rule)",paddingTop:18,animation:"fadeUp 0.3s ease" }}>
              <div style={{ fontSize:9,letterSpacing:"0.2em",textTransform:"uppercase",color:"var(--sage)",fontWeight:600,marginBottom:4 }}>Extracted Tasks</div>
              <div style={{ fontSize:11,color:"var(--ink-l)",marginBottom:12 }}>Check tasks to include · Assign days as needed</div>
              {extracted.map((item,i)=><ExtractedItem key={i} item={item} index={i} />)}
              <button onClick={add} style={{ width:"100%",marginTop:12,background:"var(--ink)",color:"white",border:"none",padding:13,borderRadius:4,fontSize:11,letterSpacing:"0.14em",textTransform:"uppercase",cursor:"pointer",fontWeight:500,transition:"background 0.2s" }}
                onMouseEnter={e=>e.target.style.background="#333"}
                onMouseLeave={e=>e.target.style.background="var(--ink)"}
              >Add Selected to Planner</button>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

// ─── Listen Modal ─────────────────────────────────────────────────────────────
function ListenModal({ open, onClose, onImport }) {
  const [listening, setListening] = useState(false);
  const [finalText, setFinalText] = useState("");
  const [interim, setInterim] = useState("");
  const [extracted, setExtracted] = useState(null);
  const [extracting, setExtracting] = useState(false);
  const [noKey, setNoKey] = useState(false);
  const [title, setTitle] = useState("");
  const [defaultDay, setDefaultDay] = useState("MON");
  // Use refs for everything the speech callbacks close over
  const listeningRef = useRef(false);
  const recogRef = useRef(null);
  const debounceRef = useRef(null);
  const finalRef = useRef("");
  const defaultDayRef = useRef("MON");
  const extractedRef = useRef([]);
  const transcriptRef = useRef(null);
  const extractingRef = useRef(false);

  // Keep refs in sync
  useEffect(() => { defaultDayRef.current = defaultDay; }, [defaultDay]);

  const stopRec = useCallback(() => {
    listeningRef.current = false;
    setListening(false);
    clearTimeout(debounceRef.current);
    if (recogRef.current) {
      try { recogRef.current.abort(); } catch {}
      recogRef.current = null;
    }
  }, []);

  const triggerExtract = useCallback(async (text) => {
    if (!text || text.trim().split(/\s+/).length < 4) return;
    if (extractingRef.current) return; // already running
    if (!getApiKey()) { setNoKey(true); return; }
    extractingRef.current = true;
    setExtracting(true);
    try {
      const raw = await callAI(buildPrompt(text, defaultDayRef.current));
      const clean = raw.replace(/```json[\s\S]*?```|```/g, "").trim();
      // Find the JSON array in the response
      const match = clean.match(/\[[\s\S]*\]/);
      if (!match) throw new Error("No JSON array in response");
      const items = JSON.parse(match[0]);
      if (Array.isArray(items) && items.length > 0) {
        extractedRef.current = items;
        setExtracted([...items]);
      }
    } catch (e) {
      if (e.message === "NO_KEY") setNoKey(true);
      // other errors: silently skip, will retry on next speech
    } finally {
      extractingRef.current = false;
      setExtracting(false);
    }
  }, []);

  const startRec = useCallback(() => {
    const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SR) { alert("Speech recognition requires Chrome or Edge."); return; }
    if (recogRef.current) { try { recogRef.current.abort(); } catch {} recogRef.current = null; }

    const r = new SR();
    r.continuous = true;
    r.interimResults = true;
    r.lang = "en-US";
    r.maxAlternatives = 1;

    r.onstart = () => { listeningRef.current = true; setListening(true); };

    r.onresult = (e) => {
      let int = "";
      for (let i = e.resultIndex; i < e.results.length; i++) {
        const t = e.results[i][0].transcript;
        if (e.results[i].isFinal) {
          finalRef.current += t + " ";
          setFinalText(finalRef.current);
          // Scroll transcript
          setTimeout(() => {
            if (transcriptRef.current) transcriptRef.current.scrollTop = transcriptRef.current.scrollHeight;
          }, 30);
          // Trigger extraction: after every final result, debounce 1.5s
          clearTimeout(debounceRef.current);
          debounceRef.current = setTimeout(() => {
            triggerExtract(finalRef.current);
          }, 1500);
        } else {
          int += t;
          // Also debounce on interim so extraction starts while still speaking
          clearTimeout(debounceRef.current);
          debounceRef.current = setTimeout(() => {
            const combined = finalRef.current + int;
            if (combined.trim().split(/\s+/).length >= 5) triggerExtract(combined);
          }, 2000);
        }
      }
      setInterim(int);
    };

    r.onerror = (e) => {
      if (e.error === "not-allowed") { alert("Microphone access denied. Please allow mic permissions and try again."); stopRec(); }
      else if (e.error === "no-speech") { /* ignore, will auto-restart */ }
      else if (e.error === "aborted") { /* intentional stop */ }
    };

    r.onend = () => {
      // Auto-restart if we're still supposed to be listening
      if (listeningRef.current) {
        setTimeout(() => {
          if (listeningRef.current && recogRef.current === r) {
            try { r.start(); } catch { recogRef.current = null; }
          }
        }, 100);
      }
    };

    recogRef.current = r;
    try { r.start(); } catch (err) { alert("Could not access microphone: " + err.message); }
  }, [stopRec, triggerExtract]);

  // Auto-start mic as soon as modal opens
  useEffect(() => {
    if (open) {
      setNoKey(!getApiKey());
      const id = setTimeout(() => startRec(), 200);
      return () => clearTimeout(id);
    } else {
      stopRec();
    }
  }, [open, startRec, stopRec]);

  const addToPlan = () => {
    const items = (extractedRef.current || [])
      .filter(i => i._checked !== false)
      .map(i => ({
        id: Date.now() + Math.random(),
        text: i.task, done: false,
        tag: i.type || "action",
        priority: i.priority || "medium",
        source: "voice", createdAt: Date.now(),
        _day: i._day || defaultDay,
      }));
    onImport(title || "Voice Meeting", finalRef.current, items, defaultDay);
    handleClose();
  };

  const handleClose = () => {
    stopRec();
    setFinalText(""); setInterim(""); setExtracted(null);
    setExtracting(false); setNoKey(false);
    finalRef.current = ""; extractedRef.current = [];
    onClose();
  };

  const clear = () => {
    stopRec();
    setFinalText(""); setInterim(""); setExtracted(null);
    setExtracting(false);
    finalRef.current = ""; extractedRef.current = [];
    // restart mic after clearing
    setTimeout(() => startRec(), 150);
  };

  // Highlight time keywords in transcript
  const highlightKeywords = (text) => {
    if (!text) return null;
    const TIME_WORDS = /(today|tomorrow|tonight|this week|next week|monday|tuesday|wednesday|thursday|friday|saturday|sunday|asap|urgent|eod|end of day|end of week|by friday|this afternoon|this morning|immediately|right away|soon|later today|in the morning)/gi;
    const parts = text.split(TIME_WORDS);
    return parts.map((p, i) =>
      TIME_WORDS.test(p)
        ? <mark key={i} style={{ background:"rgba(196,169,109,0.3)", color:"#e8c87a", borderRadius:2, padding:"0 2px" }}>{p}</mark>
        : p
    );
  };

  if (!open) return null;

  const hasText = finalText.trim().length > 0;
  const statusColor = listening ? "#8fae9b" : hasText ? "#c8dace" : "rgba(143,174,155,0.4)";
  const statusText = extracting ? "◆ Extracting tasks…" : listening ? "● Recording" : hasText ? "Mic paused — tap to resume" : "Starting mic…";

  return (
    <div onClick={e => e.target === e.currentTarget && handleClose()}
      style={{ position:"fixed",inset:0,background:"rgba(12,20,15,0.93)",zIndex:300,display:"flex",alignItems:"center",justifyContent:"center",backdropFilter:"blur(8px)" }}>
      <div style={{ width:700,maxWidth:"96vw",maxHeight:"92vh",background:"#141e18",border:"1px solid rgba(143,174,155,0.2)",borderRadius:12,overflow:"hidden",boxShadow:"0 24px 80px rgba(0,0,0,0.7)",animation:"fadeUp 0.3s ease",display:"flex",flexDirection:"column" }}>

        {/* Header */}
        <div style={{ padding:"16px 22px 14px",borderBottom:"1px solid rgba(143,174,155,0.12)",display:"flex",alignItems:"center",justifyContent:"space-between",flexShrink:0 }}>
          <div style={{ display:"flex",alignItems:"center",gap:14 }}>
            <div style={{ position:"relative",width:48,height:48,display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0 }}>
              {listening && <div className="pulse-ring" style={{ position:"absolute",inset:0,borderRadius:"50%",background:"rgba(143,174,155,0.15)" }} />}
              <button onClick={listening ? stopRec : startRec} style={{
                width:48,height:48,borderRadius:"50%",
                background: listening ? "#c46d6d" : "var(--sage)",
                border:"none",cursor:"pointer",position:"relative",zIndex:1,
                display:"flex",alignItems:"center",justifyContent:"center",transition:"all 0.2s",
              }}>
                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="white" strokeWidth="2">
                  {listening
                    ? <><rect x="6" y="4" width="4" height="16" rx="1"/><rect x="14" y="4" width="4" height="16" rx="1"/></>
                    : <><path d="M12 1a3 3 0 0 0-3 3v8a3 3 0 0 0 6 0V4a3 3 0 0 0-3-3z"/><path d="M19 10v2a7 7 0 0 1-14 0v-2M12 19v4M8 23h8"/></>
                  }
                </svg>
              </button>
            </div>
            <div>
              <div className="serif" style={{ fontSize:20,fontWeight:300,color:"#e8f0eb",letterSpacing:"0.04em" }}>
                Listen <em style={{ fontStyle:"italic",color:"var(--sage)" }}>Mode</em>
              </div>
              <div style={{ fontSize:10,letterSpacing:"0.16em",textTransform:"uppercase",marginTop:3,fontWeight:500,color:statusColor,display:"flex",alignItems:"center",gap:6 }}>
                {extracting && <span style={{ display:"inline-block",width:8,height:8,borderRadius:"50%",border:"1.5px solid #c4a96d",borderTopColor:"transparent",animation:"spin 0.7s linear infinite" }} />}
                {statusText}
              </div>
            </div>
          </div>
          <div style={{ display:"flex",alignItems:"center",gap:12 }}>
            <div style={{ display:"flex",alignItems:"center",gap:3,height:24 }}>
              {[0,1,2,3,4,5,6].map(i => (
                <div key={i} className={listening ? `wave-bar-${i%7}` : ""}
                  style={{ width:3,background:"var(--sage)",borderRadius:2,height:listening?undefined:3,opacity:0.6 }} />
              ))}
            </div>
            <button onClick={handleClose} style={{ background:"none",border:"none",color:"rgba(143,174,155,0.5)",fontSize:22,cursor:"pointer",lineHeight:1,padding:"0 4px" }}>×</button>
          </div>
        </div>

        {/* No-key warning */}
        {noKey && (
          <div style={{ padding:"10px 22px",background:"rgba(196,109,109,0.12)",borderBottom:"1px solid rgba(196,109,109,0.2)",fontSize:11,color:"#e8a0a0",display:"flex",alignItems:"center",gap:8 }}>
            <span>⚠️</span>
            <span>No API key — AI extraction disabled. Click the <strong>🔑</strong> key icon in the header to add your Gemini key, then reopen.</span>
          </div>
        )}

        {/* Controls */}
        <div style={{ padding:"10px 22px",borderBottom:"1px solid rgba(143,174,155,0.1)",display:"flex",gap:10,flexShrink:0 }}>
          <input value={title} onChange={e => setTitle(e.target.value)} placeholder="Meeting title (optional)…"
            style={{ flex:1,background:"rgba(255,255,255,0.05)",border:"1px solid rgba(143,174,155,0.2)",borderRadius:4,padding:"7px 10px",fontSize:12,color:"#e8f0eb",outline:"none",fontFamily:"'Jost',sans-serif" }} />
          <select value={defaultDay} onChange={e => setDefaultDay(e.target.value)}
            style={{ background:"rgba(255,255,255,0.05)",border:"1px solid rgba(143,174,155,0.2)",borderRadius:4,padding:"7px 10px",fontSize:12,color:"#8fae9b",outline:"none",cursor:"pointer",fontFamily:"'Jost',sans-serif" }}>
            {[...DAYS,"NEXTWEEK"].map(d => <option key={d} value={d} style={{ background:"#1a2420" }}>{DAY_NAMES[d]}</option>)}
          </select>
        </div>

        {/* Transcript + Extracted split */}
        <div style={{ flex:1,display:"flex",flexDirection:"column",overflow:"hidden",minHeight:0 }}>

          {/* Transcript */}
          <div ref={transcriptRef} style={{ flex:"0 0 auto",maxHeight:180,overflowY:"auto",padding:"16px 22px 12px",borderBottom: hasText||interim ? "1px solid rgba(143,174,155,0.1)" : "none" }}>
            {!hasText && !interim ? (
              <div style={{ display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",height:100,gap:10,opacity:0.4 }}>
                <div style={{ fontSize:28 }}>🎙</div>
                <div style={{ fontSize:11,color:"rgba(143,174,155,0.7)",letterSpacing:"0.12em",textTransform:"uppercase" }}>Starting microphone…</div>
              </div>
            ) : (
              <>
                <p style={{ fontSize:13,lineHeight:1.8,color:"#c8dace",fontFamily:"'Jost',sans-serif",wordBreak:"break-word" }}>
                  {highlightKeywords(finalText)}
                </p>
                {interim && (
                  <p style={{ fontSize:13,lineHeight:1.8,color:"rgba(143,174,155,0.45)",fontStyle:"italic",marginTop:4 }}>
                    {interim}
                  </p>
                )}
              </>
            )}
          </div>

          {/* Extracted tasks — live updating */}
          <div style={{ flex:1,overflowY:"auto",padding: extracted ? "14px 22px 8px" : "0" }}>
            {extracting && !extracted && (
              <div style={{ display:"flex",alignItems:"center",gap:10,padding:"16px 0",color:"rgba(143,174,155,0.5)",fontSize:12 }}>
                <Spinner size={12} color="rgba(143,174,155,0.6)" /> Analyzing speech for tasks…
              </div>
            )}
            {extracted && (
              <>
                <div style={{ fontSize:9,letterSpacing:"0.2em",textTransform:"uppercase",color:"rgba(143,174,155,0.6)",fontWeight:600,marginBottom:10,display:"flex",alignItems:"center",gap:8 }}>
                  <span>{extracted.length} Task{extracted.length!==1?"s":""} Found</span>
                  {extracting && <span style={{ display:"inline-block",width:8,height:8,borderRadius:"50%",border:"1.5px solid rgba(143,174,155,0.5)",borderTopColor:"transparent",animation:"spin 0.7s linear infinite" }} />}
                  {extracting && <span style={{ fontSize:9,color:"rgba(196,169,109,0.7)",letterSpacing:"0.08em" }}>updating…</span>}
                </div>
                {extracted.map((item, i) => <ExtractedItem key={i} item={item} index={i} dark />)}
              </>
            )}
          </div>
        </div>

        {/* Footer */}
        <div style={{ padding:"12px 22px",borderTop:"1px solid rgba(143,174,155,0.12)",display:"flex",gap:10,flexShrink:0 }}>
          <button onClick={() => triggerExtract(finalRef.current + interim)} disabled={extracting || (!hasText && !interim)} style={{
            flex:1,background:"rgba(143,174,155,0.15)",color:"#8fae9b",border:"1px solid rgba(143,174,155,0.25)",padding:11,borderRadius:4,
            fontSize:11,letterSpacing:"0.14em",textTransform:"uppercase",
            cursor:extracting||(!hasText&&!interim)?"not-allowed":"pointer",
            fontWeight:500,display:"flex",alignItems:"center",justifyContent:"center",gap:8,
            opacity:extracting||(!hasText&&!interim)?0.4:1,transition:"all 0.2s",
          }}>
            {extracting ? <><Spinner size={11} color="#8fae9b"/> Extracting…</> : "↻ Re-extract"}
          </button>
          <button onClick={addToPlan} disabled={!extracted || extracted.length === 0} style={{
            flex:2,background:extracted&&extracted.length>0?"var(--sage)":"rgba(143,174,155,0.1)",
            color:extracted&&extracted.length>0?"white":"rgba(143,174,155,0.3)",
            border:"none",padding:11,borderRadius:4,fontSize:11,
            letterSpacing:"0.14em",textTransform:"uppercase",fontWeight:500,
            cursor:extracted&&extracted.length>0?"pointer":"not-allowed",transition:"all 0.2s",
          }}>Add {extracted ? extracted.filter(i=>i._checked!==false).length : 0} Tasks to Planner</button>
          <button onClick={clear} title="Clear & restart" style={{ background:"rgba(143,174,155,0.08)",border:"none",color:"rgba(143,174,155,0.4)",padding:"11px 14px",borderRadius:4,cursor:"pointer",fontSize:12,transition:"all 0.2s" }}
            onMouseEnter={e=>{e.currentTarget.style.background="rgba(196,109,109,0.15)";e.currentTarget.style.color="#c46d6d";}}
            onMouseLeave={e=>{e.currentTarget.style.background="rgba(143,174,155,0.08)";e.currentTarget.style.color="rgba(143,174,155,0.4)";}}>✕</button>
        </div>

      </div>
    </div>
  );
}

// ─── History View ─────────────────────────────────────────────────────────────
function HistoryView({ allTasks, meetings }) {
  const [filter, setFilter] = useState("all"); // all | complete | pending
  const [search, setSearch] = useState("");

  const allTaskRows = useMemo(() => {
    const rows = [];
    Object.entries(allTasks).forEach(([wkey, weekData]) => {
      Object.entries(weekData).forEach(([day, dayTasks]) => {
        if (day === "priorities" || day === "notes") return;
        (dayTasks||[]).forEach(t => rows.push({ ...t, wkey, day }));
      });
    });
    return rows;
  }, [allTasks]);

  const filtered = useMemo(() => {
    let rows = allTaskRows;
    if (filter === "complete") rows = rows.filter(r=>r.done);
    if (filter === "pending") rows = rows.filter(r=>!r.done);
    if (search) rows = rows.filter(r=>r.text.toLowerCase().includes(search.toLowerCase()));
    return rows;
  }, [allTaskRows, filter, search]);

  const completeCount = allTaskRows.filter(r=>r.done).length;
  const pct = allTaskRows.length ? Math.round(completeCount/allTaskRows.length*100) : 0;

  return (
    <div>
      {/* Stats */}
      <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:12, marginBottom:24 }}>
        {[
          { label:"Total Tasks", value:allTaskRows.length },
          { label:"Complete", value:completeCount, color:"var(--sage)" },
          { label:"Pending", value:allTaskRows.length-completeCount, color:"var(--gold)" },
          { label:"Completion", value:`${pct}%`, color:pct>=70?"var(--sage)":pct>=40?"var(--gold)":"var(--red)" },
        ].map(s=>(
          <div key={s.label} style={{ background:"var(--cream)", border:"1px solid var(--rule)", borderRadius:6, padding:"16px 18px" }}>
            <div style={{ fontSize:9, letterSpacing:"0.18em", textTransform:"uppercase", color:"var(--ink-l)", marginBottom:6 }}>{s.label}</div>
            <div className="serif" style={{ fontSize:28, fontWeight:300, color:s.color||"var(--ink)" }}>{s.value}</div>
          </div>
        ))}
      </div>

      {/* Meetings */}
      {meetings.length>0 && (
        <div style={{ marginBottom:24 }}>
          <div className="serif" style={{ fontSize:20, fontWeight:300, marginBottom:12, letterSpacing:"0.02em" }}>Meeting <em style={{ fontStyle:"italic", color:"var(--sage)" }}>Log</em></div>
          <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill,minmax(280px,1fr))", gap:10 }}>
            {meetings.map(m=>(
              <div key={m.id} style={{ background:"var(--cream)", border:"1px solid var(--rule)", borderRadius:6, padding:"14px 16px", transition:"all 0.2s" }}
                onMouseEnter={e=>{ e.currentTarget.style.borderColor="var(--sage-l)"; e.currentTarget.style.boxShadow="0 2px 12px var(--shadow)"; }}
                onMouseLeave={e=>{ e.currentTarget.style.borderColor="var(--rule)"; e.currentTarget.style.boxShadow="none"; }}
              >
                <div style={{ display:"flex", justifyContent:"space-between", marginBottom:6 }}>
                  <div className="serif" style={{ fontSize:15, fontWeight:400 }}>{m.title}</div>
                  <div className="mono" style={{ fontSize:10, color:"var(--ink-l)" }}>{m.date}</div>
                </div>
                <div style={{ fontSize:11, color:"var(--ink-m)", lineHeight:1.6, overflow:"hidden", display:"-webkit-box", WebkitLineClamp:2, WebkitBoxOrient:"vertical", marginBottom:8 }}>{m.notes}</div>
                <div style={{ fontSize:10, color:"var(--sage)", letterSpacing:"0.1em", textTransform:"uppercase", fontWeight:500 }}>
                  {m.source==="voice"?"🎙 ":"📋 "}{m.taskCount} task{m.taskCount!==1?"s":""} extracted
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Task table */}
      <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", marginBottom:12, flexWrap:"wrap", gap:10 }}>
        <div className="serif" style={{ fontSize:20, fontWeight:300, letterSpacing:"0.02em" }}>Task <em style={{ fontStyle:"italic", color:"var(--sage)" }}>History</em></div>
        <div style={{ display:"flex", gap:8, flexWrap:"wrap" }}>
          <input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Search tasks…"
            style={{ border:"1px solid var(--rule)", borderRadius:4, padding:"7px 12px", fontSize:12, color:"var(--ink)", outline:"none", background:"var(--cream)", width:180 }}
            onFocus={e=>e.target.style.borderColor="var(--sage)"}
            onBlur={e=>e.target.style.borderColor="var(--rule)"}
          />
          {["all","complete","pending"].map(f=>(
            <button key={f} onClick={()=>setFilter(f)} style={{
              padding:"7px 14px", borderRadius:4, border:"1px solid",
              borderColor:filter===f?"var(--sage)":"var(--rule)",
              background:filter===f?"var(--sage-p)":"var(--cream)",
              color:filter===f?"var(--sage)":"var(--ink-l)",
              fontSize:11, letterSpacing:"0.1em", textTransform:"capitalize", cursor:"pointer",
            }}>{f}</button>
          ))}
        </div>
      </div>

      <div style={{ background:"var(--cream)", border:"1px solid var(--rule)", borderRadius:6, overflow:"hidden" }}>
        <div style={{ display:"grid", gridTemplateColumns:"1fr 80px 100px 80px 80px", borderBottom:"1px solid var(--rule)", padding:"10px 16px", background:"var(--sage-p)" }}>
          {["Task","Day","Week","Status","Type"].map(h=>(
            <div key={h} style={{ fontSize:9, letterSpacing:"0.18em", textTransform:"uppercase", color:"var(--sage)", fontWeight:600 }}>{h}</div>
          ))}
        </div>
        {filtered.length===0 ? (
          <div style={{ padding:"40px", textAlign:"center", color:"var(--ink-l)", fontSize:13 }}>No tasks match your filter.</div>
        ) : filtered.slice().reverse().map(t=>(
          <div key={t.id} style={{ display:"grid", gridTemplateColumns:"1fr 80px 100px 80px 80px", padding:"9px 16px", borderBottom:"1px solid var(--rule)", alignItems:"center", fontSize:12 }}
            onMouseEnter={e=>e.currentTarget.style.background="var(--sage-p)"}
            onMouseLeave={e=>e.currentTarget.style.background="transparent"}
          >
            <div style={{ color:t.done?"var(--ink-l)":"var(--ink-m)", textDecoration:t.done?"line-through":"none", paddingRight:12, lineHeight:1.4 }}>{t.text}</div>
            <div style={{ color:"var(--ink-l)" }}>{DAY_SHORT[t.day]||t.day}</div>
            <div className="mono" style={{ fontSize:10, color:"var(--ink-l)" }}>{t.wkey}</div>
            <div>
              <span style={{ fontSize:9, padding:"2px 7px", borderRadius:10, fontWeight:600, letterSpacing:"0.08em", textTransform:"uppercase",
                background:t.done?"#eef4f0":"#fef3e8", color:t.done?"var(--sage)":"#b07840" }}>
                {t.done?"Done":"Pending"}
              </span>
            </div>
            <Tag type={t.tag} />
          </div>
        ))}
      </div>
    </div>
  );
}

// ─── Export Panel ─────────────────────────────────────────────────────────────
function ExportPanel({ allTasks, meetings }) {
  const [fmt, setFmt] = useState("xlsx");

  const taskCount = useMemo(() => {
    let n = 0;
    Object.values(allTasks).forEach(w => Object.entries(w).forEach(([k,v])=>{ if(k!=="priorities"&&k!=="notes") n+=(v||[]).length; }));
    return n;
  }, [allTasks]);

  return (
    <div style={{ background:"var(--cream)", border:"1px solid var(--rule)", borderRadius:6, padding:"22px 24px", maxWidth:520 }}>
      <div className="serif" style={{ fontSize:22, fontWeight:300, marginBottom:4 }}>Export <em style={{ fontStyle:"italic", color:"var(--sage)" }}>Data</em></div>
      <div style={{ fontSize:12, color:"var(--ink-l)", marginBottom:18, lineHeight:1.6 }}>
        Export all your tasks and meeting logs for historical records and analysis.
      </div>

      <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10, marginBottom:18 }}>
        {[
          { label:"Tasks", value:taskCount },
          { label:"Meetings", value:meetings.length },
        ].map(s=>(
          <div key={s.label} style={{ background:"var(--sage-p)", borderRadius:4, padding:"12px 14px" }}>
            <div style={{ fontSize:9, letterSpacing:"0.18em", textTransform:"uppercase", color:"var(--sage)", fontWeight:600, marginBottom:4 }}>{s.label}</div>
            <div className="serif" style={{ fontSize:24, fontWeight:300, color:"var(--ink)" }}>{s.value}</div>
          </div>
        ))}
      </div>

      <div style={{ fontSize:9, letterSpacing:"0.18em", textTransform:"uppercase", color:"var(--sage)", fontWeight:600, marginBottom:8 }}>Format</div>
      <div style={{ display:"flex", gap:8, marginBottom:18 }}>
        {[
          { value:"xlsx", label:"Excel (.xlsx)", desc:"Multi-sheet: Tasks, Meetings, Summary" },
          { value:"csv", label:"CSV", desc:"Tasks only, plain text" },
        ].map(f=>(
          <button key={f.value} onClick={()=>setFmt(f.value)} style={{
            flex:1, padding:"12px 14px", border:"1px solid",
            borderColor:fmt===f.value?"var(--sage)":"var(--rule)",
            background:fmt===f.value?"var(--sage-p)":"white",
            borderRadius:4, cursor:"pointer", textAlign:"left", transition:"all 0.2s",
          }}>
            <div style={{ fontSize:12, fontWeight:500, color:fmt===f.value?"var(--sage)":"var(--ink)", marginBottom:3 }}>{f.label}</div>
            <div style={{ fontSize:10, color:"var(--ink-l)" }}>{f.desc}</div>
          </button>
        ))}
      </div>

      {fmt==="xlsx" && (
        <div style={{ fontSize:11, color:"var(--ink-l)", marginBottom:16, padding:"10px 12px", background:"var(--sage-p)", borderRadius:4, lineHeight:1.6 }}>
          📊 Excel export includes 3 sheets: <strong style={{ color:"var(--sage)" }}>Tasks</strong> (all weeks, all days, with status and tags), <strong style={{ color:"var(--sage)" }}>Meetings</strong> (log with notes), and <strong style={{ color:"var(--sage)" }}>Summary</strong> (completion stats).
        </div>
      )}

      <button onClick={()=>exportData(allTasks, meetings, fmt)} style={{
        width:"100%", background:"var(--ink)", color:"white", border:"none",
        padding:"13px", borderRadius:4, fontSize:11, letterSpacing:"0.14em",
        textTransform:"uppercase", cursor:"pointer", fontWeight:500,
        display:"flex", alignItems:"center", justifyContent:"center", gap:8,
        transition:"background 0.2s",
      }}
        onMouseEnter={e=>e.target.style.background="#333"}
        onMouseLeave={e=>e.target.style.background="var(--ink)"}
      >
        ↓ Download {fmt.toUpperCase()}
      </button>
    </div>
  );
}

// ─── Root App ─────────────────────────────────────────────────────────────────
export default function App() {
  const [view, setView] = useState("weekly");
  const [weekOffset, setWeekOffset] = useState(0);
  const [allTasks, setAllTasks] = useLocalStorage("dd_all_tasks", {});
  const [meetings, setMeetings] = useLocalStorage("dd_meetings", []);
  const [schedule, setSchedule] = useLocalStorage("dd_schedule", {});
  const [showImport, setShowImport] = useState(false);
  const [showListen, setShowListen] = useState(false);
  const [showApiKey, setShowApiKey] = useState(false);
  const [apiKey, setApiKey] = useState(getApiKey);
  const [toast, setToast] = useState({ msg:"", show:false });
  const toastRef = useRef(null);

  // Inject styles once
  useEffect(() => {
    const id = "dd-styles";
    if (!document.getElementById(id)) {
      const el = document.createElement("style");
      el.id = id; el.textContent = S.css;
      document.head.appendChild(el);
    }
  }, []);

  const showToast = useCallback((msg) => {
    clearTimeout(toastRef.current);
    setToast({ msg, show:true });
    toastRef.current = setTimeout(()=>setToast(t=>({...t,show:false})), 2800);
  }, []);

  // ── Week task helpers ──
  const weekData = allTasks[weekKey(weekOffset)] || {};

  const setWeekData = useCallback((updater) => {
    setAllTasks(prev => {
      const k = weekKey(weekOffset);
      const cur = prev[k] || {};
      const next = typeof updater === "function" ? updater(cur) : updater;
      return { ...prev, [k]: next };
    });
  }, [weekOffset, setAllTasks]);

  const weekTasksMap = useMemo(() => {
    const map = {};
    [...DAYS, "NEXTWEEK"].forEach(d => { map[d] = weekData[d] || []; });
    return map;
  }, [weekData]);

  const priorities = weekData.priorities || ["","",""];
  const notes = weekData.notes || "";

  const onAddTask = useCallback((day, text="", tag=null, priority=null, source="manual") => {
    setWeekData(cur => {
      const dayTasks = [...(cur[day]||[]), { id:Date.now()+Math.random(), text, done:false, tag, priority, source, createdAt:Date.now() }];
      return { ...cur, [day]: dayTasks };
    });
  }, [setWeekData]);

  const onToggleTask = useCallback((day, id) => {
    setWeekData(cur => ({
      ...cur, [day]: (cur[day]||[]).map(t=>t.id===id?{...t,done:!t.done}:t)
    }));
  }, [setWeekData]);

  const onEditTask = useCallback((day, id, text) => {
    setWeekData(cur => ({
      ...cur, [day]: (cur[day]||[]).map(t=>t.id===id?{...t,text}:t)
    }));
  }, [setWeekData]);

  const onDeleteTask = useCallback((day, id) => {
    setWeekData(cur => ({
      ...cur, [day]: (cur[day]||[]).filter(t=>t.id!==id)
    }));
  }, [setWeekData]);

  const onPriorityChange = useCallback((i, val) => {
    setWeekData(cur => {
      const p = [...(cur.priorities||["","",""])];
      p[i] = val; return { ...cur, priorities: p };
    });
  }, [setWeekData]);

  const onNotesChange = useCallback((val) => {
    setWeekData(cur => ({ ...cur, notes: val }));
  }, [setWeekData]);

  const onScheduleChange = useCallback((key, val) => {
    setSchedule(prev => ({ ...prev, [key]: val }));
  }, [setSchedule]);

  // Import handler (shared by text + voice)
  const handleImport = useCallback((title, notes, tasks, defaultDay) => {
    tasks.forEach(t => {
      onAddTask(t._day||defaultDay, t.text, t.tag, t.priority, t.source);
    });
    setMeetings(prev => [{
      id:Date.now(), title, notes,
      date: new Date().toLocaleDateString("en-US",{month:"short",day:"numeric",year:"numeric"}),
      taskCount: tasks.length,
      source: tasks[0]?.source||"text",
    }, ...prev]);
    showToast(`${tasks.length} task${tasks.length!==1?"s":""} added to planner`);
    setView("weekly");
  }, [onAddTask, setMeetings, showToast]);

  // ── Week label ──
  const dates = weekDates(weekOffset);
  const mon = dates[0]?.date;
  const sun = dates[6]?.date;
  const weekLabel = mon && sun
    ? `${mon.toLocaleDateString("en-US",{month:"long",day:"numeric"})} – ${sun.toLocaleDateString("en-US",{month:"long",day:"numeric",year:"numeric"})}`
    : "";

  const navItems = [
    { id:"weekly", label:"Weekly" },
    { id:"daily", label:"Daily" },
    { id:"history", label:"History" },
    { id:"export", label:"Export" },
  ];

  return (
    <div style={{ minHeight:"100vh", display:"flex", flexDirection:"column" }}>
      {/* Header */}
      <header style={{ background:"var(--cream)", borderBottom:"1px solid var(--rule)", padding:"0 28px", display:"flex", alignItems:"center", justifyContent:"space-between", height:62, position:"sticky", top:0, zIndex:100 }}>
        <div style={{ display:"flex", alignItems:"center", gap:10 }}>
          <div style={{ width:32,height:32,background:"var(--sage)",borderRadius:"50%",display:"flex",alignItems:"center",justifyContent:"center" }}>
            <span className="serif" style={{ color:"white",fontSize:16,fontWeight:600 }}>D</span>
          </div>
          <span style={{ fontWeight:500,fontSize:12,letterSpacing:"0.2em",textTransform:"uppercase" }}>Day Designer</span>
        </div>

        <nav style={{ display:"flex", gap:2 }}>
          {navItems.map(n=>(
            <button key={n.id} onClick={()=>setView(n.id)} style={{
              border:"none", cursor:"pointer",
              padding:"7px 14px", fontSize:11, letterSpacing:"0.14em",
              textTransform:"uppercase", borderRadius:4, fontWeight:500,
              color: view===n.id ? "var(--sage)" : "var(--ink-l)",
              background: view===n.id ? "var(--sage-p)" : "none",
              transition:"all 0.15s",
            }}>{n.label}</button>
          ))}
        </nav>

        <div style={{ display:"flex", alignItems:"center", gap:8 }}>
          <button onClick={()=>setShowApiKey(true)} title="API Key settings" style={{
            width:34, height:34, borderRadius:4, border:"1px solid var(--rule)",
            background:apiKey?"var(--sage-p)":"#fdf0f0",
            color:apiKey?"var(--sage)":"#c46d6d",
            cursor:"pointer", display:"flex", alignItems:"center", justifyContent:"center",
            transition:"all 0.2s", fontSize:15,
          }} onMouseEnter={e=>e.currentTarget.style.borderColor=apiKey?"var(--sage)":"#c46d6d"} onMouseLeave={e=>e.currentTarget.style.borderColor="var(--rule)"}>
            🔑
          </button>
          <button onClick={()=>setShowListen(true)} style={{
            background:"rgba(107,154,126,0.1)", border:"1px solid rgba(107,154,126,0.28)",
            color:"var(--sage)", padding:"8px 14px", borderRadius:4,
            fontSize:11, letterSpacing:"0.14em", textTransform:"uppercase",
            cursor:"pointer", fontWeight:500, display:"flex", alignItems:"center", gap:6,
            transition:"all 0.2s",
          }}
            onMouseEnter={e=>e.currentTarget.style.background="rgba(107,154,126,0.18)"}
            onMouseLeave={e=>e.currentTarget.style.background="rgba(107,154,126,0.1)"}
          >
            <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M12 1a3 3 0 0 0-3 3v8a3 3 0 0 0 6 0V4a3 3 0 0 0-3-3z"/><path d="M19 10v2a7 7 0 0 1-14 0v-2M12 19v4M8 23h8"/></svg>
            Listen
          </button>
          <button onClick={()=>setShowImport(true)} style={{
            background:"var(--sage)", color:"white", border:"none",
            padding:"8px 16px", borderRadius:4, fontSize:11, letterSpacing:"0.14em",
            textTransform:"uppercase", cursor:"pointer", fontWeight:500,
            display:"flex", alignItems:"center", gap:6, transition:"all 0.2s",
          }}
            onMouseEnter={e=>e.currentTarget.style.background="#5a8a6d"}
            onMouseLeave={e=>e.currentTarget.style.background="var(--sage)"}
          >
            <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M9 12h6M9 16h6M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>
            Import
          </button>
        </div>
      </header>

      {/* Main */}
      <main style={{ flex:1, maxWidth:1220, width:"100%", margin:"0 auto", padding:"28px 22px 80px" }}>

        {/* Week nav — only on weekly/daily */}
        {(view==="weekly"||view==="daily") && (
          <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", marginBottom:24 }}>
            <div className="serif" style={{ fontSize:26,fontWeight:300,letterSpacing:"0.04em" }}>
              Week of <em style={{ fontStyle:"italic",color:"var(--sage)" }}>{weekLabel}</em>
            </div>
            <div style={{ display:"flex", gap:8 }}>
              <button onClick={()=>setWeekOffset(0)} style={{ border:"1px solid var(--rule)",background:"var(--cream)",borderRadius:4,padding:"6px 12px",cursor:"pointer",fontSize:10,letterSpacing:"0.12em",textTransform:"uppercase",color:"var(--ink-l)",transition:"all 0.2s" }}
                onMouseEnter={e=>{e.target.style.borderColor="var(--sage)";e.target.style.color="var(--sage)";}}
                onMouseLeave={e=>{e.target.style.borderColor="var(--rule)";e.target.style.color="var(--ink-l)";}}>Today</button>
              {[-1,1].map(dir=>(
                <button key={dir} onClick={()=>setWeekOffset(o=>o+dir)} style={{ width:34,height:34,border:"1px solid var(--rule)",background:"var(--cream)",borderRadius:4,cursor:"pointer",display:"flex",alignItems:"center",justifyContent:"center",color:"var(--ink-m)",fontSize:16,transition:"all 0.2s" }}
                  onMouseEnter={e=>{e.target.style.borderColor="var(--sage)";e.target.style.color="var(--sage)";}}
                  onMouseLeave={e=>{e.target.style.borderColor="var(--rule)";e.target.style.color="var(--ink-m)";}}>
                  {dir===-1?"←":"→"}
                </button>
              ))}
            </div>
          </div>
        )}

        {view==="weekly" && (
          <WeeklyView
            weekOffset={weekOffset}
            weekTasksMap={weekTasksMap}
            priorities={priorities}
            notes={notes}
            onAddTask={onAddTask}
            onToggleTask={onToggleTask}
            onEditTask={onEditTask}
            onDeleteTask={onDeleteTask}
            onPriorityChange={onPriorityChange}
            onNotesChange={onNotesChange}
          />
        )}

        {view==="daily" && (
          <DailyView
            weekOffset={weekOffset}
            weekTasksMap={weekTasksMap}
            scheduleMap={schedule}
            onAddTask={onAddTask}
            onToggleTask={onToggleTask}
            onEditTask={onEditTask}
            onDeleteTask={onDeleteTask}
            onScheduleChange={onScheduleChange}
          />
        )}

        {view==="history" && (
          <HistoryView allTasks={allTasks} meetings={meetings} />
        )}

        {view==="export" && (
          <div>
            <div className="serif" style={{ fontSize:26,fontWeight:300,letterSpacing:"0.04em",marginBottom:24 }}>
              Export <em style={{ fontStyle:"italic",color:"var(--sage)" }}>& Archive</em>
            </div>
            <ExportPanel allTasks={allTasks} meetings={meetings} />
          </div>
        )}
      </main>

      {/* Modals */}
      <ApiKeyModal open={showApiKey} onClose={()=>setShowApiKey(false)} onSave={k=>{setApiKey(k);}} />
      <ImportModal open={showImport} onClose={()=>setShowImport(false)} onImport={handleImport} />
      <ListenModal open={showListen} onClose={()=>setShowListen(false)} onImport={handleImport} />

      {/* Toast */}
      <Toast msg={toast.msg} show={toast.show} />
    </div>
  );
}
