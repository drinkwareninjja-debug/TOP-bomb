import { useState, useEffect, useRef, useCallback } from "react";
import * as XLSX from "xlsx";

const TRADESHOWS = [
  "PPAI Expo (January)",
  "ASI Show Orlando (January)",
  "SXSW (March)",
  "ISS Long Beach (March)",
  "ASI Show Chicago (July)",
  "PPAI Expo East (September)",
  "ASI Show Fort Worth (October)",
  "Custom/Other",
];

const DECORATION_TYPES = [
  "Embroidery","Screen Print","Heat Transfer","Sublimation",
  "Laser Engraving","Debossing / Embossing","Direct-to-Garment (DTG)",
  "Patch","Pad Print","Dome Label","Other",
];

const PRODUCT_CATEGORIES = [
  "Apparel – Shirts","Apparel – Outerwear","Apparel – Headwear",
  "Bags & Totes","Drinkware","Writing Instruments","Tech Accessories",
  "Trade Show Displays","Awards & Recognition","Health & Wellness",
  "Outdoor & Recreation","Office Supplies","Custom / Other",
];

const STATUS_OPTIONS = ["New Lead","Quoted","Sampled","Follow-Up","Won","Lost"];

const emptyContact = {
  id: null,
  tradeshow: "", customTradeshow: "", eventType: "", date: "",
  companyName: "", contactName: "", title: "", email: "", phone: "", phoneType: "Work", cellPhone: "", website: "", industry: "",
  productsInterested: [], customProduct: "", decorationType: [], colors: "", quantity: "", budget: "",
  eventName: "", eventDate: "",
  notes: "", status: "New Lead", saleAmount: "", followUpDate: "", cid: "", sampleRequest: "", shipperNumber: "", shipToName: "", shipToAddress: "", shipToCity: "", shipToState: "", shipToZip: "",
  vendorLinks: [], logos: [],
};

// ── Shared styles ──
const inputStyle = { width:"100%", padding:"8px 12px", border:"1.5px solid #CBD5E1", borderRadius:8, fontSize:14, background:"#FAFAFA", boxSizing:"border-box", outline:"none" };
const inputSm = { ...inputStyle, width:"auto", flex:1, minWidth:120 };
const addBtn = { padding:"8px 14px", background:"#1B4F72", color:"#fff", border:"none", borderRadius:8, cursor:"pointer", fontSize:13, fontWeight:700, whiteSpace:"nowrap" };
const primaryBtn = { background:"#1B4F72", color:"#fff", border:"none", borderRadius:8, padding:"8px 18px", cursor:"pointer", fontWeight:700, fontSize:14 };
const secondaryBtn = { background:"#fff", color:"#1B4F72", border:"2px solid #1B4F72", borderRadius:8, padding:"8px 16px", cursor:"pointer", fontWeight:700, fontSize:14 };
const dangerBtn = { background:"#FEE2E2", color:"#B91C1C", border:"none", borderRadius:8, padding:"8px 14px", cursor:"pointer", fontWeight:700, fontSize:14 };
const backBtn = { background:"#fff", color:"#475569", border:"1.5px solid #CBD5E1", borderRadius:8, padding:"8px 14px", cursor:"pointer", fontSize:14 };
const shell = { minHeight:"100vh", background:"#F0F4F8", fontFamily:"'Inter', system-ui, sans-serif" };


// ── Speech to Text ──
function SpeechInput({ onFill }) {
  const [transcript, setTranscript] = useState("");
  const [status, setStatus] = useState("idle"); // idle | requesting | listening | processing | done | error | manual
  const [statusMsg, setStatusMsg] = useState("");
  const [manualText, setManualText] = useState("");
  const recognitionRef = useRef(null);

  const processText = async (text) => {
    if (!text.trim()) return;
    setStatus("processing");
    setStatusMsg("Processing with AI...");
    try {
      const response = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-6",
          max_tokens: 1000,
          messages: [{
            role: "user",
            content: "You are helping fill out a tradeshow contact form. Extract information from this spoken input and return ONLY a JSON object with any of these fields you can identify (omit fields not mentioned): companyName, contactName, title, email, phone, phoneType (Work or Cell), website, industry, colors, quantity, budget, eventName, notes, sampleRequest, shipperNumber, shipToName, shipToAddress, shipToCity, shipToState, shipToZip, cid, saleAmount, customProduct. Spoken input: " + JSON.stringify(text) + " Return ONLY valid JSON, no explanation, no markdown."
          }]
        })
      });
      const data = await response.json();
      const raw = data.content?.map(b => b.text || "").join("") || "";
      const clean = raw.replace(/```json|```/g, "").trim();
      const parsed = JSON.parse(clean);
      onFill(parsed);
      setStatus("done");
      setStatusMsg("Fields filled! Review and adjust as needed.");
    } catch(err) {
      setStatus("error");
      setStatusMsg("Could not parse. Try again or type your notes below.");
    }
  };

  const requestMicAndStart = async () => {
    setStatus("requesting");
    setStatusMsg("Requesting microphone access...");
    try {
      await navigator.mediaDevices.getUserMedia({ audio: true });
    } catch(e) {
      setStatus("manual");
      setStatusMsg("Microphone blocked. Type your contact notes below and AI will fill the form.");
      return;
    }
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SpeechRecognition) {
      setStatus("manual");
      setStatusMsg("Voice not supported here. Type your notes below instead.");
      return;
    }
    const recognition = new SpeechRecognition();
    recognition.continuous = true;
    recognition.interimResults = true;
    recognition.lang = "en-US";
    recognitionRef.current = recognition;
    recognition.onstart = () => { setStatus("listening"); setStatusMsg("Listening... speak about the contact."); setTranscript(""); };
    recognition.onresult = (e) => {
      let full = "";
      for (let i = 0; i < e.results.length; i++) full += e.results[i][0].transcript;
      setTranscript(full);
    };
    recognition.onerror = (e) => {
      if (e.error === "not-allowed" || e.error === "permission-denied") {
        setStatus("manual");
        setStatusMsg("Microphone blocked by browser. Type your notes below and AI will fill the form.");
      } else {
        setStatus("error");
        setStatusMsg("Mic error: " + e.error + ". Try typing below instead.");
      }
    };
    recognition.onend = () => {
      if (status === "listening") setStatus("idle");
    };
    recognition.start();
  };

  const stopAndProcess = () => {
    if (recognitionRef.current) recognitionRef.current.stop();
    processText(transcript);
  };

  const submitManual = () => processText(manualText);

  const reset = () => { setStatus("idle"); setStatusMsg(""); setTranscript(""); setManualText(""); };

  const statusColors = { idle:"#1B4F72", requesting:"#D97706", listening:"#DC2626", processing:"#D97706", done:"#059669", error:"#DC2626", manual:"#7C3AED" };
  const statusBg = { idle:"#EFF6FF", requesting:"#FFFBEB", listening:"#FEF2F2", processing:"#FFFBEB", done:"#F0FDF4", error:"#FEF2F2", manual:"#F5F3FF" };

  return (
    <div style={{ background: statusBg[status]||"#EFF6FF", border:"2px solid " + (statusColors[status]||"#1B4F72") + "44", borderRadius:12, padding:16, marginBottom:20 }}>
      <div style={{ display:"flex", alignItems:"center", gap:10, flexWrap:"wrap", marginBottom:8 }}>
        <div style={{ fontSize:13, fontWeight:800, color:"#0F2944", flex:1 }}>🎤 Voice Fill</div>
        {(status==="idle") && (
          <button onClick={requestMicAndStart} style={{ background:"#1B4F72", color:"#fff", border:"none", borderRadius:8, padding:"8px 16px", cursor:"pointer", fontWeight:700, fontSize:13 }}>
            🎤 Start Speaking
          </button>
        )}
        {status==="listening" && (
          <button onClick={stopAndProcess} style={{ background:"#DC2626", color:"#fff", border:"none", borderRadius:8, padding:"8px 16px", cursor:"pointer", fontWeight:700, fontSize:13 }}>
            ⏹ Stop & Fill Form
          </button>
        )}
        {(status==="done"||status==="error"||status==="manual") && (
          <button onClick={reset} style={{ background:"#64748B", color:"#fff", border:"none", borderRadius:8, padding:"8px 14px", cursor:"pointer", fontWeight:700, fontSize:13 }}>
            🔄 Reset
          </button>
        )}
      </div>

      {status==="idle" && (
        <div style={{ fontSize:12, color:"#64748B" }}>
          Tap and speak naturally — e.g. <i>"Company is Acme Corp, contact Jane Smith, 200 drinkware in navy, budget five thousand"</i>
        </div>
      )}
      {status==="requesting" && <div style={{ fontSize:13, color:"#D97706", fontWeight:600 }}>⏳ {statusMsg}</div>}
      {status==="listening" && (
        <div>
          <div style={{ fontSize:12, color:"#DC2626", fontWeight:600, marginBottom:6 }}>
            <span style={{ display:"inline-block", width:8, height:8, borderRadius:"50%", background:"#DC2626", marginRight:6 }}/>
            Recording — speak now, then tap Stop
          </div>
          {transcript && <div style={{ fontSize:12, color:"#374151", background:"#fff", borderRadius:6, padding:"6px 10px", fontStyle:"italic" }}>"{transcript}"</div>}
        </div>
      )}
      {status==="processing" && <div style={{ fontSize:13, color:"#D97706", fontWeight:600 }}>⏳ {statusMsg}</div>}
      {status==="done" && <div style={{ fontSize:13, color:"#059669", fontWeight:600 }}>✅ {statusMsg}</div>}
      {status==="error" && (
        <div>
          <div style={{ fontSize:13, color:"#DC2626", fontWeight:600, marginBottom:8 }}>⚠️ {statusMsg}</div>
          <textarea value={manualText} onChange={e=>setManualText(e.target.value)} placeholder="Type your contact notes here..." style={{ width:"100%", padding:"8px", borderRadius:6, border:"1.5px solid #CBD5E1", fontSize:13, height:70, boxSizing:"border-box", resize:"none" }} />
          <button onClick={submitManual} style={{ marginTop:6, background:"#1B4F72", color:"#fff", border:"none", borderRadius:8, padding:"7px 14px", cursor:"pointer", fontWeight:700, fontSize:13 }}>Fill Form from Text</button>
        </div>
      )}
      {status==="manual" && (
        <div>
          <div style={{ fontSize:13, color:"#7C3AED", fontWeight:600, marginBottom:8 }}>⌨️ {statusMsg}</div>
          <textarea value={manualText} onChange={e=>setManualText(e.target.value)} placeholder="Type your contact notes here and AI will fill the form... e.g. Company is Acme Corp, contact Jane Smith, wants 200 drinkware in navy blue, budget $5000" style={{ width:"100%", padding:"8px", borderRadius:6, border:"1.5px solid #C4B5FD", fontSize:13, height:80, boxSizing:"border-box", resize:"none" }} />
          <button onClick={submitManual} disabled={!manualText.trim()} style={{ marginTop:6, background: manualText.trim()?"#7C3AED":"#C4B5FD", color:"#fff", border:"none", borderRadius:8, padding:"7px 14px", cursor: manualText.trim()?"pointer":"default", fontWeight:700, fontSize:13 }}>✨ Fill Form from Text</button>
        </div>
      )}
      <style>{`@keyframes pulse { 0%,100%{opacity:1} 50%{opacity:0.4} }`}</style>
    </div>
  );
}

// ── UI helpers ──
function Header() {
  return (
    <div style={{ background:"linear-gradient(135deg, #0F2944 0%, #1B4F72 60%, #2471A3 100%)", padding:"20px 24px 24px", marginBottom:28 }}>
      <div style={{ maxWidth:900, margin:"0 auto" }}>
        <div style={{ fontSize:32, fontWeight:900, color:"#fff", letterSpacing:-1, lineHeight:1 }}>TOP <i style={{fontStyle:"italic", fontWeight:900}}>bomb</i></div>
        <div style={{ fontSize:11, color:"#7FB3D3", letterSpacing:3, fontWeight:600, textTransform:"uppercase", marginTop:2 }}>Tradeshow Opportunity Potential</div>
      </div>
    </div>
  );
}

function StatCard({ label, value, accent }) {
  return (
    <div style={{ background: accent ? "linear-gradient(135deg,#0F2944,#1B4F72)" : "#fff", borderRadius:12, padding:"14px 18px", boxShadow:"0 1px 8px #0001" }}>
      <div style={{ fontSize:11, fontWeight:700, color: accent ? "#7FB3D3" : "#94A3B8", textTransform:"uppercase", letterSpacing:1 }}>{label}</div>
      <div style={{ fontSize:26, fontWeight:900, color: accent ? "#fff" : "#0F2944", marginTop:4 }}>{value}</div>
    </div>
  );
}

function Badge({ label }) {
  const colors = { "New Lead":"#3B82F6", Quoted:"#F59E0B", Sampled:"#8B5CF6", "Follow-Up":"#EC4899", Won:"#10B981", Lost:"#6B7280" };
  return <span style={{ background: colors[label]||"#6B7280", color:"#fff", borderRadius:20, padding:"2px 12px", fontSize:12, fontWeight:700, letterSpacing:0.5 }}>{label}</span>;
}

function Lbl({ children }) {
  return <label style={{ display:"block", fontSize:12, fontWeight:700, color:"#64748B", marginBottom:4, textTransform:"uppercase", letterSpacing:0.5 }}>{children}</label>;
}

function Section({ title, children }) {
  return (
    <div style={{ marginBottom:28 }}>
      <div style={{ fontWeight:800, fontSize:13, color:"#1B4F72", borderBottom:"2px solid #DBEAFE", paddingBottom:4, marginBottom:14, textTransform:"uppercase", letterSpacing:1 }}>{title}</div>
      {children}
    </div>
  );
}

function Row({ children }) {
  return <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:14, marginBottom:14 }}>{children}</div>;
}

function Field({ label, children }) {
  return <div><Lbl>{label}</Lbl>{children}</div>;
}

function MultiCheck({ options, value, onChange }) {
  return (
    <div style={{ display:"flex", flexWrap:"wrap", gap:8 }}>
      {options.map((opt) => {
        const active = value.includes(opt);
        return (
          <button key={opt} type="button" onClick={() => onChange(active ? value.filter(v=>v!==opt) : [...value, opt])}
            style={{ padding:"4px 12px", borderRadius:20, border:`2px solid ${active?"#1B4F72":"#CBD5E1"}`, background: active?"#1B4F72":"#F8FAFC", color: active?"#fff":"#475569", fontSize:13, cursor:"pointer", fontWeight: active?700:400, transition:"all .15s" }}>
            {opt}
          </button>
        );
      })}
    </div>
  );
}

function VendorLinks({ links, onChange }) {
  const [label, setLabel] = useState("");
  const [url, setUrl] = useState("");
  const add = () => {
    if (!url.trim()) return;
    const full = url.startsWith("http") ? url : "https://" + url;
    onChange([...links, { label: label||full, url: full, id: Date.now() }]);
    setLabel(""); setUrl("");
  };
  return (
    <div>
      <div style={{ display:"flex", gap:8, flexWrap:"wrap", marginBottom:8 }}>
        <input placeholder="Label (e.g. 'Koozie Supplier')" value={label} onChange={e=>setLabel(e.target.value)} style={inputSm} />
        <input placeholder="URL (e.g. supplier.com)" value={url} onChange={e=>setUrl(e.target.value)} style={{...inputSm, flex:2}} onKeyDown={e=>e.key==="Enter"&&add()} />
        <button type="button" onClick={add} style={addBtn}>+ Add</button>
      </div>
      <div style={{ display:"flex", flexWrap:"wrap", gap:8 }}>
        {links.map(l => (
          <div key={l.id} style={{ display:"flex", alignItems:"center", gap:6, background:"#EFF6FF", borderRadius:8, padding:"4px 10px", fontSize:13 }}>
            <a href={l.url} target="_blank" rel="noreferrer" style={{ color:"#1B4F72" }}>🔗 {l.label}</a>
            <button type="button" onClick={()=>onChange(links.filter(x=>x.id!==l.id))} style={{ background:"none", border:"none", cursor:"pointer", color:"#94A3B8" }}>✕</button>
          </div>
        ))}
      </div>
    </div>
  );
}

function LogoUpload({ logos, onChange }) {
  const [dragging, setDragging] = useState(false);
  const handleFiles = (files) => {
    Array.from(files).forEach(file => {
      if (!file.type.startsWith("image/")) return;
      const reader = new FileReader();
      reader.onload = (e) => {
        onChange(prev => [...prev, { id: Date.now() + Math.random(), name: file.name, dataUrl: e.target.result }]);
      };
      reader.readAsDataURL(file);
    });
  };
  return (
    <div>
      <div
        onDragOver={e=>{ e.preventDefault(); setDragging(true); }}
        onDragLeave={()=>setDragging(false)}
        onDrop={e=>{ e.preventDefault(); setDragging(false); handleFiles(e.dataTransfer.files); }}
        onClick={()=>document.getElementById("logo-file-input").click()}
        style={{ border:`2px dashed ${dragging?"#1B4F72":"#CBD5E1"}`, borderRadius:10, padding:20, textAlign:"center", background: dragging?"#EFF6FF":"#FAFAFA", cursor:"pointer", marginBottom:12, transition:"all .15s" }}>
        <div style={{ fontSize:28, marginBottom:6 }}>🖼️</div>
        <div style={{ fontSize:13, color:"#64748B" }}>Drag & drop logo images here, or <span style={{ color:"#1B4F72", fontWeight:700 }}>click to browse</span></div>
        <div style={{ fontSize:11, color:"#94A3B8", marginTop:4 }}>PNG, JPG, SVG, GIF supported</div>
        <input id="logo-file-input" type="file" accept="image/*" multiple style={{ display:"none" }} onChange={e=>handleFiles(e.target.files)} />
      </div>
      {logos.length > 0 && (
        <div style={{ display:"flex", flexWrap:"wrap", gap:12 }}>
          {logos.map(logo => (
            <div key={logo.id} style={{ position:"relative", border:"1.5px solid #E2E8F0", borderRadius:10, overflow:"hidden", background:"#fff" }}>
              <img src={logo.dataUrl} alt={logo.name} style={{ width:100, height:100, objectFit:"contain", display:"block", padding:6 }} />
              <div style={{ fontSize:10, color:"#94A3B8", textAlign:"center", padding:"2px 6px 4px", maxWidth:100, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{logo.name}</div>
              <button type="button" onClick={()=>onChange(prev=>prev.filter(l=>l.id!==logo.id))}
                style={{ position:"absolute", top:4, right:4, background:"#0F2944CC", color:"#fff", border:"none", borderRadius:"50%", width:20, height:20, cursor:"pointer", fontSize:11, lineHeight:"20px", textAlign:"center", padding:0 }}>✕</button>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ── Main App ──
export default function TOPApp() {
  const [contacts, setContacts] = useState(() => {
    try {
      const saved = localStorage.getItem("topbomb_contacts");
      return saved ? JSON.parse(saved) : [];
    } catch { return []; }
  });
  const [view, setView] = useState("list");
  const [editing, setEditing] = useState(null);
  const [form, setForm] = useState(emptyContact);
  const [search, setSearch] = useState("");
  const [filterShow, setFilterShow] = useState("");
  const [filterStatus, setFilterStatus] = useState("");
  const [customShows, setCustomShows] = useState([]);
  const [newShow, setNewShow] = useState("");
  const [showAddShow, setShowAddShow] = useState(false);

  // Auto-save contacts to localStorage whenever they change
  useEffect(() => {
    try { localStorage.setItem("topbomb_contacts", JSON.stringify(contacts)); } catch {}
  }, [contacts]);

  // Export all contacts to Excel
  const exportToExcel = () => {
    if (contacts.length === 0) return alert("No contacts to export yet.");
    const rows = contacts.map(c => ({
      "Company": c.companyName,
      "Contact Name": c.contactName,
      "Title": c.title,
      "Industry": c.industry,
      "Email": c.email,
      [`Phone (${c.phoneType||"Work"})`]: c.phone,
      "Website": c.website,
      "CID": c.cid,
      "Tradeshow": c.tradeshow === "Custom/Other" ? c.customTradeshow : c.tradeshow,
      "Type of Event": c.eventType,
      "Show Date": c.date,
      "Products Interested": c.productsInterested.join(", "),
      "Other Products": c.customProduct,
      "Decoration Type": c.decorationType.join(", "),
      "Colors": c.colors,
      "Quantity": c.quantity,
      "Budget ($)": c.budget,
      "Event Name": c.eventName,
      "In-Hands Date": c.eventDate,
      "Status": c.status,
      "Follow-Up Date": c.followUpDate,
      "Sale Amount ($)": c.saleAmount,
      "Sample Request": c.sampleRequest,
      "Shipper Number": c.shipperNumber,
      "Ship To Name": c.shipToName,
      "Ship To Address": c.shipToAddress,
      "Ship To City": c.shipToCity,
      "Ship To State": c.shipToState,
      "Ship To ZIP": c.shipToZip,
      "Vendor Links": c.vendorLinks.map(l=>l.url).join(", "),
      "Notes": c.notes,
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Contacts");
    // Auto-size columns
    const colWidths = Object.keys(rows[0]).map(k => ({ wch: Math.max(k.length, 18) }));
    ws["!cols"] = colWidths;
    XLSX.writeFile(wb, `TOP_bomb_contacts_${new Date().toISOString().slice(0,10)}.xlsx`);
  };

  const allShows = [...TRADESHOWS, ...customShows];
  const set = (field, val) => setForm(f => ({ ...f, [field]: val }));

  const save = () => {
    if (!form.companyName.trim()) return alert("Company name is required.");
    if (editing !== null) {
      setContacts(c => c.map(x => x.id === editing ? { ...form, id: editing } : x));
    } else {
      setContacts(c => [...c, { ...form, id: Date.now() }]);
    }
    setView("list"); setEditing(null); setForm(emptyContact);
  };

  const deleteContact = (id) => {
    if (!window.confirm("Delete this contact?")) return;
    setContacts(c => c.filter(x => x.id !== id));
    setView("list");
  };

  const startEdit = (c) => { setForm(c); setEditing(c.id); setView("form"); };
  const openDetail = (c) => { setForm(c); setEditing(c.id); setView("detail"); };

  const filtered = contacts.filter(c => {
    const showName = c.tradeshow === "Custom/Other" ? c.customTradeshow : c.tradeshow;
    const matchSearch = !search || c.companyName.toLowerCase().includes(search.toLowerCase()) || c.contactName.toLowerCase().includes(search.toLowerCase()) || showName.toLowerCase().includes(search.toLowerCase());
    const matchShow = !filterShow || c.tradeshow === filterShow;
    const matchStatus = !filterStatus || c.status === filterStatus;
    return matchSearch && matchShow && matchStatus;
  });

  const totalWon = contacts.filter(c=>c.status==="Won"&&c.saleAmount).reduce((a,c)=>a+parseFloat(c.saleAmount||0),0);

  // ── DETAIL VIEW ──
  if (view === "detail") {
    const c = form;
    const showName = c.tradeshow === "Custom/Other" ? c.customTradeshow : c.tradeshow;
    return (
      <div style={shell}>
        <Header />
        <div style={{ maxWidth:720, margin:"0 auto", padding:"0 16px 40px" }}>
          <div style={{ display:"flex", gap:10, alignItems:"center", marginBottom:20 }}>
            <button onClick={()=>setView("list")} style={backBtn}>← Back</button>
            <button onClick={()=>startEdit(c)} style={primaryBtn}>Edit</button>
            <button onClick={()=>deleteContact(c.id)} style={dangerBtn}>Delete</button>
          </div>
          <div style={{ background:"#fff", borderRadius:16, padding:28, boxShadow:"0 2px 16px #0001" }}>
            <div style={{ display:"flex", justifyContent:"space-between", flexWrap:"wrap", gap:10, marginBottom:20 }}>
              <div>
                <div style={{ fontSize:24, fontWeight:900, color:"#0F2944" }}>{c.companyName}</div>
                <div style={{ color:"#475569", fontSize:15 }}>{c.contactName}{c.title ? ` · ${c.title}` : ""}</div>
              </div>
              <Badge label={c.status} />
            </div>

            <Section title="Tradeshow">
              <div style={{ fontSize:15 }}>{showName}{c.date ? ` · ${c.date}` : ""}</div>
              {c.eventType && <div style={{ fontSize:13, color:"#64748B", marginTop:4 }}>Type: <b>{c.eventType}</b></div>}
            </Section>

            <Section title="Contact Info">
              {c.email && <div>📧 <a href={`mailto:${c.email}`} style={{ color:"#1B4F72" }}>{c.email}</a></div>}
              {c.phone && <div>📞 <b>{c.phoneType||"Work"}:</b> {c.phone}</div>}
              {c.website && <div>🌐 <a href={c.website.startsWith("http")?c.website:"https://"+c.website} target="_blank" rel="noreferrer" style={{ color:"#1B4F72" }}>{c.website}</a></div>}
              {c.industry && <div>🏢 <b>Industry:</b> {c.industry}</div>}
            </Section>

            <Section title="Products & Decoration">
              {c.productsInterested.length>0 && <div style={{ marginBottom:6 }}><b>Products:</b> {c.productsInterested.join(", ")}{c.customProduct?`, ${c.customProduct}`:""}</div>}
              {c.decorationType.length>0 && <div style={{ marginBottom:6 }}><b>Decoration:</b> {c.decorationType.join(", ")}</div>}
              {c.colors && <div style={{ marginBottom:6 }}><b>Colors:</b> {c.colors}</div>}
              {c.quantity && <div style={{ marginBottom:6 }}><b>Quantity:</b> {c.quantity}</div>}
              {c.budget && <div style={{ marginBottom:6 }}><b>Budget:</b> ${c.budget}</div>}
            </Section>

            {(c.eventName||c.eventDate) && (
              <Section title="Event / Deadline">
                {c.eventName && <div><b>Event:</b> {c.eventName}</div>}
                {c.eventDate && <div><b>Needed By:</b> {c.eventDate}</div>}
              </Section>
            )}

            {c.saleAmount && <Section title="Sale"><div style={{ fontSize:22, fontWeight:900, color:"#10B981" }}>${parseFloat(c.saleAmount).toLocaleString()}</div></Section>}
            {c.followUpDate && <Section title="Follow-Up Date"><div>📅 {c.followUpDate}</div></Section>}
            {c.cid && <Section title="CID — Customer ID"><div style={{ fontWeight:700, fontSize:16, color:"#0F2944" }}>{c.cid}</div></Section>}
            {(c.sampleRequest||c.shipperNumber) && (
              <Section title="Samples & Shipping">
                {c.sampleRequest && <div style={{ marginBottom:6 }}><b>Sample Request:</b> {c.sampleRequest}</div>}
                {c.shipperNumber && <div style={{ marginBottom:6 }}><b>Shipper Number:</b> {c.shipperNumber}</div>}
                {(c.shipToAddress||c.shipToName) && (
                  <div style={{ marginTop:6 }}>
                    <b>Ship To:</b>
                    <div style={{ color:"#374151", marginTop:2 }}>
                      {c.shipToName && <div>{c.shipToName}</div>}
                      {c.shipToAddress && <div>{c.shipToAddress}</div>}
                      {(c.shipToCity||c.shipToState||c.shipToZip) && <div>{[c.shipToCity, c.shipToState, c.shipToZip].filter(Boolean).join(", ")}</div>}
                    </div>
                  </div>
                )}
              </Section>
            )}
            {c.notes && <Section title="Notes"><div style={{ whiteSpace:"pre-wrap", color:"#374151" }}>{c.notes}</div></Section>}

            {c.vendorLinks.length>0 && (
              <Section title="Vendor Links">
                <div style={{ display:"flex", flexWrap:"wrap", gap:8 }}>
                  {c.vendorLinks.map(l=>(
                    <a key={l.id} href={l.url} target="_blank" rel="noreferrer" style={{ background:"#EFF6FF", color:"#1B4F72", borderRadius:8, padding:"4px 12px", fontSize:13, fontWeight:600 }}>🔗 {l.label}</a>
                  ))}
                </div>
              </Section>
            )}

            {c.logos && c.logos.length>0 && (
              <Section title="Client Logos">
                <div style={{ display:"flex", flexWrap:"wrap", gap:12 }}>
                  {c.logos.map(logo=>(
                    <div key={logo.id} style={{ border:"1.5px solid #E2E8F0", borderRadius:10, overflow:"hidden", background:"#fff" }}>
                      <img src={logo.dataUrl} alt={logo.name} style={{ width:100, height:100, objectFit:"contain", display:"block", padding:6 }} />
                      <div style={{ fontSize:10, color:"#94A3B8", textAlign:"center", padding:"2px 6px 4px", maxWidth:100, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{logo.name}</div>
                    </div>
                  ))}
                </div>
              </Section>
            )}
          </div>
        </div>
      </div>
    );
  }

  // ── FORM VIEW ──
  if (view === "form") {
    return (
      <div style={shell}>
        <Header />
        <div style={{ maxWidth:720, margin:"0 auto", padding:"0 16px 60px" }}>
          <div style={{ display:"flex", gap:10, alignItems:"center", marginBottom:20 }}>
            <button onClick={()=>{ setView("list"); setEditing(null); setForm(emptyContact); }} style={backBtn}>← Back</button>
            <div style={{ fontSize:20, fontWeight:900, color:"#0F2944" }}>{editing ? "Edit Contact" : "New Contact"}</div>
          </div>
          <div style={{ background:"#fff", borderRadius:16, padding:28, boxShadow:"0 2px 16px #0001" }}>
            <SpeechInput onFill={(parsed) => setForm(f => ({ ...f, ...parsed }))} />

            <Section title="Tradeshow">
              <Row>
                <Field label="Tradeshow">
                  <select value={form.tradeshow} onChange={e=>set("tradeshow",e.target.value)} style={inputStyle}>
                    <option value="">Select tradeshow…</option>
                    {allShows.map(s=><option key={s} value={s}>{s}</option>)}
                  </select>
                </Field>
                <Field label="Date">
                  <input type="date" value={form.date} onChange={e=>set("date",e.target.value)} style={inputStyle} />
                </Field>
              </Row>
              {form.tradeshow==="Custom/Other" && (
                <div style={{ marginBottom:14 }}>
                  <Field label="Custom Tradeshow Name">
                    <input value={form.customTradeshow} onChange={e=>set("customTradeshow",e.target.value)} style={inputStyle} placeholder="e.g. Regional Gift Show" />
                  </Field>
                </div>
              )}
              <Field label="Type of Event">
                <select value={form.eventType} onChange={e=>set("eventType",e.target.value)} style={inputStyle}>
                  <option value="">Select type…</option>
                  <option value="National">National</option>
                  <option value="Regional">Regional</option>
                  <option value="Distributor">Distributor</option>
                  <option value="End User">End User</option>
                  <option value="Buying Group">Buying Group</option>
                </select>
              </Field>
            </Section>

            <Section title="Company & Contact">
              <Row>
                <Field label="Company Name *">
                  <input value={form.companyName} onChange={e=>set("companyName",e.target.value)} style={inputStyle} placeholder="Acme Corp" />
                </Field>
                <Field label="Contact Name">
                  <input value={form.contactName} onChange={e=>set("contactName",e.target.value)} style={inputStyle} placeholder="Jane Smith" />
                </Field>
              </Row>
              <Row>
                <Field label="Title / Role">
                  <input value={form.title} onChange={e=>set("title",e.target.value)} style={inputStyle} placeholder="Marketing Director" />
                </Field>
                <Field label="Email">
                  <input type="email" value={form.email} onChange={e=>set("email",e.target.value)} style={inputStyle} placeholder="jane@acme.com" />
                </Field>
              </Row>
              <Row>
                <Field label="Phone">
                  <div style={{ display:"flex", gap:6 }}>
                    <select value={form.phoneType} onChange={e=>set("phoneType",e.target.value)} style={{ ...inputStyle, width:"auto", minWidth:80 }}>
                      <option value="Work">Work</option>
                      <option value="Cell">Cell</option>
                    </select>
                    <input value={form.phone} onChange={e=>set("phone",e.target.value)} style={{ ...inputStyle, flex:1 }} placeholder="555-000-1234" />
                  </div>
                </Field>
                <Field label="Company Website">
                  <input value={form.website} onChange={e=>set("website",e.target.value)} style={inputStyle} placeholder="acme.com" />
                </Field>
              </Row>
              <div style={{ marginTop:4 }}>
                <Field label="Industry">
                  <select value={form.industry} onChange={e=>set("industry",e.target.value)} style={inputStyle}>
                    <option value="">Select industry…</option>
                    <option>Automotive</option>
                    <option>Banking & Finance</option>
                    <option>Construction</option>
                    <option>Education</option>
                    <option>Entertainment & Media</option>
                    <option>Food & Beverage</option>
                    <option>Government & Military</option>
                    <option>Healthcare & Medical</option>
                    <option>Hospitality & Travel</option>
                    <option>Insurance</option>
                    <option>Legal</option>
                    <option>Manufacturing</option>
                    <option>Non-Profit</option>
                    <option>Real Estate</option>
                    <option>Retail</option>
                    <option>Sports & Recreation</option>
                    <option>Technology</option>
                    <option>Transportation & Logistics</option>
                    <option>Other</option>
                  </select>
                </Field>
              </div>
            </Section>

            <Section title="Products Interested In">
              <div style={{ marginBottom:12 }}>
                <MultiCheck options={PRODUCT_CATEGORIES} value={form.productsInterested} onChange={v=>set("productsInterested",v)} />
              </div>
              <Field label="Other / Specific Products">
                <input value={form.customProduct} onChange={e=>set("customProduct",e.target.value)} style={inputStyle} placeholder="Describe specific items…" />
              </Field>
            </Section>

            <Section title="Decoration & Colors">
              <div style={{ marginBottom:14 }}>
                <Lbl>Decoration Type</Lbl>
                <MultiCheck options={DECORATION_TYPES} value={form.decorationType} onChange={v=>set("decorationType",v)} />
              </div>
              <Field label="Colors (describe or list)">
                <input value={form.colors} onChange={e=>set("colors",e.target.value)} style={inputStyle} placeholder="e.g. Navy, White, Gold logo" />
              </Field>
            </Section>

            <Section title="Quantity & Budget">
              <Row>
                <Field label="Estimated Quantity">
                  <input value={form.quantity} onChange={e=>set("quantity",e.target.value)} style={inputStyle} placeholder="e.g. 250" />
                </Field>
                <Field label="Budget ($)">
                  <input type="number" value={form.budget} onChange={e=>set("budget",e.target.value)} style={inputStyle} placeholder="5000" />
                </Field>
              </Row>
            </Section>

            <Section title="Event / In-Hands Date">
              <Row>
                <Field label="Event Name">
                  <input value={form.eventName} onChange={e=>set("eventName",e.target.value)} style={inputStyle} placeholder="Annual Sales Conference" />
                </Field>
                <Field label="Products Needed By">
                  <input type="date" value={form.eventDate} onChange={e=>set("eventDate",e.target.value)} style={inputStyle} />
                </Field>
              </Row>
            </Section>

            <Section title="Client Logos">
              <LogoUpload logos={form.logos} onChange={updater=>set("logos", typeof updater==="function" ? updater(form.logos) : updater)} />
            </Section>

            <Section title="Vendor Reference Links">
              <VendorLinks links={form.vendorLinks} onChange={v=>set("vendorLinks",v)} />
            </Section>

            <Section title="Follow-Up & Status">
              <Row>
                <Field label="Status">
                  <select value={form.status} onChange={e=>set("status",e.target.value)} style={inputStyle}>
                    {STATUS_OPTIONS.map(s=><option key={s}>{s}</option>)}
                  </select>
                </Field>
                <Field label="Follow-Up Date">
                  <input type="date" value={form.followUpDate} onChange={e=>set("followUpDate",e.target.value)} style={inputStyle} />
                </Field>
              </Row>
              <Field label="Sale Amount ($) — fill in when won">
                <input type="number" value={form.saleAmount} onChange={e=>set("saleAmount",e.target.value)} style={inputStyle} placeholder="0.00" />
              </Field>
              <div style={{ marginTop:14 }}>
                <Field label="CID — Customer ID">
                  <input value={form.cid} onChange={e=>set("cid",e.target.value)} style={{ ...inputStyle, maxWidth:260 }} placeholder="Enter customer ID…" />
                </Field>
              </div>
              <div style={{ marginTop:14 }}>
                <Row>
                  <Field label="Sample Request">
                    <input value={form.sampleRequest} onChange={e=>set("sampleRequest",e.target.value)} style={inputStyle} placeholder="Describe sample needed…" />
                  </Field>
                  <Field label="Shipper Number">
                    <input value={form.shipperNumber} onChange={e=>set("shipperNumber",e.target.value)} style={inputStyle} placeholder="e.g. UPS 1A2B3C" />
                  </Field>
                </Row>
              </div>
              <div style={{ marginTop:14 }}>
                <Lbl>Ship To Address</Lbl>
                <div style={{ marginBottom:8 }}>
                  <input value={form.shipToName} onChange={e=>set("shipToName",e.target.value)} style={inputStyle} placeholder="Recipient name / company" />
                </div>
                <div style={{ marginBottom:8 }}>
                  <input value={form.shipToAddress} onChange={e=>set("shipToAddress",e.target.value)} style={inputStyle} placeholder="Street address" />
                </div>
                <Row>
                  <Field label="City">
                    <input value={form.shipToCity} onChange={e=>set("shipToCity",e.target.value)} style={inputStyle} placeholder="Chicago" />
                  </Field>
                  <Field label="State">
                    <input value={form.shipToState} onChange={e=>set("shipToState",e.target.value)} style={inputStyle} placeholder="IL" />
                  </Field>
                </Row>
                <Field label="ZIP Code">
                  <input value={form.shipToZip} onChange={e=>set("shipToZip",e.target.value)} style={{ ...inputStyle, maxWidth:160 }} placeholder="60601" />
                </Field>
              </div>
            </Section>

            <Section title="Notes">
              <textarea value={form.notes} onChange={e=>set("notes",e.target.value)}
                style={{ ...inputStyle, height:100, resize:"vertical" }}
                placeholder="Conversation notes, preferences, anything relevant…" />
            </Section>

            <button onClick={save} style={{ ...primaryBtn, width:"100%", fontSize:16, padding:"12px 0" }}>
              {editing ? "Save Changes" : "Save Contact"}
            </button>
          </div>
        </div>
      </div>
    );
  }

  // ── LIST VIEW ──
  return (
    <div style={shell}>
      <Header />
      <div style={{ maxWidth:900, margin:"0 auto", padding:"0 16px 60px" }}>
        <div style={{ display:"grid", gridTemplateColumns:"repeat(3,1fr)", gap:12, marginBottom:24 }}>
          <StatCard label="Total Contacts" value={contacts.length} />
          <StatCard label="Won Deals" value={contacts.filter(c=>c.status==="Won").length} />
          <StatCard label="Revenue Won" value={`$${totalWon.toLocaleString()}`} accent />
        </div>

        <div style={{ display:"flex", gap:10, flexWrap:"wrap", marginBottom:16, alignItems:"center" }}>
          <input placeholder="Search company, contact, show…" value={search} onChange={e=>setSearch(e.target.value)} style={{ ...inputStyle, flex:2, minWidth:180 }} />
          <select value={filterShow} onChange={e=>setFilterShow(e.target.value)} style={{ ...inputStyle, flex:1, minWidth:140 }}>
            <option value="">All Shows</option>
            {allShows.map(s=><option key={s}>{s}</option>)}
          </select>
          <select value={filterStatus} onChange={e=>setFilterStatus(e.target.value)} style={{ ...inputStyle, flex:1, minWidth:120 }}>
            <option value="">All Statuses</option>
            {STATUS_OPTIONS.map(s=><option key={s}>{s}</option>)}
          </select>
          <button onClick={()=>{ setForm(emptyContact); setEditing(null); setView("form"); }} style={primaryBtn}>+ New Contact</button>
          <button onClick={()=>setShowAddShow(!showAddShow)} style={secondaryBtn}>+ Add Show</button>
          <button onClick={exportToExcel} style={{ ...secondaryBtn, background:"#F0FDF4", color:"#166534", border:"2px solid #86EFAC" }}>⬇ Export Excel</button>
        </div>

        {showAddShow && (
          <div style={{ background:"#EFF6FF", borderRadius:10, padding:14, marginBottom:16, display:"flex", gap:8 }}>
            <input placeholder="Tradeshow name (e.g. Miami Gift Show 2027)" value={newShow} onChange={e=>setNewShow(e.target.value)}
              style={{ ...inputSm, flex:1 }}
              onKeyDown={e=>{ if(e.key==="Enter"&&newShow.trim()){ setCustomShows(s=>[...s,newShow.trim()]); setNewShow(""); setShowAddShow(false); }}} />
            <button style={addBtn} onClick={()=>{ if(newShow.trim()){ setCustomShows(s=>[...s,newShow.trim()]); setNewShow(""); setShowAddShow(false); }}}>Add Show</button>
          </div>
        )}

        {filtered.length===0 ? (
          <div style={{ textAlign:"center", color:"#94A3B8", padding:"60px 0", fontSize:16 }}>
            {contacts.length===0 ? "No contacts yet — tap '+ New Contact' to start." : "No contacts match your filters."}
          </div>
        ) : (
          <div style={{ display:"flex", flexDirection:"column", gap:12 }}>
            {filtered.map(c=>{
              const showName = c.tradeshow==="Custom/Other" ? c.customTradeshow : c.tradeshow;
              return (
                <div key={c.id} onClick={()=>openDetail(c)}
                  style={{ background:"#fff", borderRadius:12, padding:"16px 20px", boxShadow:"0 1px 8px #0001", cursor:"pointer", display:"flex", justifyContent:"space-between", alignItems:"center", gap:12, flexWrap:"wrap", borderLeft:"4px solid #1B4F72", transition:"box-shadow .15s" }}
                  onMouseEnter={e=>e.currentTarget.style.boxShadow="0 4px 20px #0002"}
                  onMouseLeave={e=>e.currentTarget.style.boxShadow="0 1px 8px #0001"}>
                  <div style={{ flex:1 }}>
                    <div style={{ fontWeight:800, fontSize:16, color:"#0F2944" }}>{c.companyName}</div>
                    <div style={{ color:"#64748B", fontSize:13 }}>
                      {c.contactName && <span>{c.contactName} · </span>}
                      {showName && <span>🎪 {showName}</span>}
                      {c.eventType && <span> · {c.eventType}</span>}
                      {c.eventDate && <span> · 📅 Due {c.eventDate}</span>}
                    </div>
                    {c.productsInterested.length>0 && (
                      <div style={{ fontSize:12, color:"#94A3B8", marginTop:2 }}>
                        {c.productsInterested.slice(0,3).join(", ")}{c.productsInterested.length>3?` +${c.productsInterested.length-3} more`:""}
                      </div>
                    )}
                  </div>
                  <div style={{ display:"flex", alignItems:"center", gap:10 }}>
                    {c.saleAmount&&c.status==="Won" && <span style={{ fontWeight:900, color:"#10B981", fontSize:15 }}>${parseFloat(c.saleAmount).toLocaleString()}</span>}
                    <Badge label={c.status} />
                    <button onClick={e=>{ e.stopPropagation(); startEdit(c); }}
                      style={{ background:"none", border:"1.5px solid #CBD5E1", borderRadius:6, padding:"4px 10px", cursor:"pointer", fontSize:12, color:"#475569" }}>Edit</button>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>
    </div>
  );
}
