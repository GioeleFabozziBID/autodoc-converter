import { useState, useCallback } from "react";
import { Upload, Download, FileSpreadsheet, AlertCircle, CheckCircle2, X, ChevronDown, ChevronUp } from "lucide-react";
import * as XLSX from "xlsx";

const COLUMN_ORDER = [
  "name","caratteristiche_opere_edili","caratteristiche_degli_impianti_meccanici","caratteristiche_degli_impianti_elettrici",
  "opere_strutturali","opere_edili","imp_elespeciali","imp_meccanici","sicurezza","totale",
  "superficie_lorda_complessiva_intervento_m2","potenza_elettrica_impegnata_kw","distribuzione","potenza_specifica_wm2",
  "altezza_media_pes_utile_ambiente_m","n5_rooftop_mandata_aria_mch","n5_rooftop_estrazione_aria_mch",
  "gruppo_soccorritore","ups_kva","centrale_termicapdc_kw","pdc_raffrescamento_kw",
  "gruppi_ventilanti_cappe_mch","estrattori_cappe_mch","fotovoltaico_kwp","inverter_fotovoltaico_kw_max_n3",
  "capacita_termica_collettore_solare_kjm2k","tempi_di_esecuzione","sito","opera","tipo_di_intervento","mq",
  "importo_da_progetto_","importo_lavori","importo_consuntivo","anno",
  "struttura_in_ca","struttura_in_acciaio","struttura_mista","tamponamenti","tamponamenti_con_pannelli_sandwitch",
  "tamponamenti_con_blocchi_cls","pavimentazione","partizioni_interne","tinteggiature","controsoffitti",
  "impianto_meccanico","teleriscaldamento","terminali_cdz_esp_direttaidronica","linee_fluidi_termorefrigeranti",
  "chiller__unita_vrv","centrale_termofluidica","distribuzione_aeraulica","uta__unita_vam","linea_scarico_condensa",
  "impianto_idranti_antinc","impianto_vapore","impianto_aria_compres","servizi_igienici",
  "impianto_elettrico","impianto_di_terra","quadri_elettrici","ups_e_distribuz_energia_cont_assoluta",
  "impianto_fm_dorsali","impianto_fm_distribuzione_pdl","impianto_fm_altri_impianti",
  "impianto_per_illuminazione_e_emerg","impianto_trasmissione_foniadati","impianto_rilevazione_incendi",
  "impianto_evac","impianto_monitoraggio_bms","illuminazione_led","apparecchi_normali","apparecchi_emerg",
  "apparecchi_dali","impianto_fotovoltaico"
];

const PRETTY_NAMES = {
  name:"Name",caratteristiche_opere_edili:"Caratteristiche Opere Edili",caratteristiche_degli_impianti_meccanici:"Caratteristiche Impianti Meccanici",
  caratteristiche_degli_impianti_elettrici:"Caratteristiche Impianti Elettrici",opere_strutturali:"Opere Strutturali",opere_edili:"Opere Edili",
  imp_elespeciali:"Imp. Ele/Speciali",imp_meccanici:"Imp. Meccanici",sicurezza:"Sicurezza",totale:"Totale",
  superficie_lorda_complessiva_intervento_m2:"Superficie Lorda (m²)",potenza_elettrica_impegnata_kw:"Potenza Elettrica (kW)",
  distribuzione:"Distribuzione",potenza_specifica_wm2:"Potenza Specifica (W/m²)",altezza_media_pes_utile_ambiente_m:"Altezza Media (m)",
  n5_rooftop_mandata_aria_mch:"n.5 Rooftop Mandata (mc/h)",n5_rooftop_estrazione_aria_mch:"n.5 Rooftop Estrazione (mc/h)",
  gruppo_soccorritore:"Gruppo Soccorritore",ups_kva:"UPS (kVA)",centrale_termicapdc_kw:"Centrale Termica/PdC (kW)",
  pdc_raffrescamento_kw:"PdC Raffrescamento (kW)",gruppi_ventilanti_cappe_mch:"Gruppi Ventilanti Cappe (mc/h)",
  estrattori_cappe_mch:"Estrattori Cappe (mc/h)",fotovoltaico_kwp:"Fotovoltaico (kWp)",
  inverter_fotovoltaico_kw_max_n3:"Inverter FV (kW max) n.3",capacita_termica_collettore_solare_kjm2k:"Cap. Termica Collettore (kJ/m²K)",
  tempi_di_esecuzione:"Tempi di Esecuzione",sito:"Sito",opera:"Opera",tipo_di_intervento:"Tipo di Intervento",mq:"MQ",
  importo_da_progetto_:"Importo da Progetto €",importo_lavori:"Importo Lavori",importo_consuntivo:"Importo Consuntivo",anno:"Anno",
  struttura_in_ca:"Struttura in C.A.",struttura_in_acciaio:"Struttura in Acciaio",struttura_mista:"Struttura Mista",
  tamponamenti:"Tamponamenti",tamponamenti_con_pannelli_sandwitch:"Tamp. Pannelli Sandwich",tamponamenti_con_blocchi_cls:"Tamp. Blocchi CLS",
  pavimentazione:"Pavimentazione",partizioni_interne:"Partizioni Interne",tinteggiature:"Tinteggiature",controsoffitti:"Controsoffitti",
  impianto_meccanico:"Impianto Meccanico",teleriscaldamento:"Teleriscaldamento",
  terminali_cdz_esp_direttaidronica:"Terminali CDZ Esp. Diretta/Idronica",linee_fluidi_termorefrigeranti:"Linee Fluidi Termorefrigeranti",
  chiller__unita_vrv:"Chiller / Unità VRV",centrale_termofluidica:"Centrale Termofluidica",distribuzione_aeraulica:"Distribuzione Aeraulica",
  uta__unita_vam:"UTA / Unità VAM",linea_scarico_condensa:"Linea Scarico Condensa",impianto_idranti_antinc:"Impianto Idranti Antinc.",
  impianto_vapore:"Impianto Vapore",impianto_aria_compres:"Impianto Aria Compressa",servizi_igienici:"Servizi Igienici",
  impianto_elettrico:"Impianto Elettrico",impianto_di_terra:"Impianto di Terra",quadri_elettrici:"Quadri Elettrici",
  ups_e_distribuz_energia_cont_assoluta:"UPS e Distrib. Energia Cont.",impianto_fm_dorsali:"Impianto FM Dorsali",
  impianto_fm_distribuzione_pdl:"Impianto FM Distrib. PDL",impianto_fm_altri_impianti:"Impianto FM Altri",
  impianto_per_illuminazione_e_emerg:"Imp. Illuminazione e Emerg.",impianto_trasmissione_foniadati:"Imp. Trasmissione Fonia/Dati",
  impianto_rilevazione_incendi:"Imp. Rilevazione Incendi",impianto_evac:"Impianto EVAC",impianto_monitoraggio_bms:"Imp. Monitoraggio BMS",
  illuminazione_led:"Illuminazione LED",apparecchi_normali:"Apparecchi Normali",apparecchi_emerg:"Apparecchi Emerg.",
  apparecchi_dali:"Apparecchi DALI",impianto_fotovoltaico:"Impianto Fotovoltaico"
};

function extractValue(entry) {
  if (entry === "not_expected" || entry === "error") return entry;
  if (entry === null || entry === undefined) return "";
  if (typeof entry !== "object") return entry;
  let v = entry.value;
  if (v === null || v === undefined) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v === "string" && (v.toLowerCase() === "true" || v.toLowerCase() === "false")) return v.toUpperCase();
  if (Array.isArray(v)) return v.join(", ");
  if (typeof v === "object") return JSON.stringify(v);
  return v;
}

function extractReasoning(entry) {
  if (!entry || typeof entry !== "object") return "";
  return entry.reasoning || "";
}

function extractSource(entry) {
  if (!entry || typeof entry !== "object" || !entry.source) return "";
  let s = entry.source;
  if (typeof s === "string") return s;
  if (Array.isArray(s)) return s.map(x => `${x.doc_name || x.document || ""} p.${x.page ?? ""}`).join("; ");
  let dn = s.doc_name || s.document || "";
  let pg = s.page;
  if (Array.isArray(pg)) pg = pg.join(",");
  if (Array.isArray(dn)) dn = dn.join(", ");
  return dn ? `${dn} p.${pg ?? ""}` : "";
}

function buildRow(json) {
  let row = {};
  row["name"] = json.prg_name || json.prg_id || "";
  let res = json.results || {};
  for (let k of COLUMN_ORDER) {
    if (k === "name") continue;
    row[k] = extractValue(res[k]);
  }
  return row;
}

function buildReasoningRows(json) {
  let res = json.results || {};
  let rows = [];
  for (let k of COLUMN_ORDER) {
    if (k === "name") continue;
    let entry = res[k];
    if (!entry || typeof entry !== "object") continue;
    let reasoning = extractReasoning(entry);
    let src = extractSource(entry);
    let val = extractValue(entry);
    rows.push({ kpi: PRETTY_NAMES[k] || k, kpi_key: k, value: String(val), source: src, reasoning });
  }
  return rows;
}

const EXCEL_MAX_CHARS = 32767;
function xlCell(v) {
  let s = String(v ?? "");
  return s.length > EXCEL_MAX_CHARS ? s.slice(0, EXCEL_MAX_CHARS - 3) + "..." : s;
}

function generateExcel(jsonData) {
  let wb = XLSX.utils.book_new();
  let dataRow = buildRow(jsonData);
  let headers = COLUMN_ORDER.map(k => PRETTY_NAMES[k] || k);
  let vals = COLUMN_ORDER.map(k => xlCell(dataRow[k]));
  let ws = XLSX.utils.aoa_to_sheet([headers, vals]);
  let colWidths = headers.map((h, i) => {
    let v = String(vals[i] || "");
    return { wch: Math.min(Math.max(h.length, v.length > 50 ? 50 : v.length, 12), 60) };
  });
  ws["!cols"] = colWidths;
  XLSX.utils.book_append_sheet(wb, ws, "KPI Data");
  let rRows = buildReasoningRows(jsonData);
  let rHeaders = ["KPI", "KPI Key", "Value", "Source", "Reasoning"];
  let rData = [rHeaders, ...rRows.map(r => [xlCell(r.kpi), xlCell(r.kpi_key), xlCell(r.value), xlCell(r.source), xlCell(r.reasoning)])];
  let ws2 = XLSX.utils.aoa_to_sheet(rData);
  ws2["!cols"] = [{ wch: 35 }, { wch: 40 }, { wch: 50 }, { wch: 50 }, { wch: 120 }];
  XLSX.utils.book_append_sheet(wb, ws2, "Reasoning");
  let metaHeaders = ["Field", "Value"];
  let metaData = [metaHeaders,
    ["Program Name", jsonData.prg_name || ""],
    ["Program ID", jsonData.prg_id || ""],
    ["Status", jsonData.status || ""],
    ["Execution ID", jsonData.exec_id || ""],
    ["Timestamp", jsonData.timestamp || ""],
    ["Version", jsonData.version || ""],
    ["Documents - CME", jsonData.documents?.cme ?? ""],
    ["Documents - SAL", jsonData.documents?.sal ?? ""],
    ["Documents - Rel. Opere Civili", jsonData.documents?.relazione_opere_civili ?? ""],
    ["Documents - Rel. Generale", jsonData.documents?.relazione_generale ?? ""],
    ["Documents - Rel. Imp. Meccanici", jsonData.documents?.relazione_impianti_meccanici ?? ""],
    ["Documents - Rel. Imp. Elettrici", jsonData.documents?.relazione_impianti_elettrici ?? ""],
  ];
  let ws3 = XLSX.utils.aoa_to_sheet(metaData);
  ws3["!cols"] = [{ wch: 30 }, { wch: 60 }];
  XLSX.utils.book_append_sheet(wb, ws3, "Metadata");
  return XLSX.write(wb, { bookType: "xlsx", type: "array" });
}

function PreviewTable({ json }) {
  let row = buildRow(json);
  let keys = COLUMN_ORDER.filter(k => {
    let v = row[k];
    return v !== "" && v !== undefined && v !== null && v !== "not_expected";
  });
  return (
    <div className="overflow-x-auto rounded-lg border border-gray-700 bg-gray-900">
      <table className="text-sm">
        <thead>
          <tr>{keys.map(k => <th key={k} className="px-3 py-2 text-left text-xs font-medium text-gray-400 bg-gray-800 whitespace-nowrap border-b border-gray-700">{PRETTY_NAMES[k] || k}</th>)}</tr>
        </thead>
        <tbody>
          <tr>{keys.map(k => {
            let v = String(row[k] ?? "");
            let display = v.length > 80 ? v.slice(0, 77) + "..." : v;
            let color = v === "TRUE" ? "text-emerald-400" : v === "FALSE" ? "text-red-400" : v === "error" ? "text-orange-400" : "text-gray-200";
            return <td key={k} className={`px-3 py-2 whitespace-nowrap border-b border-gray-700 ${color}`} title={v}>{display}</td>;
          })}</tr>
        </tbody>
      </table>
    </div>
  );
}

export default function App() {
  let [json, setJson] = useState(null);
  let [fname, setFname] = useState("");
  let [err, setErr] = useState("");
  let [done, setDone] = useState(false);
  let [showPreview, setShowPreview] = useState(false);
  let [dragOver, setDragOver] = useState(false);

  let handleFile = useCallback((file) => {
    setErr(""); setDone(false); setJson(null); setShowPreview(false);
    if (!file) return;
    if (!file.name.endsWith(".json")) { setErr("Please upload a .json file"); return; }
    setFname(file.name);
    let reader = new FileReader();
    reader.onload = (e) => {
      try {
        let data = JSON.parse(e.target.result);
        if (!data.results) { setErr("Invalid JSON: missing 'results' key"); return; }
        setJson(data);
      } catch { setErr("Failed to parse JSON file"); }
    };
    reader.readAsText(file);
  }, []);

  let handleDrop = useCallback((e) => {
    e.preventDefault(); setDragOver(false);
    let f = e.dataTransfer.files?.[0];
    if (f) handleFile(f);
  }, [handleFile]);

  let downloadExcel = useCallback(() => {
    if (!json) return;
    try {
      let buf = generateExcel(json);
      let blob = new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      let url = URL.createObjectURL(blob);
      let a = document.createElement("a");
      a.href = url;
      a.download = (json.prg_name || "output") + ".xlsx";
      a.click();
      URL.revokeObjectURL(url);
      setDone(true);
      setTimeout(() => setDone(false), 3000);
    } catch (ex) { setErr("Error generating Excel: " + ex.message); }
  }, [json]);

  return (
    <div className="min-h-screen bg-gradient-to-br from-gray-950 via-gray-900 to-slate-900 text-gray-100 flex flex-col">
      <header className="border-b border-gray-800 bg-gray-950/80 backdrop-blur-sm px-6 py-4">
        <div className="max-w-6xl mx-auto flex items-center gap-3">
          <div className="p-2 rounded-lg bg-emerald-500/10"><FileSpreadsheet className="w-6 h-6 text-emerald-400" /></div>
          <div>
            <h1 className="text-xl font-bold tracking-tight">Autodoc JSON → Excel</h1>
            <p className="text-sm text-gray-500">Convert KPI extraction results to structured Excel files</p>
          </div>
        </div>
      </header>

      <main className="flex-1 px-6 py-8 max-w-6xl mx-auto w-full">
        <div
          className={`relative border-2 border-dashed rounded-xl p-10 text-center transition-all cursor-pointer ${dragOver ? "border-emerald-400 bg-emerald-400/5" : "border-gray-700 hover:border-gray-500 bg-gray-900/50"}`}
          onDragOver={(e) => { e.preventDefault(); setDragOver(true); }}
          onDragLeave={() => setDragOver(false)}
          onDrop={handleDrop}
          onClick={() => { let i = document.createElement("input"); i.type = "file"; i.accept = ".json"; i.onchange = (e) => handleFile(e.target.files[0]); i.click(); }}
        >
          <Upload className={`w-10 h-10 mx-auto mb-3 ${dragOver ? "text-emerald-400" : "text-gray-500"}`} />
          <p className="text-lg font-medium">{dragOver ? "Drop your JSON file" : "Drop JSON file here or click to browse"}</p>
          <p className="text-sm text-gray-500 mt-1">Accepts Autodoc KPI extraction JSON files</p>
        </div>

        {err && (
          <div className="mt-4 flex items-center gap-2 p-3 rounded-lg bg-red-500/10 border border-red-500/30 text-red-400">
            <AlertCircle className="w-4 h-4 flex-shrink-0" /><span className="text-sm">{err}</span>
            <button className="ml-auto" onClick={() => setErr("")}><X className="w-4 h-4" /></button>
          </div>
        )}

        {json && (
          <div className="mt-6 space-y-4">
            <div className="rounded-xl border border-gray-700 bg-gray-900/80 p-5">
              <div className="flex items-start justify-between">
                <div>
                  <p className="text-xs text-gray-500 uppercase tracking-wide mb-1">Loaded File</p>
                  <p className="font-semibold text-lg">{json.prg_name || fname}</p>
                  <div className="flex flex-wrap gap-x-6 gap-y-1 mt-2 text-sm text-gray-400">
                    <span>ID: <span className="text-gray-300">{json.prg_id}</span></span>
                    <span>Status: <span className={json.status === "READY" ? "text-emerald-400" : "text-yellow-400"}>{json.status}</span></span>
                    <span>Version: <span className="text-gray-300">{json.version}</span></span>
                    <span>KPIs: <span className="text-gray-300">{Object.keys(json.results || {}).length}</span></span>
                  </div>
                </div>
                <div className="flex gap-2">
                  <button onClick={() => { setJson(null); setFname(""); setShowPreview(false); }}
                    className="px-3 py-2 text-sm rounded-lg border border-gray-600 text-gray-400 hover:text-gray-200 hover:border-gray-400 transition-colors">Clear</button>
                </div>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 mt-4 pt-4 border-t border-gray-800">
                {[
                  { label: "Extracted", val: Object.values(json.results).filter(v => v && typeof v === "object" && v.value !== "" && v.value !== undefined).length, color: "text-emerald-400" },
                  { label: "Empty", val: Object.values(json.results).filter(v => v && typeof v === "object" && (v.value === "" || v.value === undefined)).length, color: "text-gray-400" },
                  { label: "Not Expected", val: Object.values(json.results).filter(v => v === "not_expected").length, color: "text-blue-400" },
                  { label: "Errors", val: Object.values(json.results).filter(v => v === "error").length, color: "text-red-400" },
                ].map(s => (
                  <div key={s.label} className="bg-gray-800/50 rounded-lg p-3 text-center">
                    <p className={`text-2xl font-bold ${s.color}`}>{s.val}</p>
                    <p className="text-xs text-gray-500 mt-1">{s.label}</p>
                  </div>
                ))}
              </div>
            </div>

            <button onClick={() => setShowPreview(p => !p)}
              className="flex items-center gap-2 text-sm text-gray-400 hover:text-gray-200 transition-colors">
              {showPreview ? <ChevronUp className="w-4 h-4" /> : <ChevronDown className="w-4 h-4" />}
              {showPreview ? "Hide Preview" : "Show Data Preview"}
            </button>
            {showPreview && <PreviewTable json={json} />}

            <button onClick={downloadExcel}
              className="w-full py-4 rounded-xl font-semibold text-lg flex items-center justify-center gap-3 bg-emerald-600 hover:bg-emerald-500 active:bg-emerald-700 transition-colors shadow-lg shadow-emerald-500/20">
              {done ? <><CheckCircle2 className="w-5 h-5" /> Downloaded!</> : <><Download className="w-5 h-5" /> Download Excel (.xlsx)</>}
            </button>

            <div className="text-xs text-gray-600 text-center space-y-0.5">
              <p>The Excel file contains 3 sheets:</p>
              <p><strong className="text-gray-400">KPI Data</strong> — all KPI values in a single row &nbsp;|&nbsp; <strong className="text-gray-400">Reasoning</strong> — extraction reasoning per KPI &nbsp;|&nbsp; <strong className="text-gray-400">Metadata</strong> — file info</p>
            </div>
          </div>
        )}

        {!json && !err && (
          <div className="mt-12 text-center text-gray-600">
            <p className="text-sm">Upload a JSON file to get started. The app will map all KPI results to an Excel table.</p>
          </div>
        )}
      </main>

      <footer className="border-t border-gray-800 px-6 py-3 text-center text-xs text-gray-600">
        Autodoc KPI Converter • Processes JSON locally in your browser — no data sent to any server
      </footer>
    </div>
  );
}
