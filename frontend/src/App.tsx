import { useEffect } from "react";
import { AppProvider, STEPS, useApp } from "./state";
import { Logo } from "./components/common";
import { Icon } from "./components/Icon";
import { api, USE_MOCK } from "./api/client";
import DestinationPage from "./pages/Destination";
import UploadPage from "./pages/Upload";
import AnalysisPage from "./pages/Analysis";
import MappingPage from "./pages/Mapping";
import ReportPage from "./pages/Report";

function Shell() {
  const { step, go, reached, config, setConfig, target, setTarget, targetOk } = useApp();
  useEffect(() => {
    if (config) return;
    api.config().then((c) => { setConfig(c); setTarget(c.default_target); }).catch(() => { /* Destination page shows the error */ });
  }, [config, setConfig, setTarget]);
  const idx = STEPS.findIndex((s) => s.id === step);
  return <div style={{ minHeight: "100%", display: "flex", flexDirection: "column" }}>
    <header style={{ background: "var(--navy)", color: "#fff", display: "flex", alignItems: "center", gap: 12, padding: "0 20px", height: 52, flex: "none" }}>
      <Logo /><span style={{ fontWeight: 700, fontSize: 16 }}>Excel para Delta</span>
      {USE_MOCK && <span className="chip chip-warning">dados simulados</span>}
      <span style={{ flex: 1 }} />
      {target.catalog && target.schema && (targetOk
        ? <span style={{ fontSize: 12.5, color: "#C9D4D8", display: "flex", gap: 6, alignItems: "center" }} title="Destino validado">
            <Icon name="db" size={14} /><span className="mono">{target.catalog}.{target.schema}</span></span>
        : <span style={{ fontSize: 12.5, color: "#9FB0B6", display: "flex", gap: 6, alignItems: "center" }} title="O destino ainda não foi validado">
            <Icon name="db" size={14} /><span className="mono" style={{ textDecoration: "line-through", textDecorationColor: "#6F858D" }}>{target.catalog}.{target.schema}</span> (não validado)</span>)}
      {config?.user && <span style={{ fontSize: 12.5, color: "#C9D4D8", borderLeft: "1px solid #3C5560", paddingLeft: 12 }}>{config.user}</span>}
    </header>
    <nav aria-label="Etapas" style={{ background: "#fff", borderBottom: "1px solid var(--gray-line)", padding: "0 20px" }}>
      <ol style={{ display: "flex", listStyle: "none", margin: 0, padding: 0, gap: 4, maxWidth: 1240, marginInline: "auto" }}>
        {STEPS.map((s, i) => {
          const done = i < idx, cur = i === idx, can = i <= reached && i !== idx;
          return <li key={s.id} style={{ flex: 1 }}>
            <button disabled={!can} onClick={() => go(s.id)} aria-current={cur ? "step" : undefined}
              style={{ width: "100%", display: "flex", alignItems: "center", gap: 8, padding: "12px 8px", background: "none", border: 0,
                borderBottom: `3px solid ${cur ? "var(--lava)" : "transparent"}`, cursor: can ? "pointer" : "default",
                color: cur ? "var(--navy)" : done || can ? "var(--navy-600)" : "#7C8D94", fontWeight: cur ? 700 : 500, fontSize: 13.5 }}>
              <span style={{ width: 22, height: 22, borderRadius: 999, display: "inline-flex", alignItems: "center", justifyContent: "center", fontSize: 12, fontWeight: 700,
                background: cur ? "var(--lava-700)" : done ? "var(--ok-fg)" : "var(--oat-dark)", color: cur || done ? "#fff" : "var(--gray-text)" }}>
                {done ? <Icon name="check" size={13} /> : i + 1}</span>{s.label}
            </button></li>;
        })}
      </ol>
    </nav>
    <main style={{ flex: 1, padding: "20px", maxWidth: 1240, width: "100%", marginInline: "auto" }} className="fade-in" key={step}>
      {step === "destino" && <DestinationPage />}
      {step === "upload" && <UploadPage />}
      {step === "analise" && <AnalysisPage />}
      {step === "mapeamento" && <MappingPage />}
      {step === "relatorio" && <ReportPage />}
    </main>
  </div>;
}
export default function App() { return <AppProvider><Shell /></AppProvider>; }
