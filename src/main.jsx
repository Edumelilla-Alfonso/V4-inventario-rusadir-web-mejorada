
import React, { useMemo, useState } from "react";
import { createRoot } from "react-dom/client";
import * as XLSX from "xlsx";
import { initialItems, profesores, espacios } from "./data.js";
import "./styles.css";

const STORAGE_KEY = "inventario_rusadir_v4_mejorada";

function createId() {
  return `local-${Date.now()}-${Math.random().toString(16).slice(2)}`;
}

function normalizeText(value) {
  return String(value || "").toLowerCase().normalize("NFD").replace(/\p{Diacritic}/gu, "");
}

function currency(value) {
  const n = Number(value || 0);
  if (!n) return "—";
  return new Intl.NumberFormat("es-ES", { style: "currency", currency: "EUR", maximumFractionDigits: 2 }).format(n);
}

function today() {
  return new Date().toISOString().slice(0, 10);
}

function App() {
  const [items, setItems] = useState(() => {
    const saved = localStorage.getItem(STORAGE_KEY);
    return saved ? JSON.parse(saved) : initialItems;
  });
  const [view, setView] = useState("inventario");
  const [query, setQuery] = useState("");
  const [profesor, setProfesor] = useState("");
  const [ubicacion, setUbicacion] = useState("");
  const [estado, setEstado] = useState("");
  const [selected, setSelected] = useState(null);
  const [form, setForm] = useState(null);
  const [compact, setCompact] = useState(false);

  function save(next) {
    setItems(next);
    localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
  }

  const responsables = useMemo(() => [...new Set(items.map(i => i.responsable || i.codigoProfesor).filter(Boolean))].sort(), [items]);
  const ubicaciones = useMemo(() => [...new Set(items.map(i => i.aula || i.ubicacion || i.sitio).filter(Boolean))].sort(), [items]);
  const estados = useMemo(() => [...new Set(items.map(i => i.estado).filter(Boolean))].sort(), [items]);

  const filtered = useMemo(() => {
    const q = normalizeText(query);
    return items.filter(i => {
      const allText = normalizeText([i.codigo, i.descripcion, i.aula, i.ubicacion, i.sitio, i.responsable, i.codigoProfesor, i.observaciones, i.tipo].join(" "));
      return (!q || allText.includes(q)) &&
        (!profesor || i.responsable === profesor || i.codigoProfesor === profesor) &&
        (!ubicacion || i.aula === ubicacion || i.ubicacion === ubicacion || i.sitio === ubicacion) &&
        (!estado || i.estado === estado);
    });
  }, [items, query, profesor, ubicacion, estado]);

  const stats = useMemo(() => {
    const unidades = filtered.reduce((s, i) => s + Number(i.cantidad || 0), 0);
    const valor = filtered.reduce((s, i) => s + Number(i.valor || 0), 0);
    return {
      articulos: filtered.length,
      unidades,
      valor,
      averiados: filtered.filter(i => i.estado === "Averiado").length,
      bajas: filtered.filter(i => i.estado === "Baja").length,
      pendientes: filtered.filter(i => i.estado === "Pendiente revisión").length
    };
  }, [filtered]);

  const agrupadoProfesor = useMemo(() => {
    const map = new Map();
    items.forEach(i => {
      const key = i.responsable || i.codigoProfesor || "Sin responsable";
      if (!map.has(key)) map.set(key, { responsable: key, articulos: 0, unidades: 0, averiados: 0, valor: 0 });
      const row = map.get(key);
      row.articulos += 1;
      row.unidades += Number(i.cantidad || 0);
      row.averiados += i.estado === "Averiado" ? 1 : 0;
      row.valor += Number(i.valor || 0);
    });
    return [...map.values()].sort((a,b) => b.articulos - a.articulos);
  }, [items]);

  const alertas = useMemo(() => {
    const sinUbicacion = items.filter(i => !i.aula && !i.ubicacion && !i.sitio);
    const sinResponsable = items.filter(i => !i.responsable && !i.codigoProfesor);
    const sinCantidad = items.filter(i => !Number(i.cantidad));
    const averiados = items.filter(i => i.estado === "Averiado");
    return { sinUbicacion, sinResponsable, sinCantidad, averiados };
  }, [items]);

  function clearFilters() {
    setQuery("");
    setProfesor("");
    setUbicacion("");
    setEstado("");
  }

  function startNew() {
    setForm({
      id: createId(), codigo: "", descripcion: "", precio: 0, cantidad: 1, aula: "", ubicacion: "",
      sitio: "", observaciones: "", foto: "", responsable: "", codigoProfesor: "", fecha: today(),
      departamento: "Instalación y Mantenimiento", estado: "Alta", tipo: "", hoja: "Alta manual"
    });
    setSelected(null);
  }

  function editItem(item) {
    setForm({ ...item });
    setSelected(item);
    setView("inventario");
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  function saveForm(e) {
    e.preventDefault();
    if (!form.codigo || !form.descripcion) {
      alert("El código y la descripción son obligatorios.");
      return;
    }
    const nextItem = { ...form, cantidad: Number(form.cantidad || 0), precio: Number(form.precio || 0) };
    nextItem.valor = Math.round((nextItem.precio || 0) * (nextItem.cantidad || 0) * 100) / 100;
    const exists = items.some(i => i.id === nextItem.id);
    const next = exists ? items.map(i => i.id === nextItem.id ? nextItem : i) : [nextItem, ...items];
    save(next);
    setForm(null);
  }

  function deleteItem(item) {
    if (!confirm(`¿Eliminar "${item.descripcion}"?`)) return;
    save(items.filter(i => i.id !== item.id));
    setSelected(null);
  }

  function handlePhoto(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => setForm({ ...form, foto: reader.result });
    reader.readAsDataURL(file);
  }

  function exportCSV() {
    const cols = ["codigo", "descripcion", "cantidad", "precio", "valor", "aula", "ubicacion", "sitio", "estado", "responsable", "codigoProfesor", "observaciones"];
    const header = cols.join(";");
    const rows = filtered.map(i => cols.map(c => `"${String(i[c] ?? "").replaceAll('"','""')}"`).join(";"));
    const blob = new Blob(["\ufeff" + [header, ...rows].join("\n")], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = "inventario_filtrado_ies_rusadir.csv"; a.click();
    URL.revokeObjectURL(url);
  }

  function exportExcel() {
    const data = filtered.map(i => ({
      "Código": i.codigo,
      "Descripción": i.descripcion,
      "Cantidad": i.cantidad,
      "Precio aproximado": i.precio,
      "Valor estimado": i.valor,
      "Aula": i.aula,
      "Ubicación": i.ubicacion,
      "Sitio": i.sitio,
      "Estado": i.estado,
      "Responsable": i.responsable,
      "Código profesor": i.codigoProfesor,
      "Observaciones": i.observaciones,
      "Hoja origen": i.hoja
    }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data), "Inventario");
    XLSX.writeFile(wb, "inventario_filtrado_ies_rusadir.xlsx");
  }

  function importExcel(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = evt => {
      const wb = XLSX.read(evt.target.result, { type: "array" });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
      const imported = rows.map((r, idx) => ({
        id: createId() + "-" + idx,
        codigo: r["Código"] || r["N° de inventario"] || r["Nº Inventario"] || "",
        descripcion: r["Descripción"] || r["Descripción del artículo"] || "",
        cantidad: Number(r["Cantidad"] || 0),
        precio: Number(r["Precio aproximado"] || r["Precio"] || 0),
        valor: Number(r["Valor estimado"] || 0),
        aula: r["Aula"] || r["Aula 1"] || "",
        ubicacion: r["Ubicación"] || r["Ubicación 1.1"] || "",
        sitio: r["Sitio"] || r["Sitio 1.1.1"] || "",
        estado: r["Estado"] || r["Estado inventario ALTO/BAJA"] || "Alta",
        responsable: r["Responsable"] || r["Revisado por:"] || "",
        codigoProfesor: r["Código profesor"] || "",
        observaciones: r["Observaciones"] || "",
        fecha: today(),
        departamento: "Instalación y Mantenimiento",
        hoja: "Importación manual"
      })).filter(i => i.codigo || i.descripcion);
      save([...imported, ...items]);
      alert(`Importados ${imported.length} registros.`);
    };
    reader.readAsArrayBuffer(file);
  }

  return (
    <div className="app">
      <aside className="sidebar">
        <div className="brand">
          <div className="logo">IM</div>
          <div>
            <strong>Inventario V4</strong>
            <span>IES Rusadir</span>
          </div>
        </div>
        <button className={view === "dashboard" ? "nav active" : "nav"} onClick={() => setView("dashboard")}>📊 Panel</button>
        <button className={view === "inventario" ? "nav active" : "nav"} onClick={() => setView("inventario")}>📦 Inventario</button>
        <button className={view === "alertas" ? "nav active" : "nav"} onClick={() => setView("alertas")}>⚠️ Revisión</button>
        <button className={view === "ayuda" ? "nav active" : "nav"} onClick={() => setView("ayuda")}>❔ Ayuda</button>
        <div className="sidebar-note">
          Datos cargados desde el Excel del curso 2024/25. Los cambios se guardan en este navegador.
        </div>
      </aside>

      <main className="main">
        <header className="topbar">
          <div>
            <h1>Departamento didáctico de Instalación y Mantenimiento</h1>
            <p>Gestión del inventario del IES Rusadir</p>
          </div>
          <div className="top-actions">
            <label className="btn secondary file">Importar Excel<input hidden type="file" accept=".xlsx,.xls" onChange={importExcel}/></label>
            <button className="btn secondary" onClick={exportCSV}>CSV</button>
            <button className="btn secondary" onClick={exportExcel}>Excel</button>
            <button className="btn" onClick={startNew}>+ Nuevo artículo</button>
          </div>
        </header>

        <section className="kpis">
          <Kpi label="Artículos" value={stats.articulos} icon="📦"/>
          <Kpi label="Unidades" value={stats.unidades} icon="🏷️"/>
          <Kpi label="Valor estimado" value={currency(stats.valor)} icon="€"/>
          <Kpi label="Averiados" value={stats.averiados} icon="🛠️" danger={stats.averiados > 0}/>
          <Kpi label="Pendientes" value={stats.pendientes} icon="⏳" warn={stats.pendientes > 0}/>
        </section>

        {view === "dashboard" && (
          <section className="grid2">
            <div className="card">
              <h2>Resumen por responsable</h2>
              <div className="responsive-table">
                <table>
                  <thead><tr><th>Responsable</th><th>Artículos</th><th>Unidades</th><th>Averiados</th><th>Valor</th></tr></thead>
                  <tbody>{agrupadoProfesor.map(r => <tr key={r.responsable}><td>{r.responsable}</td><td>{r.articulos}</td><td>{r.unidades}</td><td>{r.averiados}</td><td>{currency(r.valor)}</td></tr>)}</tbody>
                </table>
              </div>
            </div>
            <div className="card">
              <h2>Calidad de datos</h2>
              <Quality label="Sin ubicación" value={alertas.sinUbicacion.length}/>
              <Quality label="Sin responsable" value={alertas.sinResponsable.length}/>
              <Quality label="Sin cantidad" value={alertas.sinCantidad.length}/>
              <Quality label="Averiados detectados" value={alertas.averiados.length}/>
              <p className="hint">Usa la pantalla Revisión para localizar registros incompletos antes de consolidar el inventario.</p>
            </div>
          </section>
        )}

        {view === "inventario" && (
          <>
            {form && <ArticleForm form={form} setForm={setForm} saveForm={saveForm} cancel={() => setForm(null)} handlePhoto={handlePhoto} profesores={profesores} espacios={espacios}/>}
            <section className="card">
              <div className="toolbar">
                <input className="search" placeholder="Buscar por código, descripción, ubicación, observaciones..." value={query} onChange={e => setQuery(e.target.value)} />
                <select value={profesor} onChange={e => setProfesor(e.target.value)}>
                  <option value="">Todos los responsables</option>
                  {responsables.map(p => <option key={p}>{p}</option>)}
                </select>
                <select value={ubicacion} onChange={e => setUbicacion(e.target.value)}>
                  <option value="">Todas las ubicaciones</option>
                  {ubicaciones.map(u => <option key={u}>{u}</option>)}
                </select>
                <select value={estado} onChange={e => setEstado(e.target.value)}>
                  <option value="">Todos los estados</option>
                  {estados.map(e => <option key={e}>{e}</option>)}
                </select>
                <button className="btn secondary" onClick={clearFilters}>Limpiar</button>
                <button className="btn secondary" onClick={() => setCompact(!compact)}>{compact ? "Vista normal" : "Compacta"}</button>
              </div>
              <div className={compact ? "responsive-table compact" : "responsive-table"}>
                <table>
                  <thead>
                    <tr><th>Código</th><th>Artículo</th><th>Cant.</th><th>Ubicación</th><th>Estado</th><th>Responsable</th><th></th></tr>
                  </thead>
                  <tbody>
                    {filtered.map(item => (
                      <tr key={item.id} onClick={() => setSelected(item)}>
                        <td><strong>{item.codigo}</strong></td>
                        <td><div className="item-title">{item.descripcion}</div><div className="sub">{item.tipo || item.observaciones}</div></td>
                        <td>{item.cantidad}</td>
                        <td>{item.aula || item.ubicacion || item.sitio || <span className="missing">Sin ubicación</span>}</td>
                        <td><span className={"badge " + item.estado.toLowerCase().replaceAll(" ","-")}>{item.estado}</span></td>
                        <td>{item.responsable || item.codigoProfesor || <span className="missing">Sin responsable</span>}</td>
                        <td><button className="small" onClick={(e) => { e.stopPropagation(); editItem(item); }}>Editar</button></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          </>
        )}

        {view === "alertas" && (
          <section className="grid2">
            <AlertCard title="Artículos averiados" data={alertas.averiados} editItem={editItem}/>
            <AlertCard title="Sin ubicación" data={alertas.sinUbicacion} editItem={editItem}/>
            <AlertCard title="Sin responsable" data={alertas.sinResponsable} editItem={editItem}/>
            <AlertCard title="Sin cantidad" data={alertas.sinCantidad} editItem={editItem}/>
          </section>
        )}

        {view === "ayuda" && (
          <section className="card help">
            <h2>Guía rápida</h2>
            <ol>
              <li>Usa <strong>Inventario</strong> para buscar, filtrar y editar artículos.</li>
              <li>Usa <strong>+ Nuevo artículo</strong> para altas nuevas durante el curso.</li>
              <li>Usa <strong>Revisión</strong> para corregir artículos sin ubicación, sin responsable o averiados.</li>
              <li>Exporta a <strong>Excel</strong> para entregar o archivar el inventario actualizado.</li>
              <li>En esta versión piloto, los cambios se guardan en el navegador. Para uso definitivo, conviene conectar SharePoint/Supabase.</li>
            </ol>
          </section>
        )}
      </main>

      {selected && !form && (
        <div className="drawer">
          <button className="close" onClick={() => setSelected(null)}>×</button>
          <h2>{selected.descripcion}</h2>
          <div className="code">{selected.codigo}</div>
          {selected.foto && selected.foto.startsWith("data:") && <img src={selected.foto} className="photo" alt="Foto del artículo"/>}
          <dl>
            <dt>Cantidad</dt><dd>{selected.cantidad}</dd>
            <dt>Precio aproximado</dt><dd>{currency(selected.precio)}</dd>
            <dt>Valor estimado</dt><dd>{currency(selected.valor)}</dd>
            <dt>Ubicación</dt><dd>{selected.aula || selected.ubicacion || selected.sitio || "—"}</dd>
            <dt>Responsable</dt><dd>{selected.responsable || selected.codigoProfesor || "—"}</dd>
            <dt>Estado</dt><dd>{selected.estado}</dd>
            <dt>Observaciones</dt><dd>{selected.observaciones || "—"}</dd>
            <dt>Origen</dt><dd>{selected.hoja}</dd>
          </dl>
          <div className="drawer-actions">
            <button className="btn" onClick={() => editItem(selected)}>Editar</button>
            <button className="btn danger" onClick={() => deleteItem(selected)}>Eliminar</button>
          </div>
        </div>
      )}
    </div>
  );
}

function Kpi({label, value, icon, danger, warn}) {
  return <div className={"kpi " + (danger ? "danger-bg" : warn ? "warn-bg" : "")}><span>{icon}</span><div><small>{label}</small><strong>{value}</strong></div></div>
}

function Quality({label, value}) {
  return <div className="quality"><span>{label}</span><strong>{value}</strong></div>
}

function ArticleForm({ form, setForm, saveForm, cancel, handlePhoto, profesores, espacios }) {
  const estados = ["Alta", "Operativo", "Pendiente revisión", "Averiado", "Baja", "Prestado"];
  return (
    <section className="card form-card">
      <h2>{form.id?.startsWith("local") ? "Nuevo artículo" : "Editar artículo"}</h2>
      <form onSubmit={saveForm} className="form-grid">
        <label>Código<input value={form.codigo} onChange={e => setForm({...form, codigo:e.target.value})}/></label>
        <label>Descripción<input value={form.descripcion} onChange={e => setForm({...form, descripcion:e.target.value})}/></label>
        <label>Cantidad<input type="number" value={form.cantidad} onChange={e => setForm({...form, cantidad:e.target.value})}/></label>
        <label>Precio aproximado<input type="number" step="0.01" value={form.precio} onChange={e => setForm({...form, precio:e.target.value})}/></label>
        <label>Aula<input list="espacios" value={form.aula} onChange={e => setForm({...form, aula:e.target.value})}/></label>
        <label>Ubicación<input value={form.ubicacion} onChange={e => setForm({...form, ubicacion:e.target.value})}/></label>
        <label>Sitio<input value={form.sitio} onChange={e => setForm({...form, sitio:e.target.value})}/></label>
        <label>Responsable<input list="profesores" value={form.responsable} onChange={e => setForm({...form, responsable:e.target.value})}/></label>
        <label>Estado<select value={form.estado} onChange={e => setForm({...form, estado:e.target.value})}>{estados.map(e => <option key={e}>{e}</option>)}</select></label>
        <label>Tipo<input value={form.tipo || ""} onChange={e => setForm({...form, tipo:e.target.value})}/></label>
        <label className="wide">Fotografía<input type="file" accept="image/*" onChange={handlePhoto}/></label>
        <label className="wide">Observaciones<textarea value={form.observaciones || ""} onChange={e => setForm({...form, observaciones:e.target.value})}/></label>
        <datalist id="profesores">{profesores.map(p => <option key={p.codigo} value={p.nombre}/>)}</datalist>
        <datalist id="espacios">{espacios.map((e, idx) => <option key={idx} value={e.descripcion}/>)}</datalist>
        <div className="wide form-actions"><button className="btn">Guardar</button><button type="button" className="btn secondary" onClick={cancel}>Cancelar</button></div>
      </form>
    </section>
  )
}

function AlertCard({title, data, editItem}) {
  return <div className="card"><h2>{title} <span className="count">{data.length}</span></h2><div className="alert-list">{data.slice(0,60).map(i => <div className="alert-row" key={i.id}><div><strong>{i.codigo}</strong> · {i.descripcion}<br/><span>{i.aula || i.ubicacion || i.sitio || "Sin ubicación"} · {i.responsable || i.codigoProfesor || "Sin responsable"}</span></div><button className="small" onClick={() => editItem(i)}>Editar</button></div>)}{data.length > 60 && <p className="hint">Mostrando los primeros 60 registros.</p>}</div></div>
}

createRoot(document.getElementById("root")).render(<App />);
