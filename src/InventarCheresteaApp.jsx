import React, { useEffect, useMemo, useState } from "react";
import * as XLSX from "xlsx";
import { jsPDF } from "jspdf";

const STORAGE_KEY = "inventar_cherestea_lists_v1";

const PREDEFINED_ARTICOLE = [
    "Cherestea CT",
    "Cherestea ND",
    "Astereala CT",
    "Astereala ND",
    "Grinzi/Capriori",
    "Rigle",
    "Sipca",
    "Resturi lemn",
    "Capete 1m",
    "Ostrete",
    "Lambriu",
    "Lemn de foc DT",
    "Lemn de foc",
    "Busteni de lucru",
];

const PREDEFINED_SPECII = ["", "Brad", "Molid", "Stejar", "Fag", "Cires", "Tei", "Plop"];

// ---------- helpers ----------
function toNumber(v) {
    const n = Number(String(v ?? "").replace(",", "."));
    return Number.isFinite(n) ? n : 0;
}
function safeUUID() {
    return globalThis.crypto && globalThis.crypto.randomUUID
        ? globalThis.crypto.randomUUID()
        : `${Date.now()}-${Math.random().toString(36).slice(2, 9)}`;
}
function nowIso() {
    return new Date().toISOString();
}
function sanitizeName(name) {
    const cleaned = String(name || "").replace(/[^a-zA-Z0-9-_ ]/g, "").trim();
    return cleaned.split(" ").filter(Boolean).join("_");
}
function calcVolumeM3(item) {
    const L = toNumber(item.lungime); // m
    const W = toNumber(item.latime); // cm
    const T = toNumber(item.grosime); // cm
    const pcs = toNumber(item.bucati);
    return L * (W / 100) * (T / 100) * pcs;
}
function calcValoareLei(item) {
    return calcVolumeM3(item) * toNumber(item.pretMc);
}
function formatM3(v) {
    return Number(v || 0).toLocaleString("ro-RO", { minimumFractionDigits: 3, maximumFractionDigits: 3 });
}
function formatLei(v) {
    return Number(v || 0).toLocaleString("ro-RO", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
function formatNr(v) {
    return Number(v || 0).toLocaleString("ro-RO");
}
function shortDate(iso) {
    try { return new Date(iso).toLocaleString("ro-RO"); } catch { return ""; }
}
function listTotals(list, search = "") {
    const q = (search || "").trim().toLowerCase();
    const items = (list?.items || []).filter((it) => {
        if (!q) return true;
        return `${it.articol || ""} ${it.specie || ""} ${it.lungime || ""} ${it.latime || ""} ${it.grosime || ""}`
            .toLowerCase()
            .includes(q);
    });
    const totalBuc = items.reduce((s, it) => s + toNumber(it.bucati), 0);
    const totalM3 = items.reduce((s, it) => s + calcVolumeM3(it), 0);
    const totalLei = items.reduce((s, it) => s + calcValoareLei(it), 0);
    return { items, totalBuc, totalM3, totalLei };
}

// ---------- small modal ----------
function Modal({ open, title, children, onClose }) {
    if (!open) return null;
    return (
        <div style={ui.modalWrap}>
            <div style={ui.modalBackdrop} onClick={onClose} />
            <div style={ui.modalCard}>
                <div style={ui.modalHeader}>
                    <div style={{ fontWeight: 700 }}>{title}</div>
                    <button style={ui.iconBtn} onClick={onClose} aria-label="Close">✕</button>
                </div>
                <div style={ui.modalBody}>{children}</div>
            </div>
        </div>
    );
}

// ---------- main ----------
export default function InventarCheresteaApp() {
    const [view, setView] = useState("home"); // home | edit
    const [lists, setLists] = useState([]);
    const [activeListId, setActiveListId] = useState(null);

    const [search, setSearch] = useState("");
    const [editingItemId, setEditingItemId] = useState(null);

    const [form, setForm] = useState({
        articol: "",
        specie: "",
        lungime: "",
        latime: "",
        grosime: "",
        bucati: "",
        pretMc: "",
    });

    // modals
    const [newListOpen, setNewListOpen] = useState(false);
    const [newListName, setNewListName] = useState("");

    const [renameOpen, setRenameOpen] = useState(false);
    const [renameId, setRenameId] = useState(null);
    const [renameValue, setRenameValue] = useState("");

    // load/save
    useEffect(() => {
        try {
            const raw = localStorage.getItem(STORAGE_KEY);
            if (!raw) return;
            const parsed = JSON.parse(raw);
            setLists(Array.isArray(parsed?.lists) ? parsed.lists : []);
            if (parsed?.lastOpenListId) setActiveListId(parsed.lastOpenListId);
            if (parsed?.lastView) setView(parsed.lastView);
        } catch { }
    }, []);

    useEffect(() => {
        localStorage.setItem(STORAGE_KEY, JSON.stringify({ lists, lastOpenListId: activeListId, lastView: view }));
    }, [lists, activeListId, view]);

    const activeList = useMemo(() => lists.find((l) => l.id === activeListId) || null, [lists, activeListId]);

    const filtered = useMemo(() => {
        if (!activeList) return { items: [], totalBuc: 0, totalM3: 0, totalLei: 0 };
        return listTotals(activeList, search);
    }, [activeList, search]);

    const resetForm = () => {
        setEditingItemId(null);
        setForm({ articol: "", specie: "", lungime: "", latime: "", grosime: "", bucati: "", pretMc: "" });
    };

    // lists
    const createNewList = (name) => {
        const trimmed = String(name || "").trim();
        if (!trimmed) return;
        const newList = { id: safeUUID(), name: trimmed, status: "draft", createdAt: nowIso(), updatedAt: nowIso(), items: [] };
        setLists((prev) => [newList, ...prev]);
        setActiveListId(newList.id);
        setView("edit");
        setSearch("");
        resetForm();
    };

    const openList = (id) => {
        setActiveListId(id);
        setView("edit");
        setSearch("");
        resetForm();
    };

    const deleteList = (id) => {
        if (!confirm("Ștergi lista? (nu se poate recupera)")) return;
        setLists((prev) => prev.filter((l) => l.id !== id));
        if (activeListId === id) { setActiveListId(null); setView("home"); }
    };

    const openRename = (id) => {
        const l = lists.find((x) => x.id === id);
        if (!l) return;
        setRenameId(id);
        setRenameValue(l.name);
        setRenameOpen(true);
    };

    const renameList = () => {
        const name = String(renameValue || "").trim();
        if (!renameId || !name) return;
        setLists((prev) => prev.map((x) => (x.id === renameId ? { ...x, name, updatedAt: nowIso() } : x)));
        setRenameOpen(false);
        setRenameId(null);
        setRenameValue("");
    };

    const saveListDraft = () => {
        if (!activeListId) return;
        setLists((prev) => prev.map((l) => (l.id === activeListId ? { ...l, status: "draft", updatedAt: nowIso() } : l)));
    };

    const finalizeListAndBack = () => {
        if (!activeListId) return;
        setLists((prev) => prev.map((l) => (l.id === activeListId ? { ...l, status: "final", updatedAt: nowIso() } : l)));
        resetForm();
        setView("home");
        setSearch("");
    };

    // items
    const startEdit = (it) => {
        setEditingItemId(it.id);
        setForm({
            articol: it.articol || "",
            specie: it.specie || "",
            lungime: String(it.lungime ?? ""),
            latime: String(it.latime ?? ""),
            grosime: String(it.grosime ?? ""),
            bucati: String(it.bucati ?? ""),
            pretMc: String(it.pretMc ?? ""),
        });
        window.scrollTo({ top: 0, behavior: "smooth" });
    };

    const upsertItem = () => {
        if (!activeListId) return;
        const articol = String(form.articol || "").trim();
        if (!articol) { alert("Selectează Articol."); return; }

        const payload = {
            articol,
            specie: String(form.specie || "").trim(),
            lungime: toNumber(form.lungime),
            latime: toNumber(form.latime),
            grosime: toNumber(form.grosime),
            bucati: toNumber(form.bucati),
            pretMc: toNumber(form.pretMc),
            updatedAt: nowIso(),
        };

        setLists((prev) =>
            prev.map((l) => {
                if (l.id !== activeListId) return l;
                if (editingItemId) {
                    const newItems = (l.items || []).map((it) => (it.id === editingItemId ? { ...it, ...payload } : it));
                    return { ...l, items: newItems, updatedAt: nowIso() };
                }
                const newItem = { id: safeUUID(), createdAt: nowIso(), ...payload };
                return { ...l, items: [newItem, ...(l.items || [])], updatedAt: nowIso() };
            })
        );
        resetForm();
    };

    const removeItem = (id) => {
        if (!activeListId) return;
        setLists((prev) =>
            prev.map((l) =>
                l.id === activeListId ? { ...l, items: (l.items || []).filter((x) => x.id !== id), updatedAt: nowIso() } : l
            )
        );
        if (editingItemId === id) resetForm();
    };

    // exports
    const exportExcel = () => {
        if (!activeList) return;

        const rows = filtered.items.map((it, idx) => ({
            Nr: idx + 1,
            Articol: it.articol,
            Specie: it.specie || "",
            "Lungime (m)": toNumber(it.lungime),
            "Latime (cm)": toNumber(it.latime),
            "Grosime (cm)": toNumber(it.grosime),
            "Nr. bucati": toNumber(it.bucati),
            "Pret / m3 (lei)": Number(toNumber(it.pretMc).toFixed(2)),
            "Volum (m3)": Number(calcVolumeM3(it).toFixed(3)),
            "Valoare (lei)": Number(calcValoareLei(it).toFixed(2)),
        }));

        rows.push({
            Nr: "",
            Articol: "TOTAL",
            Specie: "",
            "Lungime (m)": "",
            "Latime (cm)": "",
            "Grosime (cm)": "",
            "Nr. bucati": filtered.totalBuc,
            "Pret / m3 (lei)": "",
            "Volum (m3)": Number(filtered.totalM3.toFixed(3)),
            "Valoare (lei)": Number(filtered.totalLei.toFixed(2)),
        });

        const ws = XLSX.utils.json_to_sheet(rows);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Inventar");
        const safeName = sanitizeName(activeList.name);
        XLSX.writeFile(wb, `inventar_${safeName}_${new Date().toISOString().slice(0, 10)}.xlsx`);
    };

    const drawPdfHeader = (doc, y) => {
        doc.setFontSize(8);
        doc.text("Articol / Specie", 10, y);
        doc.text("L(m)", 92, y);
        doc.text("l(cm)", 110, y);
        doc.text("g(cm)", 128, y);
        doc.text("Buc", 144, y);
        doc.text("m3", 158, y);
        doc.text("Pret", 172, y);
        doc.text("Val", 198, y, { align: "right" });
        y += 2;
        doc.line(10, y, 200, y);
        y += 5;
        return y;
    };

    const exportPdf = () => {
        if (!activeList) return;
        const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
        let y = 12;

        doc.setFontSize(14);
        doc.text(`Inventar: ${activeList.name}`, 10, y);
        y += 7;

        doc.setFontSize(9);
        doc.text(`Status: ${activeList.status === "final" ? "Finalizat" : "Draft"}`, 10, y);
        doc.text(`Data export: ${new Date().toLocaleString("ro-RO")}`, 120, y);
        y += 7;

        y = drawPdfHeader(doc, y);

        filtered.items.forEach((it) => {
            if (y > 280) {
                doc.addPage();
                y = 12;
                y = drawPdfHeader(doc, y);
            }
            const den = `${it.articol}${it.specie ? " / " + it.specie : ""}`;
            doc.setFontSize(8);
            doc.text(String(den).slice(0, 26), 10, y);

            doc.text(String(toNumber(it.lungime)), 96, y, { align: "right" });
            doc.text(String(toNumber(it.latime)), 114, y, { align: "right" });
            doc.text(String(toNumber(it.grosime)), 132, y, { align: "right" });
            doc.text(String(toNumber(it.bucati)), 150, y, { align: "right" });
            doc.text(calcVolumeM3(it).toFixed(3), 166, y, { align: "right" });
            doc.text(toNumber(it.pretMc).toFixed(0), 184, y, { align: "right" });
            doc.text(calcValoareLei(it).toFixed(2), 200, y, { align: "right" });
            y += 5;
        });

        y += 2;
        doc.line(10, y, 200, y);
        y += 6;

        doc.setFontSize(10);
        doc.text(`Total bucăți: ${formatNr(filtered.totalBuc)}`, 10, y);
        doc.text(`Total volum: ${formatM3(filtered.totalM3)} m³`, 78, y);
        doc.text(`Total valoare: ${formatLei(filtered.totalLei)} lei`, 140, y);

        const safeName = sanitizeName(activeList.name);
        doc.save(`inventar_${safeName}_${new Date().toISOString().slice(0, 10)}.pdf`);
    };

    // ---------- UI ----------
    const Status = ({ status }) => (
        <span style={{ ...ui.pill, ...(status === "final" ? ui.pillFinal : ui.pillDraft) }}>
            {status === "final" ? "Finalizat" : "Draft"}
        </span>
    );

    if (view === "home") {
        return (
            <div style={ui.page}>
                <div style={ui.topbar}>
                    <div style={ui.topbarInner}>
                        <div style={ui.brand}>
                            📋 <b>Liste inventar</b>
                        </div>
                        <button style={ui.btnPrimary} onClick={() => { setNewListName(""); setNewListOpen(true); }}>
                            + Listă nouă
                        </button>
                    </div>
                </div>

                <div style={ui.container}>
                    {lists.length === 0 ? (
                        <div style={ui.empty}>
                            Nu ai încă liste. Apasă <b>„Listă nouă”</b>.
                        </div>
                    ) : (
                        <div style={ui.grid2}>
                            {lists.map((l) => {
                                const t = listTotals(l);
                                return (
                                    <div key={l.id} style={ui.card}>
                                        <div style={ui.rowBetween}>
                                            <div style={{ minWidth: 0 }}>
                                                <div style={ui.rowGap}>
                                                    <div style={ui.h3} title={l.name}>{l.name}</div>
                                                    <Status status={l.status} />
                                                </div>
                                                <div style={ui.meta}>
                                                    Creat: {shortDate(l.createdAt)} • Update: {shortDate(l.updatedAt)}
                                                </div>
                                            </div>
                                        </div>

                                        <div style={ui.statsRow}>
                                            <div style={ui.statBox}><div style={ui.statLabel}>Buc</div><div style={ui.statValue}>{formatNr(t.totalBuc)}</div></div>
                                            <div style={ui.statBox}><div style={ui.statLabel}>m³</div><div style={ui.statValue}>{formatM3(t.totalM3)}</div></div>
                                            <div style={ui.statBox}><div style={ui.statLabel}>Lei</div><div style={ui.statValue}>{formatLei(t.totalLei)}</div></div>
                                        </div>

                                        <div style={ui.rowBetween}>
                                            <button style={ui.btn} onClick={() => openList(l.id)}>Deschide</button>
                                            <div style={ui.rowGap}>
                                                <button style={ui.btnSmall} onClick={() => openRename(l.id)}>Redenumire</button>
                                                <button style={ui.btnDanger} onClick={() => deleteList(l.id)}>Șterge</button>
                                            </div>
                                        </div>
                                    </div>
                                );
                            })}
                        </div>
                    )}
                </div>

                <Modal open={newListOpen} title="Listă nouă" onClose={() => setNewListOpen(false)}>
                    <div style={{ display: "grid", gap: 10 }}>
                        <div>
                            <div style={ui.label}>Denumire listă</div>
                            <input style={ui.input} value={newListName} onChange={(e) => setNewListName(e.target.value)} placeholder="ex: Inventar depozit 26.02" />
                        </div>
                        <div style={ui.rowGap}>
                            <button style={ui.btnPrimary} onClick={() => { createNewList(newListName); setNewListOpen(false); }}>Creează</button>
                            <button style={ui.btn} onClick={() => setNewListOpen(false)}>Anulează</button>
                        </div>
                    </div>
                </Modal>

                <Modal open={renameOpen} title="Redenumire listă" onClose={() => setRenameOpen(false)}>
                    <div style={{ display: "grid", gap: 10 }}>
                        <div>
                            <div style={ui.label}>Nume</div>
                            <input style={ui.input} value={renameValue} onChange={(e) => setRenameValue(e.target.value)} />
                        </div>
                        <div style={ui.rowGap}>
                            <button style={ui.btnPrimary} onClick={renameList}>Salvează</button>
                            <button style={ui.btn} onClick={() => setRenameOpen(false)}>Anulează</button>
                        </div>
                    </div>
                </Modal>
            </div>
        );
    }

    // EDIT view
    if (!activeList) {
        return (
            <div style={ui.page}>
                <div style={ui.container}>
                    <div style={ui.card}>
                        <div style={ui.h2}>Nu e selectată nicio listă.</div>
                        <button style={ui.btnPrimary} onClick={() => setView("home")}>Înapoi</button>
                    </div>
                </div>
            </div>
        );
    }

    return (
        <div style={ui.page}>
            <div style={ui.topbar}>
                <div style={ui.topbarInner}>
                    <button style={ui.btn} onClick={() => { setView("home"); resetForm(); setSearch(""); }}>← Liste</button>
                    <div style={{ minWidth: 0 }}>
                        <div style={ui.rowGap}>
                            <div style={{ ...ui.h3, maxWidth: "44vw" }} title={activeList.name}>{activeList.name}</div>
                            <Status status={activeList.status} />
                        </div>
                        <div style={ui.meta}>Update: {shortDate(activeList.updatedAt)}</div>
                    </div>
                    <div style={{ marginLeft: "auto", display: "flex", gap: 8, flexWrap: "wrap" }}>
                        <button style={ui.btn} onClick={saveListDraft}>Salvează</button>
                        <button style={ui.btnPrimary} onClick={finalizeListAndBack}>Finalizează</button>
                        <button style={ui.btn} onClick={exportExcel}>Excel</button>
                        <button style={ui.btn} onClick={exportPdf}>PDF</button>
                    </div>
                </div>
            </div>

            <div style={ui.container}>
                <div style={ui.gridEdit}>
                    {/* Form */}
                    <div style={ui.card}>
                        <div style={ui.h2}>{editingItemId ? "Editare articol" : "Adăugare articol"}</div>

                        <div style={ui.formGrid}>
                            <div style={{ gridColumn: "span 2" }}>
                                <div style={ui.label}>Articol</div>
                                <select style={ui.input} value={form.articol} onChange={(e) => setForm((f) => ({ ...f, articol: e.target.value }))}>
                                    <option value="">-- Selectează articol --</option>
                                    {PREDEFINED_ARTICOLE.map((a) => <option key={a} value={a}>{a}</option>)}
                                </select>
                            </div>

                            <div style={{ gridColumn: "span 2" }}>
                                <div style={ui.label}>Specie (opțional)</div>
                                <select style={ui.input} value={form.specie} onChange={(e) => setForm((f) => ({ ...f, specie: e.target.value }))}>
                                    {PREDEFINED_SPECII.map((s) => <option key={s || "(none)"} value={s}>{s || "—"}</option>)}
                                </select>
                            </div>
                            <div>
                                <div style={ui.label}>Lățime (cm)</div>
                                <input style={ui.input} inputMode="decimal" value={form.latime} onChange={(e) => setForm((f) => ({ ...f, latime: e.target.value }))} />
                            </div>
                            <div>
                                <div style={ui.label}>Grosime (cm)</div>
                                <input style={ui.input} inputMode="decimal" value={form.grosime} onChange={(e) => setForm((f) => ({ ...f, grosime: e.target.value }))} />
                            </div>
                            <div>
                                <div style={ui.label}>Lungime (m)</div>
                                <input style={ui.input} inputMode="decimal" value={form.lungime} onChange={(e) => setForm((f) => ({ ...f, lungime: e.target.value }))} />
                            </div>
                            <div>
                                <div style={ui.label}>Nr. bucăți</div>
                                <input style={ui.input} inputMode="numeric" value={form.bucati} onChange={(e) => setForm((f) => ({ ...f, bucati: e.target.value }))} />
                            </div>
                            <div style={{ gridColumn: "span 2" }}>
                                <div style={ui.label}>Preț / m³ (lei)</div>
                                <input style={ui.input} inputMode="decimal" value={form.pretMc} onChange={(e) => setForm((f) => ({ ...f, pretMc: e.target.value }))} />
                            </div>
                        </div>

                        <div style={ui.rowGap}>
                            <button style={ui.btnPrimary} onClick={upsertItem}>
                                {editingItemId ? "Salvează modificări" : "Adaugă în stoc"}
                            </button>
                            {editingItemId ? <button style={ui.btn} onClick={resetForm}>Anulează</button> : null}
                        </div>

                        <div style={ui.note}>
                            <b>Unități:</b> Lungime=m • Lățime/Grosime=cm • Volum=m³
                        </div>
                    </div>

                    {/* List */}
                    <div style={ui.card}>
                        <div style={ui.rowBetween}>
                            <div style={ui.h2}>Articole</div>
                            <input
                                style={{ ...ui.input, maxWidth: 260 }}
                                placeholder="Caută..."
                                value={search}
                                onChange={(e) => setSearch(e.target.value)}
                            />
                        </div>

                        <div style={ui.statsRow}>
                            <div style={ui.statBox}><div style={ui.statLabel}>Buc</div><div style={ui.statValue}>{formatNr(filtered.totalBuc)}</div></div>
                            <div style={ui.statBox}><div style={ui.statLabel}>m³</div><div style={ui.statValue}>{formatM3(filtered.totalM3)}</div></div>
                            <div style={ui.statBox}><div style={ui.statLabel}>Lei</div><div style={ui.statValue}>{formatLei(filtered.totalLei)}</div></div>
                        </div>

                        {filtered.items.length === 0 ? (
                            <div style={ui.empty}>Nu există articole (pentru filtrul curent).</div>
                        ) : (
                            <div style={{ display: "grid", gap: 10 }}>
                                {filtered.items.map((it) => {
                                    const volum = calcVolumeM3(it);
                                    const valoare = calcValoareLei(it);
                                    return (
                                        <div key={it.id} style={ui.item}>
                                            <div style={{ minWidth: 0, flex: 1 }}>
                                                <div style={ui.rowGap}>
                                                    <div style={{ ...ui.itemTitle, minWidth: 0 }} title={it.articol}>{it.articol}</div>
                                                    {it.specie ? <span style={ui.tag}>{it.specie}</span> : null}
                                                </div>
                                                <div style={ui.meta}>{it.lungime} m × {it.latime} cm × {it.grosime} cm • {it.bucati} buc</div>

                                                <div style={ui.itemGrid}>
                                                    <div style={ui.itemBox}><div style={ui.statLabel}>Volum</div><div style={ui.statValue}>{formatM3(volum)} m³</div></div>
                                                    <div style={ui.itemBox}><div style={ui.statLabel}>Preț/m³</div><div style={ui.statValue}>{formatLei(it.pretMc)} lei</div></div>
                                                    <div style={ui.itemBox}><div style={ui.statLabel}>Valoare</div><div style={ui.statValue}>{formatLei(valoare)} lei</div></div>
                                                </div>
                                            </div>

                                            <div style={{ display: "flex", gap: 8 }}>
                                                <button style={ui.btnSmall} onClick={() => startEdit(it)}>Editează</button>
                                                <button style={ui.btnDanger} onClick={() => removeItem(it.id)}>Șterge</button>
                                            </div>
                                        </div>
                                    );
                                })}
                            </div>
                        )}
                    </div>
                </div>

                {/* mobile action bar */}
                <div style={ui.bottomBar}>
                    <button style={{ ...ui.btnPrimary, flex: 1 }} onClick={upsertItem}>
                        {editingItemId ? "Salvează" : "Adaugă"}
                    </button>
                    {editingItemId ? <button style={ui.btn} onClick={resetForm}>✕</button> : null}
                    <button style={ui.btn} onClick={saveListDraft}>💾</button>
                    <button style={ui.btnPrimary} onClick={finalizeListAndBack}>✓</button>
                </div>
            </div>
        </div>
    );
}

// ---------- styles ----------
const ui = {
    page: { minHeight: "100vh", background: "#f3f4f6" },
    topbar: { position: "sticky", top: 0, zIndex: 20, background: "rgba(255,255,255,0.9)", backdropFilter: "blur(8px)", borderBottom: "1px solid #e5e7eb" },
    topbarInner: { maxWidth: 1100, margin: "0 auto", padding: "10px 12px", display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" },
    brand: { display: "flex", alignItems: "center", gap: 8, fontSize: 16 },
    container: { maxWidth: 1100, margin: "0 auto", padding: 12 },
    grid2: { display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(320px, 1fr))", gap: 12 },
    gridEdit: { display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(340px, 1fr))", gap: 12, paddingBottom: 72 },
    card: { background: "#fff", borderRadius: 16, padding: 12, boxShadow: "0 1px 4px rgba(0,0,0,0.08)" },
    h2: { fontSize: 18, fontWeight: 800, marginBottom: 10 },
    h3: { fontSize: 16, fontWeight: 800, maxWidth: "100%", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" },
    meta: { fontSize: 12, color: "#6b7280", marginTop: 4 },
    label: { fontSize: 12, color: "#374151", marginBottom: 4, fontWeight: 700 },
    input: { width: "100%", padding: "10px 10px", borderRadius: 10, border: "1px solid #d1d5db", fontSize: 14, boxSizing: "border-box" },
    btn: { padding: "10px 12px", borderRadius: 12, border: "1px solid #d1d5db", background: "#fff", cursor: "pointer" },
    btnPrimary: { padding: "10px 12px", borderRadius: 12, border: "1px solid #2563eb", background: "#2563eb", color: "#fff", cursor: "pointer", fontWeight: 700 },
    btnDanger: { padding: "10px 12px", borderRadius: 12, border: "1px solid #dc2626", background: "#dc2626", color: "#fff", cursor: "pointer", fontWeight: 700 },
    btnSmall: { padding: "8px 10px", borderRadius: 10, border: "1px solid #d1d5db", background: "#fff", cursor: "pointer" },
    rowBetween: { display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, flexWrap: "wrap" },
    rowGap: { display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" },
    statsRow: { display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: 8, margin: "10px 0" },
    statBox: { background: "#f8fafc", borderRadius: 12, padding: 10, textAlign: "center" },
    statLabel: { fontSize: 11, color: "#6b7280" },
    statValue: { fontSize: 14, fontWeight: 800 },
    empty: { border: "1px dashed #cbd5e1", borderRadius: 14, padding: 16, textAlign: "center", color: "#64748b", background: "#fff" },
    pill: { padding: "3px 10px", borderRadius: 999, fontSize: 12, fontWeight: 800 },
    pillDraft: { background: "#f1f5f9", color: "#334155" },
    pillFinal: { background: "#dcfce7", color: "#166534" },
    formGrid: { display: "grid", gridTemplateColumns: "repeat(2, minmax(0, 1fr))", gap: 10 },
    note: { marginTop: 10, padding: 10, borderRadius: 12, background: "#f8fafc", color: "#334155", fontSize: 13 },
    item: { display: "flex", gap: 10, alignItems: "flex-start", border: "1px solid #e5e7eb", borderRadius: 14, padding: 12, background: "#fff" },
    itemTitle: { fontSize: 14, fontWeight: 900, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" },
    tag: { fontSize: 12, background: "#f1f5f9", padding: "2px 8px", borderRadius: 999, color: "#334155", fontWeight: 700 },
    itemGrid: { display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: 8, marginTop: 8 },
    itemBox: { background: "#f8fafc", borderRadius: 12, padding: 8 },
    bottomBar: {
        position: "fixed",
        left: 12,
        right: 12,
        bottom: 12,
        display: "flex",
        gap: 8,
        padding: 10,
        borderRadius: 18,
        background: "rgba(255,255,255,0.92)",
        backdropFilter: "blur(8px)",
        border: "1px solid #e5e7eb",
        boxShadow: "0 8px 24px rgba(0,0,0,0.10)",
        maxWidth: 1100,
        margin: "0 auto",
    },
    // modal
    modalWrap: { position: "fixed", inset: 0, zIndex: 50 },
    modalBackdrop: { position: "absolute", inset: 0, background: "rgba(0,0,0,0.4)" },
    modalCard: { position: "absolute", left: "50%", top: "50%", transform: "translate(-50%,-50%)", width: "92vw", maxWidth: 420, background: "#fff", borderRadius: 16, boxShadow: "0 18px 40px rgba(0,0,0,0.2)" },
    modalHeader: { display: "flex", justifyContent: "space-between", alignItems: "center", padding: 12, borderBottom: "1px solid #e5e7eb" },
    modalBody: { padding: 12 },
    iconBtn: { width: 36, height: 36, borderRadius: 10, border: "1px solid #e5e7eb", background: "#fff", cursor: "pointer" },
};