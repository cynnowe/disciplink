"use client";

import { useState, useMemo, Fragment } from "react";
import { UploadCloud, Link as LinkIcon, Filter, ChevronDown, ChevronUp, Printer, CheckCircle, Search, ArrowUpDown } from "lucide-react";
import { parseExcelFile, filterRecords, ParsedData, StudentStats } from "@/lib/parser";
import { format } from "date-fns";

/* ─── helpers ──────────────────────────────────────────────────────────────── */

function buildListHtml(
  stats: StudentStats[],
  categories: string[],
  categoryTotals: { category: string, total: number }[],
  selectedNiveau: string,
  selectedClasse: string,
  selectedCategory: string | null
): string {
  const niveauLabel = selectedNiveau === "Toutes" ? "Tous les niveaux" : `Niveau ${selectedNiveau}`;
  const classeLabel = selectedClasse === "Toutes" ? "Toutes les classes" : selectedClasse;
  const filterText = selectedCategory ? ` &nbsp;·&nbsp; Catégorie ciblée : ${selectedCategory}` : "";

  const summaryBoxes = categoryTotals.map(item => `
    <div class="summary-box">
      <div class="summary-label">${item.category}</div>
      <div class="summary-val">${item.total}</div>
    </div>
  `).join("");

  const catHeaders = categories.map(c => `<th class="center wrap-header" title="${c}">${c}</th>`).join("");
  
  const rows = stats.map(s => {
    const catCells = categories.map(c => `<td class="center">${s.counts[c] || 0}</td>`).join("");
    return `
      <tr>
        <td>${s.nom}</td>
        <td>Niveau ${s.niveau}</td>
        <td>${s.classe}</td>
        ${catCells}
        <td class="center bold ${s.total > 0 ? "highlight" : ""}">${s.total}</td>
      </tr>`;
  }).join("");

  return `<!DOCTYPE html>
<html lang="fr">
<head>
  <meta charset="UTF-8"/>
  <title>Rapport Disciplinaire – ${niveauLabel} · ${classeLabel}</title>
  <style>
    @page { size: A4 landscape; margin: 1.5cm; }
    body { font-family: Arial, sans-serif; font-size: 11px; color: #1e293b; }
    h1 { font-size: 18px; margin: 0 0 4px; }
    .meta { color: #64748b; font-size: 11px; margin-bottom: 20px; }
    
    .summary-container { display: flex; flex-wrap: wrap; gap: 12px; margin-bottom: 24px; }
    .summary-box { border: 1px solid #e2e8f0; padding: 10px 14px; border-radius: 8px; background: #f8fafc; min-width: 100px; }
    .summary-label { font-size: 9px; text-transform: uppercase; color: #64748b; margin-bottom: 6px; letter-spacing: 0.05em; font-weight: bold; }
    .summary-val { font-size: 18px; font-weight: 900; color: #e11d48; }

    table { width: 100%; border-collapse: collapse; margin-bottom: 16px; table-layout: fixed; }
    th { background: #f1f5f9; text-align: left; padding: 8px 4px; font-size: 8px; text-transform: uppercase; letter-spacing: .03em; color: #475569; border-bottom: 2px solid #cbd5e1; vertical-align: bottom; }
    th:first-child { width: 120px; }
    th:nth-child(2), th:nth-child(3) { width: 60px; }
    th:last-child { width: 50px; }
    .wrap-header { white-space: normal; word-wrap: break-word; hyphens: auto; text-align: center; }
    td { padding: 8px 4px; border-bottom: 1px solid #f1f5f9; font-size: 10px; word-wrap: break-word; }
    tr:nth-child(even) td { background-color: #fafaf9; }
    .center { text-align: center; }
    .bold { font-weight: bold; }
    .highlight { color: #e11d48; }
    .footer-summary { font-size: 10px; color: #64748b; font-weight: bold; }
  </style>
</head>
<body>
  <h1>Analyse Disciplinaire</h1>
  <p class="meta">${niveauLabel} &nbsp;·&nbsp; ${classeLabel}${filterText} &nbsp;·&nbsp; Imprimé le ${format(new Date(), "dd/MM/yyyy à HH:mm")}</p>
  
  <div class="summary-container">
    ${summaryBoxes}
  </div>

  <table>
    <thead>
      <tr>
        <th>Élève</th><th>Niveau</th><th>Classe</th>
        ${catHeaders}
        <th class="center">Total</th>
      </tr>
    </thead>
    <tbody>${rows}</tbody>
  </table>
  <p class="footer-summary">${stats.length} élève(s) affiché(s) &nbsp;·&nbsp; ${stats.reduce((a, s) => a + s.total, 0)} fait(s) listé(s)</p>
</body>
</html>`;
}

function buildStudentHtml(student: StudentStats): string {
  const activeCategories = Object.entries(student.counts).filter(([_, val]) => val > 0);

  const rows = activeCategories.length > 0 
    ? activeCategories.map(([cat, val]) => `<tr><td>${cat}</td><td class="center bold">${val}</td></tr>`).join("")
    : `<tr><td colspan="2" class="center">Aucun fait disciplinaire enregistré.</td></tr>`;

  return `<!DOCTYPE html>
<html lang="fr">
<head>
  <meta charset="UTF-8"/>
  <title>Dossier – ${student.nom}</title>
  <style>
    @page { size: A4 portrait; margin: 1.5cm; }
    body { font-family: Arial, sans-serif; font-size: 12px; color: #1e293b; }
    h1 { font-size: 18px; margin: 0 0 4px; }
    .meta { color: #64748b; font-size: 11px; margin-bottom: 24px; }
    .counters { display: flex; gap: 24px; margin-bottom: 24px; }
    .counter { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 12px 24px; text-align: center; }
    .counter .label { font-size: 10px; text-transform: uppercase; letter-spacing: .07em; color: #94a3b8; }
    .counter .val { font-size: 24px; font-weight: bold; margin-top: 4px; color: #e11d48; }
    table { width: 100%; max-width: 600px; border-collapse: collapse; }
    th { background: #f1f5f9; text-align: left; padding: 10px 12px; font-size: 11px; text-transform: uppercase; letter-spacing: .05em; color: #475569; border-bottom: 2px solid #cbd5e1; }
    td { padding: 10px 12px; border-bottom: 1px solid #f1f5f9; vertical-align: middle; }
    tr:nth-child(even) td { background-color: #fafaf9; }
    .center { text-align: center; }
    .bold { font-weight: bold; }
  </style>
</head>
<body>
  <h1>${student.nom}</h1>
  <p class="meta">Classe : ${student.classe} &nbsp;·&nbsp; Niveau ${student.niveau} &nbsp;·&nbsp; Imprimé le ${format(new Date(), "dd/MM/yyyy à HH:mm")}</p>
  
  <div class="counters">
    <div class="counter">
      <div class="label">Total Faits Disciplinaires</div>
      <div class="val">${student.total}</div>
    </div>
  </div>

  <h2>Détail par catégorie</h2>
  <table>
    <thead><tr><th>Catégorie</th><th class="center">Nombre de fois</th></tr></thead>
    <tbody>${rows}</tbody>
  </table>
</body>
</html>`;
}

function printHtml(html: string) {
  const win = window.open("", "_blank");
  if (!win) return;
  win.document.write(html);
  win.document.close();
  win.focus();
  setTimeout(() => { win.print(); }, 400);
}

/* ─── component ────────────────────────────────────────────────────────────── */

export default function Dashboard() {
  const [data, setData] = useState<ParsedData | null>(null);
  const [loading, setLoading] = useState(false);
  const [expandedStudent, setExpandedStudent] = useState<string | null>(null);

  const [selectedNiveau, setSelectedNiveau] = useState<string>("Toutes");
  const [selectedClasse, setSelectedClasse] = useState<string>("Toutes");
  const [selectedCategory, setSelectedCategory] = useState<string | null>(null);
  const [searchQuery, setSearchQuery] = useState<string>("");
  const [sortBy, setSortBy] = useState<"nom" | "total" | "niveau" | "classe">("nom");
  const [sortOrder, setSortOrder] = useState<"asc" | "desc">("asc");

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    try {
      const parsedData = await parseExcelFile(file);
      setData(parsedData);
      setSelectedNiveau("Toutes");
      setSelectedClasse("Toutes");
      setSelectedCategory(null);
      setSearchQuery("");
      setExpandedStudent(null);
      setSortBy("nom");
      setSortOrder("asc");
    } catch (error) {
      console.error("Erreur lors de l'analyse du fichier :", error);
      alert("Une erreur s'est produite lors de la lecture du fichier Excel.");
    } finally {
      setLoading(false);
    }
  };

  const niveaux = useMemo(() => {
    if (!data) return [];
    const n = new Set(data.students.map(r => r.niveau));
    return Array.from(n).sort();
  }, [data]);

  const classes = useMemo(() => {
    if (!data) return [];
    let filtered = data.students;
    if (selectedNiveau !== "Toutes") {
      filtered = filtered.filter(r => r.niveau === selectedNiveau);
    }
    const c = new Set(filtered.map(r => r.classe));
    return Array.from(c).sort();
  }, [data, selectedNiveau]);

  const baseStudents = useMemo(() => {
    if (!data) return [];
    const filtered = filterRecords(data.students, {
      niveau: selectedNiveau === "Toutes" ? undefined : selectedNiveau,
      classe: selectedClasse === "Toutes" ? undefined : selectedClasse,
    });
    return filtered.sort((a, b) => a.lastName.localeCompare(b.lastName));
  }, [data, selectedNiveau, selectedClasse]);

  const categoryTotals = useMemo(() => {
    if (!data || baseStudents.length === 0) return null;
    const totals: Record<string, number> = {};
    data.categories.forEach(cat => totals[cat] = 0);
    
    baseStudents.forEach(student => {
      Object.entries(student.counts).forEach(([cat, val]) => {
        if (totals[cat] !== undefined) {
          totals[cat] += val;
        }
      });
    });
    
    const filteredTotals: { category: string, total: number }[] = [];
    data.categories.forEach(cat => {
      if (totals[cat] > 0) {
        filteredTotals.push({ category: cat, total: totals[cat] });
      }
    });
    return filteredTotals;
  }, [data, baseStudents]);

  const displayStudents = useMemo(() => {
    let filtered = baseStudents;
    if (selectedCategory) {
      filtered = filtered.filter(s => (s.counts[selectedCategory] || 0) > 0);
    }
    if (searchQuery.trim()) {
      const q = searchQuery.toLowerCase().trim();
      filtered = filtered.filter(s => s.nom.toLowerCase().includes(q));
    }
    
    const sorted = [...filtered];
    sorted.sort((a, b) => {
      if (sortBy === "nom") {
        const comp = a.lastName.localeCompare(b.lastName);
        return sortOrder === "asc" ? comp : -comp;
      } else if (sortBy === "total") {
        const aVal = selectedCategory ? (a.counts[selectedCategory] || 0) : a.total;
        const bVal = selectedCategory ? (b.counts[selectedCategory] || 0) : b.total;
        const comp = aVal - bVal;
        if (comp !== 0) {
          return sortOrder === "asc" ? comp : -comp;
        }
        return a.lastName.localeCompare(b.lastName);
      } else if (sortBy === "niveau") {
        const comp = a.niveau.localeCompare(b.niveau, undefined, { numeric: true });
        if (comp !== 0) {
          return sortOrder === "asc" ? comp : -comp;
        }
        return a.lastName.localeCompare(b.lastName);
      } else if (sortBy === "classe") {
        const comp = a.classe.localeCompare(b.classe, undefined, { numeric: true });
        if (comp !== 0) {
          return sortOrder === "asc" ? comp : -comp;
        }
        return a.lastName.localeCompare(b.lastName);
      }
      return 0;
    });
    return sorted;
  }, [baseStudents, selectedCategory, searchQuery, sortBy, sortOrder]);

  const handleSort = (field: "nom" | "total" | "niveau" | "classe") => {
    if (sortBy === field) {
      setSortOrder(sortOrder === "asc" ? "desc" : "asc");
    } else {
      setSortBy(field);
      setSortOrder(field === "total" ? "desc" : "asc");
    }
  };

  const handlePrintList = () => {
    if (!data) return;
    
    const printTotals: Record<string, number> = {};
    data.categories.forEach(cat => printTotals[cat] = 0);
    
    displayStudents.forEach(student => {
      Object.entries(student.counts).forEach(([cat, val]) => {
        if (printTotals[cat] !== undefined) {
          printTotals[cat] += val;
        }
      });
    });
    
    const filteredPrintTotals: { category: string, total: number }[] = [];
    data.categories.forEach(cat => {
      if (printTotals[cat] > 0) {
        filteredPrintTotals.push({ category: cat, total: printTotals[cat] });
      }
    });

    const html = buildListHtml(displayStudents, data.categories, filteredPrintTotals, selectedNiveau, selectedClasse, selectedCategory);
    printHtml(html);
  };

  const handlePrintStudent = (student: StudentStats, e: React.MouseEvent) => {
    e.stopPropagation();
    const html = buildStudentHtml(student);
    printHtml(html);
  };

  return (
    <div className="min-h-screen bg-slate-50 dark:bg-slate-900 text-slate-900 dark:text-slate-100 font-sans">
      <header className="bg-white dark:bg-slate-800 shadow-sm border-b border-slate-200 dark:border-slate-700 sticky top-0 z-10">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-4 flex items-center justify-between">
          <div className="flex items-center space-x-3">
            <div className="bg-rose-600 p-2 rounded-lg text-white shadow-md">
              <LinkIcon className="w-6 h-6" />
            </div>
            <h1 className="text-xl font-bold text-slate-900 dark:text-white tracking-tight">
              Discip-Link
            </h1>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8 space-y-8">

        {!data ? (
          <div className="flex flex-col items-center justify-center py-20 bg-white dark:bg-slate-800 rounded-2xl shadow-sm border border-slate-200 dark:border-slate-700 text-center px-4">
            <div className="w-20 h-20 bg-rose-50 dark:bg-rose-900/30 rounded-full flex items-center justify-center mb-6">
              <UploadCloud className="w-10 h-10 text-rose-600 dark:text-rose-400" />
            </div>
            <h2 className="text-2xl font-bold mb-2">Importez vos données</h2>
            <p className="text-slate-500 dark:text-slate-400 max-w-md mb-8">
              Sélectionnez le fichier Excel pour analyser les faits disciplinaires des élèves.
            </p>
            <label className="relative cursor-pointer bg-rose-600 hover:bg-rose-700 text-white font-semibold py-3 px-6 rounded-xl shadow-md transition-all duration-200 focus-within:ring-2 focus-within:ring-offset-2 focus-within:ring-rose-500">
              <span>{loading ? "Analyse en cours..." : "Choisir un fichier Excel"}</span>
              <input
                type="file"
                accept=".xlsx, .xls"
                className="sr-only"
                onChange={handleFileUpload}
                disabled={loading}
              />
            </label>
          </div>
        ) : (
          <>
            {/* Filters */}
            <div className="bg-white dark:bg-slate-800 rounded-2xl shadow-sm border border-slate-200 dark:border-slate-700 p-6">
              <div className="flex flex-col md:flex-row md:items-center justify-between mb-6 gap-4">
                <div className="flex items-center space-x-2">
                  <Filter className="w-5 h-5 text-rose-500" />
                  <h3 className="text-lg font-semibold">Filtres</h3>
                </div>
                
                <div className="flex flex-col md:flex-row gap-4 items-center w-full md:w-auto">
                  {/* Search Bar */}
                  <div className="flex items-center bg-slate-50 dark:bg-slate-900 border border-slate-300 dark:border-slate-600 rounded-lg px-3 py-2 w-full md:w-64 focus-within:ring-2 focus-within:ring-rose-500 transition-shadow">
                    <Search className="w-4 h-4 text-slate-400 mr-2" />
                    <input 
                      type="text" 
                      placeholder="Rechercher un élève..." 
                      className="bg-transparent border-none outline-none text-sm text-slate-900 dark:text-white w-full placeholder-slate-500"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                    />
                  </div>

                  <button
                    onClick={() => setData(null)}
                    className="text-sm font-medium text-slate-500 hover:text-slate-700 dark:hover:text-slate-300 transition-colors whitespace-nowrap"
                  >
                    Charger un autre fichier
                  </button>
                </div>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-6 mb-6">
                <div className="space-y-2">
                  <label className="text-sm font-medium text-slate-700 dark:text-slate-300">Niveau</label>
                  <select
                    className="w-full bg-slate-50 dark:bg-slate-900 border border-slate-300 dark:border-slate-600 text-slate-900 dark:text-white rounded-lg py-2.5 px-4 focus:ring-2 focus:ring-rose-500 transition-colors"
                    value={selectedNiveau}
                    onChange={(e) => { 
                      setSelectedNiveau(e.target.value); 
                      setSelectedClasse("Toutes"); 
                      setSelectedCategory(null);
                    }}
                  >
                    <option value="Toutes">Tous les niveaux</option>
                    {niveaux.map(n => <option key={n} value={n}>Niveau {n}</option>)}
                  </select>
                </div>

                <div className="space-y-2">
                  <label className="text-sm font-medium text-slate-700 dark:text-slate-300">Classe</label>
                  <select
                    className="w-full bg-slate-50 dark:bg-slate-900 border border-slate-300 dark:border-slate-600 text-slate-900 dark:text-white rounded-lg py-2.5 px-4 focus:ring-2 focus:ring-rose-500 transition-colors disabled:opacity-50"
                    value={selectedClasse}
                    onChange={(e) => {
                      setSelectedClasse(e.target.value);
                      setSelectedCategory(null);
                    }}
                    disabled={selectedNiveau === "Toutes"}
                  >
                    <option value="Toutes">Toutes les classes</option>
                    {classes.map(c => <option key={c} value={c}>{c}</option>)}
                  </select>
                </div>
              </div>
              
              {/* Category Summary / Clickable Filters */}
              {categoryTotals && categoryTotals.length > 0 && (
                <div className="pt-6 border-t border-slate-100 dark:border-slate-700">
                  <h4 className="text-sm font-semibold text-slate-600 dark:text-slate-300 mb-3">Aperçu pour la sélection (cliquez pour filtrer) :</h4>
                  <div className="flex flex-wrap gap-2">
                    {categoryTotals.map((item, idx) => {
                      const isSelected = selectedCategory === item.category;
                      return (
                        <button
                          key={idx}
                          onClick={() => setSelectedCategory(isSelected ? null : item.category)}
                          className={`inline-flex items-center space-x-2 border rounded-lg px-3 py-1.5 transition-all duration-200 cursor-pointer ${
                            isSelected 
                              ? 'bg-rose-600 text-white border-rose-600 shadow-md ring-2 ring-rose-300 ring-offset-1 dark:ring-offset-slate-800 scale-105'
                              : 'bg-rose-50 dark:bg-rose-900/20 hover:bg-rose-100 dark:hover:bg-rose-900/40 border-rose-200 dark:border-rose-800/50 text-slate-700 dark:text-slate-300'
                          }`}
                        >
                          <span className="text-xs font-medium">{item.category}</span>
                          <span className={`text-xs font-bold px-2 py-0.5 rounded-md ${
                            isSelected 
                              ? 'bg-rose-500 text-white' 
                              : 'bg-rose-200 dark:bg-rose-800 text-rose-800 dark:text-rose-200'
                          }`}>
                            {item.total}
                          </span>
                        </button>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>

            {/* Results Table */}
            <div className="bg-white dark:bg-slate-800 rounded-2xl shadow-sm border border-slate-200 dark:border-slate-700 overflow-hidden">
              {/* Table header with print button */}
              <div className="px-6 py-4 border-b border-slate-200 dark:border-slate-700 flex flex-wrap gap-4 items-center justify-between bg-slate-50/50 dark:bg-slate-900/20">
                <div className="text-sm text-slate-500 dark:text-slate-400">
                  <span className="font-semibold text-slate-700 dark:text-slate-200">{displayStudents.length}</span> élève(s) affiché(s) &nbsp;·&nbsp;
                  {selectedCategory && (
                    <span className="inline-flex items-center px-2 py-0.5 rounded text-xs font-medium bg-rose-100 text-rose-800 dark:bg-rose-900/50 dark:text-rose-300 ml-2">
                      Filtre actif : {selectedCategory}
                    </span>
                  )}
                </div>
                <button
                  onClick={handlePrintList}
                  className="flex items-center gap-2 bg-rose-600 hover:bg-rose-700 active:scale-95 text-white text-sm font-medium py-2 px-4 rounded-lg shadow-sm transition-all duration-150"
                >
                  <Printer className="w-4 h-4" />
                  Imprimer la liste
                </button>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left text-sm whitespace-nowrap">
                  <thead className="bg-slate-50 dark:bg-slate-900/50 text-slate-500 dark:text-slate-400 font-medium select-none">
                    <tr>
                      <th 
                        className="px-6 py-4 cursor-pointer hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-slate-700 dark:hover:text-slate-200 transition-colors group"
                        onClick={() => handleSort("nom")}
                      >
                        <div className="flex items-center space-x-1">
                          <span>Élève</span>
                          {sortBy === "nom" ? (
                            sortOrder === "asc" ? (
                              <ChevronUp className="w-4 h-4 text-rose-500" />
                            ) : (
                              <ChevronDown className="w-4 h-4 text-rose-500" />
                            )
                          ) : (
                            <ArrowUpDown className="w-3.5 h-3.5 text-slate-400 opacity-0 group-hover:opacity-100 transition-opacity" />
                          )}
                        </div>
                      </th>
                      <th 
                        className="px-6 py-4 cursor-pointer hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-slate-700 dark:hover:text-slate-200 transition-colors group"
                        onClick={() => handleSort("niveau")}
                      >
                        <div className="flex items-center space-x-1">
                          <span>Niveau</span>
                          {sortBy === "niveau" ? (
                            sortOrder === "asc" ? (
                              <ChevronUp className="w-4 h-4 text-rose-500" />
                            ) : (
                              <ChevronDown className="w-4 h-4 text-rose-500" />
                            )
                          ) : (
                            <ArrowUpDown className="w-3.5 h-3.5 text-slate-400 opacity-0 group-hover:opacity-100 transition-opacity" />
                          )}
                        </div>
                      </th>
                      <th 
                        className="px-6 py-4 cursor-pointer hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-slate-700 dark:hover:text-slate-200 transition-colors group"
                        onClick={() => handleSort("classe")}
                      >
                        <div className="flex items-center space-x-1">
                          <span>Classe</span>
                          {sortBy === "classe" ? (
                            sortOrder === "asc" ? (
                              <ChevronUp className="w-4 h-4 text-rose-500" />
                            ) : (
                              <ChevronDown className="w-4 h-4 text-rose-500" />
                            )
                          ) : (
                            <ArrowUpDown className="w-3.5 h-3.5 text-slate-400 opacity-0 group-hover:opacity-100 transition-opacity" />
                          )}
                        </div>
                      </th>
                      <th 
                        className="px-6 py-4 cursor-pointer hover:bg-slate-100 dark:hover:bg-slate-800 hover:text-slate-700 dark:hover:text-slate-200 transition-colors text-center group"
                        onClick={() => handleSort("total")}
                      >
                        <div className="flex items-center justify-center space-x-1">
                          <span>{selectedCategory ? `Total (${selectedCategory})` : "Total"}</span>
                          {sortBy === "total" ? (
                            sortOrder === "asc" ? (
                              <ChevronUp className="w-4 h-4 text-rose-500" />
                            ) : (
                              <ChevronDown className="w-4 h-4 text-rose-500" />
                            )
                          ) : (
                            <ArrowUpDown className="w-3.5 h-3.5 text-slate-400 opacity-0 group-hover:opacity-100 transition-opacity" />
                          )}
                        </div>
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200 dark:divide-slate-700">
                    {displayStudents.length === 0 ? (
                      <tr>
                        <td colSpan={4} className="px-6 py-12 text-center text-slate-500">
                          Aucun élève ne correspond à ces critères.
                        </td>
                      </tr>
                    ) : (
                      displayStudents.map((student, idx) => (
                        <Fragment key={`${student.matricule}-${idx}`}>
                          <tr
                            onClick={() => setExpandedStudent(expandedStudent === student.matricule ? null : student.matricule)}
                            className="hover:bg-slate-50 dark:hover:bg-slate-700/50 transition-colors cursor-pointer group"
                          >
                            <td className="px-6 py-4 font-medium text-slate-900 dark:text-white flex items-center space-x-2">
                              {expandedStudent === student.matricule ? (
                                <ChevronUp className="w-4 h-4 text-slate-400 group-hover:text-rose-500" />
                              ) : (
                                <ChevronDown className="w-4 h-4 text-slate-400 group-hover:text-rose-500" />
                              )}
                              <span>{student.nom}</span>
                            </td>
                            <td className="px-6 py-4">
                              <span className="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium bg-slate-100 text-slate-800 dark:bg-slate-700 dark:text-slate-300">
                                Niveau {student.niveau}
                              </span>
                            </td>
                            <td className="px-6 py-4 text-slate-600 dark:text-slate-300">{student.classe}</td>
                            <td className="px-6 py-4 text-center">
                              {(() => {
                                const displayedTotal = selectedCategory ? (student.counts[selectedCategory] || 0) : student.total;
                                return (
                                  <span className={`inline-flex items-center justify-center min-w-[3rem] px-2.5 py-1 rounded-lg text-sm font-bold ${
                                    displayedTotal === 0
                                      ? "bg-slate-100 text-slate-500 dark:bg-slate-800"
                                      : "bg-orange-50 text-orange-700 dark:bg-orange-900/30 dark:text-orange-400"
                                  }`}>
                                    {displayedTotal}
                                  </span>
                                );
                              })()}
                            </td>
                          </tr>

                          {expandedStudent === student.matricule && (
                            <tr className="bg-slate-50/50 dark:bg-slate-800/30">
                              <td colSpan={4} className="px-6 py-6 border-b border-slate-100 dark:border-slate-700">
                                <div className="rounded-xl border border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 overflow-hidden shadow-sm max-w-4xl">
                                  {/* Detail header */}
                                  <div className="px-5 py-3 bg-slate-50 dark:bg-slate-900/50 border-b border-slate-200 dark:border-slate-700 flex flex-wrap items-center justify-between gap-4">
                                    <h4 className="font-semibold text-slate-700 dark:text-slate-200 flex items-center gap-2">
                                      Détail par catégorie
                                    </h4>
                                    <div className="flex items-center gap-3">
                                      <button
                                        onClick={(e) => handlePrintStudent(student, e)}
                                        className="flex items-center gap-1.5 bg-rose-50 hover:bg-rose-100 text-rose-700 text-xs font-semibold py-1.5 px-3 rounded-lg transition-colors"
                                      >
                                        <Printer className="w-3.5 h-3.5" />
                                        Imprimer ce dossier
                                      </button>
                                      <button
                                        onClick={(e) => { e.stopPropagation(); setExpandedStudent(null); }}
                                        className="text-xs font-medium text-slate-400 hover:text-slate-600 dark:hover:text-slate-200 transition-colors"
                                      >
                                        Fermer
                                      </button>
                                    </div>
                                  </div>

                                  {/* Detail grid */}
                                  <div className="p-5 flex flex-wrap gap-4">
                                    {Object.entries(student.counts)
                                      .filter(([_, val]) => val > 0)
                                      .map(([cat, val], i) => (
                                        <div key={i} className="bg-slate-50 dark:bg-slate-900/50 border border-slate-200 dark:border-slate-700 rounded-lg p-4 min-w-[140px] flex-1 max-w-[220px]">
                                          <div className="text-[10px] text-slate-500 uppercase font-bold tracking-wide break-words whitespace-normal" title={cat}>
                                            {cat}
                                          </div>
                                          <div className="text-2xl font-black text-rose-600 dark:text-rose-400 mt-2">
                                            {val}
                                          </div>
                                        </div>
                                      ))}
                                    
                                    {student.total === 0 && (
                                      <div className="flex items-center gap-2 text-slate-500 py-4 px-2">
                                        <CheckCircle className="w-5 h-5 text-green-500" />
                                        <span>Aucun fait disciplinaire enregistré.</span>
                                      </div>
                                    )}
                                  </div>
                                </div>
                              </td>
                            </tr>
                          )}
                        </Fragment>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </>
        )}
      </main>
    </div>
  );
}
