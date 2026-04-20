import * as ExcelJS from 'exceljs';

export type StudentStats = {
  matricule: string;
  nom: string;
  lastName: string;
  classe: string;
  niveau: string;
  counts: Record<string, number>;
  total: number;
};

export type ParsedData = {
  categories: string[];
  students: StudentStats[];
};

export async function parseExcelFile(file: File): Promise<ParsedData> {
  const buffer = await file.arrayBuffer();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);
  
  const worksheet = workbook.worksheets[0];
  const headerRow = worksheet.getRow(1);
  
  const headers: string[] = [];
  headerRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
    headers[colNumber - 1] = cell.value?.toString().trim() || '';
  });

  const matriculeIdx = headers.findIndex(h => h.toLowerCase().includes('matricule'));
  const etudiantIdx = headers.findIndex(h => h.toLowerCase().includes('étudiant') || h.toLowerCase() === 'nom');
  const niveauIdx = headers.findIndex(h => h.toLowerCase() === 'niveau');
  const classeIdx = headers.findIndex(h => h.toLowerCase() === 'classe');

  const staticCols = [matriculeIdx, etudiantIdx, niveauIdx, classeIdx].filter(i => i !== -1);
  const lastStaticCol = staticCols.length > 0 ? Math.max(...staticCols) : 1; // Default to 1 (col 2) if nothing found

  const categories: string[] = [];
  const categoryCols: number[] = [];

  headers.forEach((h, idx) => {
    if (idx > lastStaticCol && h) {
      categories.push(h);
      categoryCols.push(idx + 1); // exceljs is 1-based
    }
  });

  const isFlat = niveauIdx !== -1 && classeIdx !== -1;

  const students: StudentStats[] = [];
  let currentNiveau = 'Inconnu';
  let currentClasse = 'Inconnu';

  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return; // Skip header

    const col1 = row.getCell(1).value?.toString().trim() || '';

    if (!isFlat) {
      // Check for hierarchy rows
      if (col1.toLowerCase().startsWith('niveau:')) {
        currentNiveau = col1.replace(/niveau\s*:/i, '').trim();
        return;
      }
      if (col1.toLowerCase().startsWith('classe:')) {
        currentClasse = col1.replace(/classe\s*:/i, '').trim();
        return;
      }
    }

    const matriculeVal = matriculeIdx !== -1 ? row.getCell(matriculeIdx + 1).value?.toString().trim() || '' : col1;
    const etudiantVal = etudiantIdx !== -1 ? row.getCell(etudiantIdx + 1).value?.toString().trim() || '' : row.getCell(2).value?.toString().trim() || '';

    // It's a student row only if it has a matricule and a name
    if (!matriculeVal || !etudiantVal || etudiantVal === '') return;

    if (isFlat) {
      currentNiveau = row.getCell(niveauIdx + 1).value?.toString().trim() || 'Inconnu';
      currentClasse = row.getCell(classeIdx + 1).value?.toString().trim() || 'Inconnu';
    }

    const counts: Record<string, number> = {};
    let total = 0;

    categories.forEach((cat, idx) => {
      const colNum = categoryCols[idx];
      const cellVal = row.getCell(colNum).value;
      const num = parseInt(cellVal?.toString() || '0', 10);
      const val = isNaN(num) ? 0 : num;
      counts[cat] = val;
      total += val;
    });

    let rawName = etudiantVal.replace(/\(.*?\)/g, '').trim();
    rawName = rawName.replace(/\s+/g, ' ');

    const parts = rawName.split(' ');
    const lastName = parts.length > 1 ? parts.slice(1).join(' ') : parts[0];

    students.push({
      matricule: matriculeVal,
      nom: rawName,
      lastName: lastName.toLowerCase(),
      classe: currentClasse,
      niveau: currentNiveau,
      counts,
      total
    });
  });

  return { categories, students };
}

export function filterRecords(
  students: StudentStats[],
  filters: { niveau?: string; classe?: string; }
): StudentStats[] {
  return students.filter(s => {
    if (filters.niveau && s.niveau !== filters.niveau) return false;
    if (filters.classe && s.classe !== filters.classe && filters.classe !== 'Toutes') return false;
    return true;
  });
}
