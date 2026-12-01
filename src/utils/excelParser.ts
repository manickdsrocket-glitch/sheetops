import * as XLSX from 'xlsx';

export interface ParsedWorkbook {
  fileName: string;
  sheetNames: string[];
  sheetsData: Record<string, unknown[][]>;
}

/**
 * Parses an .xlsx, .xls, or .csv File using SheetJS while preserving formatted strings
 * (including leading zeros in Site ID / Account columns).
 */
export async function parseExcelFile(file: File): Promise<ParsedWorkbook> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, {
    type: 'array',
    raw: false,
    cellDates: false,
  });

  const sheetsData: Record<string, unknown[][]> = {};
  for (const name of workbook.SheetNames) {
    const worksheet = workbook.Sheets[name];
    if (!worksheet) continue;
    const aoa = XLSX.utils.sheet_to_json<unknown[]>(worksheet, {
      header: 1,
      raw: false,
      defval: '',
      blankrows: false,
    });
    sheetsData[name] = aoa;
  }

  return {
    fileName: file.name,
    sheetNames: workbook.SheetNames,
    sheetsData,
  };
}
