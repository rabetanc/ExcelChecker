export interface CellData {
  value: string;
  links: string[];
  isLinkCell: boolean;
  verification?: {
    accuracy: number;
    discrepancies: string[];
    summary: string;
    status: 'idle' | 'loading' | 'success' | 'error';
  };
}

export interface SpreadsheetData {
  headers: string[];
  rows: CellData[][];
}
