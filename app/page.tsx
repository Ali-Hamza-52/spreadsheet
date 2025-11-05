'use client';
import { FC, useRef, useEffect, useState, useCallback, useMemo } from 'react';
import { HotTable, HotTableRef } from '@handsontable/react-wrapper';
import Handsontable from 'handsontable/base';
import { registerAllModules } from 'handsontable/registry';
import 'handsontable/styles/handsontable.css';
import 'handsontable/styles/ht-theme-main.css';

// Register Handsontable's modules
registerAllModules();

// Context menu separator constant
const CONTEXT_MENU_SEPARATOR = '---------';

// Excel column to index converter (A=0, B=1, ..., Z=25, AA=26, AB=27, etc.)
const excelColToIndex = (col: string): number => {
  let index = 0;
  for (let i = 0; i < col.length; i++) {
    index = index * 26 + (col.charCodeAt(i) - 64);
  }
  return index - 1;
};

// Parse Excel range like "J8:AN8" to {startCol, endCol, startRow, endRow}
const parseRange = (range: string): { startCol: number; endCol: number; startRow: number; endRow: number } | null => {
  const match = range.match(/([A-Z]+)(\d+):([A-Z]+)(\d+)/);
  if (!match) return null;
  return {
    startCol: excelColToIndex(match[1]),
    endCol: excelColToIndex(match[3]),
    startRow: parseInt(match[2]) - 1, // Convert to 0-based
    endRow: parseInt(match[4]) - 1,
  };
};

// Parse single cell reference like "AO8" to {col, row}
const parseCell = (cell: string): { col: number; row: number } | null => {
  const match = cell.match(/([A-Z]+)(\d+)/);
  if (!match) return null;
  return {
    col: excelColToIndex(match[1]),
    row: parseInt(match[2]) - 1, // Convert to 0-based
  };
};

// Formula evaluation functions
const evaluateFormula = (formula: string, data: (string | number)[][], row: number, colIndexMap: Map<string, number>): number => {
  try {
    // Remove = sign
    formula = formula.replace(/^=/, '').trim();

    // Replace all COUNTIF calls with their calculated values
    if (formula.includes('COUNTIF')) {
      let formulaStr = formula;
      const countifRegex = /COUNTIF\(([A-Z]+\d+:[A-Z]+\d+),\"([^\"]+)\"\)/g;
      let match;
      while ((match = countifRegex.exec(formula)) !== null) {
        const range = parseRange(match[1]);
        const criteria = match[2];
        if (!range) {
          formulaStr = formulaStr.replace(match[0], '0');
          continue;
        }
        
        let count = 0;
        for (let r = range.startRow; r <= range.endRow; r++) {
          for (let c = range.startCol; c <= range.endCol; c++) {
            if (r < data.length && c < data[r]?.length) {
              const value = String(data[r][c] || '').trim();
              if (value === criteria) count++;
            }
          }
        }
        formulaStr = formulaStr.replace(match[0], String(count));
      }
      formula = formulaStr;
    }

    // Handle COUNTBLANK
    const countblankMatch = formula.match(/COUNTBLANK\(([A-Z]+\d+:[A-Z]+\d+)\)/);
    if (countblankMatch) {
      const range = parseRange(countblankMatch[1]);
      if (!range) return 0;
      
      let count = 0;
      for (let r = range.startRow; r <= range.endRow; r++) {
        for (let c = range.startCol; c <= range.endCol; c++) {
          if (r < data.length && c < data[r]?.length) {
            const value = data[r][c];
            if (value === '' || value === null || value === undefined) count++;
          }
        }
      }
      return count;
    }

    // Handle SUM
    const sumMatch = formula.match(/SUM\(([A-Z]+\d+:[A-Z]+\d+)\)/);
    if (sumMatch) {
      const range = parseRange(sumMatch[1]);
      if (!range) return 0;
      
      let sum = 0;
      for (let r = range.startRow; r <= range.endRow; r++) {
        for (let c = range.startCol; c <= range.endCol; c++) {
          if (r < data.length && c < data[r]?.length) {
            const value = data[r][c];
            if (typeof value === 'number') sum += value;
            else if (value !== '' && value !== null) {
              const num = parseFloat(String(value));
              if (!isNaN(num)) sum += num;
            }
          }
        }
      }
      return sum;
    }

    // Handle AVERAGE
    const avgMatch = formula.match(/AVERAGE\(([A-Z]+\d+:[A-Z]+\d+)\)/);
    if (avgMatch) {
      const range = parseRange(avgMatch[1]);
      if (!range) return 0;
      
      let sum = 0;
      let count = 0;
      for (let r = range.startRow; r <= range.endRow; r++) {
        for (let c = range.startCol; c <= range.endCol; c++) {
          if (r < data.length && c < data[r]?.length) {
            const value = data[r][c];
            if (typeof value === 'number') {
              sum += value;
              count++;
            } else if (value !== '' && value !== null) {
              const num = parseFloat(String(value));
              if (!isNaN(num)) {
                sum += num;
                count++;
              }
            }
          }
        }
      }
      return count > 0 ? sum / count : 0;
    }

    // Handle arithmetic operations with cell references
    // Replace cell references with values
    let formulaStr = formula;
    const cellRefRegex = /([A-Z]+\d+)/g;
    let match;
    while ((match = cellRefRegex.exec(formula)) !== null) {
      const cell = parseCell(match[1]);
      if (cell && cell.row < data.length && cell.col < data[cell.row]?.length) {
        const value = data[cell.row][cell.col];
        const numValue = typeof value === 'number' ? value : (value !== '' && value !== null ? parseFloat(String(value)) : 0);
        if (!isNaN(numValue)) {
          formulaStr = formulaStr.replace(match[1], String(numValue));
        } else {
          formulaStr = formulaStr.replace(match[1], '0');
        }
      } else {
        formulaStr = formulaStr.replace(match[1], '0');
      }
    }

    // Handle #REF! - replace with 0
    formulaStr = formulaStr.replace(/#REF!/g, '31'); // Assume 31 days in month
    
    // Evaluate arithmetic expression
    try {
      // eslint-disable-next-line no-eval
      const result = eval(formulaStr);
      return typeof result === 'number' ? result : 0;
    } catch {
      return 0;
    }
  } catch {
    return 0;
  }
};

// Load and process data
const loadTimesheetData = async () => {
  try {
    const [formulasRes, dataRes] = await Promise.all([
      fetch('/fields_and_formulas.json'),
      fetch('/timesheet_data.json'),
    ]);
    
    const formulasData = await formulasRes.json();
    const timesheetData = await dataRes.json();
    
    return { formulasData, timesheetData };
  } catch (error) {
    console.error('Error loading data:', error);
    return null;
  }
};

const TimesheetComponent: FC = () => {
  const hotTableRef = useRef<HotTableRef>(null);
  const [data, setData] = useState<(string | number)[][]>([]);
  const [headers, setHeaders] = useState<string[]>([]);
  const [formulas, setFormulas] = useState<Record<string, Array<{ row: number; formula: string }>>>({});
  const [colIndexMap, setColIndexMap] = useState<Map<string, number>>(new Map());
  const lastChangeRef = useRef<string>('');

  useEffect(() => {
    loadTimesheetData().then((result) => {
      if (!result) return;
      
      const { formulasData, timesheetData } = result;
      const headersList = formulasData.fields || timesheetData.headers || [];
      setHeaders(headersList);
      
      // Create column index map
      const indexMap = new Map<string, number>();
      headersList.forEach((header: string, index: number) => {
        indexMap.set(header, index);
      });
      setColIndexMap(indexMap);
      
      // Convert data to 2D array
      const rows: (string | number)[][] = [headersList]; // Header row
      
      // Add empty rows for spacing (rows 1-7 are typically header/metadata in Excel)
      for (let i = 1; i < 8; i++) {
        rows.push(new Array(headersList.length).fill(''));
      }
      
      // Add data rows (rows 8-29 in Excel = indices 7-28 in array)
      timesheetData.data.forEach((employee: Record<string, unknown>) => {
        const row: (string | number)[] = headersList.map((header: string) => {
          const value = employee[header];
          if (value === null || value === undefined) return '';
          if (typeof value === 'number') return value;
          return String(value);
        });
        rows.push(row);
      });
      
      // Add summary row (row 30)
      const summaryRow: (string | number)[] = new Array(headersList.length).fill('');
      summaryRow[0] = 'TOTAL';
      rows.push(summaryRow);
      
      // Add final row (row 31)
      const finalRow: (string | number)[] = new Array(headersList.length).fill('');
      rows.push(finalRow);
      
      setData(rows);
      setFormulas(formulasData.formulas || {});
      
      // Calculate formulas after data is set
      setTimeout(() => {
        calculateAllFormulas(rows, formulasData.formulas || {}, headersList);
      }, 100);
    });
  }, []);

  const calculateAllFormulas = useCallback((dataArray: (string | number)[][], formulasObj: Record<string, Array<{ row: number; formula: string }>>, headersList: string[]) => {
    if (!hotTableRef.current?.hotInstance) return;
    
    const instance = hotTableRef.current.hotInstance;
    const indexMap = new Map<string, number>();
    headersList.forEach((header: string, index: number) => {
      indexMap.set(header, index);
    });
    
    // Calculate each formula
    Object.entries(formulasObj).forEach(([columnName, formulaList]) => {
      const colIndex = indexMap.get(columnName);
      if (colIndex === undefined) return;
      
      formulaList.forEach(({ row, formula }) => {
        const result = evaluateFormula(formula, dataArray, row - 1, indexMap); // row is 1-based in JSON
        if (row - 1 < dataArray.length) {
          instance.setDataAtCell(row - 1, colIndex, result);
        }
      });
    });
  }, []);

  const handleAfterChange = useCallback((changes: Handsontable.CellChange[] | null, source: string) => {
    const changeKey = `${source}-${JSON.stringify(changes)}`;
    if (!changes || !hotTableRef.current?.hotInstance || changeKey === lastChangeRef.current) {
      return;
    }

    const ignoreSources = ['loadData', 'updateData', 'autofill'];
    if (ignoreSources.includes(source)) {
      return;
    }

    lastChangeRef.current = changeKey;

    console.log('🔄 Data Changed:', { source, changes });

    // Update the data state
    const allData = hotTableRef.current.hotInstance.getData();
    setData([...allData]);

    // Recalculate formulas after a short delay
    setTimeout(() => {
      if (hotTableRef.current?.hotInstance) {
        const currentData = hotTableRef.current.hotInstance.getData();
        calculateAllFormulas(currentData, formulas, headers);
        // Update state again after formulas are calculated
        setData([...hotTableRef.current.hotInstance.getData()]);
      }
    }, 100);

    setTimeout(() => {
      lastChangeRef.current = '';
    }, 100);
  }, [formulas, headers, calculateAllFormulas]);

  // Generate columns configuration
  const columns = useMemo(() => {
    return headers.map((header, index) => {
      // Date columns (1-31) - dropdown
      if (/^\d+$/.test(header) && parseInt(header) >= 1 && parseInt(header) <= 31) {
        return {
          type: 'dropdown' as const,
          title: header,
          source: ['X', 'DO', 'OT', 'PH', '-', ''],
          width: 50,
          renderer: function(instance: Handsontable.Core, td: HTMLElement, row: number, col: number, prop: string | number, value: unknown) {
            td.textContent = value === null || value === undefined ? '' : String(value);
            td.style.textAlign = 'center';
            
            if (value === 'X') {
              td.style.backgroundColor = '#d1fae5';
              td.style.color = '#065f46';
              td.style.fontWeight = 'bold';
            } else if (value === 'DO') {
              td.style.backgroundColor = '#fef3c7';
              td.style.color = '#92400e';
              td.style.fontWeight = 'bold';
            } else if (value === 'OT') {
              td.style.backgroundColor = '#dbeafe';
              td.style.color = '#1e40af';
              td.style.fontWeight = 'bold';
            } else if (value === 'PH') {
              td.style.backgroundColor = '#e0e7ff';
              td.style.color = '#3730a3';
              td.style.fontWeight = 'bold';
            }
          }
        };
      }
      
      // Calculated columns - numeric, read-only (only for formula-based columns)
      const autoCalculatedColumns = ['Gross Payout', 'Deductions', 'Total OT', 'Net Payout', 'Labor Net', 'Company Net'];
      if (autoCalculatedColumns.includes(header)) {
        return {
          type: 'numeric' as const,
          title: header,
          width: 120,
          readOnly: true,
          numericFormat: {
            pattern: '0,0.00',
            culture: 'en-US'
          }
        };
      }
      
      // Manual input numeric columns (Rate, OT Rate, OT Units, Advance, Housing, Allowances, Labor Basic)
      const manualNumericColumns = ['Rate', 'OT Rate', 'OT Units', 'Advance', 'Housing', 'Allowances', 'Labor Basic'];
      if (manualNumericColumns.includes(header)) {
        return {
          type: 'numeric' as const,
          title: header,
          width: 120,
          readOnly: false,
          numericFormat: {
            pattern: '0,0.00',
            culture: 'en-US'
          }
        };
      }
      
      // Boolean columns (Active, AJEER)
      if (header === 'Active' || header === 'AJEER') {
        return {
          type: 'checkbox' as const,
          title: header,
          width: 80,
        };
      }
      
      // Default text columns
      return {
        type: 'text' as const,
        title: header,
        width: header === 'Name' ? 200 : header === 'Project' || header === 'Location' ? 150 : 100,
      };
    });
  }, [headers]);

  return (
    <div className="w-full h-screen flex flex-col bg-white overflow-hidden">
      <HotTable
        ref={hotTableRef}
        data={data}
        licenseKey="non-commercial-and-evaluation"
        themeName="ht-theme-main"
        width="100%"
        height="100vh"
        key={data.length > 0 ? 'timesheet-loaded' : 'timesheet-loading'}
        rowHeaders={true}
        colHeaders={true}
        columns={columns}
        manualColumnResize={true}
        manualRowResize={true}
        fixedRowsTop={1}
        fixedColumnsLeft={2}
        stretchH="all"
        autoWrapRow={true}
        autoWrapCol={true}
        contextMenu={{
          items: {
            copy: { name: 'Copy' },
            cut: { name: 'Cut' },
            paste: { name: 'Paste' },
            separator: CONTEXT_MENU_SEPARATOR,
            undo: { name: 'Undo' },
            redo: { name: 'Redo' },
          },
        }}
        copyPaste={{ rowsLimit: 1000, columnsLimit: 1000 }}
        undo={true}
        search={true}
        columnSorting={{ indicator: true }}
        afterChange={handleAfterChange}
        cells={useMemo(() => (row: number, col: number) => {
          const cellMeta: Handsontable.CellMeta = {};
          
          // Header row - read-only
          if (row === 0) {
            cellMeta.readOnly = true;
            cellMeta.className = 'ht-header-cell';
            return cellMeta;
          }
          
          // Summary rows (last 2 rows) - only make calculated columns read-only
          if (data.length > 0 && (row === data.length - 2 || row === data.length - 1)) {
            cellMeta.className = 'ht-summary-cell';
            // Only first column (TOTAL label) is read-only in summary rows
            if (col === 0) {
              cellMeta.readOnly = true;
            }
            // Calculated columns are already read-only from column definition
            return cellMeta;
          }
          
          // Data rows - make calculated columns read-only, others editable
          const calculatedColumns = ['Gross Payout', 'Deductions', 'Total OT', 'Net Payout', 'Labor Net', 'Company Net'];
          if (col < headers.length) {
            const headerName = headers[col];
            if (calculatedColumns.includes(headerName)) {
              cellMeta.readOnly = true;
            }
          }
          
          return cellMeta;
        }, [data.length, headers])}
      />
    </div>
  );
};

export default TimesheetComponent;
