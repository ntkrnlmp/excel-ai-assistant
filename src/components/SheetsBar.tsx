/**
 * Sheets Bar Component
 *
 * Shows current selection and workbook sheets.
 * Uploaded files shown separately - click to expand.
 */

import React, { useState, useEffect, useCallback } from 'react';
import { FileSpreadsheet, ChevronDown, ChevronRight, X } from 'lucide-react';

interface SheetInfo {
  name: string;
  isActive: boolean;
}

interface UploadedFile {
  name: string;
  sheets: string[];
}

interface SheetsBarProps {
  uploadedFiles: UploadedFile[];
  currentSelection: string;
  onSelectionChange: (selection: string, size: string) => void;
  onRemoveFile?: (fileName: string) => void;
}

export function SheetsBar({ uploadedFiles, currentSelection, onSelectionChange, onRemoveFile }: SheetsBarProps) {
  const [sheets, setSheets] = useState<SheetInfo[]>([]);
  const [expandedFile, setExpandedFile] = useState<string | null>(null);

  // Get all imported sheet names to filter from main tabs
  const importedSheetNames = new Set(
    uploadedFiles.flatMap(f => f.sheets)
  );

  // Fetch Excel context using events for instant updates
  const fetchContext = useCallback(async () => {
    try {
      await Excel.run(async (context) => {
        const worksheets = context.workbook.worksheets;
        worksheets.load('items/name');

        const activeSheet = context.workbook.worksheets.getActiveWorksheet();
        activeSheet.load('name');

        const selectedRange = context.workbook.getSelectedRange();
        selectedRange.load(['address', 'rowCount', 'columnCount']);

        await context.sync();

        setSheets(worksheets.items.map((sheet) => ({
          name: sheet.name,
          isActive: sheet.name === activeSheet.name,
        })));

        const addr = selectedRange.address;
        const selectionLabel = addr.includes('!') ? addr.split('!').pop() || addr : addr;
        const size = `${selectedRange.rowCount}×${selectedRange.columnCount}`;
        onSelectionChange(selectionLabel, size);
      });
    } catch (err) {
      console.error('Failed to fetch Excel context:', err);
    }
  }, [onSelectionChange]);

  useEffect(() => {
    fetchContext();

    const setupEventHandlers = async () => {
      try {
        await Excel.run(async (context) => {
          context.workbook.onSelectionChanged.add(() => {
            fetchContext();
            return Promise.resolve();
          });
          context.workbook.worksheets.onActivated.add(() => {
            fetchContext();
            return Promise.resolve();
          });
          context.workbook.worksheets.onAdded.add(() => {
            fetchContext();
            return Promise.resolve();
          });
          context.workbook.worksheets.onDeleted.add(() => {
            fetchContext();
            return Promise.resolve();
          });
          await context.sync();
        });
      } catch (err) {
        console.error('Failed to setup event handlers:', err);
      }
    };

    setupEventHandlers();
  }, [fetchContext]);

  const switchToSheet = useCallback(async (sheetName: string) => {
    try {
      await Excel.run(async (context) => {
        context.workbook.worksheets.getItem(sheetName).activate();
        await context.sync();
      });
    } catch (err) {
      console.error('Failed to switch sheet:', err);
    }
  }, []);

  // Filter out imported sheets from main tabs
  const mainSheets = sheets.filter(sheet => !importedSheetNames.has(sheet.name));

  return (
    <div className="sheets-bar">
      {/* Workbook Sheets (excluding imported) */}
      <div className="sheets-tabs">
        {mainSheets.map((sheet) => (
          <button
            key={sheet.name}
            className={`sheet-tab ${sheet.isActive ? 'active' : ''}`}
            onClick={() => switchToSheet(sheet.name)}
            title={sheet.name}
          >
            {sheet.name.length > 12 ? sheet.name.slice(0, 12) + '…' : sheet.name}
          </button>
        ))}
      </div>

      {/* Uploaded Files */}
      {uploadedFiles.length > 0 && (
        <>
          <div className="sheets-divider" />
          <div className="uploaded-files">
            {uploadedFiles.map((file) => (
              <div key={file.name} className="uploaded-file">
                <button
                  className={`uploaded-file-btn ${expandedFile === file.name ? 'expanded' : ''}`}
                  onClick={() => setExpandedFile(expandedFile === file.name ? null : file.name)}
                >
                  <FileSpreadsheet size={12} />
                  <span>{file.name.replace(/\.[^/.]+$/, '')}</span>
                  {expandedFile === file.name ? <ChevronDown size={10} /> : <ChevronRight size={10} />}
                </button>
                {expandedFile === file.name && (
                  <div className="uploaded-file-sheets">
                    {file.sheets.map((sheetName) => (
                      <button
                        key={sheetName}
                        className={`uploaded-sheet-btn ${sheets.find(s => s.name === sheetName)?.isActive ? 'active' : ''}`}
                        onClick={() => switchToSheet(sheetName)}
                      >
                        {sheetName}
                      </button>
                    ))}
                    {onRemoveFile && (
                      <button
                        className="uploaded-file-remove"
                        onClick={(e) => {
                          e.stopPropagation();
                          onRemoveFile(file.name);
                          setExpandedFile(null);
                        }}
                      >
                        <X size={12} />
                        <span>Ukloni fajl</span>
                      </button>
                    )}
                  </div>
                )}
              </div>
            ))}
          </div>
        </>
      )}
    </div>
  );
}

export default SheetsBar;
