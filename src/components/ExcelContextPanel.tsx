/**
 * Excel Context Panel - Compact Version
 *
 * Shows current Excel context inline:
 * - Current selection
 * - Sheet tabs
 * - INSTANT updates via Excel events
 */

import React, { useState, useEffect, useCallback, useRef } from 'react';
import { motion, AnimatePresence } from 'framer-motion';
import {
  Grid3X3,
  Copy,
  Check,
  ChevronRight,
} from 'lucide-react';

interface SheetInfo {
  name: string;
  isActive: boolean;
}

interface SelectionInfo {
  address: string;
  sheetName: string;
  rowCount: number;
  columnCount: number;
  preview: unknown[][];
}

interface ExcelContextPanelProps {
  onInsertReference?: (reference: string) => void;
}

export function ExcelContextPanel({ onInsertReference }: ExcelContextPanelProps) {
  const [expanded, setExpanded] = useState(false);
  const [selection, setSelection] = useState<SelectionInfo | null>(null);
  const [sheets, setSheets] = useState<SheetInfo[]>([]);
  const [isLoading, setIsLoading] = useState(false);
  const [copiedRef, setCopiedRef] = useState<string | null>(null);
  const eventHandlersRef = useRef<(() => Promise<void>)[]>([]);

  // Fetch Excel context
  const fetchContext = useCallback(async () => {
    setIsLoading(true);
    try {
      await Excel.run(async (context) => {
        // Get sheets
        const worksheets = context.workbook.worksheets;
        worksheets.load('items/name');

        // Get active sheet
        const activeSheet = context.workbook.worksheets.getActiveWorksheet();
        activeSheet.load('name');

        // Get selection
        const selectedRange = context.workbook.getSelectedRange();
        selectedRange.load(['address', 'rowCount', 'columnCount', 'values']);

        await context.sync();

        // Update sheets
        setSheets(
          worksheets.items.map((sheet) => ({
            name: sheet.name,
            isActive: sheet.name === activeSheet.name,
          }))
        );

        // Update selection
        const previewRows = Math.min(selectedRange.rowCount, 3);
        const previewCols = Math.min(selectedRange.columnCount, 4);
        const preview = selectedRange.values
          .slice(0, previewRows)
          .map((row) => row.slice(0, previewCols));

        setSelection({
          address: selectedRange.address,
          sheetName: activeSheet.name,
          rowCount: selectedRange.rowCount,
          columnCount: selectedRange.columnCount,
          preview,
        });
      });
    } catch (err) {
      console.error('Failed to fetch Excel context:', err);
    } finally {
      setIsLoading(false);
    }
  }, []);

  // Set up instant event-based updates
  useEffect(() => {
    fetchContext();

    // Register event handlers for instant updates
    const setupEventHandlers = async () => {
      try {
        await Excel.run(async (context) => {
          const workbook = context.workbook;

          // Selection changed event
          workbook.onSelectionChanged.add(() => {
            fetchContext();
            return Promise.resolve();
          });

          // Worksheet activated event
          workbook.worksheets.onActivated.add(() => {
            fetchContext();
            return Promise.resolve();
          });

          // Worksheet added event
          workbook.worksheets.onAdded.add(() => {
            fetchContext();
            return Promise.resolve();
          });

          // Worksheet deleted event
          workbook.worksheets.onDeleted.add(() => {
            fetchContext();
            return Promise.resolve();
          });

          await context.sync();
        });
      } catch (err) {
        console.error('Failed to setup Excel event handlers:', err);
      }
    };

    setupEventHandlers();

    // Cleanup not strictly needed as handlers are tied to Excel session
    return () => {};
  }, [fetchContext]);

  // Switch to sheet
  const switchToSheet = useCallback(async (sheetName: string) => {
    try {
      await Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem(sheetName);
        sheet.activate();
        await context.sync();
      });
      fetchContext();
    } catch (err) {
      console.error('Failed to switch sheet:', err);
    }
  }, [fetchContext]);

  // Copy/insert reference
  const handleReference = useCallback(async (ref: string) => {
    if (onInsertReference) {
      onInsertReference(ref);
    } else {
      await navigator.clipboard.writeText(ref);
    }
    setCopiedRef(ref);
    setTimeout(() => setCopiedRef(null), 1500);
  }, [onInsertReference]);

  const selectionLabel = selection?.address.split('!').pop() || '';
  const cellCount = selection ? selection.rowCount * selection.columnCount : 0;

  return (
    <div className="excel-context-compact">
      {/* Compact Header - Always Visible */}
      <button
        className={`context-compact-header ${expanded ? 'expanded' : ''}`}
        onClick={() => setExpanded(!expanded)}
      >
        <div className="context-left">
          <Grid3X3 size={12} className={isLoading ? 'pulse' : ''} />
          <span className="context-selection">{selectionLabel}</span>
          {cellCount > 1 && (
            <span className="context-size">{selection?.rowCount}×{selection?.columnCount}</span>
          )}
        </div>
        <div className="context-right">
          {/* Sheet tabs inline */}
          <div className="context-sheets">
            {sheets.slice(0, 4).map((sheet) => (
              <button
                key={sheet.name}
                className={`context-sheet-tab ${sheet.isActive ? 'active' : ''}`}
                onClick={(e) => {
                  e.stopPropagation();
                  switchToSheet(sheet.name);
                }}
                title={sheet.name}
              >
                {sheet.name.length > 8 ? sheet.name.slice(0, 8) + '…' : sheet.name}
              </button>
            ))}
            {sheets.length > 4 && (
              <span className="more-sheets">+{sheets.length - 4}</span>
            )}
          </div>
          <ChevronRight size={12} className={`expand-chevron ${expanded ? 'open' : ''}`} />
        </div>
      </button>

      {/* Expanded Panel */}
      <AnimatePresence>
        {expanded && selection && (
          <motion.div
            className="context-expanded"
            initial={{ height: 0, opacity: 0 }}
            animate={{ height: 'auto', opacity: 1 }}
            exit={{ height: 0, opacity: 0 }}
            transition={{ duration: 0.15 }}
          >
            <div className="context-expanded-content">
              {/* Selection details */}
              <div className="context-detail-row">
                <span className="detail-label">Selekcija</span>
                <button
                  className="detail-copy"
                  onClick={() => handleReference(selection.address)}
                >
                  {copiedRef === selection.address ? <Check size={10} /> : <Copy size={10} />}
                  <span>{selectionLabel}</span>
                </button>
              </div>

              {/* Preview table */}
              {selection.preview.length > 0 && (
                <div className="context-preview">
                  <table>
                    <tbody>
                      {selection.preview.map((row, i) => (
                        <tr key={i}>
                          {(row as unknown[]).map((cell, j) => (
                            <td key={j}>
                              {cell === null || cell === '' ? '—' : String(cell).slice(0, 12)}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {(selection.rowCount > 3 || selection.columnCount > 4) && (
                    <div className="preview-overflow">
                      +{Math.max(0, selection.rowCount - 3)} redova, +{Math.max(0, selection.columnCount - 4)} kolona
                    </div>
                  )}
                </div>
              )}
            </div>
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  );
}

export default ExcelContextPanel;
