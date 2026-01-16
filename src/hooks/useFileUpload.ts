/**
 * File Upload Hook
 *
 * Handles file uploads, drag & drop, and paste functionality.
 * Supports images, Excel files (imports to workbook), PDFs, and text files.
 */

import { useState, useCallback, useRef } from 'react';
import * as XLSX from 'xlsx';
import type { Attachment } from '../store/chatStore';

const MAX_ATTACHMENT_CHARS = 500000;

export function useFileUpload() {
  const [attachments, setAttachments] = useState<Attachment[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const processFile = useCallback(async (file: File): Promise<Attachment | null> => {
    const id = crypto.randomUUID();
    const { name, type: mimeType } = file;

    // Images - convert to base64
    if (mimeType.startsWith('image/')) {
      return new Promise((resolve) => {
        const reader = new FileReader();
        reader.onload = () => {
          const base64 = (reader.result as string).split(',')[1];
          resolve({
            id,
            type: 'image',
            name,
            mimeType,
            data: base64,
            preview: reader.result as string,
          });
        };
        reader.readAsDataURL(file);
      });
    }

    // Text files
    if (mimeType === 'text/plain' || name.endsWith('.txt') || name.endsWith('.csv') || name.endsWith('.json')) {
      return new Promise((resolve) => {
        const reader = new FileReader();
        reader.onload = () => {
          let text = reader.result as string;
          if (text.length > MAX_ATTACHMENT_CHARS) {
            text = text.slice(0, MAX_ATTACHMENT_CHARS) + '\n\n[... skraćeno zbog veličine ...]';
          }
          resolve({
            id,
            type: 'text',
            name,
            mimeType: mimeType || 'text/plain',
            data: text,
            preview: text.slice(0, 200),
          });
        };
        reader.readAsText(file);
      });
    }

    // Excel files - import into current workbook
    if (mimeType.includes('spreadsheet') || name.endsWith('.xlsx') || name.endsWith('.xls')) {
      return new Promise((resolve) => {
        const reader = new FileReader();
        reader.onerror = () => {
          resolve({
            id,
            type: 'excel',
            name,
            mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            data: `[Greška pri čitanju fajla: ${name}]`,
            preview: `Excel: ${name} (greška)`,
          });
        };
        reader.onload = () => {
          const importExcel = async () => {
            try {
              const data = new Uint8Array(reader.result as ArrayBuffer);
              const workbook = XLSX.read(data, { type: 'array' });
              const sheetNames = workbook.SheetNames;

              await Excel.run(async (context) => {
                const currentWorkbook = context.workbook;
                const existingSheets = currentWorkbook.worksheets;
                existingSheets.load('items/name');
                await context.sync();

                const existingNames = existingSheets.items.map(s => s.name.toLowerCase());

                for (const sheetName of sheetNames) {
                  const sheet = workbook.Sheets[sheetName];
                  const jsonData = XLSX.utils.sheet_to_json(sheet, { header: 1 }) as unknown[][];

                  if (jsonData.length === 0) continue;

                  let baseName = sheetName.slice(0, 28);
                  let newSheetName = baseName;
                  let counter = 1;
                  while (existingNames.includes(newSheetName.toLowerCase())) {
                    newSheetName = `${baseName}_${counter++}`;
                  }
                  existingNames.push(newSheetName.toLowerCase());

                  const newSheet = currentWorkbook.worksheets.add(newSheetName);
                  const numRows = jsonData.length;
                  const numCols = Math.max(...jsonData.map(row => (row as unknown[]).length), 1);

                  const paddedData = jsonData.map(row => {
                    const r = (row as unknown[]).map(cell => cell ?? '');
                    while (r.length < numCols) r.push('');
                    return r;
                  });

                  if (numRows > 0 && numCols > 0) {
                    const range = newSheet.getRangeByIndexes(0, 0, numRows, numCols);
                    range.values = paddedData;
                  }
                }
                await context.sync();
              });

              resolve({
                id,
                type: 'excel',
                name,
                mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                data: `[Excel fajl "${name}" uvezen u radnu knjigu. Novi listovi: ${sheetNames.join(', ')}. Koristi Excel alate za rad s podacima.]`,
                preview: `Uvezeno: ${name} (${sheetNames.length} listova)`,
              });
            } catch (err) {
              console.error('Failed to import Excel file:', err);
              resolve({
                id,
                type: 'excel',
                name,
                mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                data: `[Greška pri uvozu: ${err instanceof Error ? err.message : 'Unknown error'}]`,
                preview: `Excel: ${name} (greška)`,
              });
            }
          };
          importExcel();
        };
        reader.readAsArrayBuffer(file);
      });
    }

    // PDF files
    if (mimeType === 'application/pdf' || name.endsWith('.pdf')) {
      return new Promise((resolve) => {
        const reader = new FileReader();
        reader.onload = () => {
          const base64 = (reader.result as string).split(',')[1];
          resolve({
            id,
            type: 'pdf',
            name,
            mimeType,
            data: base64,
            preview: `PDF: ${name}`,
          });
        };
        reader.readAsDataURL(file);
      });
    }

    return null;
  }, []);

  const handleFileSelect = useCallback(async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files) return;

    setIsProcessing(true);
    try {
      for (const file of Array.from(files)) {
        const attachment = await processFile(file);
        if (attachment) {
          setAttachments(prev => [...prev, attachment]);
        }
      }
    } finally {
      setIsProcessing(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  }, [processFile]);

  const handlePaste = useCallback(async (e: React.ClipboardEvent) => {
    const items = e.clipboardData.items;

    for (const item of Array.from(items)) {
      if (item.type.startsWith('image/')) {
        e.preventDefault();
        const file = item.getAsFile();
        if (file) {
          setIsProcessing(true);
          try {
            const attachment = await processFile(file);
            if (attachment) {
              setAttachments(prev => [...prev, attachment]);
            }
          } finally {
            setIsProcessing(false);
          }
        }
        break;
      }
    }
  }, [processFile]);

  const handleDrop = useCallback(async (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();

    const files = e.dataTransfer.files;
    if (!files.length) return;

    setIsProcessing(true);
    try {
      for (const file of Array.from(files)) {
        const attachment = await processFile(file);
        if (attachment) {
          setAttachments(prev => [...prev, attachment]);
        }
      }
    } finally {
      setIsProcessing(false);
    }
  }, [processFile]);

  const handleDragOver = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
  }, []);

  const removeAttachment = useCallback((id: string) => {
    setAttachments(prev => prev.filter(a => a.id !== id));
  }, []);

  const clearAttachments = useCallback(() => {
    setAttachments([]);
  }, []);

  const openFilePicker = useCallback(() => {
    fileInputRef.current?.click();
  }, []);

  return {
    attachments,
    setAttachments,
    isProcessing,
    fileInputRef,
    handleFileSelect,
    handlePaste,
    handleDrop,
    handleDragOver,
    removeAttachment,
    clearAttachments,
    openFilePicker,
  };
}
