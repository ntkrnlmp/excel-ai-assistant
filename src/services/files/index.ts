/**
 * File Processing Service
 *
 * Handles parsing of various file types for the AI assistant.
 */

import { ProcessedFile } from '../../runtime/types';

// Supported file extensions by type
const IMAGE_EXTENSIONS = ['jpg', 'jpeg', 'png', 'gif', 'webp'];
const PDF_EXTENSIONS = ['pdf'];
const EXCEL_EXTENSIONS = ['xlsx', 'xls', 'csv'];
const TEXT_EXTENSIONS = ['txt', 'md', 'json', 'xml', 'html', 'css', 'js', 'ts'];

/**
 * Get the file type category
 */
export function getFileType(file: File): 'image' | 'pdf' | 'excel' | 'text' {
  const extension = file.name.split('.').pop()?.toLowerCase() || '';

  if (IMAGE_EXTENSIONS.includes(extension)) return 'image';
  if (PDF_EXTENSIONS.includes(extension)) return 'pdf';
  if (EXCEL_EXTENSIONS.includes(extension)) return 'excel';
  return 'text';
}

/**
 * Process a file and return structured content for the AI
 */
export async function processFile(file: File): Promise<ProcessedFile> {
  const type = getFileType(file);

  switch (type) {
    case 'image':
      return processImage(file);
    case 'pdf':
      return processPdf(file);
    case 'excel':
      return processExcel(file);
    default:
      return processText(file);
  }
}

/**
 * Process an image file - convert to base64
 */
async function processImage(file: File): Promise<ProcessedFile> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      resolve({
        type: 'image',
        data: reader.result as string,
        mimeType: file.type,
        name: file.name,
      });
    };
    reader.onerror = () => reject(new Error('Failed to read image'));
    reader.readAsDataURL(file);
  });
}

/**
 * Process a PDF file - extract text content
 */
async function processPdf(file: File): Promise<ProcessedFile> {
  try {
    // Dynamic import to avoid bundling issues
    const pdfjsLib = await import('pdfjs-dist');

    // Set worker source
    pdfjsLib.GlobalWorkerOptions.workerSrc = `https://cdnjs.cloudflare.com/ajax/libs/pdf.js/${pdfjsLib.version}/pdf.worker.min.js`;

    const arrayBuffer = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;

    let fullText = `[PDF: ${file.name}]\n\n`;

    for (let i = 1; i <= pdf.numPages; i++) {
      const page = await pdf.getPage(i);
      const textContent = await page.getTextContent();
      const pageText = textContent.items
        .map((item: any) => item.str)
        .join(' ');
      fullText += `--- Page ${i} of ${pdf.numPages} ---\n${pageText}\n\n`;
    }

    return {
      type: 'text',
      content: fullText,
      name: file.name,
    };
  } catch (error) {
    console.error('PDF parsing error:', error);
    return {
      type: 'text',
      content: `[Could not parse PDF: ${file.name}. Error: ${error}]`,
      name: file.name,
    };
  }
}

/**
 * Process an Excel file - convert to text/CSV
 */
async function processExcel(file: File): Promise<ProcessedFile> {
  try {
    // Dynamic import to reduce bundle size
    const XLSX = await import('xlsx');

    const arrayBuffer = await file.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: 'array' });

    let fullText = `[Excel File: ${file.name}]\n\n`;

    for (const sheetName of workbook.SheetNames) {
      const sheet = workbook.Sheets[sheetName];
      const csv = XLSX.utils.sheet_to_csv(sheet);
      const rowCount = csv.split('\n').length;
      fullText += `--- Sheet: "${sheetName}" (${rowCount} rows) ---\n${csv}\n\n`;
    }

    return {
      type: 'text',
      content: fullText,
      name: file.name,
    };
  } catch (error) {
    console.error('Excel parsing error:', error);
    return {
      type: 'text',
      content: `[Could not parse Excel file: ${file.name}. Error: ${error}]`,
      name: file.name,
    };
  }
}

/**
 * Process a text file - read as UTF-8
 */
async function processText(file: File): Promise<ProcessedFile> {
  try {
    const content = await file.text();
    return {
      type: 'text',
      content: `[File: ${file.name}]\n\n${content}`,
      name: file.name,
    };
  } catch (error) {
    console.error('Text file error:', error);
    return {
      type: 'text',
      content: `[Could not read file: ${file.name}]`,
      name: file.name,
    };
  }
}

/**
 * Check if a file type is supported
 */
export function isFileSupported(file: File): boolean {
  const extension = file.name.split('.').pop()?.toLowerCase() || '';
  return (
    IMAGE_EXTENSIONS.includes(extension) ||
    PDF_EXTENSIONS.includes(extension) ||
    EXCEL_EXTENSIONS.includes(extension) ||
    TEXT_EXTENSIONS.includes(extension) ||
    file.type.startsWith('text/') ||
    file.type.startsWith('image/')
  );
}

/**
 * Get accepted file types for input element
 */
export function getAcceptedFileTypes(): string {
  return [
    ...IMAGE_EXTENSIONS.map((e) => `.${e}`),
    ...PDF_EXTENSIONS.map((e) => `.${e}`),
    ...EXCEL_EXTENSIONS.map((e) => `.${e}`),
    ...TEXT_EXTENSIONS.map((e) => `.${e}`),
  ].join(',');
}

/**
 * Format file size for display
 */
export function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}
