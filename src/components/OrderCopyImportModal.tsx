import React, { useState, useRef, useEffect, useMemo, useCallback } from 'react';
import { motion, AnimatePresence } from 'motion/react';
import {
  X,
  Upload,
  Image as ImageIcon,
  Loader2,
  AlertCircle,
  Check,
  RotateCcw,
  Eye,
  EyeOff,
  ArrowRight,
  Trash2,
} from 'lucide-react';
import type { AppDatabase, ExtractedOrderData, InvoiceItem, Specification } from '../types';

interface OrderCopyImportModalProps {
  isOpen: boolean;
  onClose: () => void;
  db: AppDatabase;
  hasExistingItems: boolean;
  onImport: (payload: {
    clientName: string;
    date: string;
    oldInvoiceDue: number;
    oldOtherAmountDue: number;
    chequeAdvanceAmount: number;
    otherAdvanceAmount: number;
    items: InvoiceItem[];
    mode: 'replace' | 'append';
    addNewEntriesToDb: boolean;
  }) => void;
}

interface ReviewItem {
  tempId: string;
  selected: boolean;
  designName: string;
  quality: 'PRE' | 'STD' | 'COM';
  surface: string;
  bodyType: string;
  printedSize: string;
  printedThickness: string;
  specId: string;
  specMatched: boolean;
  noOfBoxes: number;
  billRateSqFt: number;
  sellRateSqFt: number;
}

const ALLOWED_TYPES = ['image/jpeg', 'image/png', 'image/webp', 'image/gif'];
const MAX_FILE_BYTES = 10 * 1024 * 1024;
const MAX_IMAGE_DIMENSION = 1600;
const COMPRESS_THRESHOLD_BYTES = 600 * 1024;
const GLOSSY_SERIES_REGEX = /class\s*tone|nano\s*series/i;

function getQualityClass(quality: 'PRE' | 'STD' | 'COM'): string {
  if (quality === 'STD') return 'bg-yellow-100 border-yellow-300 text-yellow-800';
  if (quality === 'COM') return 'bg-red-100 border-red-200 text-red-700';
  return 'bg-emerald-100 border-emerald-300 text-emerald-800';
}

function normalizeText(value: string): string {
  return value.toLowerCase().replace(/[^a-z0-9]/g, '');
}

function findExistingMatch(list: string[], candidate: string): string | null {
  const norm = normalizeText(candidate);
  if (!norm) return null;
  return list.find((entry) => normalizeText(entry) === norm) ?? null;
}

function normalizeSurfaceName(rawSurface: string, surfaces: string[]): string {
  const trimmed = rawSurface.trim();
  if (GLOSSY_SERIES_REGEX.test(trimmed)) {
    return findExistingMatch(surfaces, 'Glossy') ?? 'Glossy';
  }
  return findExistingMatch(surfaces, trimmed) ?? trimmed;
}

function normalizeSize(size: string): string {
  return size
    .toLowerCase()
    .replace(/mm|cm|ft|inch|in|\s/g, '')
    .replace(/[×*xX]/g, 'x');
}

function resolveSpec(
  specs: Specification[],
  matchedSpecId: string,
  printedSize: string,
  printedThickness: string
): { specId: string; matched: boolean } {
  if (matchedSpecId && specs.some((s) => s.id === matchedSpecId)) {
    return { specId: matchedSpecId, matched: true };
  }

  const targetSize = normalizeSize(printedSize);
  const targetThick = normalizeText(printedThickness);

  if (targetSize) {
    const exactBoth = specs.find(
      (s) =>
        normalizeSize(s.size) === targetSize &&
        (!targetThick || normalizeText(s.thickness) === targetThick)
    );
    if (exactBoth) return { specId: exactBoth.id, matched: true };

    const exactSize = specs.find((s) => normalizeSize(s.size) === targetSize);
    if (exactSize) return { specId: exactSize.id, matched: true };
  }

  return { specId: specs[0]?.id ?? '', matched: false };
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function prepareImageForUpload(
  dataUrl: string,
  mime: string,
  fileBytes: number
): Promise<{ base64: string; mimeType: string; previewUrl: string }> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const needsResize = img.width > MAX_IMAGE_DIMENSION || img.height > MAX_IMAGE_DIMENSION;
      const needsCompress = fileBytes > COMPRESS_THRESHOLD_BYTES;

      if (!needsResize && !needsCompress) {
        const base64 = dataUrl.includes(',') ? dataUrl.split(',')[1] : '';
        resolve({ base64, mimeType: mime, previewUrl: dataUrl });
        return;
      }

      const scale = Math.min(1, MAX_IMAGE_DIMENSION / Math.max(img.width, img.height));
      const targetW = Math.max(1, Math.round(img.width * scale));
      const targetH = Math.max(1, Math.round(img.height * scale));
      const canvas = document.createElement('canvas');
      canvas.width = targetW;
      canvas.height = targetH;
      const ctx = canvas.getContext('2d');
      if (!ctx) {
        const base64 = dataUrl.includes(',') ? dataUrl.split(',')[1] : '';
        resolve({ base64, mimeType: mime, previewUrl: dataUrl });
        return;
      }
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, targetW, targetH);
      ctx.drawImage(img, 0, 0, targetW, targetH);
      const outUrl = canvas.toDataURL('image/jpeg', 0.85);
      const outBase64 = outUrl.includes(',') ? outUrl.split(',')[1] : '';
      resolve({ base64: outBase64, mimeType: 'image/jpeg', previewUrl: outUrl });
    };
    img.onerror = () => {
      const base64 = dataUrl.includes(',') ? dataUrl.split(',')[1] : '';
      resolve({ base64, mimeType: mime, previewUrl: dataUrl });
    };
    img.src = dataUrl;
  });
}

export function OrderCopyImportModal({
  isOpen,
  onClose,
  db,
  hasExistingItems,
  onImport,
}: OrderCopyImportModalProps) {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const abortControllerRef = useRef<AbortController | null>(null);

  const [step, setStep] = useState<'upload' | 'review'>('upload');
  const [imagePreviewUrl, setImagePreviewUrl] = useState<string>('');
  const [imageBase64, setImageBase64] = useState<string>('');
  const [imageMimeType, setImageMimeType] = useState<string>('');
  const [fileName, setFileName] = useState<string>('');
  const [fileSize, setFileSize] = useState<number>(0);
  const [isDragging, setIsDragging] = useState(false);
  const [isExtracting, setIsExtracting] = useState(false);
  const [error, setError] = useState<string>('');
  const [showImageInReview, setShowImageInReview] = useState(false);

  // Review state
  const [clientName, setClientName] = useState('');
  const [date, setDate] = useState('');
  const [oldInvoiceDue, setOldInvoiceDue] = useState(0);
  const [oldOtherAmountDue, setOldOtherAmountDue] = useState(0);
  const [chequeAdvanceAmount, setChequeAdvanceAmount] = useState(0);
  const [otherAdvanceAmount, setOtherAdvanceAmount] = useState(0);
  const [notes, setNotes] = useState('');
  const [reviewItems, setReviewItems] = useState<ReviewItem[]>([]);
  const [importMode, setImportMode] = useState<'replace' | 'append'>('replace');
  const [addNewEntriesToDb, setAddNewEntriesToDb] = useState(true);

  const resetAll = useCallback(() => {
    if (abortControllerRef.current) {
      abortControllerRef.current.abort();
      abortControllerRef.current = null;
    }
    setStep('upload');
    setImagePreviewUrl('');
    setImageBase64('');
    setImageMimeType('');
    setFileName('');
    setFileSize(0);
    setIsDragging(false);
    setIsExtracting(false);
    setError('');
    setShowImageInReview(false);
    setClientName('');
    setDate('');
    setOldInvoiceDue(0);
    setOldOtherAmountDue(0);
    setChequeAdvanceAmount(0);
    setOtherAdvanceAmount(0);
    setNotes('');
    setReviewItems([]);
    setImportMode(hasExistingItems ? 'append' : 'replace');
    setAddNewEntriesToDb(true);
    if (fileInputRef.current) fileInputRef.current.value = '';
  }, [hasExistingItems]);

  useEffect(() => {
    if (isOpen) {
      setImportMode(hasExistingItems ? 'append' : 'replace');
    } else {
      resetAll();
    }
  }, [isOpen, hasExistingItems, resetAll]);

  const loadFile = useCallback((file: File) => {
    setError('');
    const mime = file.type === 'image/jpg' ? 'image/jpeg' : file.type;
    if (!ALLOWED_TYPES.includes(mime)) {
      setError('Unsupported file format. Please select a JPG, PNG, WebP, or GIF image.');
      return;
    }
    if (file.size > MAX_FILE_BYTES) {
      setError('Image is larger than 10 MB. Please choose a smaller screenshot or photo.');
      return;
    }

    const reader = new FileReader();
    reader.onload = async () => {
      const dataUrl = typeof reader.result === 'string' ? reader.result : '';
      if (!dataUrl.includes(',')) {
        setError('Could not read the selected image file.');
        return;
      }
      const prepared = await prepareImageForUpload(dataUrl, mime, file.size);
      if (!prepared.base64) {
        setError('Could not process the selected image file.');
        return;
      }
      setImagePreviewUrl(prepared.previewUrl);
      setImageBase64(prepared.base64);
      setImageMimeType(prepared.mimeType);
      setFileName(file.name || 'pasted-order-copy.png');
      setFileSize(file.size);
    };
    reader.onerror = () => {
      setError('Failed to read the image file. Please try again.');
    };
    reader.readAsDataURL(file);
  }, []);

  // Support pasting screenshots directly while the upload step is open
  useEffect(() => {
    if (!isOpen || step !== 'upload') return;
    const handlePaste = (e: ClipboardEvent) => {
      const items = e.clipboardData?.items;
      if (!items) return;
      for (const item of Array.from(items)) {
        if (item.type.startsWith('image/')) {
          const pastedFile = item.getAsFile();
          if (pastedFile) {
            e.preventDefault();
            loadFile(pastedFile);
          }
          break;
        }
      }
    };
    window.addEventListener('paste', handlePaste);
    return () => window.removeEventListener('paste', handlePaste);
  }, [isOpen, step, loadFile]);

  const handleExtract = async () => {
    if (!imageBase64 || !imageMimeType) return;
    setError('');
    setIsExtracting(true);
    const controller = new AbortController();
    abortControllerRef.current = controller;
    let didTimeout = false;
    const timeoutId = window.setTimeout(() => {
      didTimeout = true;
      controller.abort();
    }, 35000);

    try {
      const response = await fetch('/api/extract-order', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        signal: controller.signal,
        body: JSON.stringify({
          imageBase64,
          mimeType: imageMimeType,
          database: {
            designNames: db.designNames,
            surfaces: db.surfaces,
            bodyTypes: db.bodyTypes,
            specifications: db.specifications,
          },
        }),
      });

      const data = await response.json().catch(() => ({}));
      if (!response.ok) {
        throw new Error(
          typeof data?.error === 'string'
            ? data.error
            : `Failed to read order copy (HTTP ${response.status}).`
        );
      }

      const extracted = data as ExtractedOrderData;
      setClientName(extracted.clientName || '');
      setDate(extracted.date || '');
      setOldInvoiceDue(extracted.oldInvoiceDue || 0);
      setOldOtherAmountDue(extracted.oldOtherAmountDue || 0);
      setChequeAdvanceAmount(extracted.chequeAdvanceAmount || 0);
      setOtherAdvanceAmount(extracted.otherAdvanceAmount || 0);
      setNotes(extracted.notes || '');

      const mappedItems: ReviewItem[] = (extracted.items || []).map((raw) => {
        const matchedDesign = findExistingMatch(db.designNames, raw.designName);
        const normalizedSurface = normalizeSurfaceName(raw.surface, db.surfaces);
        const matchedBody = findExistingMatch(db.bodyTypes, raw.bodyType);
        const resolved = resolveSpec(
          db.specifications,
          raw.matchedSpecId,
          raw.size,
          raw.thickness
        );

        return {
          tempId: crypto.randomUUID(),
          selected: true,
          designName: matchedDesign ?? raw.designName,
          quality: raw.quality || 'PRE',
          surface: normalizedSurface || db.surfaces[0] || 'Polished',
          bodyType: matchedBody ?? (raw.bodyType || db.bodyTypes[0] || 'Full Body'),
          printedSize: raw.size || '',
          printedThickness: raw.thickness || '',
          specId: resolved.specId,
          specMatched: resolved.matched,
          noOfBoxes: raw.noOfBoxes || 0,
          billRateSqFt: raw.billRateSqFt || 0,
          sellRateSqFt: raw.sellRateSqFt || 0,
        };
      });

      setReviewItems(mappedItems);
      setStep('review');
    } catch (err) {
      if (err instanceof DOMException && err.name === 'AbortError') {
        if (didTimeout) {
          setError('Reading the order copy timed out. Please try again with a clearer image.');
        }
        return;
      }
      setError(
        err instanceof Error ? err.message : 'Something went wrong while reading the order copy.'
      );
    } finally {
      window.clearTimeout(timeoutId);
      if (abortControllerRef.current === controller) {
        abortControllerRef.current = null;
      }
      setIsExtracting(false);
    }
  };

  const updateReviewItem = <K extends keyof ReviewItem>(
    tempId: string,
    field: K,
    value: ReviewItem[K]
  ) => {
    setReviewItems((prev) =>
      prev.map((item) => {
        if (item.tempId !== tempId) return item;
        if (field === 'specId') {
          return { ...item, specId: value as string, specMatched: true };
        }
        return { ...item, [field]: value };
      })
    );
  };

  const removeReviewItem = (tempId: string) => {
    setReviewItems((prev) => prev.filter((item) => item.tempId !== tempId));
  };

  const selectedItems = useMemo(
    () => reviewItems.filter((item) => item.selected),
    [reviewItems]
  );

  const newEntryCounts = useMemo(() => {
    const newDesigns = new Set<string>();
    const newSurfaces = new Set<string>();
    const newBodies = new Set<string>();
    for (const item of selectedItems) {
      if (item.designName.trim() && !findExistingMatch(db.designNames, item.designName)) {
        newDesigns.add(item.designName.trim());
      }
      if (item.surface.trim() && !findExistingMatch(db.surfaces, item.surface)) {
        newSurfaces.add(item.surface.trim());
      }
      if (item.bodyType.trim() && !findExistingMatch(db.bodyTypes, item.bodyType)) {
        newBodies.add(item.bodyType.trim());
      }
    }
    return {
      designs: Array.from(newDesigns),
      surfaces: Array.from(newSurfaces),
      bodies: Array.from(newBodies),
      total: newDesigns.size + newSurfaces.size + newBodies.size,
    };
  }, [selectedItems, db]);

  const handleConfirmImport = () => {
    const itemsToImport: InvoiceItem[] = selectedItems.map((item) => ({
      id: crypto.randomUUID(),
      designName:
        findExistingMatch(db.designNames, item.designName) ?? item.designName.trim(),
      quality: item.quality,
      surface: findExistingMatch(db.surfaces, item.surface) ?? item.surface.trim(),
      bodyType: findExistingMatch(db.bodyTypes, item.bodyType) ?? item.bodyType.trim(),
      specId: item.specId || db.specifications[0]?.id || '',
      noOfBoxes: item.noOfBoxes,
      billRateSqFt: item.billRateSqFt,
      sellRateSqFt: item.sellRateSqFt,
    }));

    onImport({
      clientName: clientName.trim(),
      date: date.trim(),
      oldInvoiceDue,
      oldOtherAmountDue,
      chequeAdvanceAmount,
      otherAdvanceAmount,
      items: itemsToImport,
      mode: importMode,
      addNewEntriesToDb,
    });
    onClose();
  };

  return (
    <AnimatePresence>
      {isOpen && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-xs"
          onClick={onClose}
        >
          <motion.div
            initial={{ opacity: 0, scale: 0.96, y: 8 }}
            animate={{ opacity: 1, scale: 1, y: 0 }}
            exit={{ opacity: 0, scale: 0.96, y: 8 }}
            transition={{ duration: 0.18 }}
            onClick={(e) => e.stopPropagation()}
            className={`bg-white rounded-2xl border border-slate-200 shadow-2xl w-full flex flex-col max-h-[90vh] overflow-hidden ${
              step === 'review' ? 'max-w-5xl' : 'max-w-xl'
            }`}
          >
            {/* Header */}
            <div className="px-6 py-4 border-b border-slate-100 flex items-center justify-between shrink-0">
              <div className="flex items-center gap-3">
                <div className="w-9 h-9 bg-indigo-50 text-indigo-600 rounded-xl flex items-center justify-center">
                  <ImageIcon className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="text-base font-bold text-slate-900">
                    {step === 'upload' ? 'Import Order Copy' : 'Review Extracted Order'}
                  </h3>
                  <p className="text-xs text-slate-500">
                    {step === 'upload'
                      ? 'Upload or paste a screenshot/photo of your order copy'
                      : 'Verify the extracted fields before importing into New Proforma'}
                  </p>
                </div>
              </div>
              <button
                onClick={onClose}
                className="p-2 text-slate-400 hover:text-slate-600 hover:bg-slate-50 rounded-lg transition-colors"
                aria-label="Close modal"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* Body */}
            <div className="p-6 overflow-y-auto flex-1 space-y-5">
              {error && (
                <div className="flex items-start gap-2.5 p-3.5 bg-red-50 border border-red-200 rounded-xl text-sm text-red-700">
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                  <span>{error}</span>
                </div>
              )}

              {step === 'upload' ? (
                <div className="space-y-4">
                  {!imagePreviewUrl ? (
                    <div
                      onDragOver={(e) => {
                        e.preventDefault();
                        setIsDragging(true);
                      }}
                      onDragLeave={() => setIsDragging(false)}
                      onDrop={(e) => {
                        e.preventDefault();
                        setIsDragging(false);
                        const dropped = e.dataTransfer.files?.[0];
                        if (dropped) loadFile(dropped);
                      }}
                      onClick={() => fileInputRef.current?.click()}
                      className={`border-2 border-dashed rounded-2xl p-10 text-center cursor-pointer transition-all ${
                        isDragging
                          ? 'border-indigo-500 bg-indigo-50/60'
                          : 'border-slate-200 bg-slate-50/70 hover:border-indigo-300 hover:bg-indigo-50/30'
                      }`}
                    >
                      <div className="w-12 h-12 mx-auto mb-3 bg-white border border-slate-200 rounded-xl flex items-center justify-center text-indigo-600 shadow-xs">
                        <Upload className="w-6 h-6" />
                      </div>
                      <p className="text-sm font-semibold text-slate-800">
                        Click to upload, drag & drop, or paste (Ctrl+V)
                      </p>
                      <p className="text-xs text-slate-500 mt-1">
                        JPG, PNG, WebP, or GIF up to 10 MB
                      </p>
                    </div>
                  ) : (
                    <div className="space-y-3">
                      <div className="relative bg-slate-50 border border-slate-200 rounded-2xl overflow-hidden flex items-center justify-center max-h-80">
                        <img
                          src={imagePreviewUrl}
                          alt="Uploaded order copy preview"
                          className="max-h-80 w-auto object-contain"
                        />
                      </div>
                      <div className="flex items-center justify-between text-xs text-slate-500 px-1">
                        <span className="truncate font-medium text-slate-700 max-w-xs">
                          {fileName} <span className="text-slate-400 font-normal">({formatBytes(fileSize)})</span>
                        </span>
                        <button
                          type="button"
                          onClick={() => {
                            setImagePreviewUrl('');
                            setImageBase64('');
                            setImageMimeType('');
                            setFileName('');
                            setFileSize(0);
                            setError('');
                            if (fileInputRef.current) fileInputRef.current.value = '';
                          }}
                          disabled={isExtracting}
                          className="text-indigo-600 hover:text-indigo-700 font-semibold disabled:opacity-50"
                        >
                          Change image
                        </button>
                      </div>
                    </div>
                  )}

                  <input
                    ref={fileInputRef}
                    type="file"
                    accept="image/jpeg,image/png,image/webp,image/gif"
                    className="hidden"
                    onChange={(e) => {
                      const file = e.target.files?.[0];
                      if (file) loadFile(file);
                    }}
                  />
                </div>
              ) : (
                <div className="space-y-5">
                  {/* Top action bar inside review */}
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => setStep('upload')}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-600 bg-slate-100 hover:bg-slate-200 rounded-lg transition-colors"
                      >
                        <RotateCcw className="w-3.5 h-3.5" />
                        Change Image
                      </button>
                      <button
                        type="button"
                        onClick={() => setShowImageInReview((v) => !v)}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-indigo-600 bg-indigo-50 hover:bg-indigo-100 rounded-lg transition-colors"
                      >
                        {showImageInReview ? (
                          <>
                            <EyeOff className="w-3.5 h-3.5" />
                            Hide Order Image
                          </>
                        ) : (
                          <>
                            <Eye className="w-3.5 h-3.5" />
                            View Order Image
                          </>
                        )}
                      </button>
                    </div>

                    {hasExistingItems && (
                      <div className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-0.5 text-xs font-medium">
                        <button
                          type="button"
                          onClick={() => setImportMode('append')}
                          className={`px-3 py-1 rounded-md transition-colors ${
                            importMode === 'append'
                              ? 'bg-white text-indigo-600 shadow-xs'
                              : 'text-slate-500 hover:text-slate-700'
                          }`}
                        >
                          Add to existing
                        </button>
                        <button
                          type="button"
                          onClick={() => setImportMode('replace')}
                          className={`px-3 py-1 rounded-md transition-colors ${
                            importMode === 'replace'
                              ? 'bg-white text-indigo-600 shadow-xs'
                              : 'text-slate-500 hover:text-slate-700'
                          }`}
                        >
                          Replace existing
                        </button>
                      </div>
                    )}
                  </div>

                  {showImageInReview && imagePreviewUrl && (
                    <div className="bg-slate-50 border border-slate-200 rounded-xl p-2 flex justify-center max-h-64 overflow-auto">
                      <img
                        src={imagePreviewUrl}
                        alt="Reference order copy"
                        className="max-h-60 w-auto object-contain rounded"
                      />
                    </div>
                  )}

                  {notes && (
                    <div className="p-3 bg-amber-50 border border-amber-200 rounded-xl text-xs text-amber-800 flex items-start gap-2">
                      <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-amber-600" />
                      <span>
                        <strong className="font-semibold">Note from scan:</strong> {notes}
                      </span>
                    </div>
                  )}

                  {/* Header details */}
                  <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-3 bg-slate-50 p-4 rounded-xl border border-slate-100">
                    <div className="col-span-2 space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Client Name</label>
                      <input
                        type="text"
                        value={clientName}
                        onChange={(e) => setClientName(e.target.value)}
                        placeholder="Keep existing"
                        className="w-full px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-sm outline-none focus:border-indigo-500"
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Date</label>
                      <input
                        type="date"
                        value={date}
                        onChange={(e) => setDate(e.target.value)}
                        className="w-full px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-sm outline-none focus:border-indigo-500"
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Old Inv. Due</label>
                      <input
                        type="number"
                        value={oldInvoiceDue}
                        onChange={(e) => setOldInvoiceDue(parseFloat(e.target.value) || 0)}
                        className="w-full px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-sm outline-none focus:border-indigo-500"
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Cheque Adv.</label>
                      <input
                        type="number"
                        value={chequeAdvanceAmount}
                        onChange={(e) => setChequeAdvanceAmount(parseFloat(e.target.value) || 0)}
                        className="w-full px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-sm outline-none focus:border-indigo-500"
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Other Due / Adv.</label>
                      <div className="flex gap-1">
                        <input
                          type="number"
                          title="Old Other Amount Due"
                          placeholder="Due"
                          value={oldOtherAmountDue}
                          onChange={(e) => setOldOtherAmountDue(parseFloat(e.target.value) || 0)}
                          className="w-1/2 px-2 py-1.5 bg-white border border-slate-200 rounded-lg text-xs outline-none focus:border-indigo-500"
                        />
                        <input
                          type="number"
                          title="Other Advance Amount"
                          placeholder="Adv"
                          value={otherAdvanceAmount}
                          onChange={(e) => setOtherAdvanceAmount(parseFloat(e.target.value) || 0)}
                          className="w-1/2 px-2 py-1.5 bg-white border border-slate-200 rounded-lg text-xs outline-none focus:border-indigo-500"
                        />
                      </div>
                    </div>
                  </div>

                  {/* Extracted items table */}
                  <div className="space-y-2">
                    <div className="flex items-center justify-between">
                      <h4 className="text-xs font-bold uppercase tracking-wider text-slate-500">
                        Extracted Items ({selectedItems.length} of {reviewItems.length} selected)
                      </h4>
                    </div>

                    {reviewItems.length === 0 ? (
                      <div className="py-8 text-center border-2 border-dashed border-slate-200 rounded-xl text-sm text-slate-500">
                        No line items were detected in this image. You can go back and try a clearer photo.
                      </div>
                    ) : (
                      <div className="border border-slate-200 rounded-xl overflow-x-auto">
                        <table className="w-full text-xs text-left min-w-[780px]">
                          <thead className="bg-slate-50 text-slate-500 uppercase text-[10px] tracking-wider border-b border-slate-200">
                            <tr>
                              <th className="px-2.5 py-2.5 w-8 text-center">
                                <input
                                  type="checkbox"
                                  checked={reviewItems.length > 0 && selectedItems.length === reviewItems.length}
                                  onChange={(e) => {
                                    const checked = e.target.checked;
                                    setReviewItems((prev) => prev.map((it) => ({ ...it, selected: checked })));
                                  }}
                                  className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                                />
                              </th>
                              <th className="px-2 py-2.5">Design Name</th>
                              <th className="px-2 py-2.5 w-20">Quality</th>
                              <th className="px-2 py-2.5 w-28">Surface</th>
                              <th className="px-2 py-2.5 w-28">Body Type</th>
                              <th className="px-2 py-2.5 w-36">Size / Thickness</th>
                              <th className="px-2 py-2.5 w-20">Boxes</th>
                              <th className="px-2 py-2.5 w-24">Bill Rate</th>
                              <th className="px-2 py-2.5 w-24">Sell Rate</th>
                              <th className="px-2 py-2.5 w-8"></th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            {reviewItems.map((item) => {
                              const isNewDesign =
                                item.designName.trim() &&
                                !findExistingMatch(db.designNames, item.designName);
                              const isNewSurface =
                                item.surface.trim() &&
                                !findExistingMatch(db.surfaces, item.surface);
                              const isNewBody =
                                item.bodyType.trim() &&
                                !findExistingMatch(db.bodyTypes, item.bodyType);

                              return (
                                <tr
                                  key={item.tempId}
                                  className={item.selected ? 'bg-white' : 'bg-slate-50/70 opacity-60'}
                                >
                                  <td className="px-2.5 py-2 text-center align-top pt-3">
                                    <input
                                      type="checkbox"
                                      checked={item.selected}
                                      onChange={(e) =>
                                        updateReviewItem(item.tempId, 'selected', e.target.checked)
                                      }
                                      className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                                    />
                                  </td>
                                  <td className="px-2 py-2 align-top">
                                    <input
                                      type="text"
                                      value={item.designName}
                                      onChange={(e) =>
                                        updateReviewItem(item.tempId, 'designName', e.target.value)
                                      }
                                      className="w-full px-2 py-1 border border-slate-200 rounded-md outline-none focus:border-indigo-500"
                                    />
                                    {isNewDesign && (
                                      <span className="inline-block mt-1 text-[10px] text-amber-700 font-medium">
                                        New design
                                      </span>
                                    )}
                                  </td>
                                  <td className="px-2 py-2 align-top">
                                    <select
                                      value={item.quality}
                                      onChange={(e) =>
                                        updateReviewItem(
                                          item.tempId,
                                          'quality',
                                          e.target.value as 'PRE' | 'STD' | 'COM'
                                        )
                                      }
                                      className={`w-full px-1.5 py-1 border rounded-md outline-none focus:border-indigo-500 font-bold ${getQualityClass(item.quality)}`}
                                    >
                                      <option value="PRE" className="bg-emerald-100 text-emerald-800">PRE</option>
                                      <option value="STD" className="bg-yellow-100 text-yellow-800">STD</option>
                                      <option value="COM" className="bg-red-100 text-red-700">COM</option>
                                    </select>
                                  </td>
                                  <td className="px-2 py-2 align-top">
                                    <input
                                      type="text"
                                      list="import-surface-options"
                                      value={item.surface}
                                      onChange={(e) =>
                                        updateReviewItem(item.tempId, 'surface', e.target.value)
                                      }
                                      className="w-full px-2 py-1 border border-slate-200 rounded-md outline-none focus:border-indigo-500"
                                    />
                                    {isNewSurface && (
                                      <span className="inline-block mt-1 text-[10px] text-amber-700 font-medium">
                                        New surface
                                      </span>
                                    )}
                                  </td>
                                  <td className="px-2 py-2 align-top">
                                    <input
                                      type="text"
                                      list="import-body-options"
                                      value={item.bodyType}
                                      onChange={(e) =>
                                        updateReviewItem(item.tempId, 'bodyType', e.target.value)
                                      }
                                      className="w-full px-2 py-1 border border-slate-200 rounded-md outline-none focus:border-indigo-500"
                                    />
                                    {isNewBody && (
                                      <span className="inline-block mt-1 text-[10px] text-amber-700 font-medium">
                                        New body
                                      </span>
                                    )}
                                  </td>
                                  <td className="px-2 py-2 align-top">
                                    <select
                                      value={item.specId}
                                      onChange={(e) =>
                                        updateReviewItem(item.tempId, 'specId', e.target.value)
                                      }
                                      className={`w-full px-1.5 py-1 border rounded-md outline-none focus:border-indigo-500 bg-white ${
                                        item.specMatched
                                          ? 'border-slate-200'
                                          : 'border-amber-400 bg-amber-50/40'
                                      }`}
                                    >
                                      {db.specifications.map((spec) => (
                                        <option key={spec.id} value={spec.id}>
                                          {spec.size} ({spec.thickness})
                                        </option>
                                      ))}
                                    </select>
                                    {!item.specMatched && item.printedSize && (
                                      <span className="inline-block mt-1 text-[10px] text-amber-700 font-medium">
                                        Copy: {item.printedSize}
                                        {item.printedThickness ? ` ${item.printedThickness}` : ''}
                                      </span>
                                    )}
                                  </td>
                                  <td className="px-2 py-2 align-top">
                                    <input
                                      type="number"
                                      value={item.noOfBoxes}
                                      onChange={(e) =>
                                        updateReviewItem(
                                          item.tempId,
                                          'noOfBoxes',
                                          parseFloat(e.target.value) || 0
                                        )
                                      }
                                      className="w-full px-2 py-1 border border-slate-200 rounded-md outline-none focus:border-indigo-500"
                                    />
                                  </td>
                                  <td className="px-2 py-2 align-top">
                                    <input
                                      type="number"
                                      value={item.billRateSqFt}
                                      onChange={(e) =>
                                        updateReviewItem(
                                          item.tempId,
                                          'billRateSqFt',
                                          parseFloat(e.target.value) || 0
                                        )
                                      }
                                      className="w-full px-2 py-1 border border-slate-200 rounded-md outline-none focus:border-indigo-500"
                                    />
                                  </td>
                                  <td className="px-2 py-2 align-top">
                                    <input
                                      type="number"
                                      value={item.sellRateSqFt}
                                      onChange={(e) =>
                                        updateReviewItem(
                                          item.tempId,
                                          'sellRateSqFt',
                                          parseFloat(e.target.value) || 0
                                        )
                                      }
                                      className="w-full px-2 py-1 border border-slate-200 rounded-md outline-none focus:border-indigo-500"
                                    />
                                  </td>
                                  <td className="px-2 py-2 align-top pt-2.5">
                                    <button
                                      type="button"
                                      onClick={() => removeReviewItem(item.tempId)}
                                      className="text-slate-300 hover:text-red-500 transition-colors"
                                      aria-label="Remove item"
                                    >
                                      <Trash2 className="w-3.5 h-3.5" />
                                    </button>
                                  </td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>

                        <datalist id="import-surface-options">
                          {db.surfaces.map((s) => (
                            <option key={s} value={s} />
                          ))}
                        </datalist>
                        <datalist id="import-body-options">
                          {db.bodyTypes.map((b) => (
                            <option key={b} value={b} />
                          ))}
                        </datalist>
                      </div>
                    )}

                    {newEntryCounts.total > 0 && (
                      <label className="flex items-center gap-2 text-xs text-slate-600 pt-1 cursor-pointer select-none">
                        <input
                          type="checkbox"
                          checked={addNewEntriesToDb}
                          onChange={(e) => setAddNewEntriesToDb(e.target.checked)}
                          className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                        />
                        <span>
                          Auto-add{' '}
                          <strong className="text-slate-800">{newEntryCounts.total}</strong> new{' '}
                          {newEntryCounts.total === 1 ? 'entry' : 'entries'} (
                          {[
                            newEntryCounts.designs.length > 0 &&
                              `${newEntryCounts.designs.length} design`,
                            newEntryCounts.surfaces.length > 0 &&
                              `${newEntryCounts.surfaces.length} surface`,
                            newEntryCounts.bodies.length > 0 &&
                              `${newEntryCounts.bodies.length} body type`,
                          ]
                            .filter(Boolean)
                            .join(', ')}
                          ) to Design Database so dropdowns display them
                        </span>
                      </label>
                    )}
                  </div>
                </div>
              )}
            </div>

            {/* Footer */}
            <div className="px-6 py-4 bg-slate-50 border-t border-slate-100 flex items-center justify-end gap-3 shrink-0">
              <button
                type="button"
                onClick={onClose}
                className="px-4 py-2 text-sm font-medium text-slate-600 hover:bg-slate-200/70 rounded-xl transition-colors"
              >
                Cancel
              </button>

              {step === 'upload' ? (
                <button
                  type="button"
                  onClick={handleExtract}
                  disabled={!imageBase64 || isExtracting}
                  className="inline-flex items-center gap-2 px-5 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold rounded-xl shadow-sm transition-colors disabled:opacity-50 disabled:cursor-not-allowed"
                >
                  {isExtracting ? (
                    <>
                      <Loader2 className="w-4 h-4 animate-spin" />
                      Reading Order Copy...
                    </>
                  ) : (
                    <>
                      Extract Order Details
                      <ArrowRight className="w-4 h-4" />
                    </>
                  )}
                </button>
              ) : (
                <button
                  type="button"
                  onClick={handleConfirmImport}
                  disabled={selectedItems.length === 0 && !clientName.trim() && !date.trim()}
                  className="inline-flex items-center gap-2 px-5 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold rounded-xl shadow-sm transition-colors disabled:opacity-50 disabled:cursor-not-allowed"
                >
                  <Check className="w-4 h-4" />
                  Import {selectedItems.length > 0 ? `${selectedItems.length} ` : ''}
                  {selectedItems.length === 1 ? 'Item' : 'Items'} into Proforma
                </button>
              )}
            </div>
          </motion.div>
        </div>
      )}
    </AnimatePresence>
  );
}
