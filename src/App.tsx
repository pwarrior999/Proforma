/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useMemo, useRef, useEffect } from 'react';
import { 
  Plus, 
  Trash2, 
  Download, 
  Upload, 
  Database, 
  FileText, 
  Calculator,
  Printer,
  ChevronRight,
  ChevronDown,
  Search,
  X,
  Settings,
  Layers,
  Maximize2,
  Minimize2,
  Weight,
  Copy,
  Image as ImageIcon
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import * as XLSX from 'xlsx';
import jsPDF from 'jspdf';
import html2canvas from 'html2canvas';
import { Specification, InvoiceItem, ProformaInvoice, AppDatabase } from './types';
import { OrderCopyImportModal } from './components/OrderCopyImportModal';

export default function App() {
  const getQualityColorClass = (quality?: 'PRE' | 'STD' | 'COM') => {
    if (quality === 'STD') return 'bg-yellow-100 border-yellow-300 text-yellow-800';
    if (quality === 'COM') return 'bg-red-100 border-red-200 text-red-700';
    return 'bg-emerald-100 border-emerald-300 text-emerald-800';
  };

  // --- State ---
  const [db, setDb] = useState<AppDatabase>(() => {
    const saved = localStorage.getItem('proforma_db');
    const defaultDb = {
      designNames: ['Statuario', 'Calacatta', 'Nero Marquina'],
      surfaces: ['Polished', 'Matt', 'Satin', 'High Gloss'],
      bodyTypes: ['Full Body', 'Color Body', 'GVT/PGVT'],
      specifications: [
        { id: '1', size: '600x1200', thickness: '9mm', sqFtPerBox: 15.5, weightPerBox: 28 },
        { id: '2', size: '800x1600', thickness: '9mm', sqFtPerBox: 27.55, weightPerBox: 52 }
      ]
    };
    
    if (saved) {
      const parsed = JSON.parse(saved);
      return {
        ...defaultDb,
        ...parsed,
        // Ensure arrays exist even if missing in old saved data
        designNames: parsed.designNames || defaultDb.designNames,
        surfaces: parsed.surfaces || defaultDb.surfaces,
        bodyTypes: parsed.bodyTypes || defaultDb.bodyTypes,
        specifications: parsed.specifications || defaultDb.specifications
      };
    }
    return defaultDb;
  });

  const [invoice, setInvoice] = useState<ProformaInvoice>({
    clientName: '',
    date: new Date().toISOString().split('T')[0],
    items: [],
    oldInvoiceDue: 0,
    oldOtherAmountDue: 0,
    chequeAdvanceAmount: 0,
    otherAdvanceAmount: 0
  });

  const [activeTab, setActiveTab] = useState<'database' | 'generator'>('generator');
  const [searchTerm, setSearchTerm] = useState('');
  const [isAddingSpec, setIsAddingSpec] = useState(false);
  const [isImportModalOpen, setIsImportModalOpen] = useState(false);
  const [isDataEntryPopupOpen, setIsDataEntryPopupOpen] = useState(false);
  const [newSpecForm, setNewSpecForm] = useState({
    size: '',
    thickness: '',
    sqFtPerBox: '',
    weightPerBox: ''
  });

  const invoiceRef = useRef<HTMLDivElement>(null);

  // --- Persistence ---
  useEffect(() => {
    localStorage.setItem('proforma_db', JSON.stringify(db));
  }, [db]);

  // --- Full-screen Data Entry Popup UX ---
  useEffect(() => {
    if (!isDataEntryPopupOpen) return;
    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';

    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !isImportModalOpen) {
        setIsDataEntryPopupOpen(false);
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => {
      document.body.style.overflow = prevOverflow;
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [isDataEntryPopupOpen, isImportModalOpen]);

  // --- Database Management ---
  const addDesignName = (name: string) => {
    if (!name || db.designNames.includes(name)) return;
    setDb(prev => ({ ...prev, designNames: [...prev.designNames, name] }));
  };

  const removeDesignName = (name: string) => {
    setDb(prev => ({ ...prev, designNames: prev.designNames.filter(n => n !== name) }));
  };

  const addSurface = (surface: string) => {
    if (!surface || db.surfaces.includes(surface)) return;
    setDb(prev => ({ ...prev, surfaces: [...prev.surfaces, surface] }));
  };

  const removeSurface = (surface: string) => {
    setDb(prev => ({ ...prev, surfaces: prev.surfaces.filter(s => s !== surface) }));
  };

  const addBodyType = (type: string) => {
    if (!type || db.bodyTypes.includes(type)) return;
    setDb(prev => ({ ...prev, bodyTypes: [...prev.bodyTypes, type] }));
  };

  const removeBodyType = (type: string) => {
    setDb(prev => ({ ...prev, bodyTypes: prev.bodyTypes.filter(t => t !== type) }));
  };

  const submitNewSpec = () => {
    if (!newSpecForm.size || !newSpecForm.thickness || !newSpecForm.sqFtPerBox || !newSpecForm.weightPerBox) {
      alert('Please fill in all specification fields.');
      return;
    }
    const newSpec: Specification = {
      id: crypto.randomUUID(),
      size: newSpecForm.size,
      thickness: newSpecForm.thickness,
      sqFtPerBox: parseFloat(newSpecForm.sqFtPerBox),
      weightPerBox: parseFloat(newSpecForm.weightPerBox)
    };
    setDb(prev => ({ ...prev, specifications: [...prev.specifications, newSpec] }));
    setIsAddingSpec(false);
    setNewSpecForm({ size: '', thickness: '', sqFtPerBox: '', weightPerBox: '' });
  };

  const updateSpec = (id: string, field: keyof Specification, value: any) => {
    setDb(prev => ({
      ...prev,
      specifications: prev.specifications.map(s => s.id === id ? { ...s, [field]: value } : s)
    }));
  };

  const removeSpec = (id: string) => {
    setDb(prev => ({ ...prev, specifications: prev.specifications.filter(s => s.id !== id) }));
  };

  const handleSpecUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        const jsonData = XLSX.utils.sheet_to_json(worksheet) as any[];
        
        const newSpecs: Specification[] = jsonData.map((row: any) => ({
          id: crypto.randomUUID(),
          size: row['Size'] || row.size || '',
          thickness: row['Thickness'] || row.thickness || '',
          sqFtPerBox: parseFloat(row['Sq Ft per Box'] || row.sqFtPerBox || 0),
          weightPerBox: parseFloat(row['Weight per Box'] || row.weightPerBox || 0)
        }));

        setDb(prev => ({ ...prev, specifications: [...prev.specifications, ...newSpecs] }));
        alert(`Imported ${newSpecs.length} specifications!`);
      } catch (err) {
        alert('Error reading Excel file.');
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleSpecExport = () => {
    if (db.specifications.length === 0) {
      alert('No specifications to export.');
      return;
    }

    const exportData = db.specifications.map(spec => ({
      'Size': spec.size,
      'Thickness': spec.thickness,
      'Sq Ft per Box': spec.sqFtPerBox,
      'Weight per Box': spec.weightPerBox
    }));

    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Specifications');
    XLSX.writeFile(workbook, 'Specifications_Database.xlsx');
  };

  const exportFullDatabase = () => {
    const dataStr = JSON.stringify(db, null, 2);
    const dataUri = 'data:application/json;charset=utf-8,'+ encodeURIComponent(dataStr);
    const exportFileDefaultName = 'invoice_pro_database.json';

    const linkElement = document.createElement('a');
    linkElement.setAttribute('href', dataUri);
    linkElement.setAttribute('download', exportFileDefaultName);
    linkElement.click();
  };

  const importFullDatabase = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const content = evt.target?.result as string;
        const importedDb = JSON.parse(content);
        
        // Basic validation
        if (importedDb.designNames && importedDb.surfaces && importedDb.bodyTypes && importedDb.specifications) {
          setDb(importedDb);
          alert('Database imported successfully!');
        } else {
          alert('Invalid database file format.');
        }
      } catch (err) {
        alert('Error reading database file.');
      }
    };
    reader.readAsText(file);
  };

  // --- Invoice Logic ---
  const addInvoiceItem = () => {
    if (db.designNames.length === 0 || db.specifications.length === 0) {
      alert('Please configure Design Names and Specifications in the database first!');
      return;
    }
    const newItem: InvoiceItem = {
      id: crypto.randomUUID(),
      designName: db.designNames[0],
      surface: db.surfaces[0] || 'Polished',
      bodyType: db.bodyTypes[0] || 'Full Body',
      specId: db.specifications[0].id,
      noOfBoxes: 0,
      billRateSqFt: 0,
      sellRateSqFt: 0,
      quality: 'PRE'
    };
    setInvoice(prev => ({ ...prev, items: [...prev.items, newItem] }));
  };

  const updateInvoiceItem = (id: string, field: keyof InvoiceItem, value: any) => {
    setInvoice(prev => ({
      ...prev,
      items: prev.items.map(item => item.id === id ? { ...item, [field]: value } : item)
    }));
  };

  const removeInvoiceItem = (id: string) => {
    setInvoice(prev => ({
      ...prev,
      items: prev.items.filter(item => item.id !== id)
    }));
  };

  const handleOrderCopyImport = (payload: {
    clientName: string;
    date: string;
    oldInvoiceDue: number;
    oldOtherAmountDue: number;
    chequeAdvanceAmount: number;
    otherAdvanceAmount: number;
    items: InvoiceItem[];
    mode: 'replace' | 'append';
    addNewEntriesToDb: boolean;
  }) => {
    if (payload.addNewEntriesToDb && payload.items.length > 0) {
      const norm = (v: string) => v.toLowerCase().replace(/[^a-z0-9]/g, '');
      setDb(prev => {
        const designNames = [...prev.designNames];
        const surfaces = [...prev.surfaces];
        const bodyTypes = [...prev.bodyTypes];

        for (const item of payload.items) {
          if (item.designName && !designNames.some(d => norm(d) === norm(item.designName))) {
            designNames.push(item.designName);
          }
          if (item.surface && !surfaces.some(s => norm(s) === norm(item.surface))) {
            surfaces.push(item.surface);
          }
          if (item.bodyType && !bodyTypes.some(b => norm(b) === norm(item.bodyType))) {
            bodyTypes.push(item.bodyType);
          }
        }

        return { ...prev, designNames, surfaces, bodyTypes };
      });
    }

    setInvoice(prev => ({
      ...prev,
      clientName: payload.clientName || prev.clientName,
      date: payload.date || prev.date,
      oldInvoiceDue:
        payload.mode === 'replace'
          ? payload.oldInvoiceDue
          : payload.oldInvoiceDue > 0
            ? payload.oldInvoiceDue
            : prev.oldInvoiceDue,
      oldOtherAmountDue:
        payload.mode === 'replace'
          ? payload.oldOtherAmountDue
          : payload.oldOtherAmountDue > 0
            ? payload.oldOtherAmountDue
            : prev.oldOtherAmountDue,
      chequeAdvanceAmount:
        payload.mode === 'replace'
          ? payload.chequeAdvanceAmount
          : payload.chequeAdvanceAmount > 0
            ? payload.chequeAdvanceAmount
            : prev.chequeAdvanceAmount,
      otherAdvanceAmount:
        payload.mode === 'replace'
          ? payload.otherAdvanceAmount
          : payload.otherAdvanceAmount > 0
            ? payload.otherAdvanceAmount
            : prev.otherAdvanceAmount,
      items: payload.mode === 'replace' ? payload.items : [...prev.items, ...payload.items]
    }));
  };

  // --- Calculations ---
  const calculatedItems = useMemo(() => {
    return invoice.items.map(item => {
      const spec = db.specifications.find(s => s.id === item.specId);
      if (!spec) return null;

      const taxableAmount = Math.round((item.noOfBoxes * spec.sqFtPerBox * item.billRateSqFt) * 100) / 100;
      const cnAmount = Math.round((item.noOfBoxes * spec.sqFtPerBox * (item.sellRateSqFt - item.billRateSqFt)) * 100) / 100;
      const totalWeight = Math.round((item.noOfBoxes * spec.weightPerBox) * 100) / 100;
      const insurance = Math.round((taxableAmount * 0.007) * 100) / 100;
      const gst = Math.round(((taxableAmount + insurance) * 0.18) * 100) / 100;
      const billAmount = Math.round((taxableAmount + insurance + gst) * 100) / 100;

      return {
        ...item,
        spec,
        taxableAmount,
        cnAmount,
        totalWeight,
        insurance,
        gst,
        billAmount
      };
    }).filter(Boolean);
  }, [invoice.items, db.specifications]);

  const totals = useMemo(() => {
    const rawTotals = calculatedItems.reduce((acc, item) => {
      if (!item) return acc;
      const spec = db.specifications.find(s => s.id === item.specId);
      const sqFt = item.noOfBoxes * (spec?.sqFtPerBox || 0);
      return {
        taxable: acc.taxable + item.taxableAmount,
        cn: acc.cn + item.cnAmount,
        weight: acc.weight + item.totalWeight,
        insurance: acc.insurance + item.insurance,
        gst: acc.gst + item.gst,
        bill: acc.bill + item.billAmount,
        boxes: acc.boxes + item.noOfBoxes,
        sqFt: acc.sqFt + sqFt
      };
    }, { taxable: 0, cn: 0, weight: 0, insurance: 0, gst: 0, bill: 0, boxes: 0, sqFt: 0 });

    const billAmountDue = (rawTotals.bill + (invoice.oldInvoiceDue || 0)) - (invoice.chequeAdvanceAmount || 0);
    const otherAmountDue = (rawTotals.cn + (invoice.oldOtherAmountDue || 0)) - (invoice.otherAdvanceAmount || 0);

    return {
      taxable: Math.round(rawTotals.taxable * 100) / 100,
      cn: Math.round(rawTotals.cn * 100) / 100,
      weight: Math.round(rawTotals.weight * 100) / 100,
      insurance: Math.round(rawTotals.insurance * 100) / 100,
      gst: Math.round(rawTotals.gst * 100) / 100,
      bill: Math.round(rawTotals.bill * 100) / 100,
      boxes: rawTotals.boxes,
      sqFt: Math.round(rawTotals.sqFt * 100) / 100,
      billAmountDue: Math.round(billAmountDue * 100) / 100,
      otherAmountDue: Math.round(otherAmountDue * 100) / 100
    };
  }, [calculatedItems, invoice.oldInvoiceDue, invoice.oldOtherAmountDue, invoice.chequeAdvanceAmount, invoice.otherAdvanceAmount]);

  const generatePDF = async () => {
    if (!invoiceRef.current) return;
    try {
      const element = invoiceRef.current;
      const canvas = await html2canvas(element, { 
        scale: 2,
        useCORS: true,
        backgroundColor: '#ffffff',
        logging: false,
        width: element.offsetWidth,
        height: element.offsetHeight,
      });
      
      const imgData = canvas.toDataURL('image/png');
      const pdf = new jsPDF('p', 'mm', 'a4');
      const pageWidth = pdf.internal.pageSize.getWidth();
      const pageHeight = pdf.internal.pageSize.getHeight();
      
      const imgWidth = pageWidth;
      const imgHeight = (canvas.height * imgWidth) / canvas.width;
      
      let heightLeft = imgHeight;
      let position = 0;
      
      pdf.addImage(imgData, 'PNG', 0, position, imgWidth, imgHeight);
      heightLeft -= pageHeight;
      
      // Use a small threshold (5mm) to prevent blank pages due to rounding errors
      while (heightLeft > 5) {
        position = heightLeft - imgHeight;
        pdf.addPage();
        pdf.addImage(imgData, 'PNG', 0, position, imgWidth, imgHeight);
        heightLeft -= pageHeight;
      }
      
      pdf.save(`Proforma_${invoice.clientName || 'Invoice'}.pdf`);
    } catch (error) {
      console.error('PDF generation error:', error);
      alert('Failed to generate PDF. Please try again.');
    }
  };

  const copyAsImage = async () => {
    if (!invoiceRef.current) return;
    try {
      const canvas = await html2canvas(invoiceRef.current, { 
        scale: 3,
        useCORS: true,
        backgroundColor: '#ffffff',
        logging: false,
        windowWidth: 794,
      });
      canvas.toBlob(async (blob) => {
        if (blob) {
          try {
            const data = [new ClipboardItem({ 'image/png': blob })];
            await navigator.clipboard.write(data);
            alert('Invoice copied to clipboard as image!');
          } catch (err) {
            console.error('Clipboard error:', err);
            // Fallback for browsers that don't support ClipboardItem or have issues
            const url = canvas.toDataURL('image/png');
            const link = document.createElement('a');
            link.href = url;
            link.download = `Proforma_${invoice.clientName || 'Invoice'}.png`;
            link.click();
            alert('Clipboard copy failed. Downloaded image instead.');
          }
        }
      }, 'image/png');
    } catch (error) {
      console.error('Image capture error:', error);
      alert('Failed to capture invoice as image.');
    }
  };

  const renderProformaForm = (isPopup: boolean) => (
    <div className={`bg-white ${isPopup ? 'p-6 sm:p-8' : 'p-6'} rounded-2xl border border-slate-200 shadow-sm space-y-6`}>
      <div className={isPopup ? 'grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-4' : 'grid grid-cols-2 gap-4'}>
        <div className="space-y-1.5">
          <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">Client Name</label>
          <input
            type="text"
            placeholder="Enter client name"
            className="w-full px-4 py-2.5 bg-slate-50 border border-slate-100 rounded-xl focus:bg-white focus:border-indigo-500 transition-all outline-none"
            value={invoice.clientName}
            onChange={e => setInvoice({ ...invoice, clientName: e.target.value })}
          />
        </div>
        <div className="space-y-1.5">
          <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">Date</label>
          <input
            type="date"
            className="w-full px-4 py-2.5 bg-slate-50 border border-slate-100 rounded-xl focus:bg-white focus:border-indigo-500 transition-all outline-none"
            value={invoice.date}
            onChange={e => setInvoice({ ...invoice, date: e.target.value })}
          />
        </div>
        <div className="space-y-1.5">
          <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">Old Invoice Due</label>
          <input
            type="number"
            placeholder="0"
            className="w-full px-4 py-2.5 bg-slate-50 border border-slate-100 rounded-xl focus:bg-white focus:border-indigo-500 transition-all outline-none"
            value={invoice.oldInvoiceDue}
            onChange={e => setInvoice({ ...invoice, oldInvoiceDue: parseFloat(e.target.value) || 0 })}
          />
        </div>
        <div className="space-y-1.5">
          <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">Old Other Amount Due</label>
          <input
            type="number"
            placeholder="0"
            className="w-full px-4 py-2.5 bg-slate-50 border border-slate-100 rounded-xl focus:bg-white focus:border-indigo-500 transition-all outline-none"
            value={invoice.oldOtherAmountDue}
            onChange={e => setInvoice({ ...invoice, oldOtherAmountDue: parseFloat(e.target.value) || 0 })}
          />
        </div>
        <div className="space-y-1.5">
          <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">Cheque Advance Amount</label>
          <input
            type="number"
            placeholder="0"
            className="w-full px-4 py-2.5 bg-slate-50 border border-slate-100 rounded-xl focus:bg-white focus:border-indigo-500 transition-all outline-none"
            value={invoice.chequeAdvanceAmount}
            onChange={e => setInvoice({ ...invoice, chequeAdvanceAmount: parseFloat(e.target.value) || 0 })}
          />
        </div>
        <div className="space-y-1.5">
          <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">Other Advance Amount</label>
          <input
            type="number"
            placeholder="0"
            className="w-full px-4 py-2.5 bg-slate-50 border border-slate-100 rounded-xl focus:bg-white focus:border-indigo-500 transition-all outline-none"
            value={invoice.otherAdvanceAmount}
            onChange={e => setInvoice({ ...invoice, otherAdvanceAmount: parseFloat(e.target.value) || 0 })}
          />
        </div>
      </div>

      <div className="space-y-4">
        <div className="flex items-center justify-between">
          <h3 className="text-sm font-bold text-slate-700">
            Items {invoice.items.length > 0 && <span className="text-slate-400 font-medium">({invoice.items.length})</span>}
          </h3>
          <button
            type="button"
            onClick={addInvoiceItem}
            className="text-xs font-bold text-indigo-600 hover:text-indigo-700 flex items-center gap-1"
          >
            <Plus className="w-3.5 h-3.5" /> Add Item
          </button>
        </div>

        <div className="space-y-3">
          <AnimatePresence>
            {invoice.items.map((item, index) => {
              const spec = db.specifications.find(s => s.id === item.specId);
              const itemSqFt = spec ? item.noOfBoxes * spec.sqFtPerBox : 0;
              const itemWeight = spec ? item.noOfBoxes * spec.weightPerBox : 0;
              const itemAmount = itemSqFt * item.billRateSqFt;

              return (
                <motion.div
                  key={item.id}
                  initial={{ opacity: 0, scale: 0.98 }}
                  animate={{ opacity: 1, scale: 1 }}
                  exit={{ opacity: 0, scale: 0.98 }}
                  className="p-4 bg-slate-50 rounded-2xl border border-slate-100 space-y-3"
                >
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex flex-wrap items-center gap-3">
                      <span className="text-[10px] font-bold text-slate-400 uppercase">Item #{index + 1}</span>
                      {isPopup && spec && (
                        <span className="text-[11px] font-medium text-slate-500">
                          {itemSqFt.toFixed(2)} SqFt · {itemWeight.toFixed(1)} KG · <strong className="text-slate-700">₹{itemAmount.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</strong>
                        </span>
                      )}
                    </div>
                    <button
                      type="button"
                      onClick={() => removeInvoiceItem(item.id)}
                      className="text-slate-300 hover:text-red-500 transition-colors"
                      aria-label={`Remove item ${index + 1}`}
                    >
                      <X className="w-4 h-4" />
                    </button>
                  </div>
                  <div className={isPopup ? 'grid grid-cols-2 sm:grid-cols-4 xl:grid-cols-8 gap-3' : 'grid grid-cols-2 md:grid-cols-3 gap-3'}>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Design Name</label>
                      <select
                        className="w-full bg-white border border-slate-200 rounded-lg px-2 py-1.5 text-sm outline-none focus:border-indigo-500"
                        value={item.designName}
                        onChange={e => updateInvoiceItem(item.id, 'designName', e.target.value)}
                      >
                        {item.designName && !db.designNames.includes(item.designName) && (
                          <option value={item.designName}>{item.designName}</option>
                        )}
                        {db.designNames.map(name => (
                          <option key={name} value={name}>{name}</option>
                        ))}
                      </select>
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Quality</label>
                      <select
                        className={`w-full border rounded-lg px-2 py-1.5 text-sm font-bold outline-none focus:border-indigo-500 ${getQualityColorClass(item.quality || 'PRE')}`}
                        value={item.quality || 'PRE'}
                        onChange={e => updateInvoiceItem(item.id, 'quality', e.target.value)}
                      >
                        <option value="PRE" className="bg-emerald-100 text-emerald-800">PRE</option>
                        <option value="STD" className="bg-yellow-100 text-yellow-800">STD</option>
                        <option value="COM" className="bg-red-100 text-red-700">COM</option>
                      </select>
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Surface</label>
                      <select
                        className="w-full bg-white border border-slate-200 rounded-lg px-2 py-1.5 text-sm outline-none focus:border-indigo-500"
                        value={item.surface}
                        onChange={e => updateInvoiceItem(item.id, 'surface', e.target.value)}
                      >
                        {item.surface && !db.surfaces.includes(item.surface) && (
                          <option value={item.surface}>{item.surface}</option>
                        )}
                        {db.surfaces.map(s => (
                          <option key={s} value={s}>{s}</option>
                        ))}
                      </select>
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Body Type</label>
                      <select
                        className="w-full bg-white border border-slate-200 rounded-lg px-2 py-1.5 text-sm outline-none focus:border-indigo-500"
                        value={item.bodyType}
                        onChange={e => updateInvoiceItem(item.id, 'bodyType', e.target.value)}
                      >
                        {item.bodyType && !db.bodyTypes.includes(item.bodyType) && (
                          <option value={item.bodyType}>{item.bodyType}</option>
                        )}
                        {db.bodyTypes.map(t => (
                          <option key={t} value={t}>{t}</option>
                        ))}
                      </select>
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Size / Thickness</label>
                      <select
                        className="w-full bg-white border border-slate-200 rounded-lg px-2 py-1.5 text-sm outline-none focus:border-indigo-500"
                        value={item.specId}
                        onChange={e => updateInvoiceItem(item.id, 'specId', e.target.value)}
                      >
                        {db.specifications.map(specOption => (
                          <option key={specOption.id} value={specOption.id}>{specOption.size} ({specOption.thickness})</option>
                        ))}
                      </select>
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">No of Boxes</label>
                      <input
                        type="number"
                        className="w-full bg-white border border-slate-200 rounded-lg px-2 py-1.5 text-sm outline-none focus:border-indigo-500"
                        value={item.noOfBoxes}
                        onChange={e => updateInvoiceItem(item.id, 'noOfBoxes', parseFloat(e.target.value) || 0)}
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Bill Rate/SqFt</label>
                      <input
                        type="number"
                        className="w-full bg-white border border-slate-200 rounded-lg px-2 py-1.5 text-sm outline-none focus:border-indigo-500"
                        value={item.billRateSqFt}
                        onChange={e => updateInvoiceItem(item.id, 'billRateSqFt', parseFloat(e.target.value) || 0)}
                      />
                    </div>
                    <div className="space-y-1">
                      <label className="text-[10px] font-bold text-slate-400 uppercase">Sell Rate/SqFt</label>
                      <input
                        type="number"
                        className="w-full bg-white border border-slate-200 rounded-lg px-2 py-1.5 text-sm outline-none focus:border-indigo-500"
                        value={item.sellRateSqFt}
                        onChange={e => updateInvoiceItem(item.id, 'sellRateSqFt', parseFloat(e.target.value) || 0)}
                      />
                    </div>
                  </div>
                </motion.div>
              );
            })}
          </AnimatePresence>
          {invoice.items.length === 0 && (
            <div className="py-10 text-center border-2 border-dashed border-slate-100 rounded-2xl text-slate-400 text-sm">
              No items added yet. Click "Add Item" to begin.
            </div>
          )}
        </div>

        {!isPopup && invoice.items.length > 0 && (
          <div className="pt-6 border-t border-slate-100 flex flex-col items-end space-y-2">
            <div className="flex items-center gap-4">
              <span className="text-xs font-bold text-slate-900 uppercase">Total Bill:</span>
              <span className="text-xl font-black text-slate-900">₹{totals.bill.toLocaleString()}</span>
            </div>
            <div className="flex items-center gap-4">
              <span className="text-xs font-bold text-slate-900 uppercase">CN Amount:</span>
              <span className="text-lg font-bold text-slate-900">₹{totals.cn.toLocaleString()}</span>
            </div>
          </div>
        )}
      </div>
    </div>
  );

  return (
    <div className="min-h-screen bg-[#F8FAFC] text-slate-900 font-sans">
      {/* Sidebar Navigation */}
      <div className="fixed left-0 top-0 h-full w-64 bg-white border-r border-slate-200 p-6 hidden md:block">
        <div className="flex items-center gap-3 mb-10">
          <div className="w-10 h-10 bg-indigo-600 rounded-xl flex items-center justify-center text-white shadow-lg shadow-indigo-200">
            <Calculator className="w-6 h-6" />
          </div>
          <h1 className="font-bold text-lg tracking-tight">InvoicePro</h1>
        </div>

        <nav className="space-y-2">
          <button 
            onClick={() => setActiveTab('generator')}
            className={`w-full flex items-center gap-3 px-4 py-3 rounded-xl transition-all ${activeTab === 'generator' ? 'bg-indigo-50 text-indigo-600 font-semibold' : 'text-slate-500 hover:bg-slate-50'}`}
          >
            <FileText className="w-5 h-5" />
            Generator
          </button>
          <button 
            onClick={() => setActiveTab('database')}
            className={`w-full flex items-center gap-3 px-4 py-3 rounded-xl transition-all ${activeTab === 'database' ? 'bg-indigo-50 text-indigo-600 font-semibold' : 'text-slate-500 hover:bg-slate-50'}`}
          >
            <Database className="w-5 h-5" />
            Design Database
          </button>
        </nav>
      </div>

      {/* Main Content */}
      <main className="md:ml-64 p-8">
        <div className="max-w-6xl mx-auto">
          
          {activeTab === 'database' ? (
            <motion.div initial={{ opacity: 0, y: 10 }} animate={{ opacity: 1, y: 0 }} className="space-y-8">
              <div className="flex items-center justify-between">
                <div>
                  <h2 className="text-2xl font-bold">Design Database</h2>
                  <p className="text-slate-500 text-sm">Configure design names, surfaces, and specifications</p>
                </div>
                <div className="flex gap-3">
                  <button 
                    onClick={exportFullDatabase}
                    className="flex items-center gap-2 px-4 py-2 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 transition-all text-sm font-medium"
                  >
                    <Download className="w-4 h-4" />
                    Export Full DB
                  </button>
                  <label className="flex items-center gap-2 px-4 py-2 bg-white border border-slate-200 rounded-lg cursor-pointer hover:bg-slate-50 transition-all text-sm font-medium">
                    <Upload className="w-4 h-4" />
                    Import Full DB
                    <input type="file" className="hidden" accept=".json" onChange={importFullDatabase} />
                  </label>
                </div>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
                {/* Design Names Section */}
                <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm space-y-4">
                  <div className="flex items-center justify-between">
                    <h3 className="text-sm font-bold text-slate-700 flex items-center gap-2">
                      <Layers className="w-4 h-4 text-indigo-500" />
                      Design Names
                    </h3>
                  </div>
                  <div className="flex gap-2">
                    <input 
                      type="text" 
                      placeholder="Add new design name..."
                      className="flex-1 px-3 py-1.5 bg-slate-50 border border-slate-100 rounded-lg text-sm outline-none focus:bg-white focus:border-indigo-500"
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          addDesignName(e.currentTarget.value);
                          e.currentTarget.value = '';
                        }
                      }}
                    />
                  </div>
                  <div className="flex flex-wrap gap-2">
                    {db.designNames.map(name => (
                      <span key={name} className="px-3 py-1 bg-indigo-50 text-indigo-600 rounded-full text-xs font-medium flex items-center gap-1.5 group">
                        {name}
                        <button onClick={() => removeDesignName(name)} className="hover:text-red-500 opacity-0 group-hover:opacity-100 transition-all">
                          <X className="w-3 h-3" />
                        </button>
                      </span>
                    ))}
                  </div>
                </div>

                {/* Surface Types Section */}
                <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm space-y-4">
                  <div className="flex items-center justify-between">
                    <h3 className="text-sm font-bold text-slate-700 flex items-center gap-2">
                      <Settings className="w-4 h-4 text-emerald-500" />
                      Surface Types
                    </h3>
                  </div>
                  <div className="flex gap-2">
                    <input 
                      type="text" 
                      placeholder="Add new surface type..."
                      className="flex-1 px-3 py-1.5 bg-slate-50 border border-slate-100 rounded-lg text-sm outline-none focus:bg-white focus:border-indigo-500"
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          addSurface(e.currentTarget.value);
                          e.currentTarget.value = '';
                        }
                      }}
                    />
                  </div>
                  <div className="flex flex-wrap gap-2">
                    {db.surfaces.map(surface => (
                      <span key={surface} className="px-3 py-1 bg-emerald-50 text-emerald-600 rounded-full text-xs font-medium flex items-center gap-1.5 group">
                        {surface}
                        <button onClick={() => removeSurface(surface)} className="hover:text-red-500 opacity-0 group-hover:opacity-100 transition-all">
                          <X className="w-3 h-3" />
                        </button>
                      </span>
                    ))}
                  </div>
                </div>

                {/* Body Types Section */}
                <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm space-y-4">
                  <div className="flex items-center justify-between">
                    <h3 className="text-sm font-bold text-slate-700 flex items-center gap-2">
                      <Database className="w-4 h-4 text-rose-500" />
                      Body Types
                    </h3>
                  </div>
                  <div className="flex gap-2">
                    <input 
                      type="text" 
                      placeholder="Add new body type..."
                      className="flex-1 px-3 py-1.5 bg-slate-50 border border-slate-100 rounded-lg text-sm outline-none focus:bg-white focus:border-indigo-500"
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          addBodyType(e.currentTarget.value);
                          e.currentTarget.value = '';
                        }
                      }}
                    />
                  </div>
                  <div className="flex flex-wrap gap-2">
                    {db.bodyTypes.map(type => (
                      <span key={type} className="px-3 py-1 bg-rose-50 text-rose-600 rounded-full text-xs font-medium flex items-center gap-1.5 group">
                        {type}
                        <button onClick={() => removeBodyType(type)} className="hover:text-red-500 opacity-0 group-hover:opacity-100 transition-all">
                          <X className="w-3 h-3" />
                        </button>
                      </span>
                    ))}
                  </div>
                </div>
              </div>

              {/* Specifications Section */}
              <div className="bg-white rounded-2xl border border-slate-200 overflow-hidden shadow-sm">
                <div className="p-6 border-b border-slate-100 flex items-center justify-between">
                  <h3 className="text-sm font-bold text-slate-700 flex items-center gap-2">
                    <Maximize2 className="w-4 h-4 text-amber-500" />
                    Specifications (Size & Thickness Mapping)
                  </h3>
                  <div className="flex gap-3">
                    <label className="flex items-center gap-2 px-3 py-1.5 bg-slate-50 border border-slate-200 rounded-lg cursor-pointer hover:bg-slate-100 transition-all text-xs font-medium">
                      <Upload className="w-3 h-3" />
                      Import Specs
                      <input type="file" className="hidden" accept=".xlsx, .xls" onChange={handleSpecUpload} />
                    </label>
                    <button 
                      onClick={handleSpecExport}
                      className="flex items-center gap-2 px-3 py-1.5 bg-slate-50 border border-slate-200 rounded-lg hover:bg-slate-100 transition-all text-xs font-medium"
                    >
                      <Download className="w-3 h-3" />
                      Export Specs
                    </button>
                    <button 
                      onClick={() => setIsAddingSpec(true)}
                      className="flex items-center gap-2 px-3 py-1.5 bg-indigo-600 text-white rounded-lg hover:bg-indigo-700 transition-all text-xs font-medium"
                    >
                      <Plus className="w-3 h-3" />
                      Add Spec
                    </button>
                  </div>
                </div>

                <AnimatePresence>
                  {isAddingSpec && (
                    <motion.div 
                      initial={{ opacity: 0, height: 0 }}
                      animate={{ opacity: 1, height: 'auto' }}
                      exit={{ opacity: 0, height: 0 }}
                      className="bg-slate-50 border-b border-slate-100 overflow-hidden"
                    >
                      <div className="p-6 grid grid-cols-1 md:grid-cols-5 gap-4 items-end">
                        <div className="space-y-1">
                          <label className="text-[10px] font-bold text-slate-400 uppercase">Size (mm)</label>
                          <input 
                            type="text" 
                            placeholder="e.g. 600x1200"
                            className="w-full px-3 py-1.5 bg-white border border-slate-200 rounded-lg text-sm outline-none focus:border-indigo-500"
                            value={newSpecForm.size}
                            onChange={e => setNewSpecForm({...newSpecForm, size: e.target.value})}
                          />
                        </div>
                        <div className="space-y-1">
                          <label className="text-[10px] font-bold text-slate-400 uppercase">Thickness</label>
                          <input 
                            type="text" 
                            placeholder="e.g. 9mm"
                            className="w-full px-3 py-1.5 bg-white border border-slate-200 rounded-lg text-sm outline-none focus:border-indigo-500"
                            value={newSpecForm.thickness}
                            onChange={e => setNewSpecForm({...newSpecForm, thickness: e.target.value})}
                          />
                        </div>
                        <div className="space-y-1">
                          <label className="text-[10px] font-bold text-slate-400 uppercase">SqFt / Box</label>
                          <input 
                            type="number" 
                            placeholder="0.00"
                            className="w-full px-3 py-1.5 bg-white border border-slate-200 rounded-lg text-sm outline-none focus:border-indigo-500"
                            value={newSpecForm.sqFtPerBox}
                            onChange={e => setNewSpecForm({...newSpecForm, sqFtPerBox: e.target.value})}
                          />
                        </div>
                        <div className="space-y-1">
                          <label className="text-[10px] font-bold text-slate-400 uppercase">Weight / Box (KG)</label>
                          <input 
                            type="number" 
                            placeholder="0.00"
                            className="w-full px-3 py-1.5 bg-white border border-slate-200 rounded-lg text-sm outline-none focus:border-indigo-500"
                            value={newSpecForm.weightPerBox}
                            onChange={e => setNewSpecForm({...newSpecForm, weightPerBox: e.target.value})}
                          />
                        </div>
                        <div className="flex gap-2">
                          <button 
                            onClick={submitNewSpec}
                            className="flex-1 bg-indigo-600 text-white py-1.5 rounded-lg text-xs font-bold hover:bg-indigo-700 transition-all"
                          >
                            Save Spec
                          </button>
                          <button 
                            onClick={() => setIsAddingSpec(false)}
                            className="px-3 py-1.5 bg-white border border-slate-200 text-slate-400 rounded-lg hover:bg-slate-50 transition-all"
                          >
                            <X className="w-4 h-4" />
                          </button>
                        </div>
                      </div>
                    </motion.div>
                  )}
                </AnimatePresence>
                <div className="overflow-x-auto">
                  <table className="w-full text-sm text-left">
                    <thead className="bg-slate-50 text-slate-500 font-medium uppercase text-[10px] tracking-wider">
                      <tr>
                        <th className="px-6 py-4">Size (mm)</th>
                        <th className="px-6 py-4">Thickness</th>
                        <th className="px-6 py-4">SqFt / Box</th>
                        <th className="px-6 py-4">Weight / Box (KG)</th>
                        <th className="px-6 py-4 text-right">Action</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {db.specifications.map(spec => (
                        <tr key={spec.id} className="hover:bg-slate-50/50 transition-colors">
                          <td className="px-6 py-3">
                            <input 
                              type="text" 
                              value={spec.size} 
                              onChange={e => updateSpec(spec.id, 'size', e.target.value)}
                              className="w-full bg-transparent border-none focus:ring-0 font-medium"
                            />
                          </td>
                          <td className="px-6 py-3">
                            <input 
                              type="text" 
                              value={spec.thickness} 
                              onChange={e => updateSpec(spec.id, 'thickness', e.target.value)}
                              className="w-full bg-transparent border-none focus:ring-0"
                            />
                          </td>
                          <td className="px-6 py-3">
                            <input 
                              type="number" 
                              value={spec.sqFtPerBox} 
                              onChange={e => updateSpec(spec.id, 'sqFtPerBox', parseFloat(e.target.value) || 0)}
                              className="w-24 bg-transparent border-none focus:ring-0"
                            />
                          </td>
                          <td className="px-6 py-3">
                            <input 
                              type="number" 
                              value={spec.weightPerBox} 
                              onChange={e => updateSpec(spec.id, 'weightPerBox', parseFloat(e.target.value) || 0)}
                              className="w-24 bg-transparent border-none focus:ring-0"
                            />
                          </td>
                          <td className="px-6 py-3 text-right">
                            <button onClick={() => removeSpec(spec.id)} className="text-slate-300 hover:text-red-500 transition-colors">
                              <Trash2 className="w-4 h-4" />
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </motion.div>
          ) : (
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-8">
              {/* Generator Form */}
              <motion.div initial={{ opacity: 0, x: -20 }} animate={{ opacity: 1, x: 0 }} className="lg:col-span-7 space-y-6">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h2 className="text-2xl font-bold">New Proforma</h2>
                    <p className="text-slate-500 text-sm">Fill in the details to generate an invoice</p>
                  </div>
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={() => setIsDataEntryPopupOpen(true)}
                      className="inline-flex items-center gap-2 px-4 py-2 bg-indigo-600 text-white rounded-xl hover:bg-indigo-700 transition-all text-sm font-semibold shadow-xs"
                    >
                      <Maximize2 className="w-4 h-4" />
                      POPUP
                    </button>
                    <button
                      type="button"
                      onClick={() => setIsImportModalOpen(true)}
                      className="inline-flex items-center gap-2 px-4 py-2 bg-white border border-indigo-200 text-indigo-600 rounded-xl hover:bg-indigo-50 transition-all text-sm font-semibold shadow-xs"
                    >
                      <ImageIcon className="w-4 h-4" />
                      Import Order Copy
                    </button>
                  </div>
                </div>

                {renderProformaForm(false)}
              </motion.div>

              {/* Preview Panel */}
              <motion.div initial={{ opacity: 0, x: 20 }} animate={{ opacity: 1, x: 0 }} className="lg:col-span-5 space-y-6">
                <div className="flex items-center justify-between">
                  <h2 className="text-sm font-bold uppercase tracking-widest text-slate-400">Preview</h2>
                  <div className="flex gap-2">
                    <button onClick={() => window.print()} className="p-2 bg-white border border-slate-200 rounded-lg hover:bg-slate-50 transition-all">
                      <Printer className="w-4 h-4 text-slate-600" />
                    </button>
                    <button 
                      onClick={copyAsImage}
                      className="flex items-center gap-2 px-4 py-2 bg-white border border-slate-200 text-slate-600 rounded-lg hover:bg-slate-50 transition-all text-sm font-medium"
                    >
                      <Copy className="w-4 h-4" />
                      Copy Image
                    </button>
                    <button 
                      onClick={generatePDF}
                      className="flex items-center gap-2 px-4 py-2 bg-indigo-600 text-white rounded-lg hover:bg-indigo-700 transition-all text-sm font-medium shadow-lg shadow-indigo-100"
                    >
                      <Download className="w-4 h-4" />
                      Export PDF
                    </button>
                  </div>
                </div>

                <div 
                  ref={invoiceRef}
                  className="bg-white shadow-xl rounded-sm p-12 mx-auto w-[210mm] min-h-[297mm] text-[11px] leading-relaxed print:shadow-none print:p-0 invoice-capture-area flex flex-col border border-slate-100"
                  style={{ width: '210mm' }}
                >
                  <div className="text-center mb-8 pb-6 border-b-2 border-slate-900">
                    <h1 className="text-3xl font-black uppercase tracking-[0.2em] mb-2 text-slate-900">Proforma Invoice</h1>
                    <div className="flex justify-between items-center mt-4">
                      <div className="text-left">
                        <p className="text-[10px] font-bold text-slate-500 uppercase">Invoice No:</p>
                        <p className="font-bold text-slate-900">PI-{new Date().getFullYear()}-{Math.floor(1000 + Math.random() * 9000)}</p>
                      </div>
                      <div className="text-right">
                        <p className="text-[10px] font-bold text-slate-500 uppercase">Date:</p>
                        <p className="font-bold text-slate-900">{new Date(invoice.date).toLocaleDateString('en-IN', { day: '2-digit', month: 'long', year: 'numeric' })}</p>
                      </div>
                    </div>
                  </div>

                  <div className="mb-10">
                    <p className="font-bold text-slate-400 uppercase mb-2 text-xs tracking-wider">To:</p>
                    <p className="text-xl font-bold text-slate-900">{invoice.clientName || 'Valued Client'}</p>
                  </div>

                  <div className="flex-grow">
                    <table className="w-full mb-10 border border-slate-900 border-collapse table-fixed">
                      <thead>
                        <tr className="bg-slate-900 text-white">
                          <th className="border border-slate-900 px-2 py-3 font-bold uppercase w-[30%] text-[9px] tracking-wider text-left">Design / Size</th>
                          <th className="border border-slate-900 px-2 py-3 font-bold uppercase w-[10%] text-[9px] tracking-wider text-center">Boxes</th>
                          <th className="border border-slate-900 px-2 py-3 font-bold uppercase w-[12%] text-[9px] tracking-wider text-center">SqFt</th>
                          <th className="border border-slate-900 px-2 py-3 font-bold uppercase w-[16%] text-[9px] tracking-wider text-right">Bill Rate</th>
                          <th className="border border-slate-900 px-2 py-3 font-bold uppercase w-[16%] text-[9px] tracking-wider text-right">Sell Rate</th>
                          <th className="border border-slate-900 px-2 py-3 font-bold uppercase w-[16%] text-[9px] tracking-wider text-right">Amount</th>
                        </tr>
                      </thead>
                      <tbody>
                        {calculatedItems.map((item: any) => (
                          <tr key={item.id}>
                            <td className="border border-slate-900 p-2 align-top">
                              <p className="font-bold text-slate-900 text-[11px] flex items-center gap-1.5 flex-wrap">
                                <span>{item.designName}</span>
                                <span className={`inline-block border rounded px-1.5 py-0.5 text-[9px] font-bold leading-none ${getQualityColorClass(item.quality || 'PRE')}`}>
                                  {item.quality || 'PRE'}
                                </span>
                              </p>
                              <p className="text-slate-600 text-[9px] mt-0.5">{item.spec.size} | {item.surface} | {item.bodyType}</p>
                            </td>
                            <td className="border border-slate-900 p-2 text-center font-medium text-slate-700 align-top">{item.noOfBoxes}</td>
                            <td className="border border-slate-900 p-2 text-center font-medium text-slate-700 align-top">{(item.noOfBoxes * item.spec.sqFtPerBox).toFixed(2)}</td>
                            <td className="border border-slate-900 p-2 text-right font-medium text-slate-700 align-top">₹{item.billRateSqFt.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</td>
                            <td className="border border-slate-900 p-2 text-right font-medium text-slate-700 align-top">₹{item.sellRateSqFt.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</td>
                            <td className="border border-slate-900 p-2 text-right font-bold text-slate-900 align-top">₹{item.taxableAmount.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</td>
                          </tr>
                        ))}
                        {/* Totals Row */}
                        <tr className="bg-slate-50">
                          <td className="border border-slate-900 p-2 font-bold text-right uppercase text-[9px]">Total</td>
                          <td className="border border-slate-900 p-2 text-center font-bold">{totals.boxes}</td>
                          <td className="border border-slate-900 p-2 text-center font-bold">{totals.sqFt.toFixed(2)}</td>
                          <td className="border border-slate-900 p-2" colSpan={2}></td>
                          <td className="border border-slate-900 p-2 text-right font-bold">₹{totals.taxable.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</td>
                        </tr>
                      </tbody>
                    </table>
                  </div>

                  <div className="mt-auto pt-8 border-t border-slate-100">
                    <div className="flex justify-end mb-10">
                      <div className="w-64 space-y-2.5">
                        <div className="flex justify-between text-slate-600">
                          <span className="font-medium">Taxable Amount</span>
                          <span className="font-bold">₹{totals.taxable.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                        </div>
                        <div className="flex justify-between text-slate-600">
                          <span className="font-medium">Insurance (0.7%)</span>
                          <span className="font-bold">₹{totals.insurance.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                        </div>
                        <div className="flex justify-between text-slate-600">
                          <span className="font-medium">GST (18%)</span>
                          <span className="font-bold">₹{totals.gst.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                        </div>
                        <div className="flex justify-between pt-3 border-t border-slate-900">
                          <span className="font-black uppercase text-xs">Total Bill Amount</span>
                          <span className="text-sm font-black">₹{totals.bill.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                        </div>
                        
                        {invoice.oldInvoiceDue > 0 && (
                          <div className="flex justify-between text-slate-600">
                            <span className="font-medium">Old Invoice Due</span>
                            <span className="font-bold">₹{invoice.oldInvoiceDue.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                          </div>
                        )}
                        {invoice.chequeAdvanceAmount > 0 && (
                          <div className="flex justify-between text-red-600">
                            <span className="font-medium">Cheque Advance</span>
                            <span className="font-bold">- ₹{invoice.chequeAdvanceAmount.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                          </div>
                        )}
                        
                        {(invoice.oldInvoiceDue > 0 || invoice.chequeAdvanceAmount > 0) && (
                          <div className="flex justify-between pt-2 border-t border-slate-200 bg-indigo-50/50 px-2 py-1 rounded">
                            <span className="font-bold uppercase text-[10px] text-indigo-700">
                              {totals.billAmountDue >= 0 ? 'Total Bill Amount Due' : 'Total Bill Advance Amount'}
                            </span>
                            <span className="text-sm font-black text-indigo-700">
                              ₹{Math.abs(totals.billAmountDue).toLocaleString('en-IN', { minimumFractionDigits: 2 })}
                            </span>
                          </div>
                        )}

                        <div className="flex justify-between pt-6 border-t border-slate-900">
                          <span className="font-black uppercase text-xs">Other Amount (CN)</span>
                          <span className="text-sm font-black">₹{totals.cn.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                        </div>
                        {invoice.oldOtherAmountDue > 0 && (
                          <div className="flex justify-between text-slate-600">
                            <span className="font-medium">Old Other Due</span>
                            <span className="font-bold">₹{invoice.oldOtherAmountDue.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                          </div>
                        )}
                        {invoice.otherAdvanceAmount > 0 && (
                          <div className="flex justify-between text-red-600">
                            <span className="font-medium">Other Advance</span>
                            <span className="font-bold">- ₹{invoice.otherAdvanceAmount.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                          </div>
                        )}
                        
                        {(invoice.oldOtherAmountDue > 0 || invoice.otherAdvanceAmount > 0) && (
                          <div className="flex justify-between pt-2 border-t border-slate-200 bg-emerald-50/50 px-2 py-1 rounded">
                            <span className="font-bold uppercase text-[10px] text-emerald-700">
                              {totals.otherAmountDue >= 0 ? 'Total Other Amount Due' : 'Total Other Advance Amount'}
                            </span>
                            <span className="text-sm font-black text-emerald-700">
                              ₹{Math.abs(totals.otherAmountDue).toLocaleString('en-IN', { minimumFractionDigits: 2 })}
                            </span>
                          </div>
                        )}
                      </div>
                    </div>

                    <div className="flex justify-between items-end pt-8 border-t border-slate-100">
                      <div className="bg-slate-50 p-4 rounded-xl border border-slate-100">
                        <p className="font-bold uppercase text-slate-400 text-[10px] tracking-widest mb-1">Additional Info</p>
                        <p className="text-xl font-black text-red-600">TOTAL WEIGHT: {totals.weight.toLocaleString('en-IN', { minimumFractionDigits: 2 })} KG</p>
                      </div>
                      <div className="text-right space-y-2">
                        <div className="inline-block border-2 border-slate-900 bg-white text-slate-900 px-5 py-3 rounded-xl shadow-sm">
                          <p className="text-[13px] font-black uppercase tracking-tight">
                            {(invoice.oldInvoiceDue > 0 || invoice.chequeAdvanceAmount > 0) 
                              ? (totals.billAmountDue >= 0 ? 'Total Bill Due' : 'Total Bill Advance')
                              : 'Total Bill Amount'
                            }: <span className="text-indigo-700">₹{Math.abs(totals.billAmountDue).toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                          </p>
                          <p className="text-[13px] font-black uppercase tracking-tight mt-1.5 pt-1.5 border-t border-slate-100">
                            {(invoice.oldOtherAmountDue > 0 || invoice.otherAdvanceAmount > 0)
                              ? (totals.otherAmountDue >= 0 ? 'Total Other Due' : 'Total Other Advance')
                              : 'Total Other Amount (CN)'
                            }: <span className="text-emerald-700">₹{Math.abs(totals.otherAmountDue).toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                          </p>
                        </div>
                      </div>
                    </div>
                  </div>
                </div>
              </motion.div>
            </div>
          )}
        </div>
      </main>

      <AnimatePresence>
        {isDataEntryPopupOpen && (
          <motion.div
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            transition={{ duration: 0.16 }}
            className="fixed inset-0 z-40 bg-[#F8FAFC] flex flex-col print:hidden"
          >
            {/* Popup Header */}
            <div className="bg-white border-b border-slate-200 px-6 py-4 flex flex-wrap items-center justify-between gap-3 shrink-0">
              <div className="flex items-center gap-3">
                <div className="w-9 h-9 bg-indigo-600 rounded-xl flex items-center justify-center text-white shadow-sm">
                  <FileText className="w-5 h-5" />
                </div>
                <div>
                  <h2 className="text-lg font-bold text-slate-900 leading-tight">New Proforma — Data Entry</h2>
                  <p className="text-xs text-slate-500">Changes sync live with your invoice preview</p>
                </div>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => setIsImportModalOpen(true)}
                  className="inline-flex items-center gap-2 px-4 py-2 bg-white border border-indigo-200 text-indigo-600 rounded-xl hover:bg-indigo-50 transition-all text-sm font-semibold"
                >
                  <ImageIcon className="w-4 h-4" />
                  Import Order Copy
                </button>
                <button
                  type="button"
                  onClick={addInvoiceItem}
                  className="inline-flex items-center gap-2 px-4 py-2 bg-white border border-slate-200 text-slate-700 rounded-xl hover:bg-slate-50 transition-all text-sm font-semibold"
                >
                  <Plus className="w-4 h-4" />
                  Add Item
                </button>
                <button
                  type="button"
                  onClick={() => setIsDataEntryPopupOpen(false)}
                  className="inline-flex items-center gap-2 px-4 py-2 bg-indigo-600 text-white rounded-xl hover:bg-indigo-700 transition-all text-sm font-semibold shadow-sm"
                >
                  <Minimize2 className="w-4 h-4" />
                  Close Popup
                </button>
              </div>
            </div>

            {/* Popup Scrollable Content */}
            <div className="flex-1 overflow-y-auto p-6">
              <div className="max-w-[1440px] mx-auto">
                {renderProformaForm(true)}
              </div>
            </div>

            {/* Popup Sticky Totals Footer */}
            <div className="bg-white border-t border-slate-200 px-6 py-4 flex flex-wrap items-center justify-between gap-4 shrink-0">
              <div className="flex flex-wrap items-center gap-x-6 gap-y-2 text-sm">
                <div>
                  <span className="text-[10px] font-bold text-slate-400 uppercase block">Total Boxes</span>
                  <span className="font-bold text-slate-900">{totals.boxes}</span>
                </div>
                <div>
                  <span className="text-[10px] font-bold text-slate-400 uppercase block">Total SqFt</span>
                  <span className="font-bold text-slate-900">{totals.sqFt.toFixed(2)}</span>
                </div>
                <div>
                  <span className="text-[10px] font-bold text-slate-400 uppercase block">Total Weight</span>
                  <span className="font-bold text-red-600">{totals.weight.toLocaleString('en-IN', { minimumFractionDigits: 2 })} KG</span>
                </div>
                <div>
                  <span className="text-[10px] font-bold text-slate-400 uppercase block">Total Bill</span>
                  <span className="font-black text-indigo-700">₹{totals.bill.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                </div>
                <div>
                  <span className="text-[10px] font-bold text-slate-400 uppercase block">Other Amount (CN)</span>
                  <span className="font-black text-emerald-700">₹{totals.cn.toLocaleString('en-IN', { minimumFractionDigits: 2 })}</span>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setIsDataEntryPopupOpen(false)}
                className="px-6 py-2.5 bg-slate-900 text-white rounded-xl hover:bg-slate-800 transition-all text-sm font-semibold"
              >
                Done &amp; View Preview
              </button>
            </div>
          </motion.div>
        )}
      </AnimatePresence>

      <OrderCopyImportModal
        isOpen={isImportModalOpen}
        onClose={() => setIsImportModalOpen(false)}
        db={db}
        hasExistingItems={invoice.items.length > 0}
        onImport={handleOrderCopyImport}
      />
    </div>
  );
}
