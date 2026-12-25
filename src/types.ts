export interface Specification {
  id: string;
  size: string;
  thickness: string;
  sqFtPerBox: number;
  weightPerBox: number;
}

export interface InvoiceItem {
  id: string;
  designName: string;
  surface: string;
  bodyType: string;
  specId: string; // References a Specification
  noOfBoxes: number;
  billRateSqFt: number;
  sellRateSqFt: number;
  quality: 'PRE' | 'STD' | 'COM';
}

export interface ProformaInvoice {
  clientName: string;
  date: string;
  items: InvoiceItem[];
  oldInvoiceDue?: number;
  oldOtherAmountDue?: number;
  chequeAdvanceAmount?: number;
  otherAdvanceAmount?: number;
}

export interface AppDatabase {
  designNames: string[];
  surfaces: string[];
  bodyTypes: string[];
  specifications: Specification[];
}

export interface ExtractedOrderItem {
  designName: string;
  quality: 'PRE' | 'STD' | 'COM';
  surface: string;
  bodyType: string;
  size: string;
  thickness: string;
  matchedSpecId: string;
  noOfBoxes: number;
  billRateSqFt: number;
  sellRateSqFt: number;
}

export interface ExtractedOrderData {
  clientName: string;
  date: string;
  oldInvoiceDue: number;
  oldOtherAmountDue: number;
  chequeAdvanceAmount: number;
  otherAdvanceAmount: number;
  notes: string;
  items: ExtractedOrderItem[];
}

