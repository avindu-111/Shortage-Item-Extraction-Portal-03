export interface ReportItem {
  id: string;
  productDescription: string;
  plannedQty: number;
  issuedQty: number;
  openQty: number;
  availableQty: number;
  reservedQty: number;
  shortageItem: number;
}

export interface ReportData {
  jobNumber: string;
  customer: string;
  engineer: string;
  jobDate: string;
  deliveryDate: string;
  productDescriptionHeader?: string;
  items: ReportItem[];
}
