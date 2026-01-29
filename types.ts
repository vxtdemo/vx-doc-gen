
export interface CustomerInfo {
  customerName: string;
  representative: string;
  address: string;
}

export interface EquipmentItem {
  [key: string]: string | number | null | undefined;
}

export interface ExcelData {
  headers: string[];
  rows: EquipmentItem[];
}
