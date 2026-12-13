import path from 'node:path';
import fs from 'node:fs';
import XLSX from 'xlsx';
import chokidar from 'chokidar';
import {
  InventoryItem,
  OrderItem,
  CustomerItem,
  SpareItem,
  replaceInventory,
  replaceOrders,
  replaceCustomers,
  replaceSpares,
  addSyncLog,
  getInventory,
  getOrders,
  getCustomers,
  getSpares,
  getSheetSources,
} from './db.js';

export const EXCEL_DIR = path.resolve(process.cwd(), '..', 'data', 'excel');
export const INVENTORY_FILE = path.join(EXCEL_DIR, 'inventory.xlsx');
export const ORDERS_FILE = path.join(EXCEL_DIR, 'orders.xlsx');
export const CUSTOMERS_FILE = path.join(EXCEL_DIR, 'customers.xlsx');
export const SPARES_FILE = path.join(EXCEL_DIR, 'spares.xlsx');

export type SyncCallback = (payload: {
  sheetType: 'inventory' | 'orders' | 'customers' | 'spares';
  fileName: string;
  rowsCount: number;
  syncedAt: string;
}) => void;

function normalizeKey(key: string): string {
  return key.trim().toLowerCase().replace(/[\s-]+/g, '_');
}

function normalizeRow(row: Record<string, unknown>): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(row)) {
    out[normalizeKey(k)] = v;
  }
  return out;
}

export function ensureSampleExcelFiles(): void {
  fs.mkdirSync(EXCEL_DIR, { recursive: true });

  if (!fs.existsSync(INVENTORY_FILE)) {
    const sampleInventory = [
      { 'Site Name': 'North Plant A', 'Complaint Given By': 'Rajesh Kumar', 'Assigned By': 'Amit Sharma', Attendants: 'Suresh, Vikram', 'Site Visit': '2026-12-10', Deployment: 'Completed' },
      { 'Site Name': 'South Depot B', 'Complaint Given By': 'Priya Singh', 'Assigned By': 'Amit Sharma', Attendants: 'Manoj, Deepak', 'Site Visit': '2026-12-11', Deployment: 'In Progress' },
      { 'Site Name': 'East Hub C', 'Complaint Given By': 'Anil Verma', 'Assigned By': 'Neha Gupta', Attendants: 'Rakesh', 'Site Visit': '2026-12-12', Deployment: 'Pending' },
      { 'Site Name': 'West Terminal D', 'Complaint Given By': 'Karan Patel', 'Assigned By': 'Neha Gupta', Attendants: 'Sanjay, Arjun', 'Site Visit': '2026-12-09', Deployment: 'Completed' },
    ];
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(sampleInventory);
    XLSX.utils.book_append_sheet(wb, ws, 'SiteComplaints');
    XLSX.writeFile(wb, INVENTORY_FILE);
  }

  if (!fs.existsSync(ORDERS_FILE)) {
    const sampleOrders = [
      { 'Order Number': 'ORD-5001', Customer: 'Acme Corp', 'Product SKU': 'SKU-1001', Quantity: 5, 'Total Amount': 149.95, Status: 'Shipped', 'Order Date': '2026-12-10' },
      { 'Order Number': 'ORD-5002', Customer: 'Globex Inc', 'Product SKU': 'SKU-1003', Quantity: 2, 'Total Amount': 698.00, Status: 'Processing', 'Order Date': '2026-12-11' },
      { 'Order Number': 'ORD-5003', Customer: 'Soylent Co', 'Product SKU': 'SKU-1002', Quantity: 3, 'Total Amount': 268.50, Status: 'Pending', 'Order Date': '2026-12-12' },
      { 'Order Number': 'ORD-5004', Customer: 'Initech LLC', 'Product SKU': 'SKU-1005', Quantity: 4, 'Total Amount': 599.96, Status: 'Delivered', 'Order Date': '2026-12-09' },
    ];
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(sampleOrders);
    XLSX.utils.book_append_sheet(wb, ws, 'Orders');
    XLSX.writeFile(wb, ORDERS_FILE);
  }

  if (!fs.existsSync(CUSTOMERS_FILE)) {
    const sampleCustomers = [
      { 'Serial No': 1, Model: 'CAT-320D', 'Manufacturing Company': 'Caterpillar', Quantity: 3, 'Site Start Date': '2026-01-15', 'Site End Date': '2026-12-30' },
      { 'Serial No': 2, Model: 'PC210-10', 'Manufacturing Company': 'Komatsu', Quantity: 2, 'Site Start Date': '2026-02-01', 'Site End Date': '2026-11-20' },
      { 'Serial No': 3, Model: 'EX200-5', 'Manufacturing Company': 'Hitachi', Quantity: 5, 'Site Start Date': '2026-03-10', 'Site End Date': '2027-03-09' },
      { 'Serial No': 4, Model: 'EC210B', 'Manufacturing Company': 'Volvo', Quantity: 4, 'Site Start Date': '2026-04-05', 'Site End Date': '2026-10-15' },
    ];
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(sampleCustomers);
    XLSX.utils.book_append_sheet(wb, ws, 'SiteEquipment');
    XLSX.writeFile(wb, CUSTOMERS_FILE);
  }

  if (!fs.existsSync(SPARES_FILE)) {
    const sampleSpares = [
      { 'Serial No': 1, 'Spare Name': 'Hydraulic Pump Seal', 'OEM Cost': 1200, 'Local Cost': 780, Profit: 420, 'Yearly Saving': 5040 },
      { 'Serial No': 2, 'Spare Name': 'Conveyor Belt Roller', 'OEM Cost': 850, 'Local Cost': 520, Profit: 330, 'Yearly Saving': 3960 },
      { 'Serial No': 3, 'Spare Name': 'Air Filter Assembly', 'OEM Cost': 450, 'Local Cost': 290, Profit: 160, 'Yearly Saving': 1920 },
      { 'Serial No': 4, 'Spare Name': 'Bearing Kit 6205', 'OEM Cost': 320, 'Local Cost': 195, Profit: 125, 'Yearly Saving': 1500 },
    ];
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(sampleSpares);
    XLSX.utils.book_append_sheet(wb, ws, 'Spares');
    XLSX.writeFile(wb, SPARES_FILE);
  }
}

export function parseAndSyncFile(filePath: string, eventType = 'change'): {
  sheetType: 'inventory' | 'orders' | 'customers' | 'spares';
  rowsCount: number;
  syncedAt: string;
} | null {
  const fileName = path.basename(filePath);
  if (fileName.startsWith('~$') || !fileName.endsWith('.xlsx')) {
    return null;
  }

  const now = new Date().toISOString();
  const workbook = XLSX.readFile(filePath);
  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) return null;

  const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(workbook.Sheets[firstSheetName]);
  const lowerName = fileName.toLowerCase();

  if (lowerName.includes('inventory')) {
    const prevCount = getInventory().length;
    const items: InventoryItem[] = rawRows.map((raw, idx) => {
      const r = normalizeRow(raw);
      return {
        id: `SITE-LOG-${idx + 1}`,
        site_name: String(r.site_name ?? 'N/A'),
        complaint_given_by: String(r.complaint_given_by ?? 'N/A'),
        assigned_by: String(r.assigned_by ?? 'N/A'),
        attendants: String(r.attendants ?? 'N/A'),
        site_visit: String(r.site_visit ?? ''),
        deployment: String(r.deployment ?? 'Pending'),
        updated_at: now,
      };
    });

    replaceInventory(items);
    addSyncLog({
      sheet_type: 'inventory',
      file_name: fileName,
      event_type: eventType,
      rows_count: items.length,
      changes_summary: `Synced ${items.length} site complaint rows (was ${prevCount})`,
      synced_at: now,
    });
    return { sheetType: 'inventory', rowsCount: items.length, syncedAt: now };
  }

  if (lowerName.includes('order')) {
    const prevCount = getOrders().length;
    const items: OrderItem[] = rawRows.map((raw, idx) => {
      const r = normalizeRow(raw);
      const orderNumber = String(r.order_number ?? `ORD-${idx + 1}`);
      return {
        id: orderNumber,
        order_number: orderNumber,
        customer: String(r.customer ?? 'Unknown Customer'),
        product_sku: String(r.product_sku ?? ''),
        quantity: Number(r.quantity ?? 1) || 1,
        total_amount: Number(r.total_amount ?? 0) || 0,
        status: String(r.status ?? 'Pending'),
        order_date: String(r.order_date ?? now.slice(0, 10)),
        updated_at: now,
      };
    });

    replaceOrders(items);
    addSyncLog({
      sheet_type: 'orders',
      file_name: fileName,
      event_type: eventType,
      rows_count: items.length,
      changes_summary: `Synced ${items.length} order rows (was ${prevCount})`,
      synced_at: now,
    });
    return { sheetType: 'orders', rowsCount: items.length, syncedAt: now };
  }

  if (lowerName.includes('customer')) {
    const prevCount = getCustomers().length;
    const items: CustomerItem[] = rawRows.map((raw, idx) => {
      const r = normalizeRow(raw);
      const serialNo = Number(r.serial_no ?? idx + 1) || idx + 1;
      return {
        id: `SITE-${serialNo}`,
        serial_no: serialNo,
        model: String(r.model ?? 'N/A'),
        manufacturing_company: String(r.manufacturing_company ?? 'N/A'),
        quantity: Number(r.quantity ?? 0) || 0,
        site_start_date: String(r.site_start_date ?? ''),
        site_end_date: String(r.site_end_date ?? ''),
        updated_at: now,
      };
    });

    replaceCustomers(items);
    addSyncLog({
      sheet_type: 'customers',
      file_name: fileName,
      event_type: eventType,
      rows_count: items.length,
      changes_summary: `Synced ${items.length} site equipment rows (was ${prevCount})`,
      synced_at: now,
    });
    return { sheetType: 'customers', rowsCount: items.length, syncedAt: now };
  }

  if (lowerName.includes('spare')) {
    const prevCount = getSpares().length;
    const items: SpareItem[] = rawRows.map((raw, idx) => {
      const r = normalizeRow(raw);
      const serialNo = Number(r.serial_no ?? idx + 1) || idx + 1;
      const oemCost = Number(r.oem_cost ?? 0) || 0;
      const localCost = Number(r.local_cost ?? 0) || 0;
      const profit = Number((oemCost - localCost).toFixed(2));
      const yearlySaving = Number((profit * 12).toFixed(2));
      return {
        id: `SPARE-${serialNo}`,
        serial_no: serialNo,
        spare_name: String(r.spare_name ?? 'Unnamed Spare'),
        oem_cost: oemCost,
        local_cost: localCost,
        profit,
        yearly_saving: yearlySaving,
        updated_at: now,
      };
    });

    replaceSpares(items);
    addSyncLog({
      sheet_type: 'spares',
      file_name: fileName,
      event_type: eventType,
      rows_count: items.length,
      changes_summary: `Synced ${items.length} spare rows (was ${prevCount})`,
      synced_at: now,
    });
    return { sheetType: 'spares', rowsCount: items.length, syncedAt: now };
  }

  return null;
}

export function startExcelWatcher(onSync: SyncCallback): void {
  ensureSampleExcelFiles();

  // Initial sync on startup
  if (fs.existsSync(INVENTORY_FILE)) parseAndSyncFile(INVENTORY_FILE, 'startup');
  if (fs.existsSync(ORDERS_FILE)) parseAndSyncFile(ORDERS_FILE, 'startup');
  if (fs.existsSync(CUSTOMERS_FILE)) parseAndSyncFile(CUSTOMERS_FILE, 'startup');
  if (fs.existsSync(SPARES_FILE)) parseAndSyncFile(SPARES_FILE, 'startup');

  const debounceTimers = new Map<string, NodeJS.Timeout>();

  const watcher = chokidar.watch(EXCEL_DIR, {
    ignoreInitial: true,
    usePolling: true,
    interval: 500,
    awaitWriteFinish: {
      stabilityThreshold: 400,
      pollInterval: 100,
    },
  });

  const handleEvent = (eventType: string, filePath: string) => {
    const fileName = path.basename(filePath);
    if (fileName.startsWith('~$') || !fileName.endsWith('.xlsx')) return;

    const existing = debounceTimers.get(filePath);
    if (existing) clearTimeout(existing);

    const timer = setTimeout(() => {
      debounceTimers.delete(filePath);
      try {
        const result = parseAndSyncFile(filePath, eventType);
        if (result) {
          onSync({
            sheetType: result.sheetType,
            fileName,
            rowsCount: result.rowsCount,
            syncedAt: result.syncedAt,
          });
          console.log(`[ExcelWatcher] Synced ${fileName} (${result.rowsCount} rows)`);
        }
      } catch (err) {
        console.error(`[ExcelWatcher] Failed to sync ${fileName}:`, err);
      }
    }, 250);

    debounceTimers.set(filePath, timer);
  };

  watcher.on('add', (p) => handleEvent('add', p));
  watcher.on('change', (p) => handleEvent('change', p));

  console.log(`[ExcelWatcher] Watching ${EXCEL_DIR} for .xlsx changes...`);
}

export function normalizeSheetUrl(rawUrl: string): string {
  const trimmed = rawUrl.trim();
  const gsheetMatch = trimmed.match(/https:\/\/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (gsheetMatch && !trimmed.includes('/export')) {
    return `https://docs.google.com/spreadsheets/d/${gsheetMatch[1]}/export?format=xlsx`;
  }
  return trimmed;
}

const SHEET_FILE_MAP: Record<'inventory' | 'orders' | 'customers' | 'spares', string> = {
  inventory: INVENTORY_FILE,
  orders: ORDERS_FILE,
  customers: CUSTOMERS_FILE,
  spares: SPARES_FILE,
};

export async function syncFromRemoteUrl(
  sheetType: 'inventory' | 'orders' | 'customers' | 'spares',
  rawUrl: string,
  onSync: SyncCallback
): Promise<{ rowsCount: number; syncedAt: string }> {
  const fetchUrl = normalizeSheetUrl(rawUrl);
  const res = await fetch(fetchUrl);
  if (!res.ok) {
    throw new Error(`Failed to fetch ${fetchUrl}: HTTP ${res.status}`);
  }
  const arrayBuf = await res.arrayBuffer();
  const targetFile = SHEET_FILE_MAP[sheetType];
  fs.writeFileSync(targetFile, Buffer.from(arrayBuf));

  const result = parseAndSyncFile(targetFile, 'remote-url');
  if (!result) {
    throw new Error(`Could not parse remote Excel file for ${sheetType}`);
  }
  onSync({
    sheetType: result.sheetType,
    fileName: path.basename(targetFile),
    rowsCount: result.rowsCount,
    syncedAt: result.syncedAt,
  });
  return { rowsCount: result.rowsCount, syncedAt: result.syncedAt };
}

export function startRemoteUrlPoller(onSync: SyncCallback, intervalMs = 15000): void {
  setInterval(async () => {
    const sources = getSheetSources();
    for (const src of sources) {
      if (!src.url) continue;
      try {
        await syncFromRemoteUrl(src.sheet_type, src.url, onSync);
      } catch (err) {
        console.error(`[RemotePoller] Failed to sync ${src.sheet_type}:`, err);
      }
    }
  }, intervalMs);
  console.log(`[RemotePoller] Polling configured sheet URLs every ${intervalMs / 1000}s`);
}
