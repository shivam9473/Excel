import path from 'node:path';
import fs from 'node:fs';
import * as XLSX from 'xlsx';
import chokidar from 'chokidar';
import {
  InventoryItem,
  OrderItem,
  replaceInventory,
  replaceOrders,
  addSyncLog,
  getInventory,
  getOrders,
} from './db.js';

export const EXCEL_DIR = path.resolve(process.cwd(), '..', 'data', 'excel');
export const INVENTORY_FILE = path.join(EXCEL_DIR, 'inventory.xlsx');
export const ORDERS_FILE = path.join(EXCEL_DIR, 'orders.xlsx');

export type SyncCallback = (payload: {
  sheetType: 'inventory' | 'orders';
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
      { SKU: 'SKU-1001', Name: 'Wireless Ergonomic Mouse', Category: 'Peripherals', Quantity: 45, 'Unit Price': 29.99, Status: 'In Stock' },
      { SKU: 'SKU-1002', Name: 'Mechanical Keyboard RGB', Category: 'Peripherals', Quantity: 18, 'Unit Price': 89.50, Status: 'In Stock' },
      { SKU: 'SKU-1003', Name: '27-inch 4K IPS Monitor', Category: 'Displays', Quantity: 6, 'Unit Price': 349.00, Status: 'Low Stock' },
      { SKU: 'SKU-1004', Name: 'USB-C Docking Station', Category: 'Accessories', Quantity: 0, 'Unit Price': 119.00, Status: 'Out of Stock' },
      { SKU: 'SKU-1005', Name: 'Noise-Canceling Headset', Category: 'Audio', Quantity: 24, 'Unit Price': 149.99, Status: 'In Stock' },
    ];
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(sampleInventory);
    XLSX.utils.book_append_sheet(wb, ws, 'Inventory');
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
}

export function parseAndSyncFile(filePath: string, eventType = 'change'): {
  sheetType: 'inventory' | 'orders';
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
      const sku = String(r.sku ?? `SKU-${idx + 1}`);
      const qty = Number(r.quantity ?? 0);
      const status =
        r.status != null && String(r.status).trim() !== ''
          ? String(r.status)
          : qty <= 0
            ? 'Out of Stock'
            : qty <= 10
              ? 'Low Stock'
              : 'In Stock';

      return {
        id: sku,
        sku,
        name: String(r.name ?? 'Unnamed Item'),
        category: String(r.category ?? 'General'),
        quantity: Number.isFinite(qty) ? qty : 0,
        unit_price: Number(r.unit_price ?? 0) || 0,
        status,
        updated_at: now,
      };
    });

    replaceInventory(items);
    addSyncLog({
      sheet_type: 'inventory',
      file_name: fileName,
      event_type: eventType,
      rows_count: items.length,
      changes_summary: `Synced ${items.length} inventory rows (was ${prevCount})`,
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

  return null;
}

export function startExcelWatcher(onSync: SyncCallback): void {
  ensureSampleExcelFiles();

  // Initial sync on startup
  if (fs.existsSync(INVENTORY_FILE)) parseAndSyncFile(INVENTORY_FILE, 'startup');
  if (fs.existsSync(ORDERS_FILE)) parseAndSyncFile(ORDERS_FILE, 'startup');

  const debounceTimers = new Map<string, NodeJS.Timeout>();

  const watcher = chokidar.watch(EXCEL_DIR, {
    ignoreInitial: true,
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
