import { DatabaseSync } from 'node:sqlite';
import path from 'node:path';
import fs from 'node:fs';

const DATA_DIR = path.resolve(process.cwd(), '..', 'data');
fs.mkdirSync(DATA_DIR, { recursive: true });

const DB_PATH = path.join(DATA_DIR, 'excel-sync.db');
export const db = new DatabaseSync(DB_PATH);

export interface InventoryItem {
  id: string;
  sku: string;
  name: string;
  category: string;
  quantity: number;
  unit_price: number;
  status: string;
  updated_at: string;
}

export interface OrderItem {
  id: string;
  order_number: string;
  customer: string;
  product_sku: string;
  quantity: number;
  total_amount: number;
  status: string;
  order_date: string;
  updated_at: string;
}

export interface SyncLog {
  id?: number;
  sheet_type: 'inventory' | 'orders';
  file_name: string;
  event_type: string;
  rows_count: number;
  changes_summary: string;
  synced_at: string;
}

export function initDatabase(): void {
  db.exec(`
    CREATE TABLE IF NOT EXISTS inventory_items (
      id TEXT PRIMARY KEY,
      sku TEXT NOT NULL,
      name TEXT NOT NULL,
      category TEXT NOT NULL,
      quantity INTEGER NOT NULL DEFAULT 0,
      unit_price REAL NOT NULL DEFAULT 0,
      status TEXT NOT NULL DEFAULT 'In Stock',
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS orders (
      id TEXT PRIMARY KEY,
      order_number TEXT NOT NULL,
      customer TEXT NOT NULL,
      product_sku TEXT NOT NULL,
      quantity INTEGER NOT NULL DEFAULT 1,
      total_amount REAL NOT NULL DEFAULT 0,
      status TEXT NOT NULL DEFAULT 'Pending',
      order_date TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS sync_logs (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      sheet_type TEXT NOT NULL,
      file_name TEXT NOT NULL,
      event_type TEXT NOT NULL,
      rows_count INTEGER NOT NULL,
      changes_summary TEXT NOT NULL,
      synced_at TEXT NOT NULL
    );
  `);
}

export function replaceInventory(items: InventoryItem[]): void {
  const del = db.prepare('DELETE FROM inventory_items');
  const ins = db.prepare(`
    INSERT INTO inventory_items (id, sku, name, category, quantity, unit_price, status, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
  `);

  db.exec('BEGIN');
  try {
    del.run();
    for (const item of items) {
      ins.run(
        item.id,
        item.sku,
        item.name,
        item.category,
        item.quantity,
        item.unit_price,
        item.status,
        item.updated_at
      );
    }
    db.exec('COMMIT');
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }
}

export function replaceOrders(items: OrderItem[]): void {
  const del = db.prepare('DELETE FROM orders');
  const ins = db.prepare(`
    INSERT INTO orders (id, order_number, customer, product_sku, quantity, total_amount, status, order_date, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
  `);

  db.exec('BEGIN');
  try {
    del.run();
    for (const item of items) {
      ins.run(
        item.id,
        item.order_number,
        item.customer,
        item.product_sku,
        item.quantity,
        item.total_amount,
        item.status,
        item.order_date,
        item.updated_at
      );
    }
    db.exec('COMMIT');
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }
}

export function getInventory(): InventoryItem[] {
  return db.prepare('SELECT * FROM inventory_items ORDER BY sku ASC').all() as unknown as InventoryItem[];
}

export function getOrders(): OrderItem[] {
  return db.prepare('SELECT * FROM orders ORDER BY order_date DESC, order_number DESC').all() as unknown as OrderItem[];
}

export function addSyncLog(log: SyncLog): void {
  db.prepare(`
    INSERT INTO sync_logs (sheet_type, file_name, event_type, rows_count, changes_summary, synced_at)
    VALUES (?, ?, ?, ?, ?, ?)
  `).run(log.sheet_type, log.file_name, log.event_type, log.rows_count, log.changes_summary, log.synced_at);
}

export function getSyncLogs(limit = 30): SyncLog[] {
  return db.prepare('SELECT * FROM sync_logs ORDER BY id DESC LIMIT ?').all(limit) as unknown as SyncLog[];
}
