import { DatabaseSync } from 'node:sqlite';
import path from 'node:path';
import fs from 'node:fs';

const DATA_DIR = path.resolve(process.cwd(), '..', 'data');
fs.mkdirSync(DATA_DIR, { recursive: true });

const DB_PATH = path.join(DATA_DIR, 'excel-sync.db');
export const db = new DatabaseSync(DB_PATH);

export interface InventoryItem {
  id: string;
  site_name: string;
  complaint_given_by: string;
  assigned_by: string;
  attendants: string;
  site_visit: string;
  deployment: string;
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
  sheet_type: 'inventory' | 'orders' | 'customers' | 'spares';
  file_name: string;
  event_type: string;
  rows_count: number;
  changes_summary: string;
  synced_at: string;
}

export interface SpareItem {
  id: string;
  serial_no: number;
  spare_name: string;
  oem_cost: number;
  local_cost: number;
  profit: number;
  yearly_saving: number;
  updated_at: string;
}

export interface SheetSource {
  sheet_type: 'inventory' | 'orders' | 'customers' | 'spares';
  url: string;
  updated_at: string;
}

export interface CustomerItem {
  id: string;
  serial_no: number;
  model: string;
  manufacturing_company: string;
  quantity: number;
  site_start_date: string;
  site_end_date: string;
  updated_at: string;
}

export function initDatabase(): void {
  db.exec(`
    DROP TABLE IF EXISTS inventory_items;
    CREATE TABLE inventory_items (
      id TEXT PRIMARY KEY,
      site_name TEXT NOT NULL,
      complaint_given_by TEXT NOT NULL,
      assigned_by TEXT NOT NULL,
      attendants TEXT NOT NULL,
      site_visit TEXT NOT NULL,
      deployment TEXT NOT NULL,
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

    DROP TABLE IF EXISTS customers;
    CREATE TABLE customers (
      id TEXT PRIMARY KEY,
      serial_no INTEGER NOT NULL,
      model TEXT NOT NULL,
      manufacturing_company TEXT NOT NULL,
      quantity INTEGER NOT NULL DEFAULT 0,
      site_start_date TEXT NOT NULL,
      site_end_date TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS spares (
      id TEXT PRIMARY KEY,
      serial_no INTEGER NOT NULL,
      spare_name TEXT NOT NULL,
      oem_cost REAL NOT NULL DEFAULT 0,
      local_cost REAL NOT NULL DEFAULT 0,
      profit REAL NOT NULL DEFAULT 0,
      yearly_saving REAL NOT NULL DEFAULT 0,
      updated_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS sheet_sources (
      sheet_type TEXT PRIMARY KEY,
      url TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );
  `);
}

export function replaceInventory(items: InventoryItem[]): void {
  const del = db.prepare('DELETE FROM inventory_items');
  const ins = db.prepare(`
    INSERT INTO inventory_items (id, site_name, complaint_given_by, assigned_by, attendants, site_visit, deployment, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
  `);

  db.exec('BEGIN');
  try {
    del.run();
    for (const item of items) {
      ins.run(
        item.id,
        item.site_name,
        item.complaint_given_by,
        item.assigned_by,
        item.attendants,
        item.site_visit,
        item.deployment,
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
  return db.prepare('SELECT * FROM inventory_items ORDER BY id ASC').all() as unknown as InventoryItem[];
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

export function replaceCustomers(items: CustomerItem[]): void {
  const del = db.prepare('DELETE FROM customers');
  const ins = db.prepare(`
    INSERT INTO customers (id, serial_no, model, manufacturing_company, quantity, site_start_date, site_end_date, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
  `);

  db.exec('BEGIN');
  try {
    del.run();
    for (const item of items) {
      ins.run(
        item.id,
        item.serial_no,
        item.model,
        item.manufacturing_company,
        item.quantity,
        item.site_start_date,
        item.site_end_date,
        item.updated_at
      );
    }
    db.exec('COMMIT');
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }
}

export function getCustomers(): CustomerItem[] {
  return db.prepare('SELECT * FROM customers ORDER BY serial_no ASC').all() as unknown as CustomerItem[];
}

export function replaceSpares(items: SpareItem[]): void {
  const del = db.prepare('DELETE FROM spares');
  const ins = db.prepare(`
    INSERT INTO spares (id, serial_no, spare_name, oem_cost, local_cost, profit, yearly_saving, updated_at)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
  `);

  db.exec('BEGIN');
  try {
    del.run();
    for (const item of items) {
      ins.run(
        item.id,
        item.serial_no,
        item.spare_name,
        item.oem_cost,
        item.local_cost,
        item.profit,
        item.yearly_saving,
        item.updated_at
      );
    }
    db.exec('COMMIT');
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }
}

export function getSpares(): SpareItem[] {
  return db.prepare('SELECT * FROM spares ORDER BY serial_no ASC').all() as unknown as SpareItem[];
}

export function upsertSheetSource(sheetType: SheetSource['sheet_type'], url: string): void {
  const now = new Date().toISOString();
  db.prepare(`
    INSERT INTO sheet_sources (sheet_type, url, updated_at)
    VALUES (?, ?, ?)
    ON CONFLICT(sheet_type) DO UPDATE SET url = excluded.url, updated_at = excluded.updated_at
  `).run(sheetType, url, now);
}

export function getSheetSources(): SheetSource[] {
  return db.prepare('SELECT * FROM sheet_sources ORDER BY sheet_type ASC').all() as unknown as SheetSource[];
}
