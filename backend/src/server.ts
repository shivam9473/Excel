import http from 'node:http';
import path from 'node:path';
import fs from 'node:fs';
import express from 'express';
import cors from 'cors';
import { WebSocketServer, WebSocket } from 'ws';
import { initDatabase, getInventory, getOrders, getCustomers, getSpares, getSyncLogs, getSheetSources, upsertSheetSource } from './db.js';
import { startExcelWatcher, startRemoteUrlPoller, syncFromRemoteUrl, EXCEL_DIR } from './excelService.js';

const PORT = Number(process.env.PORT) || 4000;

initDatabase();

const app = express();
app.use(cors());
app.use(express.json());

app.get('/api/health', (_req, res) => {
  res.json({ status: 'ok', timestamp: new Date().toISOString() });
});

app.get('/api/info', (_req, res) => {
  res.json({
    excelDir: EXCEL_DIR,
    sheets: ['inventory.xlsx', 'orders.xlsx', 'customers.xlsx', 'spares.xlsx'],
  });
});

app.get('/api/sheets/inventory', (_req, res) => {
  res.json({ items: getInventory() });
});

app.get('/api/sheets/orders', (_req, res) => {
  res.json({ items: getOrders() });
});

app.get('/api/sheets/customers', (_req, res) => {
  res.json({ items: getCustomers() });
});

app.get('/api/sheets/spares', (_req, res) => {
  res.json({ items: getSpares() });
});

app.get('/api/sync-logs', (_req, res) => {
  res.json({ logs: getSyncLogs(30) });
});

app.get('/api/sheet-sources', (_req, res) => {
  res.json({ sources: getSheetSources() });
});

app.post('/api/sheet-sources', async (req, res) => {
  const { sheetType, url } = req.body as {
    sheetType?: 'inventory' | 'orders' | 'customers' | 'spares';
    url?: string;
  };
  if (!sheetType || !url) {
    res.status(400).json({ error: 'sheetType and url are required' });
    return;
  }
  try {
    upsertSheetSource(sheetType, url);
    const result = await syncFromRemoteUrl(sheetType, url, handleSync);
    res.json({ ok: true, ...result });
  } catch (err) {
    res.status(500).json({ error: err instanceof Error ? err.message : 'Sync failed' });
  }
});

const FRONTEND_DIST = path.resolve(process.cwd(), '..', 'frontend', 'dist');
if (fs.existsSync(FRONTEND_DIST)) {
  app.use(express.static(FRONTEND_DIST));
  app.get('*', (_req, res) => {
    res.sendFile(path.join(FRONTEND_DIST, 'index.html'));
  });
}

const server = http.createServer(app);
const wss = new WebSocketServer({ server, path: '/ws' });

function broadcast(payload: unknown): void {
  const message = JSON.stringify(payload);
  for (const client of wss.clients) {
    if (client.readyState === WebSocket.OPEN) {
      client.send(message);
    }
  }
}

wss.on('connection', (ws) => {
  ws.send(
    JSON.stringify({
      type: 'INITIAL_STATE',
      inventory: getInventory(),
      orders: getOrders(),
      customers: getCustomers(),
      spares: getSpares(),
      syncLogs: getSyncLogs(30),
      excelDir: EXCEL_DIR,
    })
  );
});

const handleSync = ({
  sheetType,
  fileName,
  rowsCount,
  syncedAt,
}: {
  sheetType: 'inventory' | 'orders' | 'customers' | 'spares';
  fileName: string;
  rowsCount: number;
  syncedAt: string;
}) => {
  broadcast({
    type: 'SHEET_UPDATED',
    sheetType,
    fileName,
    rowsCount,
    syncedAt,
    inventory: sheetType === 'inventory' ? getInventory() : undefined,
    orders: sheetType === 'orders' ? getOrders() : undefined,
    customers: sheetType === 'customers' ? getCustomers() : undefined,
    spares: sheetType === 'spares' ? getSpares() : undefined,
    syncLogs: getSyncLogs(30),
  });
};

startExcelWatcher(handleSync);
startRemoteUrlPoller(handleSync, 15000);

server.listen(PORT, () => {
  console.log(`[Server] Backend listening on http://localhost:${PORT}`);
  console.log(`[Server] WebSocket endpoint at ws://localhost:${PORT}/ws`);
});
