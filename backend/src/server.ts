import http from 'node:http';
import express from 'express';
import cors from 'cors';
import { WebSocketServer, WebSocket } from 'ws';
import { initDatabase, getInventory, getOrders, getSyncLogs } from './db.js';
import { startExcelWatcher, EXCEL_DIR } from './excelService.js';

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
    sheets: ['inventory.xlsx', 'orders.xlsx'],
  });
});

app.get('/api/sheets/inventory', (_req, res) => {
  res.json({ items: getInventory() });
});

app.get('/api/sheets/orders', (_req, res) => {
  res.json({ items: getOrders() });
});

app.get('/api/sync-logs', (_req, res) => {
  res.json({ logs: getSyncLogs(30) });
});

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
      syncLogs: getSyncLogs(30),
      excelDir: EXCEL_DIR,
    })
  );
});

startExcelWatcher(({ sheetType, fileName, rowsCount, syncedAt }) => {
  broadcast({
    type: 'SHEET_UPDATED',
    sheetType,
    fileName,
    rowsCount,
    syncedAt,
    inventory: sheetType === 'inventory' ? getInventory() : undefined,
    orders: sheetType === 'orders' ? getOrders() : undefined,
    syncLogs: getSyncLogs(30),
  });
});

server.listen(PORT, () => {
  console.log(`[Server] Backend listening on http://localhost:${PORT}`);
  console.log(`[Server] WebSocket endpoint at ws://localhost:${PORT}/ws`);
});
