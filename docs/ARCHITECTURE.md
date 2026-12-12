# Architecture

1. **Excel Watcher (`backend/src/excelService.ts`)**: Watches `data/excel/` for `.xlsx` changes using `chokidar`, ignores temporary `~$` files, and parses sheets with `xlsx`.
2. **Database (`backend/src/db.ts`)**: Persists `inventory_items`, `orders`, and `sync_logs` in SQLite via `node:sqlite`.
3. **WebSocket & API (`backend/src/server.ts`)**: Broadcasts `SHEET_UPDATED` events over `/ws` to connected clients.
4. **Dashboard (`frontend/src/App.tsx`)**: Subscribes to `/ws` and updates Inventory and Orders tables in real time.
