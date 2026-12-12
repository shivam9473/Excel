import { useEffect, useMemo, useState } from 'react';

interface InventoryItem {
  id: string;
  sku: string;
  name: string;
  category: string;
  quantity: number;
  unit_price: number;
  status: string;
  updated_at: string;
}

interface OrderItem {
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

interface SyncLog {
  id: number;
  sheet_type: 'inventory' | 'orders';
  file_name: string;
  event_type: string;
  rows_count: number;
  changes_summary: string;
  synced_at: string;
}

function getStatusBadgeClass(status: string): string {
  const s = status.toLowerCase();
  if (s.includes('in stock') || s.includes('delivered')) return 'badge green';
  if (s.includes('low') || s.includes('pending') || s.includes('processing')) return 'badge yellow';
  if (s.includes('out')) return 'badge red';
  if (s.includes('shipped')) return 'badge blue';
  return 'badge';
}

export default function App() {
  const [activeTab, setActiveTab] = useState<'inventory' | 'orders'>('inventory');
  const [inventory, setInventory] = useState<InventoryItem[]>([]);
  const [orders, setOrders] = useState<OrderItem[]>([]);
  const [syncLogs, setSyncLogs] = useState<SyncLog[]>([]);
  const [excelDir, setExcelDir] = useState<string>('data/excel');
  const [connected, setConnected] = useState(false);
  const [lastSyncBanner, setLastSyncBanner] = useState<string | null>(null);
  const [search, setSearch] = useState('');

  useEffect(() => {
    let ws: WebSocket | null = null;
    let reconnectTimer: number | undefined;

    const connect = () => {
      const protocol = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
      const wsUrl = `${protocol}//${window.location.host}/ws`;
      ws = new WebSocket(wsUrl);

      ws.onopen = () => setConnected(true);
      ws.onclose = () => {
        setConnected(false);
        reconnectTimer = window.setTimeout(connect, 2000);
      };
      ws.onmessage = (event) => {
        try {
          const msg = JSON.parse(event.data);
          if (msg.type === 'INITIAL_STATE') {
            setInventory(msg.inventory ?? []);
            setOrders(msg.orders ?? []);
            setSyncLogs(msg.syncLogs ?? []);
            if (msg.excelDir) setExcelDir(msg.excelDir);
          } else if (msg.type === 'SHEET_UPDATED') {
            if (msg.inventory) setInventory(msg.inventory);
            if (msg.orders) setOrders(msg.orders);
            if (msg.syncLogs) setSyncLogs(msg.syncLogs);
            setLastSyncBanner(
              `Auto-synced ${msg.fileName} (${msg.rowsCount} rows) at ${new Date(msg.syncedAt).toLocaleTimeString()}`
            );
          }
        } catch (err) {
          console.error('WebSocket message parse error:', err);
        }
      };
    };

    connect();
    return () => {
      if (reconnectTimer) clearTimeout(reconnectTimer);
      ws?.close();
    };
  }, []);

  const filteredInventory = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return inventory;
    return inventory.filter(
      (item) =>
        item.sku.toLowerCase().includes(q) ||
        item.name.toLowerCase().includes(q) ||
        item.category.toLowerCase().includes(q) ||
        item.status.toLowerCase().includes(q)
    );
  }, [inventory, search]);

  const filteredOrders = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return orders;
    return orders.filter(
      (order) =>
        order.order_number.toLowerCase().includes(q) ||
        order.customer.toLowerCase().includes(q) ||
        order.product_sku.toLowerCase().includes(q) ||
        order.status.toLowerCase().includes(q)
    );
  }, [orders, search]);

  const inventoryValue = useMemo(
    () => inventory.reduce((sum, i) => sum + i.quantity * i.unit_price, 0),
    [inventory]
  );

  const ordersRevenue = useMemo(
    () => orders.reduce((sum, o) => sum + o.total_amount, 0),
    [orders]
  );

  return (
    <div className="container">
      <header className="header">
        <div>
          <h1 className="title">Excel Live Sync Dashboard</h1>
          <p className="subtitle">
            Watching <code>{excelDir}</code> — edit &amp; save <code>inventory.xlsx</code> or{' '}
            <code>orders.xlsx</code> in Excel for instant updates.
          </p>
        </div>
        <div className={`status-pill ${connected ? 'connected' : ''}`}>
          <span className="status-dot" />
          {connected ? 'Live WebSocket Connected' : 'Reconnecting...'}
        </div>
      </header>

      {lastSyncBanner && <div className="banner">{lastSyncBanner}</div>}

      <section className="stats-grid">
        <div className="stat-card">
          <div className="stat-label">Inventory SKUs</div>
          <div className="stat-value">{inventory.length}</div>
        </div>
        <div className="stat-card">
          <div className="stat-label">Inventory Value</div>
          <div className="stat-value">${inventoryValue.toFixed(2)}</div>
        </div>
        <div className="stat-card">
          <div className="stat-label">Total Orders</div>
          <div className="stat-value">{orders.length}</div>
        </div>
        <div className="stat-card">
          <div className="stat-label">Orders Revenue</div>
          <div className="stat-value">${ordersRevenue.toFixed(2)}</div>
        </div>
      </section>

      <div className="toolbar">
        <div className="tabs">
          <button
            className={`tab-btn ${activeTab === 'inventory' ? 'active' : ''}`}
            onClick={() => setActiveTab('inventory')}
          >
            Sheet 1: Inventory ({inventory.length})
          </button>
          <button
            className={`tab-btn ${activeTab === 'orders' ? 'active' : ''}`}
            onClick={() => setActiveTab('orders')}
          >
            Sheet 2: Orders ({orders.length})
          </button>
        </div>
        <input
          className="search-input"
          type="text"
          placeholder="Search rows..."
          value={search}
          onChange={(e) => setSearch(e.target.value)}
        />
      </div>

      <div className="card">
        <div className="table-wrap">
          {activeTab === 'inventory' ? (
            <table>
              <thead>
                <tr>
                  <th>SKU</th>
                  <th>Name</th>
                  <th>Category</th>
                  <th>Quantity</th>
                  <th>Unit Price</th>
                  <th>Status</th>
                </tr>
              </thead>
              <tbody>
                {filteredInventory.map((item) => (
                  <tr key={item.id}>
                    <td><strong>{item.sku}</strong></td>
                    <td>{item.name}</td>
                    <td>{item.category}</td>
                    <td>{item.quantity}</td>
                    <td>${item.unit_price.toFixed(2)}</td>
                    <td>
                      <span className={getStatusBadgeClass(item.status)}>{item.status}</span>
                    </td>
                  </tr>
                ))}
                {filteredInventory.length === 0 && (
                  <tr>
                    <td colSpan={6} className="muted">No inventory items match your search.</td>
                  </tr>
                )}
              </tbody>
            </table>
          ) : (
            <table>
              <thead>
                <tr>
                  <th>Order #</th>
                  <th>Customer</th>
                  <th>Product SKU</th>
                  <th>Quantity</th>
                  <th>Total Amount</th>
                  <th>Order Date</th>
                  <th>Status</th>
                </tr>
              </thead>
              <tbody>
                {filteredOrders.map((order) => (
                  <tr key={order.id}>
                    <td><strong>{order.order_number}</strong></td>
                    <td>{order.customer}</td>
                    <td>{order.product_sku}</td>
                    <td>{order.quantity}</td>
                    <td>${order.total_amount.toFixed(2)}</td>
                    <td>{order.order_date}</td>
                    <td>
                      <span className={getStatusBadgeClass(order.status)}>{order.status}</span>
                    </td>
                  </tr>
                ))}
                {filteredOrders.length === 0 && (
                  <tr>
                    <td colSpan={7} className="muted">No orders match your search.</td>
                  </tr>
                )}
              </tbody>
            </table>
          )}
        </div>
      </div>

      <div className="card">
        <div style={{ padding: '14px 16px', borderBottom: '1px solid #f1f5f9', fontWeight: 600 }}>
          Automatic Sync Activity Log
        </div>
        <ul className="log-list">
          {syncLogs.map((log) => (
            <li key={log.id} className="log-item">
              <span>
                <strong>{log.file_name}</strong> — {log.changes_summary}
              </span>
              <span className="muted">{new Date(log.synced_at).toLocaleString()}</span>
            </li>
          ))}
          {syncLogs.length === 0 && (
            <li className="log-item muted">No sync events recorded yet.</li>
          )}
        </ul>
      </div>
    </div>
  );
}
