import { useEffect, useMemo, useState } from 'react';

interface InventoryItem {
  id: string;
  site_name: string;
  complaint_given_by: string;
  assigned_by: string;
  attendants: string;
  site_visit: string;
  deployment: string;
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
  sheet_type: 'inventory' | 'orders' | 'customers' | 'spares';
  file_name: string;
  event_type: string;
  rows_count: number;
  changes_summary: string;
  synced_at: string;
}

interface SpareItem {
  id: string;
  serial_no: number;
  spare_name: string;
  oem_cost: number;
  local_cost: number;
  profit: number;
  yearly_saving: number;
  updated_at: string;
}

interface CustomerItem {
  id: string;
  serial_no: number;
  model: string;
  manufacturing_company: string;
  quantity: number;
  site_start_date: string;
  site_end_date: string;
  updated_at: string;
}

function getStatusBadgeClass(status: string): string {
  const s = status.toLowerCase();
  if (s.includes('in stock') || s.includes('delivered') || s.includes('active')) return 'badge green';
  if (s.includes('low') || s.includes('pending') || s.includes('processing')) return 'badge yellow';
  if (s.includes('out')) return 'badge red';
  if (s.includes('shipped')) return 'badge blue';
  return 'badge';
}

export default function App() {
  const [activeTab, setActiveTab] = useState<'inventory' | 'orders' | 'customers' | 'spares'>('inventory');
  const [inventory, setInventory] = useState<InventoryItem[]>([]);
  const [orders, setOrders] = useState<OrderItem[]>([]);
  const [customers, setCustomers] = useState<CustomerItem[]>([]);
  const [spares, setSpares] = useState<SpareItem[]>([]);
  const [syncLogs, setSyncLogs] = useState<SyncLog[]>([]);
  const [excelDir, setExcelDir] = useState<string>('data/excel');
  const [connected, setConnected] = useState(false);
  const [lastSyncBanner, setLastSyncBanner] = useState<string | null>(null);
  const [search, setSearch] = useState('');
  const [remoteUrl, setRemoteUrl] = useState('');
  const [syncingUrl, setSyncingUrl] = useState(false);

  const handleSaveRemoteUrl = async () => {
    if (!remoteUrl.trim()) return;
    setSyncingUrl(true);
    try {
      const res = await fetch('/api/sheet-sources', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ sheetType: activeTab, url: remoteUrl.trim() }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Sync failed');
      setLastSyncBanner(`Linked & synced ${activeTab} (${data.rowsCount} rows) — auto-syncing every 15s`);
      setRemoteUrl('');
    } catch (err) {
      setLastSyncBanner(`Error: ${err instanceof Error ? err.message : 'Failed to sync link'}`);
    } finally {
      setSyncingUrl(false);
    }
  };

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
            setCustomers(msg.customers ?? []);
            setSpares(msg.spares ?? []);
            setSyncLogs(msg.syncLogs ?? []);
            if (msg.excelDir) setExcelDir(msg.excelDir);
          } else if (msg.type === 'SHEET_UPDATED') {
            if (msg.inventory) setInventory(msg.inventory);
            if (msg.orders) setOrders(msg.orders);
            if (msg.customers) setCustomers(msg.customers);
            if (msg.spares) setSpares(msg.spares);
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
        item.site_name.toLowerCase().includes(q) ||
        item.complaint_given_by.toLowerCase().includes(q) ||
        item.assigned_by.toLowerCase().includes(q) ||
        item.attendants.toLowerCase().includes(q) ||
        item.deployment.toLowerCase().includes(q)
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

  const filteredCustomers = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return customers;
    return customers.filter(
      (c) =>
        String(c.serial_no).includes(q) ||
        c.model.toLowerCase().includes(q) ||
        c.manufacturing_company.toLowerCase().includes(q) ||
        c.site_start_date.toLowerCase().includes(q) ||
        c.site_end_date.toLowerCase().includes(q)
    );
  }, [customers, search]);

  const filteredSpares = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return spares;
    return spares.filter(
      (s) =>
        String(s.serial_no).includes(q) ||
        s.spare_name.toLowerCase().includes(q)
    );
  }, [spares, search]);

  const totalYearlySaving = useMemo(
    () => spares.reduce((sum, s) => sum + s.yearly_saving, 0),
    [spares]
  );

  const deployedCount = useMemo(
    () => inventory.filter((i) => i.deployment.toLowerCase().includes('complet')).length,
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

      <div className="card" style={{ padding: '12px 16px', marginBottom: 20, display: 'flex', flexWrap: 'wrap', gap: 10, alignItems: 'center' }}>
        <strong style={{ fontSize: '0.88rem' }}>Cloud Link Sync ({activeTab}):</strong>
        <input
          className="search-input"
          style={{ flex: 1, minWidth: 260 }}
          type="url"
          placeholder="Paste Google Sheets or OneDrive .xlsx link..."
          value={remoteUrl}
          onChange={(e) => setRemoteUrl(e.target.value)}
        />
        <button className="tab-btn active" onClick={handleSaveRemoteUrl} disabled={syncingUrl}>
          {syncingUrl ? 'Syncing...' : 'Save & Sync Link'}
        </button>
      </div>

      <section className="stats-grid">
        <div className="stat-card">
          <div className="stat-label">Site Complaints</div>
          <div className="stat-value">{inventory.length}</div>
        </div>
        <div className="stat-card">
          <div className="stat-label">Deployments Completed</div>
          <div className="stat-value">{deployedCount}</div>
        </div>
        <div className="stat-card">
          <div className="stat-label">Total Orders</div>
          <div className="stat-value">{orders.length}</div>
        </div>
        <div className="stat-card">
          <div className="stat-label">Orders Revenue</div>
          <div className="stat-value">${ordersRevenue.toFixed(2)}</div>
        </div>
        <div className="stat-card">
          <div className="stat-label">Yearly Spares Saving</div>
          <div className="stat-value">${totalYearlySaving.toFixed(2)}</div>
        </div>
      </section>

      <div className="toolbar">
        <div className="tabs">
          <button
            className={`tab-btn ${activeTab === 'inventory' ? 'active' : ''}`}
            onClick={() => setActiveTab('inventory')}
          >
            Sheet 1: Site Complaints ({inventory.length})
          </button>
          <button
            className={`tab-btn ${activeTab === 'orders' ? 'active' : ''}`}
            onClick={() => setActiveTab('orders')}
          >
            Sheet 2: Orders ({orders.length})
          </button>
          <button
            className={`tab-btn ${activeTab === 'customers' ? 'active' : ''}`}
            onClick={() => setActiveTab('customers')}
          >
            Sheet 3: Site Equipment ({customers.length})
          </button>
          <button
            className={`tab-btn ${activeTab === 'spares' ? 'active' : ''}`}
            onClick={() => setActiveTab('spares')}
          >
            Sheet 4: Spares &amp; Savings ({spares.length})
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
                  <th>Site Name</th>
                  <th>Complaint Given By</th>
                  <th>Assigned By</th>
                  <th>Attendants</th>
                  <th>Site Visit</th>
                  <th>Deployment</th>
                </tr>
              </thead>
              <tbody>
                {filteredInventory.map((item) => (
                  <tr key={item.id}>
                    <td><strong>{item.site_name}</strong></td>
                    <td>{item.complaint_given_by}</td>
                    <td>{item.assigned_by}</td>
                    <td>{item.attendants}</td>
                    <td>{item.site_visit}</td>
                    <td>
                      <span className={getStatusBadgeClass(item.deployment)}>{item.deployment}</span>
                    </td>
                  </tr>
                ))}
                {filteredInventory.length === 0 && (
                  <tr>
                    <td colSpan={6} className="muted">No site complaints match your search.</td>
                  </tr>
                )}
              </tbody>
            </table>
          ) : activeTab === 'orders' ? (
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
          ) : activeTab === 'customers' ? (
            <table>
              <thead>
                <tr>
                  <th>Serial No</th>
                  <th>Model</th>
                  <th>Manufacturing Company</th>
                  <th>Quantity</th>
                  <th>Site Start Date</th>
                  <th>Site End Date</th>
                </tr>
              </thead>
              <tbody>
                {filteredCustomers.map((c) => (
                  <tr key={c.id}>
                    <td><strong>{c.serial_no}</strong></td>
                    <td>{c.model}</td>
                    <td>{c.manufacturing_company}</td>
                    <td>{c.quantity}</td>
                    <td>{c.site_start_date}</td>
                    <td>{c.site_end_date}</td>
                  </tr>
                ))}
                {filteredCustomers.length === 0 && (
                  <tr>
                    <td colSpan={6} className="muted">No records match your search.</td>
                  </tr>
                )}
              </tbody>
            </table>
          ) : (
            <table>
              <thead>
                <tr>
                  <th>Serial No</th>
                  <th>Spare Name</th>
                  <th>OEM Cost</th>
                  <th>Local Cost</th>
                  <th>Profit (OEM - Local)</th>
                  <th>Yearly Saving (Profit × 12)</th>
                </tr>
              </thead>
              <tbody>
                {filteredSpares.map((s) => (
                  <tr key={s.id}>
                    <td><strong>{s.serial_no}</strong></td>
                    <td>{s.spare_name}</td>
                    <td>${s.oem_cost.toFixed(2)}</td>
                    <td>${s.local_cost.toFixed(2)}</td>
                    <td>
                      <span className={s.profit >= 0 ? 'badge green' : 'badge red'}>
                        ${s.profit.toFixed(2)}
                      </span>
                    </td>
                    <td><strong>${s.yearly_saving.toFixed(2)}</strong></td>
                  </tr>
                ))}
                {filteredSpares.length === 0 && (
                  <tr>
                    <td colSpan={6} className="muted">No spares match your search.</td>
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
