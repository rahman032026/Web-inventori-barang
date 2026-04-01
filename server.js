const express = require('express');
const session = require('express-session');
const PgSession = require('connect-pg-simple')(session);
const bcrypt = require('bcrypt');
const ExcelJS = require('exceljs');
const PDFDocument = require('pdfkit');
const os = require('os');
const path = require('path');
const pool = require('./db');
require('dotenv').config();

const app = express();

const ROLE = {
  ADMIN: 'admin',
  STAFF: 'staff',
  PURCHASING: 'purchasing',
  PIMPINAN: 'pimpinan',
};

app.set('view engine', 'ejs');
app.set('views', path.join(__dirname, 'views'));

app.use(express.urlencoded({ extended: true }));
app.use(express.static(path.join(__dirname, 'public')));

app.use(
  session({
    store: new PgSession({ pool, tableName: 'session' }),
    secret: process.env.SESSION_SECRET || 'devsecret',
    resave: false,
    saveUninitialized: false,
    cookie: { maxAge: 1000 * 60 * 60 * 8 }, // 8 hours
  })
);

function setFlash(req, message, type = 'success') {
  req.session.flash = { message, type };
}

function getFlash(req) {
  const flash = req.session.flash;
  delete req.session.flash;
  return flash;
}

app.use((req, res, next) => {
  res.locals.user = req.session.user || null;
  res.locals.flash = getFlash(req);
  res.locals.currentPath = req.path;
  res.locals.currentUrl = req.originalUrl;
  res.locals.isActive = (paths) => {
    const current = req.path;
    const list = Array.isArray(paths) ? paths : [paths];
    return list.some((p) => {
      if (p === '/') return current === '/';
      return current === p || current.startsWith(p + '/') || current.startsWith(p);
    });
  };
  res.locals.formatDate = (value) => {
    if (!value) return '';
    const d = value instanceof Date ? value : new Date(value);
    return d.toISOString().slice(0, 10);
  };
  next();
});

function requireAuth(req, res, next) {
  if (!req.session.user) return res.redirect('/login');
  next();
}

function requireRole(roles) {
  return (req, res, next) => {
    if (!req.session.user) return res.redirect('/login');
    if (!roles.includes(req.session.user.role)) {
      return res.status(403).render('forbidden');
    }
    next();
  };
}

function formatDateYYYYMMDD(value) {
  if (!value) return '';
  if (value instanceof Date) {
    return value.toISOString().slice(0, 10).replace(/-/g, '');
  }
  if (typeof value === 'string') {
    return value.replace(/-/g, '');
  }
  const d = new Date(value);
  return d.toISOString().slice(0, 10).replace(/-/g, '');
}

function formatDateLocal(date) {
  const d = date instanceof Date ? date : new Date(date);
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

function getLocalIP() {
  const nets = os.networkInterfaces();
  for (const name of Object.keys(nets)) {
    for (const net of nets[name]) {
      if (net.family === 'IPv4' && !net.internal) {
        return net.address;
      }
    }
  }
  return null;
}

function addDays(date, days) {
  const d = new Date(date);
  d.setDate(d.getDate() + days);
  return d;
}

function getDefaultRange(period) {
  const today = new Date();
  let daysBack = 7;
  if (period === 'week') daysBack = 56;
  if (period === 'month') daysBack = 365;
  return {
    from: formatDateLocal(addDays(today, -daysBack)),
    to: formatDateLocal(today),
  };
}

function toNumber(value) {
  if (value === null || value === undefined) return 0;
  const num = Number(value);
  return Number.isNaN(num) ? 0 : num;
}

async function generateTrxNo(trxType, trxDate, client) {
  const dateStr = formatDateYYYYMMDD(trxDate);
  const { rows } = await client.query(
    `SELECT COUNT(*)::int AS count
     FROM transactions
     WHERE trx_type = $1 AND trx_date = $2`,
    [trxType, trxDate]
  );
  const nextNum = rows[0].count + 1;
  const seq = String(nextNum).padStart(3, '0');
  return `${trxType}-${dateStr}-${seq}`;
}

function normalizePeriod(period) {
  if (['day', 'week', 'month'].includes(period)) return period;
  return 'day';
}

async function fetchReportData(period, from, to) {
  const periodExpr =
    period === 'week'
      ? "date_trunc('week', t.trx_date)"
      : period === 'month'
        ? "date_trunc('month', t.trx_date)"
        : 't.trx_date';

  const summaryQuery = `
    SELECT ${periodExpr}::date AS period_date,
           COALESCE(SUM(CASE WHEN t.trx_type = 'IN' THEN ti.qty ELSE 0 END), 0) AS qty_in,
           COALESCE(SUM(CASE WHEN t.trx_type = 'OUT' THEN ti.qty ELSE 0 END), 0) AS qty_out
    FROM transactions t
    JOIN transaction_items ti ON ti.transaction_id = t.id
    WHERE t.trx_date BETWEEN $1 AND $2
    GROUP BY period_date
    ORDER BY period_date
  `;

  const perItemQuery = `
    SELECT i.id AS item_id, i.name, i.unit,
           COALESCE(SUM(CASE WHEN t.trx_type = 'IN' THEN ti.qty ELSE 0 END), 0) AS in_qty,
           COALESCE(SUM(CASE WHEN t.trx_type = 'OUT' THEN ti.qty ELSE 0 END), 0) AS out_qty
    FROM items i
    LEFT JOIN transaction_items ti ON ti.item_id = i.id
    LEFT JOIN transactions t ON t.id = ti.transaction_id AND t.trx_date BETWEEN $1 AND $2
    GROUP BY i.id
    ORDER BY i.name
  `;

  const stockEndQuery = `
    SELECT i.id AS item_id,
           COALESCE(SUM(CASE WHEN t.trx_type = 'IN' THEN ti.qty ELSE -ti.qty END), 0) AS stock
    FROM items i
    LEFT JOIN transaction_items ti ON ti.item_id = i.id
    LEFT JOIN transactions t ON t.id = ti.transaction_id AND t.trx_date <= $1
    GROUP BY i.id
  `;

  const topUsedQuery = `
    SELECT i.id AS item_id, i.name, i.unit, COALESCE(SUM(ti.qty), 0) AS out_qty
    FROM transaction_items ti
    JOIN transactions t ON t.id = ti.transaction_id
    JOIN items i ON i.id = ti.item_id
    WHERE t.trx_type = 'OUT' AND t.trx_date BETWEEN $1 AND $2
    GROUP BY i.id
    ORDER BY out_qty DESC
    LIMIT 10
  `;

  const [summary, perItem, stockEnd, topUsed] = await Promise.all([
    pool.query(summaryQuery, [from, to]),
    pool.query(perItemQuery, [from, to]),
    pool.query(stockEndQuery, [to]),
    pool.query(topUsedQuery, [from, to]),
  ]);

  const stockMap = new Map();
  stockEnd.rows.forEach((row) => {
    stockMap.set(row.item_id, toNumber(row.stock));
  });

  const perItemRows = perItem.rows.map((row) => ({
    item_id: row.item_id,
    name: row.name,
    unit: row.unit,
    in_qty: toNumber(row.in_qty),
    out_qty: toNumber(row.out_qty),
    end_stock: stockMap.get(row.item_id) || 0,
  }));

  const summaryRows = summary.rows.map((row) => ({
    period_date: row.period_date,
    qty_in: toNumber(row.qty_in),
    qty_out: toNumber(row.qty_out),
  }));

  const topUsedRows = topUsed.rows.map((row) => ({
    item_id: row.item_id,
    name: row.name,
    unit: row.unit,
    out_qty: toNumber(row.out_qty),
  }));

  return { summaryRows, perItemRows, topUsedRows };
}

async function fetchStockCard(itemId, from, to) {
  const [itemRes, openingRes, movesRes] = await Promise.all([
    pool.query('SELECT id, name, unit FROM items WHERE id = $1', [itemId]),
    pool.query(
      `SELECT COALESCE(SUM(CASE WHEN t.trx_type = 'IN' THEN ti.qty ELSE -ti.qty END), 0) AS opening
       FROM transaction_items ti
       JOIN transactions t ON t.id = ti.transaction_id
       WHERE ti.item_id = $1 AND t.trx_date < $2`,
      [itemId, from]
    ),
    pool.query(
      `SELECT ti.transaction_id, t.trx_no, t.trx_type, t.trx_date, ti.qty,
              s.name AS supplier_name, d.name AS department_name
       FROM transaction_items ti
       JOIN transactions t ON t.id = ti.transaction_id
       LEFT JOIN suppliers s ON s.id = t.supplier_id
       LEFT JOIN departments d ON d.id = t.department_id
       WHERE ti.item_id = $1 AND t.trx_date BETWEEN $2 AND $3
       ORDER BY t.trx_date ASC, t.id ASC, ti.id ASC`,
      [itemId, from, to]
    ),
  ]);

  if (!itemRes.rows.length) return null;

  const item = itemRes.rows[0];
  const openingBalance = toNumber(openingRes.rows[0].opening);
  let balance = openingBalance;

  const movements = movesRes.rows.map((row) => {
    const qty = toNumber(row.qty);
    const delta = row.trx_type === 'IN' ? qty : -qty;
    balance += delta;
    return {
      transaction_id: row.transaction_id,
      trx_no: row.trx_no,
      trx_type: row.trx_type,
      trx_date: row.trx_date,
      qty,
      partner: row.supplier_name || row.department_name || '-',
      balance,
    };
  });

  return {
    item,
    openingBalance,
    closingBalance: balance,
    movements,
  };
}

app.get('/login', (req, res) => {
  res.render('login');
});

app.post('/login', async (req, res) => {
  const { username, password } = req.body;
  if (!username || !password) {
    setFlash(req, 'Username dan password wajib diisi', 'error');
    return res.redirect('/login');
  }

  try {
    const { rows } = await pool.query('SELECT * FROM users WHERE username = $1', [username]);
    const user = rows[0];
    if (!user) {
      setFlash(req, 'User tidak ditemukan', 'error');
      return res.redirect('/login');
    }

    const ok = await bcrypt.compare(password, user.password_hash);
    if (!ok) {
      setFlash(req, 'Password salah', 'error');
      return res.redirect('/login');
    }

    req.session.user = {
      id: user.id,
      username: user.username,
      role: user.role,
      full_name: user.full_name,
    };
    res.redirect('/');
  } catch (err) {
    console.error(err);
    setFlash(req, 'Terjadi kesalahan saat login', 'error');
    res.redirect('/login');
  }
});

app.get('/logout', (req, res) => {
  req.session.destroy(() => {
    res.redirect('/login');
  });
});

app.get('/', requireAuth, async (req, res) => {
  try {
    const [items, suppliers, departments, trxToday, trxLatest] = await Promise.all([
      pool.query('SELECT COUNT(*)::int AS count FROM items'),
      pool.query('SELECT COUNT(*)::int AS count FROM suppliers'),
      pool.query('SELECT COUNT(*)::int AS count FROM departments'),
      pool.query(
        `SELECT COUNT(*)::int AS count
         FROM transactions
         WHERE trx_date = CURRENT_DATE`
      ),
      pool.query(
        `SELECT t.id, t.trx_no, t.trx_type, t.trx_date, s.name AS supplier_name, d.name AS department_name
         FROM transactions t
         LEFT JOIN suppliers s ON s.id = t.supplier_id
         LEFT JOIN departments d ON d.id = t.department_id
         ORDER BY t.id DESC
         LIMIT 5`
      ),
    ]);

    res.render('dashboard', {
      stats: {
        items: items.rows[0].count,
        suppliers: suppliers.rows[0].count,
        departments: departments.rows[0].count,
        trxToday: trxToday.rows[0].count,
      },
      latest: trxLatest.rows,
    });
  } catch (err) {
    console.error(err);
    setFlash(req, 'Gagal memuat dashboard', 'error');
    res.redirect('/login');
  }
});

app.get('/items', requireRole([ROLE.ADMIN]), async (req, res) => {
  const { rows } = await pool.query('SELECT * FROM items ORDER BY id DESC');
  res.render('items', { items: rows });
});

app.post('/items', requireRole([ROLE.ADMIN]), async (req, res) => {
  const { sku, name, category, unit, min_stock } = req.body;
  if (!name || !unit) {
    setFlash(req, 'Nama barang dan satuan wajib diisi', 'error');
    return res.redirect('/items');
  }
  try {
    await pool.query(
      `INSERT INTO items (sku, name, category, unit, min_stock)
       VALUES ($1, $2, $3, $4, $5)`,
      [sku || null, name, category || null, unit, min_stock || 0]
    );
    setFlash(req, 'Barang berhasil ditambahkan');
    res.redirect('/items');
  } catch (err) {
    console.error(err);
    setFlash(req, 'Gagal menambahkan barang', 'error');
    res.redirect('/items');
  }
});

app.post('/items/:id/delete', requireRole([ROLE.ADMIN]), async (req, res) => {
  try {
    await pool.query('DELETE FROM items WHERE id = $1', [req.params.id]);
    setFlash(req, 'Barang berhasil dihapus');
  } catch (err) {
    console.error(err);
    setFlash(req, 'Tidak bisa menghapus barang yang sudah dipakai transaksi', 'error');
  }
  res.redirect('/items');
});

app.get('/suppliers', requireRole([ROLE.ADMIN]), async (req, res) => {
  const { rows } = await pool.query('SELECT * FROM suppliers ORDER BY id DESC');
  res.render('suppliers', { suppliers: rows });
});

app.post('/suppliers', requireRole([ROLE.ADMIN]), async (req, res) => {
  const { name, phone, address } = req.body;
  if (!name) {
    setFlash(req, 'Nama supplier wajib diisi', 'error');
    return res.redirect('/suppliers');
  }
  try {
    await pool.query(
      `INSERT INTO suppliers (name, phone, address)
       VALUES ($1, $2, $3)`,
      [name, phone || null, address || null]
    );
    setFlash(req, 'Supplier berhasil ditambahkan');
    res.redirect('/suppliers');
  } catch (err) {
    console.error(err);
    setFlash(req, 'Gagal menambahkan supplier', 'error');
    res.redirect('/suppliers');
  }
});

app.post('/suppliers/:id/delete', requireRole([ROLE.ADMIN]), async (req, res) => {
  try {
    await pool.query('DELETE FROM suppliers WHERE id = $1', [req.params.id]);
    setFlash(req, 'Supplier berhasil dihapus');
  } catch (err) {
    console.error(err);
    setFlash(req, 'Tidak bisa menghapus supplier yang sudah dipakai transaksi', 'error');
  }
  res.redirect('/suppliers');
});

app.get('/departments', requireRole([ROLE.ADMIN]), async (req, res) => {
  const { rows } = await pool.query('SELECT * FROM departments ORDER BY id DESC');
  res.render('departments', { departments: rows });
});

app.post('/departments', requireRole([ROLE.ADMIN]), async (req, res) => {
  const { name, description } = req.body;
  if (!name) {
    setFlash(req, 'Nama departemen wajib diisi', 'error');
    return res.redirect('/departments');
  }
  try {
    await pool.query(
      `INSERT INTO departments (name, description)
       VALUES ($1, $2)`,
      [name, description || null]
    );
    setFlash(req, 'Departemen berhasil ditambahkan');
    res.redirect('/departments');
  } catch (err) {
    console.error(err);
    setFlash(req, 'Gagal menambahkan departemen', 'error');
    res.redirect('/departments');
  }
});

app.post('/departments/:id/delete', requireRole([ROLE.ADMIN]), async (req, res) => {
  try {
    await pool.query('DELETE FROM departments WHERE id = $1', [req.params.id]);
    setFlash(req, 'Departemen berhasil dihapus');
  } catch (err) {
    console.error(err);
    setFlash(req, 'Tidak bisa menghapus departemen yang sudah dipakai transaksi', 'error');
  }
  res.redirect('/departments');
});

app.get('/users', requireRole([ROLE.ADMIN]), async (req, res) => {
  const { rows } = await pool.query('SELECT id, username, full_name, role, created_at FROM users ORDER BY id DESC');
  res.render('users', { users: rows });
});

app.post('/users', requireRole([ROLE.ADMIN]), async (req, res) => {
  const { username, full_name, role, password } = req.body;
  if (!username || !password || !role) {
    setFlash(req, 'Username, role, dan password wajib diisi', 'error');
    return res.redirect('/users');
  }
  try {
    const hash = await bcrypt.hash(password, 10);
    await pool.query(
      `INSERT INTO users (username, full_name, role, password_hash)
       VALUES ($1, $2, $3, $4)`,
      [username, full_name || null, role, hash]
    );
    setFlash(req, 'User berhasil ditambahkan');
    res.redirect('/users');
  } catch (err) {
    console.error(err);
    setFlash(req, 'Gagal menambahkan user (username mungkin sudah dipakai)', 'error');
    res.redirect('/users');
  }
});

app.post('/users/:id/delete', requireRole([ROLE.ADMIN]), async (req, res) => {
  try {
    await pool.query('DELETE FROM users WHERE id = $1', [req.params.id]);
    setFlash(req, 'User berhasil dihapus');
  } catch (err) {
    console.error(err);
    setFlash(req, 'Tidak bisa menghapus user ini', 'error');
  }
  res.redirect('/users');
});

app.get('/transactions', requireAuth, async (req, res) => {
  const { type, from, to, supplier_id, department_id } = req.query;
  const params = [];
  const where = [];

  if (type) {
    params.push(type);
    where.push(`t.trx_type = $${params.length}`);
  }
  if (from) {
    params.push(from);
    where.push(`t.trx_date >= $${params.length}`);
  }
  if (to) {
    params.push(to);
    where.push(`t.trx_date <= $${params.length}`);
  }
  if (supplier_id) {
    params.push(supplier_id);
    where.push(`t.supplier_id = $${params.length}`);
  }
  if (department_id) {
    params.push(department_id);
    where.push(`t.department_id = $${params.length}`);
  }

  const whereSql = where.length ? `WHERE ${where.join(' AND ')}` : '';

  const [trx, suppliers, departments] = await Promise.all([
    pool.query(
      `SELECT t.*, s.name AS supplier_name, d.name AS department_name, u.full_name AS created_by_name
       FROM transactions t
       LEFT JOIN suppliers s ON s.id = t.supplier_id
       LEFT JOIN departments d ON d.id = t.department_id
       LEFT JOIN users u ON u.id = t.created_by
       ${whereSql}
       ORDER BY t.id DESC`,
      params
    ),
    pool.query('SELECT id, name FROM suppliers ORDER BY name ASC'),
    pool.query('SELECT id, name FROM departments ORDER BY name ASC'),
  ]);

  res.render('transactions', {
    transactions: trx.rows,
    suppliers: suppliers.rows,
    departments: departments.rows,
    filters: { type, from, to, supplier_id, department_id },
  });
});

app.get('/transactions/new', requireRole([ROLE.ADMIN, ROLE.STAFF, ROLE.PURCHASING]), async (req, res) => {
  const type = req.query.type || 'IN';
  if (type === 'OUT' && req.session.user.role === ROLE.PURCHASING) {
    return res.status(403).render('forbidden');
  }
  const [items, suppliers, departments] = await Promise.all([
    pool.query('SELECT id, name, unit FROM items ORDER BY name ASC'),
    pool.query('SELECT id, name FROM suppliers ORDER BY name ASC'),
    pool.query('SELECT id, name FROM departments ORDER BY name ASC'),
  ]);
  res.render('transactions_new', {
    type,
    items: items.rows,
    suppliers: suppliers.rows,
    departments: departments.rows,
  });
});

app.post('/transactions', requireRole([ROLE.ADMIN, ROLE.STAFF, ROLE.PURCHASING]), async (req, res) => {
  const { trx_type, trx_date, supplier_id, department_id, notes } = req.body;
  if (!trx_type || !trx_date) {
    setFlash(req, 'Tanggal dan tipe transaksi wajib diisi', 'error');
    return res.redirect('/transactions/new?type=' + (trx_type || 'IN'));
  }
  if (trx_type === 'IN' && !supplier_id) {
    setFlash(req, 'Supplier wajib dipilih untuk barang masuk', 'error');
    return res.redirect('/transactions/new?type=IN');
  }
  if (trx_type === 'OUT' && !department_id) {
    setFlash(req, 'Departemen wajib dipilih untuk barang keluar', 'error');
    return res.redirect('/transactions/new?type=OUT');
  }
  if (trx_type === 'OUT' && req.session.user.role === ROLE.PURCHASING) {
    return res.status(403).render('forbidden');
  }

  const itemIds = Array.isArray(req.body.item_id) ? req.body.item_id : [req.body.item_id];
  const qtys = Array.isArray(req.body.qty) ? req.body.qty : [req.body.qty];

  const items = [];
  for (let i = 0; i < itemIds.length; i += 1) {
    const itemId = itemIds[i];
    const qty = parseFloat(qtys[i]);
    if (itemId && !Number.isNaN(qty) && qty > 0) {
      items.push({ itemId, qty });
    }
  }

  if (!items.length) {
    setFlash(req, 'Minimal isi satu item dengan qty > 0', 'error');
    return res.redirect('/transactions/new?type=' + trx_type);
  }

  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    const trxDate = trx_date;
    let trxNo = await generateTrxNo(trx_type, trxDate, client);

    let trxRow;
    try {
      const { rows } = await client.query(
        `INSERT INTO transactions (trx_no, trx_type, trx_date, supplier_id, department_id, notes, created_by)
         VALUES ($1, $2, $3, $4, $5, $6, $7)
         RETURNING id`,
        [
          trxNo,
          trx_type,
          trxDate,
          supplier_id || null,
          department_id || null,
          notes || null,
          req.session.user.id,
        ]
      );
      trxRow = rows[0];
    } catch (err) {
      if (err.code === '23505') {
        trxNo = await generateTrxNo(trx_type, trxDate, client);
        const { rows } = await client.query(
          `INSERT INTO transactions (trx_no, trx_type, trx_date, supplier_id, department_id, notes, created_by)
           VALUES ($1, $2, $3, $4, $5, $6, $7)
           RETURNING id`,
          [
            trxNo,
            trx_type,
            trxDate,
            supplier_id || null,
            department_id || null,
            notes || null,
            req.session.user.id,
          ]
        );
        trxRow = rows[0];
      } else {
        throw err;
      }
    }

    for (const item of items) {
      await client.query(
        `INSERT INTO transaction_items (transaction_id, item_id, qty)
         VALUES ($1, $2, $3)`,
        [trxRow.id, item.itemId, item.qty]
      );
    }

    await client.query('COMMIT');
    setFlash(req, `Transaksi tersimpan dengan nomor ${trxNo}`);
    res.redirect('/transactions');
  } catch (err) {
    await client.query('ROLLBACK');
    console.error(err);
    setFlash(req, 'Gagal menyimpan transaksi', 'error');
    res.redirect('/transactions/new?type=' + trx_type);
  } finally {
    client.release();
  }
});

app.get('/transactions/:id', requireAuth, async (req, res) => {
  const trxId = req.params.id;
  const [trx, items] = await Promise.all([
    pool.query(
      `SELECT t.*, s.name AS supplier_name, d.name AS department_name, u.full_name AS created_by_name
       FROM transactions t
       LEFT JOIN suppliers s ON s.id = t.supplier_id
       LEFT JOIN departments d ON d.id = t.department_id
       LEFT JOIN users u ON u.id = t.created_by
       WHERE t.id = $1`,
      [trxId]
    ),
    pool.query(
      `SELECT ti.qty, i.name AS item_name, i.unit
       FROM transaction_items ti
       JOIN items i ON i.id = ti.item_id
       WHERE ti.transaction_id = $1`,
      [trxId]
    ),
  ]);

  if (!trx.rows.length) {
    return res.status(404).render('notfound');
  }

  res.render('transaction_detail', {
    trx: trx.rows[0],
    items: items.rows,
  });
});

app.get('/reports', requireRole([ROLE.ADMIN, ROLE.PIMPINAN]), async (req, res) => {
  const period = normalizePeriod(req.query.period || 'day');
  const defaults = getDefaultRange(period);
  const from = req.query.from || defaults.from;
  const to = req.query.to || defaults.to;

  try {
    const { summaryRows, perItemRows, topUsedRows } = await fetchReportData(period, from, to);
    res.render('reports', {
      period,
      from,
      to,
      summary: summaryRows,
      perItem: perItemRows,
      topUsed: topUsedRows,
    });
  } catch (err) {
    console.error(err);
    setFlash(req, 'Gagal memuat laporan', 'error');
    res.redirect('/');
  }
});

app.get('/reports/export', requireRole([ROLE.ADMIN, ROLE.PIMPINAN]), async (req, res) => {
  const period = normalizePeriod(req.query.period || 'day');
  const defaults = getDefaultRange(period);
  const from = req.query.from || defaults.from;
  const to = req.query.to || defaults.to;
  const format = (req.query.format || 'xlsx').toLowerCase();

  try {
    const { summaryRows, perItemRows, topUsedRows } = await fetchReportData(period, from, to);

    if (format === 'xlsx') {
      const workbook = new ExcelJS.Workbook();
      const sheetSummary = workbook.addWorksheet('Ringkasan');
      sheetSummary.columns = [
        { header: 'Periode', key: 'period', width: 15 },
        { header: 'Total Masuk', key: 'qty_in', width: 15 },
        { header: 'Total Keluar', key: 'qty_out', width: 15 },
      ];
      summaryRows.forEach((row) => {
        sheetSummary.addRow({
          period: formatDateLocal(row.period_date),
          qty_in: row.qty_in,
          qty_out: row.qty_out,
        });
      });

      const sheetItem = workbook.addWorksheet('Rekap Barang');
      sheetItem.columns = [
        { header: 'Barang', key: 'name', width: 30 },
        { header: 'Satuan', key: 'unit', width: 10 },
        { header: 'Masuk', key: 'in_qty', width: 12 },
        { header: 'Keluar', key: 'out_qty', width: 12 },
        { header: 'Stok Akhir', key: 'end_stock', width: 12 },
      ];
      perItemRows.forEach((row) => sheetItem.addRow(row));

      const sheetTop = workbook.addWorksheet('Top Used');
      sheetTop.columns = [
        { header: 'Barang', key: 'name', width: 30 },
        { header: 'Satuan', key: 'unit', width: 10 },
        { header: 'Total Keluar', key: 'out_qty', width: 15 },
      ];
      topUsedRows.forEach((row) => sheetTop.addRow(row));

      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader(
        'Content-Disposition',
        `attachment; filename=\"laporan-${period}-${from}-${to}.xlsx\"`
      );
      await workbook.xlsx.write(res);
      return res.end();
    }

    if (format === 'pdf') {
      res.setHeader('Content-Type', 'application/pdf');
      res.setHeader(
        'Content-Disposition',
        `attachment; filename=\"laporan-${period}-${from}-${to}.pdf\"`
      );

      const doc = new PDFDocument({ margin: 40 });
      doc.pipe(res);
      doc.fontSize(16).text('Laporan Inventori', { align: 'center' });
      doc.moveDown(0.5);
      doc.fontSize(10).text(`Periode: ${from} s/d ${to} (${period})`);
      doc.moveDown();

      doc.fontSize(12).text('Ringkasan Periode');
      doc.fontSize(10);
      summaryRows.forEach((row) => {
        doc.text(
          `${formatDateLocal(row.period_date)} | IN: ${row.qty_in} | OUT: ${row.qty_out}`
        );
      });

      doc.moveDown();
      doc.fontSize(12).text('Rekap Per Barang');
      doc.fontSize(10);
      perItemRows.forEach((row) => {
        doc.text(
          `${row.name} (${row.unit}) | IN: ${row.in_qty} | OUT: ${row.out_qty} | Stok: ${row.end_stock}`
        );
      });

      doc.moveDown();
      doc.fontSize(12).text('Barang Paling Sering Digunakan');
      doc.fontSize(10);
      topUsedRows.forEach((row) => {
        doc.text(`${row.name} (${row.unit}) | OUT: ${row.out_qty}`);
      });

      doc.end();
      return;
    }

    res.status(400).send('Format tidak didukung');
  } catch (err) {
    console.error(err);
    res.status(500).send('Gagal export laporan');
  }
});

app.get('/stock-card', requireAuth, async (req, res) => {
  const items = await pool.query('SELECT id, name FROM items ORDER BY name ASC');
  const selectedItemId = req.query.item_id || '';
  const defaults = { from: formatDateLocal(addDays(new Date(), -30)), to: formatDateLocal(new Date()) };
  const from = req.query.from || defaults.from;
  const to = req.query.to || defaults.to;

  if (!selectedItemId) {
    return res.render('stock_card', {
      items: items.rows,
      selectedItemId,
      from,
      to,
      item: null,
      openingBalance: 0,
      closingBalance: 0,
      movements: [],
    });
  }

  try {
    const card = await fetchStockCard(selectedItemId, from, to);
    if (!card) {
      setFlash(req, 'Barang tidak ditemukan', 'error');
      return res.redirect('/stock-card');
    }
    res.render('stock_card', {
      items: items.rows,
      selectedItemId,
      from,
      to,
      item: card.item,
      openingBalance: card.openingBalance,
      closingBalance: card.closingBalance,
      movements: card.movements,
    });
  } catch (err) {
    console.error(err);
    setFlash(req, 'Gagal memuat kartu stok', 'error');
    res.redirect('/stock-card');
  }
});

app.get('/stock-card/export', requireAuth, async (req, res) => {
  const itemId = req.query.item_id;
  if (!itemId) return res.status(400).send('item_id wajib diisi');
  const defaults = { from: formatDateLocal(addDays(new Date(), -30)), to: formatDateLocal(new Date()) };
  const from = req.query.from || defaults.from;
  const to = req.query.to || defaults.to;
  const format = (req.query.format || 'xlsx').toLowerCase();

  try {
    const card = await fetchStockCard(itemId, from, to);
    if (!card) return res.status(404).send('Barang tidak ditemukan');

    if (format === 'xlsx') {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('Kartu Stok');
      sheet.addRow([`Barang: ${card.item.name}`]);
      sheet.addRow([`Satuan: ${card.item.unit}`]);
      sheet.addRow([`Periode: ${from} s/d ${to}`]);
      sheet.addRow([]);
      sheet.addRow(['Tanggal', 'No Transaksi', 'Tipe', 'Qty', 'Partner', 'Saldo']);
      sheet.getRow(5).font = { bold: true };
      sheet.getColumn(1).width = 14;
      sheet.getColumn(2).width = 20;
      sheet.getColumn(3).width = 8;
      sheet.getColumn(4).width = 10;
      sheet.getColumn(5).width = 25;
      sheet.getColumn(6).width = 10;

      sheet.addRow(['Saldo Awal', '', '', '', '', card.openingBalance]);
      card.movements.forEach((m) => {
        sheet.addRow([
          formatDateLocal(m.trx_date),
          m.trx_no,
          m.trx_type,
          m.qty,
          m.partner,
          m.balance,
        ]);
      });

      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader(
        'Content-Disposition',
        `attachment; filename=\"kartu-stok-${card.item.name}-${from}-${to}.xlsx\"`
      );
      await workbook.xlsx.write(res);
      return res.end();
    }

    if (format === 'pdf') {
      res.setHeader('Content-Type', 'application/pdf');
      res.setHeader(
        'Content-Disposition',
        `attachment; filename=\"kartu-stok-${card.item.name}-${from}-${to}.pdf\"`
      );
      const doc = new PDFDocument({ margin: 40 });
      doc.pipe(res);
      doc.fontSize(16).text('Kartu Stok', { align: 'center' });
      doc.moveDown(0.5);
      doc.fontSize(10).text(`Barang: ${card.item.name} (${card.item.unit})`);
      doc.text(`Periode: ${from} s/d ${to}`);
      doc.text(`Saldo Awal: ${card.openingBalance}`);
      doc.moveDown();
      doc.fontSize(12).text('Mutasi');
      doc.fontSize(10);
      card.movements.forEach((m) => {
        doc.text(
          `${formatDateLocal(m.trx_date)} | ${m.trx_no} | ${m.trx_type} | ${m.qty} | ${m.partner} | ${m.balance}`
        );
      });
      doc.end();
      return;
    }

    res.status(400).send('Format tidak didukung');
  } catch (err) {
    console.error(err);
    res.status(500).send('Gagal export kartu stok');
  }
});

app.get('/forbidden', (req, res) => {
  res.status(403).render('forbidden');
});

app.get('/health', (req, res) => {
  res.json({ status: 'ok' });
});

const port = process.env.PORT || 3000;
const host = process.env.HOST || '0.0.0.0';
app.listen(port, host, () => {
  console.log(`Server running on http://localhost:${port}`);
  const ip = getLocalIP();
  if (ip) {
    console.log(`LAN access: http://${ip}:${port}`);
  }
});
