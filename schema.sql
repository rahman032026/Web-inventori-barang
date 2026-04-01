-- Schema for Aplikasi Inventori (Tahap 1)

CREATE EXTENSION IF NOT EXISTS pgcrypto;

CREATE TABLE IF NOT EXISTS users (
  id SERIAL PRIMARY KEY,
  username VARCHAR(50) UNIQUE NOT NULL,
  full_name VARCHAR(100),
  role VARCHAR(20) NOT NULL CHECK (role IN ('admin','staff','purchasing','pimpinan')),
  password_hash TEXT NOT NULL,
  created_at TIMESTAMP NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS suppliers (
  id SERIAL PRIMARY KEY,
  name VARCHAR(120) NOT NULL,
  phone VARCHAR(50),
  address TEXT,
  created_at TIMESTAMP NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS departments (
  id SERIAL PRIMARY KEY,
  name VARCHAR(120) NOT NULL,
  description TEXT,
  created_at TIMESTAMP NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS items (
  id SERIAL PRIMARY KEY,
  sku VARCHAR(50) UNIQUE,
  name VARCHAR(150) NOT NULL,
  category VARCHAR(100),
  unit VARCHAR(30) NOT NULL,
  min_stock INT NOT NULL DEFAULT 0,
  created_at TIMESTAMP NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS transactions (
  id SERIAL PRIMARY KEY,
  trx_no VARCHAR(30) UNIQUE NOT NULL,
  trx_type VARCHAR(3) NOT NULL CHECK (trx_type IN ('IN','OUT')),
  trx_date DATE NOT NULL,
  supplier_id INT REFERENCES suppliers(id),
  department_id INT REFERENCES departments(id),
  notes TEXT,
  created_by INT REFERENCES users(id) NOT NULL,
  created_at TIMESTAMP NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS transaction_items (
  id SERIAL PRIMARY KEY,
  transaction_id INT NOT NULL REFERENCES transactions(id) ON DELETE CASCADE,
  item_id INT NOT NULL REFERENCES items(id),
  qty NUMERIC(12,2) NOT NULL CHECK (qty > 0)
);

CREATE INDEX IF NOT EXISTS idx_transactions_date ON transactions(trx_date);
CREATE INDEX IF NOT EXISTS idx_transaction_items_item ON transaction_items(item_id);

-- Table for connect-pg-simple session store
CREATE TABLE IF NOT EXISTS "session" (
  "sid" VARCHAR PRIMARY KEY COLLATE "default",
  "sess" JSON NOT NULL,
  "expire" TIMESTAMP(6) NOT NULL
);

CREATE INDEX IF NOT EXISTS "IDX_session_expire" ON "session" ("expire");

-- Seed admin user (password: admin123)
INSERT INTO users (username, full_name, role, password_hash)
VALUES (
  'admin',
  'Administrator',
  'admin',
  crypt('admin123', gen_salt('bf'))
)
ON CONFLICT (username) DO NOTHING;
