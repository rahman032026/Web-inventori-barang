const path = require('path');
require('dotenv').config({ path: path.join(__dirname, '.env') });
const { Pool } = require('pg');

function buildPoolConfig() {
  const connStr = process.env.DATABASE_URL;
  if (!connStr) {
    console.error('DATABASE_URL belum diisi. Pastikan file .env ada.');
    return null;
  }

  try {
    const url = new URL(connStr);
    return {
      host: url.hostname,
      port: url.port ? Number(url.port) : 5432,
      user: decodeURIComponent(url.username),
      password: decodeURIComponent(url.password || ''),
      database: url.pathname.replace(/^\//, ''),
    };
  } catch (err) {
    console.error('Format DATABASE_URL tidak valid, coba periksa kembali.');
    return { connectionString: connStr };
  }
}

const config = buildPoolConfig();
if (config) {
  console.log('[DB] Config loaded', {
    host: config.host,
    port: config.port,
    user: config.user,
    database: config.database,
    passwordType: typeof config.password,
    hasPassword: Boolean(config.password),
  });
}

const pool = new Pool(config || {});

pool.on('error', (err) => {
  console.error('Unexpected PG client error', err);
  process.exit(-1);
});

module.exports = pool;
