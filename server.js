const express = require("express");
const cors = require("cors");
const axios = require("axios");
const Papa = require("papaparse");
const XLSX = require("xlsx");
const _ = require("lodash");
const multer = require("multer");
const path = require("path");
const fs = require("fs").promises;

const app = express();
const PORT = process.env.PORT || 4000;

app.use(cors());
app.use(express.json({ limit: "20mb" }));

// Multer config - memory storage for file upload
const upload = multer({ 
  storage: multer.memoryStorage(),
  limits: { fileSize: 20 * 1024 * 1024 }, // 20MB
  fileFilter: (req, file, cb) => {
    const ext = path.extname(file.originalname).toLowerCase();
    if (['.csv', '.xlsx', '.xls'].includes(ext)) {
      cb(null, true);
    } else {
      cb(new Error('Only CSV and Excel files allowed'));
    }
  }
});

// ─────────────────────────────────────────────────────────────────────────────
// UTILITIES
// ─────────────────────────────────────────────────────────────────────────────

function normalizeGoogleSheets(url) {
  const match = url.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (!match) return url;
  const id = match[1];
  const gidMatch = url.match(/gid=(\d+)/);
  const gid = gidMatch ? gidMatch[1] : "0";
  return `https://docs.google.com/spreadsheets/d/${id}/export?format=csv&gid=${gid}`;
}

function detectColumnType(values) {
  const nonEmpty = values.filter((v) => v !== null && v !== undefined && String(v).trim() !== "");
  if (!nonEmpty.length) return "string";
  const numericCount = nonEmpty.filter((v) => !isNaN(parseFloat(v)) && isFinite(v)).length;
  if (numericCount / nonEmpty.length > 0.75) return "numeric";
  const datePatterns = [
    /^\d{4}-\d{2}-\d{2}/,
    /^\d{2}\/\d{2}\/\d{4}/,
    /^\d{2}-\d{2}-\d{4}/,
    /^[A-Za-z]{3}\s\d{1,2},?\s\d{4}/,
  ];
  const dateCount = nonEmpty.filter((v) =>
    datePatterns.some((p) => p.test(String(v)))
  ).length;
  if (dateCount / nonEmpty.length > 0.6) return "date";
  return "string";
}

function cleanRows(rows) {
  return rows
    .filter((row) =>
      Object.values(row).some(
        (v) => v !== null && v !== undefined && String(v).trim() !== ""
      )
    )
    .map((row) => {
      const clean = {};
      for (const [rawKey, val] of Object.entries(row)) {
        const key = String(rawKey).trim().replace(/\s+/g, "_").replace(/[^\w]/g, "");
        if (!key) continue;
        if (val === null || val === undefined || String(val).trim() === "") {
          clean[key] = null;
        } else if (!isNaN(parseFloat(val)) && isFinite(val)) {
          clean[key] = parseFloat(val);
        } else {
          clean[key] = String(val).trim();
        }
      }
      return clean;
    });
}

function buildSchema(rows) {
  if (!rows.length) return {};
  const schema = {};
  const keys = Object.keys(rows[0]);
  for (const key of keys) {
    const vals = rows.map((r) => r[key]);
    schema[key] = detectColumnType(vals);
  }
  return schema;
}

function computeStats(rows, schema) {
  const stats = {};
  for (const [col, type] of Object.entries(schema)) {
    if (type !== "numeric") continue;
    const vals = rows.map((r) => r[col]).filter((v) => v !== null && !isNaN(v));
    if (!vals.length) continue;
    const sorted = [...vals].sort((a, b) => a - b);
    stats[col] = {
      sum: _.round(_.sum(vals), 2),
      avg: _.round(_.mean(vals), 2),
      min: _.min(vals),
      max: _.max(vals),
      count: vals.length,
      median: sorted[Math.floor(sorted.length / 2)],
    };
  }
  return stats;
}

function computeCategoryDistributions(rows, schema) {
  const dist = {};
  const catCols = Object.entries(schema)
    .filter(([, t]) => t === "string")
    .map(([k]) => k)
    .slice(0, 4);

  for (const col of catCols) {
    const counts = _.countBy(
      rows.filter((r) => r[col] !== null),
      col
    );
    dist[col] = Object.entries(counts)
      .sort(([, a], [, b]) => b - a)
      .slice(0, 12)
      .map(([name, value]) => ({ name: String(name).slice(0, 24), value }));
  }
  return dist;
}

function computeTimeSeries(rows, schema) {
  const dateCols = Object.entries(schema)
    .filter(([, t]) => t === "date")
    .map(([k]) => k);
  const numCols = Object.entries(schema)
    .filter(([, t]) => t === "numeric")
    .map(([k]) => k);

  if (!dateCols.length || !numCols.length) return {};

  const dateCol = dateCols[0];
  const numCol = numCols[0];

  const grouped = _.groupBy(
    rows.filter((r) => r[dateCol] && r[numCol] !== null),
    (r) => {
      const raw = String(r[dateCol]);
      const d = new Date(raw);
      if (isNaN(d.getTime())) return raw.slice(0, 7);
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
    }
  );

  const series = Object.entries(grouped)
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([period, items]) => ({
      period,
      value: _.round(_.sum(items.map((r) => r[numCol])), 2),
    }));

  return { [`${dateCol}__${numCol}`]: series };
}

function computeCrossTab(rows, schema) {
  const catCols = Object.entries(schema)
    .filter(([, t]) => t === "string")
    .map(([k]) => k);
  const numCols = Object.entries(schema)
    .filter(([, t]) => t === "numeric")
    .map(([k]) => k);

  if (!catCols.length || !numCols.length) return {};

  const catCol = catCols[0];
  const numCol = numCols[0];

  const grouped = _.groupBy(
    rows.filter((r) => r[catCol] && r[numCol] !== null),
    catCol
  );

  const result = Object.entries(grouped)
    .map(([name, items]) => ({
      name: String(name).slice(0, 20),
      total: _.round(_.sum(items.map((r) => r[numCol])), 2),
      avg: _.round(_.mean(items.map((r) => r[numCol])), 2),
      count: items.length,
    }))
    .sort((a, b) => b.total - a.total)
    .slice(0, 15);

  return { [`${catCol}__${numCol}`]: result };
}

function generateInsights(rows, schema, stats, timeSeries) {
  const insights = [];
  const numCols = Object.entries(schema)
    .filter(([, t]) => t === "numeric")
    .map(([k]) => k);
  const catCols = Object.entries(schema)
    .filter(([, t]) => t === "string")
    .map(([k]) => k);

  insights.push(
    `Dataset has ${rows.length.toLocaleString()} records across ${Object.keys(schema).length} columns.`
  );

  for (const col of numCols.slice(0, 2)) {
    const s = stats[col];
    if (!s) continue;
    insights.push(
      `${col.replace(/_/g, " ")}: total ${s.sum.toLocaleString()}, average ${s.avg.toLocaleString()}, range ${s.min} – ${s.max}.`
    );
  }

  for (const [key, series] of Object.entries(timeSeries)) {
    if (series.length < 2) continue;
    const first = series[0].value;
    const last = series[series.length - 1].value;
    if (first === 0) continue;
    const pct = (((last - first) / Math.abs(first)) * 100).toFixed(1);
    const direction = pct >= 0 ? "increased" : "decreased";
    insights.push(
      `Trend: ${key.split("__")[1]?.replace(/_/g, " ")} ${direction} by ${Math.abs(pct)}% over the tracked period.`
    );
  }

  if (catCols.length) {
    const col = catCols[0];
    const counts = _.countBy(rows.filter((r) => r[col]), col);
    const top = Object.entries(counts).sort(([, a], [, b]) => b - a)[0];
    if (top)
      insights.push(
        `Most frequent ${col.replace(/_/g, " ")}: "${top[0]}" with ${top[1]} occurrences.`
      );
  }

  return insights;
}

// ─────────────────────────────────────────────────────────────────────────────
// FETCHERS
// ─────────────────────────────────────────────────────────────────────────────

async function fetchCSV(url) {
  const res = await axios.get(url, { responseType: "text", timeout: 15000 });
  return new Promise((resolve, reject) => {
    Papa.parse(res.data, {
      header: true,
      skipEmptyLines: true,
      complete: (r) => resolve(r.data),
      error: reject,
    });
  });
}

async function fetchExcel(url) {
  const res = await axios.get(url, {
    responseType: "arraybuffer",
    timeout: 15000,
  });
  const wb = XLSX.read(res.data, { type: "buffer" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { defval: "" });
}

async function fetchJSON(url) {
  const res = await axios.get(url, { timeout: 15000 });
  const data = res.data;
  if (Array.isArray(data)) return data;
  for (const val of Object.values(data)) {
    if (Array.isArray(val) && val.length && typeof val[0] === "object")
      return val;
  }
  return [data];
}

async function loadData(rawUrl) {
  let url = rawUrl.trim();

  if (url.includes("docs.google.com/spreadsheets")) {
    url = normalizeGoogleSheets(url);
    return fetchCSV(url);
  }
  if (/\.(xlsx|xls)(\?.*)?$/i.test(url)) return fetchExcel(url);
  if (
    /\.(csv)(\?.*)?$/i.test(url) ||
    url.includes("format=csv") ||
    url.includes("download=csv")
  )
    return fetchCSV(url);

  try {
    return await fetchJSON(url);
  } catch {
    return fetchCSV(url);
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// ROUTES
// ─────────────────────────────────────────────────────────────────────────────

app.post("/upload", upload.single('file'), async (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ error: "No file uploaded" });
    }

    const buffer = req.file.buffer;
    const ext = path.extname(req.file.originalname).toLowerCase();

    let raw;
    if (ext === '.csv') {
      raw = await new Promise((resolve, reject) => {
        Papa.parse(buffer.toString('utf8'), {
          header: true,
          skipEmptyLines: true,
          complete: (results) => resolve(results.data),
          error: reject
        });
      });
    } else if (['.xlsx', '.xls'].includes(ext)) {
      const wb = XLSX.read(buffer, { type: 'buffer' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      raw = XLSX.utils.sheet_to_json(ws, { defval: '' });
    } else {
      return res.status(400).json({ error: 'Unsupported file type' });
    }

    const rows = cleanRows(raw);
    if (!rows.length) {
      return res.status(422).json({ error: "File is empty or unreadable" });
    }

    const schema = buildSchema(rows);
    const stats = computeStats(rows, schema);
    const categoryDist = computeCategoryDistributions(rows, schema);
    const timeSeries = computeTimeSeries(rows, schema);
    const crossTab = computeCrossTab(rows, schema);
    const insights = generateInsights(rows, schema, stats, timeSeries);

    res.json({
      ok: true,
      meta: {
        rowCount: rows.length,
        columnCount: Object.keys(schema).length,
        schema,
        sourceUrl: req.file.originalname,
      },
      preview: rows.slice(0, 200),
      analytics: { stats, categoryDist, timeSeries, crossTab },
      insights,
    });
  } catch (err) {
    console.error("[upload]", err.message);
    res.status(500).json({ error: `File processing failed: ${err.message}` });
  }
});

app.post("/analyze", async (req, res) => {
  const { url } = req.body;
  if (!url || typeof url !== "string" || !url.trim()) {
    return res.status(400).json({ error: "A URL is required." });
  }

  try {
    const raw = await loadData(url);
    if (!raw || !raw.length) {
      return res
        .status(422)
        .json({ error: "No data found. Check the URL and try again." });
    }

    const rows = cleanRows(raw);
    if (!rows.length) {
      return res
        .status(422)
        .json({ error: "Data was found but could not be parsed." });
    }

    const schema = buildSchema(rows);
    const stats = computeStats(rows, schema);
    const categoryDist = computeCategoryDistributions(rows, schema);
    const timeSeries = computeTimeSeries(rows, schema);
    const crossTab = computeCrossTab(rows, schema);
    const insights = generateInsights(rows, schema, stats, timeSeries);

    res.json({
      ok: true,
      meta: {
        rowCount: rows.length,
        columnCount: Object.keys(schema).length,
        schema,
        sourceUrl: url,
      },
      preview: rows.slice(0, 200),
      analytics: { stats, categoryDist, timeSeries, crossTab },
      insights,
    });
  } catch (err) {
    console.error("[analyze]", err.message);

    if (err.response?.status === 403)
      return res
        .status(403)
        .json({ error: "Access denied. Make sure the URL is public." });
    if (err.code === "ENOTFOUND" || err.code === "ECONNREFUSED")
      return res
        .status(400)
        .json({ error: "Cannot reach that URL. Check the link." });
    if (err.code === "ETIMEDOUT")
      return res.status(408).json({ error: "Request timed out." });

    res
      .status(500)
      .json({ error: `Processing failed: ${err.message}` });
  }
});

app.listen(PORT, () =>
  console.log(`✅  Dashboard API → http://localhost:${PORT}`)
);
