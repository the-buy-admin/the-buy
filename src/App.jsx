import React, { useState, useEffect, useLayoutEffect, useMemo, useRef, useCallback } from "react";
import {
  ResponsiveContainer, ComposedChart, Bar, Line, XAxis, YAxis, CartesianGrid,
  Tooltip, Legend, BarChart, Cell,
} from "recharts";
import * as XLSX from "xlsx";
import { SPLASH_MIN_MS } from "./lib/splashTiming.js";
import { encryptLocal, decryptLocal } from "./lib/storage.js";
import { putDraft, getDraft, clearDraft } from "./lib/draftStore.js";

/* ------------------------------------------------------------------ */
/* Constants & helpers                                                 */
/* ------------------------------------------------------------------ */

const MKEY = "bybrand:masters";
const EKEY = "bybrand:entries";

const uid = () => Math.random().toString(36).slice(2, 10);

const DEFAULT_CURRENCIES = [
  { code: "JPY", name: "Yen", base: true },
  { code: "EUR", name: "Euro" },
  { code: "GBP", name: "Pound" },
  { code: "PLN", name: "Zloty" },
];

// ---- Order-entry (Orders tab) constants ----
const DEFAULT_SIZE_SYSTEMS = [
  { id: "letter", label: "Letter (XXS–OS)", sizesText: "XXS,XS,S,M,L,OS" },
  { id: "eu-even", label: "EU Even (44–OS)", sizesText: "44,46,48,50,52,OS" },
  { id: "eu-odd", label: "EU Odd (41–46)", sizesText: "41,42,43,44,45,46" },
];
const ITEM_TYPES = ["BL", "JK", "SK", "CO", "PT", "TP", "VT", "OP", "OT"];
const CIRCLED_NUMBERS = ["①", "②", "③", "④", "⑤"];
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const DEFAULT_RATES = { EUR: 165, GBP: 195, USD: 150, PLN: 40, JPY: 1 };

// Bulk Excel import (Orders tab): fixed per-brand column layout, since each
// supplier's order sheet uses a stable, unchanging format.
const DEFAULT_IMPORT_TEMPLATES = [
  {
    id: "tpl-ma",
    brandId: "m-a",
    sheetName: "Sheet1",
    headerRow: 9,
    dataStartRow: 10,
    orderFlagCol: "T",
    orderFlagThreshold: 1,
    columns: {
      model: "B", fabricCode: "C", description: "D", color: "E",
      unitPrice: "F", note: "G", qty: "T", ltsMonth: "AE",
    },
    sizeColumns: [
      { size: "0", col: "H" }, { size: "38", col: "I" }, { size: "40", col: "J" },
      { size: "42", col: "K" }, { size: "44", col: "L" }, { size: "46", col: "M" },
      { size: "48", col: "N" }, { size: "50", col: "O" }, { size: "52", col: "P" },
      { size: "54", col: "Q" }, { size: "56", col: "R" }, { size: "58", col: "S" },
    ],
    currency: "EUR", exrate: 186, afipcPct: 25, costPct: 45,
  },
];

function blankImportTemplate() {
  return {
    id: uid(),
    brandId: "",
    sheetName: "Sheet1",
    headerRow: 1,
    dataStartRow: 2,
    orderFlagCol: "",
    orderFlagThreshold: 1,
    columns: { model: "", fabricCode: "", description: "", color: "", unitPrice: "", note: "", qty: "", ltsMonth: "" },
    sizeColumns: [],
    currency: "EUR",
    exrate: 165,
    afipcPct: 20,
    costPct: 45,
  };
}

function monthNumToAbbr(v) {
  const n = Number(v);
  if (!n || n < 1 || n > 12) return "";
  return MONTHS[n - 1];
}

function getTemplateCell(sheet, colLetter, rowIndex0) {
  if (!colLetter) return undefined;
  try {
    const c = XLSX.utils.decode_col(String(colLetter).trim().toUpperCase());
    const addr = XLSX.utils.encode_cell({ r: rowIndex0, c });
    const cell = sheet[addr];
    return cell ? cell.v : undefined;
  } catch (err) {
    return undefined;
  }
}

// Reads every qualifying row (order-flag column >= threshold) out of a sheet
// per a saved import template, returning plain objects ready to become order
// forms - no XLSX/cell concepts leak past this function.
function parseTemplateRows(sheet, template) {
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  const startRow0 = Math.max((Number(template.dataStartRow) || 1) - 1, 0);
  const threshold = Number(template.orderFlagThreshold) || 1;
  const rows = [];
  for (let r = startRow0; r <= range.e.r; r++) {
    const flagVal = Number(getTemplateCell(sheet, template.orderFlagCol, r)) || 0;
    if (flagVal < threshold) continue;
    const model = getTemplateCell(sheet, template.columns.model, r);
    if (model === undefined || model === null || String(model).trim() === "") continue;
    const fabricCode = getTemplateCell(sheet, template.columns.fabricCode, r);
    const description = getTemplateCell(sheet, template.columns.description, r);
    const color = getTemplateCell(sheet, template.columns.color, r);
    const unitPrice = getTemplateCell(sheet, template.columns.unitPrice, r);
    const note = getTemplateCell(sheet, template.columns.note, r);
    const ltsRaw = getTemplateCell(sheet, template.columns.ltsMonth, r);
    const sizes = {};
    (template.sizeColumns || []).forEach((sc) => {
      const v = Number(getTemplateCell(sheet, sc.col, r)) || 0;
      if (v > 0) sizes[sc.size] = v;
    });
    rows.push({
      rowNum: r + 1,
      model: [model, description].map((v) => String(v ?? "").trim()).filter(Boolean).join(" "),
      fabric: String(fabricCode ?? "").trim(),
      color: String(color ?? "").trim(),
      wsp: Number(unitPrice) || 0,
      note: String(note ?? "").trim(),
      lts: monthNumToAbbr(ltsRaw),
      sizes,
    });
  }
  return rows;
}

function blankOrderForm() {
  return {
    brandId: "", seasonId: "", delivery: "Aug", item: "BL", model: "",
    fabric: "", color: "", acc1: "", acc2: "", acc3: "", acc4: "",
    imgModel: null, imgFabric: null, imgAcc1: null, imgAcc2: null, imgAcc3: null, imgAcc4: null,
    sizeSystem: "letter", customSizes: "", sizes: {},
    currency: "EUR", exrate: 165, wsp: "", afipcPct: 20, costPct: 45,
    lts: "", note: "", memo: "",
  };
}

const ORDER_IMAGE_FIELDS = ["imgModel", "imgFabric", "imgAcc1", "imgAcc2", "imgAcc3", "imgAcc4"];

// Splits an order-like object into { rest, images }, where images holds only
// the 6 photo fields. Orders are stored without images (in the small, fast
// `orders` array); each order's images live in their own storage key so a
// growing photo library never crowds out other orders' data.
function splitOrderImages(obj) {
  const images = {};
  const rest = { ...obj };
  ORDER_IMAGE_FIELDS.forEach((k) => {
    images[k] = obj[k] || null;
    delete rest[k];
  });
  return { rest, images };
}

async function saveOrderImages(id, images) {
  // Drop anything that isn't a decodable image so a failed upload can't be
  // persisted as a "photo" that renders broken everywhere.
  images = { ...images };
  ORDER_IMAGE_FIELDS.forEach((k) => {
    if (images[k] && !isUsableImageDataUrl(images[k])) images[k] = null;
  });
  const hasAny = ORDER_IMAGE_FIELDS.some((k) => images[k]);
  if (hasAny) {
    await window.storage.set(`order-img:${id}`, JSON.stringify(images), false);
  } else {
    await window.storage.delete(`order-img:${id}`, false);
  }
}

async function loadOrderImages(id) {
  try {
    const r = await window.storage.get(`order-img:${id}`, false);
    if (r && r.value) return JSON.parse(r.value);
  } catch (err) { /* no images saved for this order */ }
  const blank = {};
  ORDER_IMAGE_FIELDS.forEach((k) => (blank[k] = null));
  return blank;
}

function getOrderSizeList(form, sizeSystems = DEFAULT_SIZE_SYSTEMS) {
  if (form.sizeSystem === "custom") {
    return (form.customSizes || "").split(",").map((s) => s.trim()).filter(Boolean);
  }
  const match = sizeSystems.find((sys) => sys.id === form.sizeSystem);
  const text = match ? match.sizesText : sizeSystems[0]?.sizesText;
  return (text || "").split(",").map((s) => s.trim()).filter(Boolean);
}

// Trims a size list down to the run that was actually ordered: from the
// first size with qty > 0 through the last one, keeping any zero-qty sizes
// in between (they're part of the ordered size curve) but dropping the
// untouched sizes before/after it. If nothing was ordered, leaves it as-is.
function trimSizeRangeToOrdered(sizeList, sizesObj) {
  let firstIdx = -1, lastIdx = -1;
  sizeList.forEach((s, i) => {
    if (Number(sizesObj?.[s]) > 0) {
      if (firstIdx === -1) firstIdx = i;
      lastIdx = i;
    }
  });
  if (firstIdx === -1) return sizeList;
  return sizeList.slice(firstIdx, lastIdx + 1);
}

// Union of every size key used across a set of orders, ordered sensibly:
// known letter sizes first (XXS..OS), then numeric sizes ascending, then
// any leftover custom labels in first-seen order.
const SIZE_LETTER_ORDER = ["XXS", "XS", "S", "M", "L", "XL", "XXL", "OS"];

// Orders size keys smallest-to-largest: known letter sizes first (XXS..OS),
// then numeric sizes ascending, then any leftover custom labels as-is.
function sortSizeKeys(all) {
  const letters = SIZE_LETTER_ORDER.filter((s) => all.includes(s));
  const numeric = all.filter((s) => !isNaN(Number(s))).sort((a, b) => Number(a) - Number(b));
  const rest = all.filter((s) => !letters.includes(s) && !numeric.includes(s));
  return [...letters, ...numeric, ...rest];
}

// Short brand code for PO numbers: initials of each word for multi-word
// names (e.g. "Bourrienne Paris X" -> "BPX"), or the first 3 letters for a
// single-word name (e.g. "nitto" -> "NIT"). Collisions between brands are
// resolved by the caller.
function brandInitials(name) {
  const words = (String(name || "")).split(/\s+/).filter(Boolean);
  if (words.length > 1) {
    return words
      .map((w) => (w.match(/[A-Za-z0-9]/) || [""])[0].toUpperCase())
      .join("");
  }
  return (words[0] || "").replace(/[^A-Za-z0-9]/g, "").slice(0, 3).toUpperCase();
}

function collectSizeColumns(ordersList) {
  const seen = new Set();
  (ordersList || []).forEach((o) => {
    Object.entries(o.sizes || {}).forEach(([k, v]) => {
      if (Number(v) > 0) seen.add(k);
    });
  });
  return sortSizeKeys(Array.from(seen));
}

function computeOrderTotals(form) {
  const totalUnits = Object.values(form.sizes || {}).reduce((a, b) => a + (Number(b) || 0), 0);
  const wsp = Number(form.wsp) || 0;
  const afipcMul = 1 + (Number(form.afipcPct) || 0) / 100;
  const wsplb = wsp * afipcMul;
  const rate = form.currency === "JPY" ? 1 : (Number(form.exrate) || 0);
  const costPerUnitJPY = wsplb * rate;
  const costPct = Number(form.costPct) || 0;
  const rp = costPct > 0 ? Math.round(costPerUnitJPY / (costPct / 100) / 100) * 100 : 0;
  const totalWSP = totalUnits * wsp;
  const totalWSPLB = totalUnits * wsplb;
  const erp = rp * totalUnits;
  const markup = wsp && rate ? rp / wsp / rate : null;
  return { totalUnits, wsplb, totalWSP, totalWSPLB, rp, erp, markup };
}

// iPhones save photos as HEIC/HEIF by default. Browsers' <img>/canvas can't
// decode that format at all (Chrome, Firefox, Edge - even Safari's support is
// inconsistent), so a HEIC upload used to fail decoding silently and leave
// the order with no photo. Detect it by MIME type or, since some mobile
// browsers hand over HEIC files with a blank `file.type`, by extension too.
function isHeicFile(file) {
  const type = (file.type || "").toLowerCase();
  if (type === "image/heic" || type === "image/heif") return true;
  if (!type) return /\.hei[cf]$/i.test(file.name || "");
  return false;
}

// A real JPEG of any useful size is well over 1KB as a data URL. When a canvas
// can't be allocated (iOS Safari caps total canvas memory, and a session with
// many photo uploads hits it), toDataURL() silently returns "data:," instead of
// throwing - which used to get saved as the order's photo and render as a
// broken image. Anything that fails this check is treated as a failed upload.
const MIN_IMAGE_DATAURL_LENGTH = 1000;
function isUsableImageDataUrl(v) {
  return typeof v === "string" && v.startsWith("data:image/") && v.length >= MIN_IMAGE_DATAURL_LENGTH;
}

// Downscales an uploaded image before storing it (persistent storage has a
// 5MB-per-key ceiling, and raw camera photos as base64 blow past that fast).
// Retries once at a smaller size if the first attempt yields an unusable result.
async function resizeImageFile(file, maxDim = 1200, quality = 0.85) {
  try {
    const out = await resizeImageFileOnce(file, maxDim, quality);
    if (isUsableImageDataUrl(out)) return out;
  } catch (err) { /* fall through to the smaller retry */ }
  const retry = await resizeImageFileOnce(file, 800, 0.8);
  if (!isUsableImageDataUrl(retry)) throw new Error("image could not be processed");
  return retry;
}

async function resizeImageFileOnce(file, maxDim, quality) {
  if (isHeicFile(file)) {
    const heic2any = (await import("heic2any")).default;
    const converted = await heic2any({ blob: file, toType: "image/jpeg", quality });
    file = Array.isArray(converted) ? converted[0] : converted;
  }
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error("read failed"));
    reader.onload = () => {
      const img = new Image();
      img.onerror = () => reject(new Error("decode failed"));
      img.onload = () => {
        let { width, height } = img;
        if (!width || !height) { reject(new Error("image has no size")); return; }
        if (width > height && width > maxDim) { height = Math.round(height * (maxDim / width)); width = maxDim; }
        else if (height > maxDim) { width = Math.round(width * (maxDim / height)); height = maxDim; }
        const canvas = document.createElement("canvas");
        try {
          canvas.width = width;
          canvas.height = height;
          const ctx = canvas.getContext("2d");
          if (!ctx) throw new Error("canvas unavailable");
          ctx.drawImage(img, 0, 0, width, height);
          resolve(canvas.toDataURL("image/jpeg", quality));
        } catch (err) {
          reject(err);
        } finally {
          // Free the canvas's backing memory right away instead of waiting for
          // GC - on iOS, leftover canvases from earlier uploads are what push
          // later ones over the memory cap.
          canvas.width = 0;
          canvas.height = 0;
        }
      };
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  });
}

// Imported from the original "By Brand" Excel sheet (brand, currency, active).
const SEED_BRANDS = [{"id": "32paradis", "name": "32PARADIS", "currency": "EUR", "active": false}, {"id": "archivio-jm-rivot", "name": "ARCHIVIO JM Rivot", "currency": "EUR", "active": false}, {"id": "bourrienne-paris-x", "name": "BOURRIENNE PARIS X", "currency": "EUR", "active": true}, {"id": "gs-studio", "name": "GS studio", "currency": "EUR", "active": true}, {"id": "ematyte", "name": "EMATYTE", "currency": "EUR", "active": true}, {"id": "faliero-sarti", "name": "Faliero Sarti", "currency": "EUR", "active": false}, {"id": "geoffrey-b-small", "name": "Geoffrey B Small Ⅱ", "currency": "EUR", "active": true}, {"id": "geoffrey-b-small-mens", "name": "Geoffrey B Small Mens", "currency": "EUR", "active": true}, {"id": "geoffrey-b-small-personal", "name": "Geoffrey B Small Personal", "currency": "EUR", "active": true}, {"id": "guidi", "name": "Guidi", "currency": "EUR", "active": true}, {"id": "horisaki", "name": "Horisaki", "currency": "EUR", "active": true}, {"id": "liwan", "name": "LIWAN", "currency": "EUR", "active": true}, {"id": "liwan-towell", "name": "LIWAN  TOWELL", "currency": "EUR", "active": true}, {"id": "geoffrey-b-small-2", "name": "Geoffrey B. Small", "currency": "EUR", "active": true}, {"id": "m-a", "name": "m.a+", "currency": "EUR", "active": true}, {"id": "ma-men-s", "name": "Ma+ Men's", "currency": "EUR", "active": true}, {"id": "ma-personal", "name": "Ma＋personal", "currency": "EUR", "active": true}, {"id": "maria-apron", "name": "Maria Apron", "currency": "EUR", "active": true}, {"id": "maria-turri", "name": "MARIA TURRI", "currency": "EUR", "active": true}, {"id": "maria-turri-2", "name": "MARIA TURRI Ⅱ", "currency": "EUR", "active": true}, {"id": "mirror-in-the-sky", "name": "Mirror in The Sky", "currency": "EUR", "active": true}, {"id": "nanna-pause", "name": "Nanna Pause", "currency": "EUR", "active": true}, {"id": "nitto", "name": "nitto", "currency": "EUR", "active": true}, {"id": "nosapluna", "name": "NOSAPLUNA", "currency": "EUR", "active": true}, {"id": "scha", "name": "scha", "currency": "EUR", "active": true}, {"id": "shoto", "name": "SHOTO", "currency": "EUR", "active": true}, {"id": "stouls", "name": "STOULS", "currency": "EUR", "active": true}, {"id": "boboutic", "name": "Boboutic", "currency": "EUR", "active": true}, {"id": "aehrr", "name": "AEHRR", "currency": "JPY", "active": true}, {"id": "bresciani", "name": "Bresciani", "currency": "JPY", "active": true}, {"id": "corgi", "name": "Corgi", "currency": "JPY", "active": true}, {"id": "kristensen", "name": "Kristensen", "currency": "JPY", "active": true}, {"id": "kristensen-high-summer", "name": "Kristensen High Summer", "currency": "JPY", "active": true}, {"id": "maison-fabre", "name": "Maison Fabre", "currency": "JPY", "active": true}, {"id": "private0204", "name": "Private0204", "currency": "JPY", "active": true}, {"id": "silvana-manetti", "name": "Silvana Manetti", "currency": "JPY", "active": true}, {"id": "stonesstone-zoo", "name": "stonesstone zoo", "currency": "JPY", "active": true}, {"id": "rose-carmine", "name": "Rose Carmine", "currency": "EUR", "active": true}, {"id": "tagliovivo", "name": "tagliovivo", "currency": "JPY", "active": true}, {"id": "the-row", "name": "THE ROW Ⅰ", "currency": "JPY", "active": true}, {"id": "the-row-2", "name": "THE ROW Ⅱ", "currency": "JPY", "active": true}, {"id": "oluhi", "name": "oluhi", "currency": "PLN", "active": true}, {"id": "isabella-stefanelli", "name": "isabella stefanelli", "currency": "GBP", "active": true}, {"id": "mariko-tsuchiyama", "name": "Mariko Tsuchiyama", "currency": "GBP", "active": true}, {"id": "atelier-inscere", "name": "Atelier Inscere", "currency": "EUR", "active": true}, {"id": "maria-la-rosa", "name": "Maria La Rosa", "currency": "EUR", "active": true}, {"id": "rosie-sugden", "name": "Rosie Sugden", "currency": "EUR", "active": true}];

// One-time seed for the "Default IPC %" brand field, keyed by lowercased
// brand name (averages worked out from past actuals). Brands not listed here
// fall back to "N/A" for JPY (no import cost concept) or blank for everything
// else, awaiting manual entry. A few JPY brands (Bresciani, Maria La Rosa,
// ematyte) are deliberately left blank rather than "N/A" - see below.
const DEFAULT_IPC_PCT_SEED = {
  "scha": "65.3",
  "shoto": "36.5",
  "geoffrey b. small": "25.0",
  "maria turri": "20.9",
  "bourrienne paris x": "20.1",
  "m.a+": "18.0",
  "stouls": "17.2",
  "atelier inscere": "16.6",
  "nanna pause": "16.1",
  "archivio jm rivot": "15.5",
  "isabella stefanelli": "13.9",
  "nitto": "12.7",
  "mariko tsuchiyama": "11.8",
  "mirror in the sky": "4.0",
  "nosapluna": "0.0",
  "bresciani": "",
  "maria la rosa": "",
  "ematyte": "",
};

// Applies the one-time Default IPC % seed to any brand that doesn't already
// have the field set. Once a brand has a value (including an intentionally
// blank ""), it's left alone on future runs.
function seedDefaultIpcPct(brands) {
  let changed = false;
  const next = brands.map((b) => {
    if (typeof b.defaultIpcPct !== "undefined") return b;
    changed = true;
    const key = (b.name || "").trim().toLowerCase();
    if (Object.prototype.hasOwnProperty.call(DEFAULT_IPC_PCT_SEED, key)) {
      return { ...b, defaultIpcPct: DEFAULT_IPC_PCT_SEED[key] };
    }
    return { ...b, defaultIpcPct: b.currency === "JPY" ? "N/A" : "" };
  });
  return { brands: next, changed };
}

// Parses a brand's Default IPC % field (free text - can hold "N/A" or be
// blank) into a usable number, or null when it isn't one.
function parseDefaultIpcPct(value) {
  if (value === undefined || value === null) return null;
  const trimmed = String(value).trim();
  if (trimmed === "" || trimmed.toUpperCase() === "N/A") return null;
  const n = Number(trimmed);
  return Number.isFinite(n) ? n : null;
}

// Imported historical Plan/Actual figures, keyed as `${brandId}|${seasonId}|plan|actual`.
const RAW_SEED_ENTRIES = {"32paradis|2021-FW|plan": {"local": 13800, "rate": 130.0}, "archivio-jm-rivot|2026-SS|plan": {"local": 6464.6465, "rate": 165.0}, "archivio-jm-rivot|2026-SS|actual": {"local": 5560, "rate": 0.0}, "archivio-jm-rivot|2025-SS|plan": {"local": 6464.6465, "rate": 165.0}, "archivio-jm-rivot|2025-SS|actual": {"local": 6410, "rate": 165.0}, "archivio-jm-rivot|2025-FW|plan": {"local": 6545.4545, "rate": 165.0}, "archivio-jm-rivot|2025-FW|actual": {"local": 3080, "rate": 165.0}, "archivio-jm-rivot|2024-FW|plan": {"local": 5729.8276, "rate": 163.0}, "archivio-jm-rivot|2024-FW|actual": {"local": 5830, "rate": 163.0}, "archivio-jm-rivot|2021-FW|plan": {"local": 2725, "rate": 130.0}, "bourrienne-paris-x|2026-SS|actual": {"local": 3919, "rate": 182.0}, "bourrienne-paris-x|2026-FW|plan": {"local": 3088, "rate": 188.0}, "bourrienne-paris-x|2026-FW|actual": {"local": 3088, "rate": 189.0}, "gs-studio|2026-FW|plan": {"local": 470, "rate": 189.0}, "gs-studio|2026-FW|actual": {"local": 2045, "rate": 189.0}, "ematyte|2026-SS|plan": {"local": 3232.3232, "rate": 165.0}, "ematyte|2026-FW|plan": {"local": 3054.5455, "rate": 165.0}, "ematyte|2025-SS|plan": {"local": 3232.3232, "rate": 165.0}, "ematyte|2025-SS|actual": {"local": 3060, "rate": 165.0}, "ematyte|2025-FW|plan": {"local": 4363.6364, "rate": 165.0}, "ematyte|2025-FW|actual": {"local": 5820, "rate": 165.0}, "ematyte|2024-SS|actual": {"local": 6150, "rate": 163.0}, "ematyte|2024-FW|plan": {"local": 5544.9945, "rate": 163.0}, "ematyte|2024-FW|actual": {"local": 3840, "rate": 163.0}, "ematyte|2023-SS|actual": {"local": 900, "rate": 146.5}, "ematyte|2023-FW|plan": {"local": 5603, "rate": 158.500089}, "ematyte|2021-SS|actual": {"local": 2780, "rate": 130.0}, "ematyte|2021-FW|plan": {"local": 3000, "rate": 130.0}, "faliero-sarti|2024-FW|plan": {"local": 6469.1602, "rate": 163.0}, "faliero-sarti|2024-FW|actual": {"local": 650000, "rate": 1.0}, "faliero-sarti|2023-SS|actual": {"local": 13789, "rate": 146.500036}, "faliero-sarti|2023-FW|plan": {"local": 6777, "rate": 158.500074}, "faliero-sarti|2022-FW|plan": {"local": 4979, "rate": 144.5}, "faliero-sarti|2021-FW|plan": {"local": 4576, "rate": 130.0}, "geoffrey-b-small|2023-SS|actual": {"local": 7993, "rate": 146.500063}, "geoffrey-b-small-mens|2022-FW|plan": {"local": 13504, "rate": 144.5}, "geoffrey-b-small-personal|2023-SS|actual": {"local": 3690, "rate": 146.5}, "geoffrey-b-small-personal|2021-FW|plan": {"local": 1134, "rate": 130.0}, "guidi|2021-SS|actual": {"local": 14200, "rate": 130.0}, "horisaki|2025-FW|plan": {"local": 2181.8182, "rate": 165.0}, "horisaki|2024-FW|actual": {"local": 2640, "rate": 163.0}, "liwan|2021-SS|actual": {"local": 2160, "rate": 130.0}, "liwan-towell|2023-SS|actual": {"local": 23945, "rate": 146.500021}, "liwan-towell|2023-FW|plan": {"local": 25945, "rate": 158.500019}, "liwan-towell|2021-SS|actual": {"local": 180, "rate": 130.0}, "geoffrey-b-small-2|2026-SS|plan": {"local": 22564.1026, "rate": 182.0}, "geoffrey-b-small-2|2026-SS|actual": {"local": 15088.125, "rate": 182.0}, "geoffrey-b-small-2|2026-FW|plan": {"local": 29333.3333, "rate": 189.0}, "geoffrey-b-small-2|2026-FW|actual": {"local": 44140, "rate": 189.0}, "geoffrey-b-small-2|2025-SS|plan": {"local": 35555.5556, "rate": 165.0}, "geoffrey-b-small-2|2025-SS|actual": {"local": 35690, "rate": 165.0}, "geoffrey-b-small-2|2025-FW|plan": {"local": 48000, "rate": 165.0}, "geoffrey-b-small-2|2025-FW|actual": {"local": 48000, "rate": 165.0}, "geoffrey-b-small-2|2024-SS|actual": {"local": 20778.125, "rate": 163.0}, "geoffrey-b-small-2|2024-FW|plan": {"local": 27724.9724, "rate": 163.0}, "geoffrey-b-small-2|2024-FW|actual": {"local": 41850.5, "rate": 163.0}, "geoffrey-b-small-2|2023-SS|actual": {"local": 17422, "rate": 146.5}, "geoffrey-b-small-2|2022-FW|plan": {"local": 18251, "rate": 144.5}, "geoffrey-b-small-2|2021-SS|actual": {"local": 38048, "rate": 130.0}, "m-a|2026-SS|plan": {"local": 29090.9091, "rate": 165.0}, "m-a|2026-SS|actual": {"local": 16640, "rate": 182.0}, "m-a|2026-FW|plan": {"local": 4285.7143, "rate": 189.0}, "m-a|2026-FW|actual": {"local": 3900, "rate": 189.0}, "m-a|2025-SS|plan": {"local": 29090.9091, "rate": 165.0}, "m-a|2025-SS|actual": {"local": 27195, "rate": 165.0}, "m-a|2025-FW|plan": {"local": 17706.6667, "rate": 165.0}, "m-a|2025-FW|actual": {"local": 16295, "rate": 165.0}, "m-a|2024-SS|actual": {"local": 32855, "rate": 163.0}, "m-a|2024-FW|plan": {"local": 33269.9668, "rate": 163.0}, "m-a|2024-FW|actual": {"local": 27545, "rate": 163.0}, "m-a|2023-SS|actual": {"local": 21685, "rate": 146.500023}, "m-a|2023-FW|plan": {"local": 9075, "rate": 158.500055}, "m-a|2022-SS|actual": {"local": 69185, "rate": 136.9}, "m-a|2022-FW|plan": {"local": 16980, "rate": 144.5}, "m-a|2021-SS|actual": {"local": 42095, "rate": 130.0}, "m-a|2021-FW|plan": {"local": 90885, "rate": 130.0}, "ma-men-s|2022-FW|plan": {"local": 31900, "rate": 144.5}, "ma-personal|2022-SS|actual": {"local": 2435, "rate": 136.9}, "ma-personal|2021-SS|actual": {"local": 1760, "rate": 130.0}, "ma-personal|2021-FW|plan": {"local": 6095, "rate": 130.0}, "maria-apron|2026-SS|plan": {"local": 2386.3636, "rate": 165.0}, "maria-apron|2026-FW|plan": {"local": 1527.2727, "rate": 165.0}, "maria-apron|2025-SS|plan": {"local": 2386.3636, "rate": 165.0}, "maria-apron|2025-FW|plan": {"local": 2181.8182, "rate": 165.0}, "maria-apron|2024-FW|plan": {"local": 3696.663, "rate": 163.0}, "maria-turri|2026-SS|plan": {"local": 4246.5616, "rate": 165.0}, "maria-turri|2026-SS|actual": {"local": 5000, "rate": 182.0}, "maria-turri|2026-FW|plan": {"local": 4285.7143, "rate": 189.0}, "maria-turri|2026-FW|actual": {"local": 3650, "rate": 189.0}, "maria-turri|2025-SS|plan": {"local": 4246.5616, "rate": 165.0}, "maria-turri|2025-SS|actual": {"local": 4890, "rate": 165.0}, "maria-turri|2025-FW|plan": {"local": 10909.0909, "rate": 165.0}, "maria-turri|2025-FW|actual": {"local": 3160, "rate": 165.0}, "maria-turri|2024-SS|actual": {"local": 4030, "rate": 163.0}, "maria-turri|2024-FW|plan": {"local": 5544.9945, "rate": 163.0}, "maria-turri|2024-FW|actual": {"local": 8940, "rate": 163.0}, "maria-turri|2022-SS|actual": {"local": 9056, "rate": 136.9}, "maria-turri|2022-FW|plan": {"local": 2110, "rate": 144.5}, "maria-turri|2021-SS|actual": {"local": 5270, "rate": 130.0}, "maria-turri|2021-FW|plan": {"local": 16695, "rate": 130.0}, "maria-turri-2|2024-SS|actual": {"local": 2180, "rate": 163.0}, "maria-turri-2|2021-SS|actual": {"local": 4980, "rate": 130.0}, "mirror-in-the-sky|2026-FW|plan": {"local": 4285.7143, "rate": 189.0}, "mirror-in-the-sky|2026-FW|actual": {"local": 4406, "rate": 189.0}, "mirror-in-the-sky|2025-FW|actual": {"local": 3376, "rate": 165.0}, "nanna-pause|2026-FW|plan": {"local": 7142.8571, "rate": 189.0}, "nanna-pause|2026-FW|actual": {"local": 6893, "rate": 189.0}, "nanna-pause|2025-FW|actual": {"local": 5320, "rate": 165.0}, "nitto|2026-SS|plan": {"local": 6086.7692, "rate": 209.3}, "nitto|2026-SS|actual": {"local": 6260, "rate": 182.0}, "nitto|2026-FW|plan": {"local": 7142.8571, "rate": 189.0}, "nitto|2026-FW|actual": {"local": 6203, "rate": 189.0}, "nitto|2025-SS|plan": {"local": 6464.6465, "rate": 165.0}, "nitto|2025-SS|actual": {"local": 7947, "rate": 165.0}, "nitto|2025-FW|plan": {"local": 21818.1818, "rate": 165.0}, "nitto|2025-FW|actual": {"local": 14909, "rate": 165.0}, "nitto|2024-SS|actual": {"local": 2208, "rate": 163.0}, "nitto|2024-FW|plan": {"local": 3696.663, "rate": 163.0}, "nitto|2024-FW|actual": {"local": 6994, "rate": 163.0}, "nosapluna|2026-SS|plan": {"local": 4400.8081, "rate": 165.0}, "nosapluna|2025-SS|plan": {"local": 4400.8081, "rate": 165.0}, "nosapluna|2024-SS|actual": {"local": 3890, "rate": 163.0}, "nosapluna|2024-FW|plan": {"local": 3696.663, "rate": 163.0}, "nosapluna|2024-FW|actual": {"local": 3020, "rate": 163.0}, "scha|2026-SS|plan": {"local": 1431.8182, "rate": 165.0}, "scha|2025-SS|plan": {"local": 1431.8182, "rate": 165.0}, "scha|2025-SS|actual": {"local": 1260, "rate": 165.0}, "scha|2024-SS|actual": {"local": 1350, "rate": 163.0}, "shoto|2026-SS|plan": {"local": 500000.04, "rate": 1.0}, "shoto|2025-SS|plan": {"local": 500000.04, "rate": 1.0}, "shoto|2025-SS|actual": {"local": 1464, "rate": 165.0}, "shoto|2024-SS|actual": {"local": 766500, "rate": 1.0}, "stouls|2026-SS|plan": {"local": 6464.6465, "rate": 165.0}, "stouls|2025-SS|plan": {"local": 6464.6465, "rate": 165.0}, "stouls|2025-SS|actual": {"local": 6132, "rate": 165.0}, "stouls|2025-FW|actual": {"local": 3984, "rate": 165.0}, "stouls|2024-SS|actual": {"local": 5647, "rate": 163.0}, "stouls|2024-FW|plan": {"local": 5544.9945, "rate": 163.0}, "stouls|2024-FW|actual": {"local": 6912, "rate": 163.0}, "stouls|2022-SS|actual": {"local": 5785, "rate": 136.9}, "stouls|2022-FW|plan": {"local": 5695, "rate": 144.5}, "stouls|2021-FW|plan": {"local": 14510, "rate": 130.0}, "boboutic|2026-FW|plan": {"local": 9818.1818, "rate": 165.0}, "boboutic|2026-FW|actual": {"local": 5280, "rate": 189.0}, "boboutic|2025-SS|plan": {"local": 6464.6465, "rate": 165.0}, "boboutic|2025-SS|actual": {"local": 6132, "rate": 165.0}, "boboutic|2025-FW|actual": {"local": 3984, "rate": 165.0}, "boboutic|2024-SS|actual": {"local": 5647, "rate": 163.0}, "boboutic|2024-FW|plan": {"local": 5544.9945, "rate": 163.0}, "boboutic|2024-FW|actual": {"local": 6912, "rate": 163.0}, "boboutic|2022-SS|actual": {"local": 5785, "rate": 136.9}, "boboutic|2022-FW|plan": {"local": 5695, "rate": 144.5}, "boboutic|2021-FW|plan": {"local": 14510, "rate": 130.0}, "aehrr|2026-SS|actual": {"local": 1231500, "rate": 1}, "aehrr|2026-FW|plan": {"local": 810000, "rate": 1}, "aehrr|2026-FW|actual": {"local": 1125905, "rate": 1}, "aehrr|2025-SS|actual": {"local": 324500, "rate": 1}, "aehrr|2025-FW|plan": {"local": 6545.454545454545, "rate": 1}, "aehrr|2025-FW|actual": {"local": 399300.00000000006, "rate": 1}, "bresciani|2026-SS|plan": {"local": 213333.3333333333, "rate": 1}, "bresciani|2026-SS|actual": {"local": 126720, "rate": 1}, "bresciani|2026-FW|plan": {"local": 270000, "rate": 1}, "bresciani|2026-FW|actual": {"local": 231120, "rate": 1}, "bresciani|2025-SS|plan": {"local": 213333.3333333333, "rate": 1}, "bresciani|2025-SS|actual": {"local": 228240, "rate": 1}, "bresciani|2025-FW|actual": {"local": 276840, "rate": 1}, "bresciani|2024-SS|actual": {"local": 200000, "rate": 1}, "bresciani|2024-FW|actual": {"local": 150000, "rate": 1}, "bresciani|2021-SS|actual": {"local": 266400, "rate": 1}, "bresciani|2021-FW|plan": {"local": 517750, "rate": 1}, "corgi|2025-FW|plan": {"local": 216000, "rate": 1}, "corgi|2024-FW|actual": {"local": 210895, "rate": 1}, "corgi|2021-SS|actual": {"local": 266400, "rate": 1}, "corgi|2021-FW|plan": {"local": 517750, "rate": 1}, "kristensen|2026-SS|plan": {"local": 5120000, "rate": 1}, "kristensen|2026-SS|actual": {"local": 5365800, "rate": 1}, "kristensen|2026-FW|plan": {"local": 1890000.0000000002, "rate": 1}, "kristensen|2026-FW|actual": {"local": 1903000, "rate": 1}, "kristensen|2025-SS|plan": {"local": 5120000, "rate": 1}, "kristensen|2025-SS|actual": {"local": 5135900, "rate": 1}, "kristensen|2025-FW|plan": {"local": 3600000, "rate": 1}, "kristensen|2025-FW|actual": {"local": 3619000, "rate": 1}, "kristensen|2024-SS|actual": {"local": 6564250, "rate": 1}, "kristensen|2024-FW|actual": {"local": 3615750, "rate": 1}, "kristensen|2023-SS|actual": {"local": 1756000, "rate": 1}, "kristensen|2023-FW|plan": {"local": 6146500, "rate": 1}, "kristensen|2022-SS|actual": {"local": 3296000, "rate": 1}, "kristensen|2022-FW|plan": {"local": 1972000, "rate": 1}, "kristensen|2021-SS|actual": {"local": 1837450, "rate": 1}, "kristensen|2021-FW|plan": {"local": 6816500, "rate": 1}, "kristensen-high-summer|2026-SS|plan": {"local": 3413333.3333333335, "rate": 1}, "kristensen-high-summer|2026-SS|actual": {"local": 2261050, "rate": 1}, "kristensen-high-summer|2025-SS|plan": {"local": 3413333.3333333335, "rate": 1}, "kristensen-high-summer|2025-SS|actual": {"local": 3402850, "rate": 1}, "kristensen-high-summer|2024-SS|actual": {"local": 1454750, "rate": 1}, "kristensen-high-summer|2023-SS|actual": {"local": 6418000, "rate": 1}, "kristensen-high-summer|2022-SS|actual": {"local": 1590000, "rate": 1}, "kristensen-high-summer|2021-SS|actual": {"local": 2967000, "rate": 1}, "maison-fabre|2021-SS|actual": {"local": 266400, "rate": 1}, "maison-fabre|2021-FW|plan": {"local": 517750, "rate": 1}, "private0204|2026-SS|plan": {"local": 2133333.3333333335, "rate": 1}, "private0204|2026-SS|actual": {"local": 574200, "rate": 1}, "private0204|2026-FW|plan": {"local": 1800000, "rate": 1}, "private0204|2026-FW|actual": {"local": 132000, "rate": 1}, "private0204|2025-SS|plan": {"local": 2133333.3333333335, "rate": 1}, "private0204|2025-SS|actual": {"local": 2170850, "rate": 1}, "private0204|2025-FW|plan": {"local": 1800000, "rate": 1}, "private0204|2025-FW|actual": {"local": 1606000, "rate": 1}, "private0204|2024-SS|actual": {"local": 2012450, "rate": 1}, "private0204|2024-FW|actual": {"local": 1871100, "rate": 1}, "private0204|2023-SS|actual": {"local": 2036000, "rate": 1}, "private0204|2023-FW|plan": {"local": 2024500, "rate": 1}, "private0204|2022-SS|actual": {"local": 3127000, "rate": 1}, "private0204|2022-FW|plan": {"local": 1183000, "rate": 1}, "private0204|2021-SS|actual": {"local": 1928500, "rate": 1}, "private0204|2021-FW|plan": {"local": 2397500, "rate": 1}, "silvana-manetti|2024-FW|plan": {"local": 1848.331490797546, "rate": 1}, "silvana-manetti|2024-FW|actual": {"local": 170400, "rate": 1}, "stonesstone-zoo|2023-SS|actual": {"local": 2370000, "rate": 1}, "stonesstone-zoo|2023-FW|plan": {"local": 347400, "rate": 1}, "stonesstone-zoo|2022-FW|plan": {"local": 1359600, "rate": 1}, "rose-carmine|2023-FW|plan": {"local": 6024, "rate": 158.5}, "rose-carmine|2022-FW|plan": {"local": 2150, "rate": 144.5}, "tagliovivo|2026-SS|plan": {"local": 533333.3333333334, "rate": 1}, "tagliovivo|2026-SS|actual": {"local": 1202300, "rate": 1}, "tagliovivo|2026-FW|plan": {"local": 540000, "rate": 1}, "tagliovivo|2026-FW|actual": {"local": 1885150, "rate": 1}, "tagliovivo|2025-SS|plan": {"local": 533333.3333333334, "rate": 1}, "tagliovivo|2025-SS|actual": {"local": 900900, "rate": 1}, "tagliovivo|2025-FW|plan": {"local": 1080000, "rate": 1}, "tagliovivo|2025-FW|actual": {"local": 583000, "rate": 1}, "tagliovivo|2024-SS|actual": {"local": 1009800, "rate": 1}, "tagliovivo|2024-FW|actual": {"local": 353100.00000000006, "rate": 1}, "tagliovivo|2023-FW|plan": {"local": 2528400, "rate": 1}, "tagliovivo|2021-SS|actual": {"local": 275000, "rate": 1}, "the-row|2026-SS|plan": {"local": 2560000, "rate": 1}, "the-row|2026-SS|actual": {"local": 5537000, "rate": 1}, "the-row|2026-FW|plan": {"local": 2700000, "rate": 1}, "the-row|2026-FW|actual": {"local": 3167500, "rate": 1}, "the-row|2025-SS|plan": {"local": 2560000, "rate": 1}, "the-row|2025-SS|actual": {"local": 2326500, "rate": 1}, "the-row|2025-FW|plan": {"local": 5435100, "rate": 1}, "the-row|2025-FW|actual": {"local": 5435100, "rate": 1}, "the-row|2024-SS|actual": {"local": 3173500, "rate": 1}, "the-row|2024-FW|plan": {"local": 4142572.9537500003, "rate": 1}, "the-row|2024-FW|actual": {"local": 4741500, "rate": 1}, "the-row|2023-SS|actual": {"local": 1941000, "rate": 1}, "the-row|2023-FW|plan": {"local": 3973000, "rate": 1}, "the-row|2022-SS|actual": {"local": 3529000, "rate": 1}, "the-row|2022-FW|plan": {"local": 1656500, "rate": 1}, "the-row|2021-SS|actual": {"local": 857000, "rate": 1}, "the-row|2021-FW|plan": {"local": 920000, "rate": 1}, "the-row-2|2026-SS|plan": {"local": 1706666.6666666667, "rate": 1}, "the-row-2|2026-SS|actual": {"local": 2275500, "rate": 1}, "the-row-2|2026-FW|plan": {"local": 1890000.0000000002, "rate": 1}, "the-row-2|2026-FW|actual": {"local": 1488500, "rate": 1}, "the-row-2|2025-SS|plan": {"local": 1706666.6666666667, "rate": 1}, "the-row-2|2025-SS|actual": {"local": 3861550, "rate": 1}, "the-row-2|2025-FW|actual": {"local": 2760500, "rate": 1}, "the-row-2|2024-SS|actual": {"local": 3180500, "rate": 1}, "the-row-2|2024-FW|plan": {"local": 2108946.231, "rate": 1}, "the-row-2|2024-FW|actual": {"local": 2314500, "rate": 1}, "the-row-2|2023-SS|actual": {"local": 1315000, "rate": 1}, "the-row-2|2023-FW|plan": {"local": 4114000, "rate": 1}, "the-row-2|2022-SS|actual": {"local": 1393500, "rate": 1}, "the-row-2|2022-FW|plan": {"local": 1493000, "rate": 1}, "the-row-2|2021-FW|plan": {"local": 4185000, "rate": 1}, "oluhi|2026-SS|plan": {"local": 17073.1707, "rate": 41.0}, "oluhi|2025-SS|plan": {"local": 17073.1707, "rate": 41.0}, "oluhi|2025-FW|plan": {"local": 4363.6364, "rate": 165.0}, "oluhi|2024-FW|plan": {"local": 3696.663, "rate": 163.0}, "isabella-stefanelli|2026-SS|plan": {"local": 10512.8197, "rate": 195.0}, "isabella-stefanelli|2026-SS|actual": {"local": 7250, "rate": 195.0}, "isabella-stefanelli|2026-FW|plan": {"local": 14727.2727, "rate": 220.0}, "isabella-stefanelli|2026-FW|actual": {"local": 5330, "rate": 220.0}, "isabella-stefanelli|2025-SS|plan": {"local": 10512.8197, "rate": 195.0}, "isabella-stefanelli|2025-SS|actual": {"local": 13369, "rate": 195.0}, "isabella-stefanelli|2025-FW|plan": {"local": 17052.6316, "rate": 190.0}, "isabella-stefanelli|2025-FW|actual": {"local": 13714, "rate": 190.0}, "isabella-stefanelli|2024-SS|actual": {"local": 15189, "rate": 181.94}, "isabella-stefanelli|2024-FW|actual": {"local": 9726, "rate": 190.0}, "isabella-stefanelli|2023-SS|actual": {"local": 12764, "rate": 161.899013}, "isabella-stefanelli|2022-SS|actual": {"local": 16568, "rate": 161.899}, "isabella-stefanelli|2022-FW|plan": {"local": 16684, "rate": 161.899}, "isabella-stefanelli|2021-SS|actual": {"local": 22340, "rate": 150.9644}, "isabella-stefanelli|2021-FW|plan": {"local": 25564, "rate": 150.9644}, "mariko-tsuchiyama|2023-SS|actual": {"local": 3700, "rate": 161.898919}, "mariko-tsuchiyama|2023-FW|plan": {"local": 6000, "rate": 181.94}, "mariko-tsuchiyama|2022-FW|plan": {"local": 1740, "rate": 161.899}, "mariko-tsuchiyama|2021-SS|actual": {"local": 2577, "rate": 150.9644}, "mariko-tsuchiyama|2021-FW|plan": {"local": 3525, "rate": 150.9644}, "atelier-inscere|2025-FW|actual": {"local": 1980, "rate": 165.0}, "rosie-sugden|2025-FW|actual": {"local": 1710, "rate": 190.0}};

function roundTo(n, d) {
  const f = Math.pow(10, d);
  return Math.round(n * f) / f;
}

const SEED_ENTRIES = Object.fromEntries(
  Object.entries(RAW_SEED_ENTRIES).map(([k, v]) => [k, { ...v, local: roundTo(v.local, 0) }])
);

function seedSeasons() {
  const years = [2021, 2022, 2023, 2024, 2025, 2026];
  const list = [];
  years.forEach((y) => {
    ["SS", "FW"].forEach((t) => {
      list.push({ id: `${y}-${t}`, year: y, type: t, label: `${y} ${t}` });
    });
  });
  return list;
}

function seasonOrderValue(s) {
  return Number(s.year) * 2 + (s.type === "SS" ? 0 : 1);
}

function sortSeasons(list) {
  return [...list].sort((a, b) => seasonOrderValue(a) - seasonOrderValue(b));
}

// Shared by both the Orders list and the PDF/print export, so the two never
// drift apart again. NFKC folds full-width alphanumerics/punctuation to
// their half-width equivalents (e.g. "ＥＶ１２" -> "EV12") in addition to
// the usual case/whitespace normalization, so notation differences in the
// model# don't split what's really the same style into separate spots.
function normalizeForSort(str) {
  return (str || "").trim().normalize("NFKC").toLowerCase();
}

// Brand -> Model# -> Color, so same-model color variants always land next
// to each other regardless of registration order.
function compareOrdersForDisplay(a, b, brandMap) {
  const brandA = brandMap[a.brandId]?.name || "";
  const brandB = brandMap[b.brandId]?.name || "";
  if (brandA !== brandB) return brandA.localeCompare(brandB);
  const modelA = normalizeForSort(a.model);
  const modelB = normalizeForSort(b.model);
  if (modelA !== modelB) return modelA.localeCompare(modelB);
  return normalizeForSort(a.color).localeCompare(normalizeForSort(b.color));
}

// For brand-picker dropdowns: like normalizeForSort, but periods and
// whitespace are stripped entirely (not just trimmed/collapsed) - so
// notation variants of what's really the same brand name (e.g.
// "Geoffrey B Small" vs "Geoffrey B. Small") sort next to each other
// instead of being split apart by punctuation the user never asked to be
// sorted on. This only ever feeds a comparator, never what's displayed -
// the brand's own `name` is still shown as-is in every option.
function normalizeBrandForSort(name) {
  return (name || "").normalize("NFKC").toLowerCase().replace(/[.\s]+/g, "");
}
function compareBrandsForDisplay(a, b) {
  return normalizeBrandForSort(a.name).localeCompare(normalizeBrandForSort(b.name));
}

// Search key for the brand picker: more forgiving than the sort key - *every*
// non-letter/number character (periods, spaces, "+", apostrophes, full-width
// punctuation...) is dropped after NFKC folding and lowercasing, so typing
// "ma" finds "m.a+" and "Ma+ Men's", and "liwan" finds "LIWAN  TOWELL".
function normalizeBrandForSearch(text) {
  return (text || "").normalize("NFKC").toLowerCase().replace(/[^\p{L}\p{N}]+/gu, "");
}

// Turns free-text (a brand name, etc.) into something safe to use as a
// filename: any run of characters that isn't a letter or number (in any
// script - spaces, periods, +/&/,/', full-width symbols, filesystem-illegal
// characters, all of it) collapses to a single underscore, then leading/
// trailing underscores are trimmed. Only letters, digits, and underscores
// can survive, so the result is always filename-safe on every OS.
function sanitizeForFilename(str) {
  return (str || "").trim().replace(/[^\p{L}\p{N}]+/gu, "_").replace(/^_+|_+$/g, "");
}

function seedMasters() {
  return {
    currencies: DEFAULT_CURRENCIES,
    brands: SEED_BRANDS,
    seasons: seedSeasons(),
  };
}

const fmtJPY = (n) => {
  if (n === null || n === undefined || Number.isNaN(n)) return "—";
  const r = Math.round(n);
  return r.toLocaleString("ja-JP");
};
const fmtPct = (n, digits = 1) => {
  if (n === null || n === undefined || !Number.isFinite(n)) return "—";
  return `${(n * 100).toFixed(digits)}%`;
};
const fmtNum = (n, digits = 2) => {
  if (n === null || n === undefined || Number.isNaN(n)) return "";
  return Number(n).toString();
};

// Display-only season label formatting - e.g. "2026 SS" -> "2026 SPRING/SUMMER".
// Stored season ids/types/labels (Firebase, "26SS"-style keys, etc.) are
// untouched; this only affects what's rendered on screen.
const SEASON_TYPE_LABELS = { SS: "Spring/Summer", FW: "Fall/Winter" };
function formatSeasonLabel(season, { upper = false } = {}) {
  if (!season) return "";
  const typeLabel = SEASON_TYPE_LABELS[season.type] || season.type;
  return `${season.year} ${upper ? typeLabel.toUpperCase() : typeLabel}`;
}

function entryKey(brandId, seasonId, kind) {
  return `${brandId}|${seasonId}|${kind}`;
}

function computeJPY(local, rate, currencyCode) {
  const l = Number(local) || 0;
  if (currencyCode === "JPY") return l;
  const r = Number(rate) || 0;
  return l * r;
}

// Sums Total WSP (local currency) and derives a blended JPY rate from
// registered Orders for a given brand+season. Returns null if there are
// no orders for that combination, so manual Actual entries take over.
function rollupOrdersForBrandSeason(orders, brandId, seasonId) {
  const matches = (orders || []).filter((o) => o.brandId === brandId && o.seasonId === seasonId);
  if (matches.length === 0) return null;
  let local = 0;
  let jpy = 0;
  matches.forEach((o) => {
    const wsp = Number(o.totalWSP) || 0;
    const rate = o.currency === "JPY" ? 1 : (Number(o.exrate) || 0);
    local += wsp;
    jpy += wsp * rate;
  });
  const rate = local ? jpy / local : 0;
  return { local, rate, jpy, count: matches.length };
}

// The store-launch fiscal year runs February -> January.
// Builds the 12 ordered {key, label, monthNum, year} columns for a given fiscal year.
function fiscalMonthColumns(fiscalYear) {
  const cols = [];
  for (let i = 0; i < 12; i++) {
    const monthNum = ((1 + i) % 12) + 1; // 2,3,...,12,1
    const year = monthNum === 1 ? fiscalYear + 1 : fiscalYear;
    cols.push({ key: `${year}-${String(monthNum).padStart(2, "0")}`, label: MONTHS[monthNum - 1], monthNum, year });
  }
  return cols;
}

// Maps an order's LTS (ship month name) to a concrete year+month key, inferring
// the year from the order's season year (January ships are treated as the
// following calendar year, matching the Feb-start fiscal year convention).
function orderMonthKey(order, seasonsById) {
  if (!order.lts) return null;
  const monthNum = MONTHS.indexOf(order.lts) + 1;
  if (monthNum <= 0) return null;
  const season = seasonsById[order.seasonId];
  const seasonYear = season ? season.year : new Date().getFullYear();
  const year = monthNum === 1 ? seasonYear + 1 : seasonYear;
  return `${year}-${String(monthNum).padStart(2, "0")}`;
}

// Splits an order's money into the "Purchase Amount" (Total WSP, what's wired
// to the brand) and the "IPC Amount" (the AF/IPC markup portion on top of it),
// each in local currency and its JPY equivalent — for accounts-payable planning.
function computeOrderMoney(o) {
  const rate = o.currency === "JPY" ? 1 : (Number(o.exrate) || 0);
  const purchaseLocal = Number(o.totalWSP) || 0;
  const ipcLocal = (Number(o.totalWSPLB) || 0) - purchaseLocal;
  return {
    purchaseLocal,
    purchaseJPY: purchaseLocal * rate,
    ipcLocal,
    ipcJPY: ipcLocal * rate,
  };
}

/* ------------------------------------------------------------------ */
/* Small building blocks                                               */
/* ------------------------------------------------------------------ */

function EditableNumber({ value, onCommit, placeholder = "0", align = "right", width = 88, mono = true, round = null, thousands = false }) {
  const format = (v) => {
    if (v === undefined || v === null || v === "") return "";
    return thousands ? Number(v).toLocaleString("en-US", { maximumFractionDigits: 6 }) : String(v);
  };
  const [text, setText] = useState(format(value));
  useEffect(() => {
    setText(format(value));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [value]);
  return (
    <input
      className="bbp-input"
      style={{ width, textAlign: align, fontFamily: mono ? "var(--font-mono)" : "inherit" }}
      value={text}
      placeholder={placeholder}
      inputMode="decimal"
      onFocus={() => {
        if (thousands) setText(value === undefined || value === null || value === "" ? "" : String(value));
      }}
      onChange={(e) => setText(e.target.value)}
      onBlur={() => {
        if (text.trim() === "") { onCommit(""); return; }
        let n = Number(text.replace(/,/g, ""));
        if (Number.isNaN(n)) n = 0;
        if (round !== null) {
          const f = Math.pow(10, round);
          n = Math.round(n * f) / f;
        }
        onCommit(n);
      }}
      onKeyDown={(e) => { if (e.key === "Enter") e.target.blur(); }}
    />
  );
}

function Pill({ children, tone = "neutral" }) {
  return <span className={`bbp-pill bbp-pill--${tone}`}>{children}</span>;
}

function Modal({ modal, onClose }) {
  const [values, setValues] = useState({});

  useEffect(() => {
    if (modal && modal.fields) {
      const init = {};
      modal.fields.forEach((f) => { init[f.key] = f.defaultValue || ""; });
      setValues(init);
    } else {
      setValues({});
    }
  }, [modal]);

  if (!modal) return null;

  const handleConfirm = () => {
    if (modal.onConfirm) modal.onConfirm(values);
    onClose();
  };

  return (
    <div className="bbp-modal-overlay" onClick={onClose}>
      <div className="bbp-modal" onClick={(e) => e.stopPropagation()}>
        <div className="bbp-modal-title">{modal.title}</div>
        {modal.message && <div className="bbp-modal-message">{modal.message}</div>}
        {modal.fields && modal.fields.map((f, i) => (
          <div key={f.key} className="bbp-modal-field">
            <label>{f.label}</label>
            <input
              autoFocus={i === 0}
              value={values[f.key] || ""}
              placeholder={f.placeholder}
              onChange={(e) => setValues((v) => ({ ...v, [f.key]: e.target.value }))}
              onKeyDown={(e) => { if (e.key === "Enter") handleConfirm(); }}
            />
          </div>
        ))}
        <div className="bbp-modal-actions">
          {modal.type !== "alert" && (
            <button className="bbp-modal-btn bbp-modal-btn--ghost" onClick={onClose}>Cancel</button>
          )}
          <button
            className={`bbp-modal-btn ${modal.danger ? "bbp-modal-btn--danger" : ""}`}
            onClick={handleConfirm}
          >
            {modal.confirmLabel || (modal.type === "alert" ? "OK" : "Confirm")}
          </button>
        </div>
      </div>
    </div>
  );
}

function Splash() {
  return (
    <div className="bbp-splash">
      <div className="bbp-splash-eyebrow">T.O</div>
      <div className="bbp-splash-title">THE BUY</div>
      <div className="bbp-splash-bar"><div className="bbp-splash-bar-fill" /></div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Main App                                                             */
/* ------------------------------------------------------------------ */

export default function App() {
  const [masters, setMasters] = useState(null);
  const [entries, setEntries] = useState(null);
  const [orders, setOrders] = useState(null);
  const [launchPlan, setLaunchPlan] = useState(null);
  const [tab, setTab] = useState("home");
  const [seasonId, setSeasonId] = useState(null);
  const [showInactive, setShowInactive] = useState(false);
  const [saveState, setSaveState] = useState("idle"); // idle | saving | saved
  const [loadError, setLoadError] = useState(false);
  const [importMsg, setImportMsg] = useState("");
  const [modal, setModal] = useState(null);
  const [minSplashDone, setMinSplashDone] = useState(false);
  const saveTimer = useRef(null);
  const firstLoad = useRef(true);
  const fileInputRef = useRef(null);

  // Keeps the splash (with its fade-in + unlock click) on screen for a fixed
  // minimum duration, regardless of how fast data actually loads.
  useEffect(() => {
    const t = setTimeout(() => setMinSplashDone(true), SPLASH_MIN_MS);
    return () => clearTimeout(t);
  }, []);

  /* ---- load ---- */
  useEffect(() => {
    (async () => {
      let m = null, e = null, o = null, lp = null;
      try {
        const r = await window.storage.get("bybrand:masters");
        if (r && r.value) m = JSON.parse(r.value);
      } catch (err) { /* not found */ }
      try {
        const r = await window.storage.get("bybrand:entries");
        if (r && r.value) e = JSON.parse(r.value);
      } catch (err) { /* not found */ }
      try {
        const r = await window.storage.get("bybrand:orders");
        if (r && r.value) o = JSON.parse(r.value);
      } catch (err) { /* not found */ }
      try {
        const r = await window.storage.get("bybrand:launchplan");
        if (r && r.value) lp = JSON.parse(r.value);
      } catch (err) { /* not found */ }

      if (!m) m = seedMasters();
      if (!e) e = SEED_ENTRIES;
      if (!o) o = [];
      if (!lp) lp = { fiscalYear: new Date().getFullYear(), taxRate: 0.10, events: [], eventValues: {}, salesPlan: {} };

      // One-time migration: older versions stored each order's photos inline
      // (base64) inside the orders array itself. Move any such photos out to
      // their own per-order key so a growing photo library never crowds out
      // other orders' data, and so photos can be stored at higher quality.
      let migrated = false;
      const migratedOrders = [];
      for (const ord of o) {
        const hasInline = ORDER_IMAGE_FIELDS.some((k) => typeof ord[k] === "string" && ord[k].startsWith("data:"));
        if (hasInline) {
          const { rest, images } = splitOrderImages(ord);
          try { await saveOrderImages(ord.id, images); } catch (err) { /* best-effort one-time migration */ }
          migratedOrders.push(rest);
          migrated = true;
        } else {
          migratedOrders.push(ord);
        }
      }
      if (migrated) {
        o = migratedOrders;
        try { await window.storage.set("bybrand:orders", JSON.stringify(o), false); } catch (err) { /* will retry on next save */ }
      }

      // One-time seed: give every brand a "Default IPC %" value if it
      // doesn't have one yet (see seedDefaultIpcPct for the rules).
      const ipcSeed = seedDefaultIpcPct(m.brands);
      if (ipcSeed.changed) {
        m = { ...m, brands: ipcSeed.brands };
        try { await window.storage.set("bybrand:masters", JSON.stringify(m), false); } catch (err) { /* will retry on next save */ }
      }

      setMasters(m);
      setEntries(e);
      setOrders(o);
      setLaunchPlan(lp);
      const sorted = sortSeasons(m.seasons);
      setSeasonId(sorted[sorted.length - 1]?.id ?? null);
    })().catch(() => setLoadError(true));
  }, []);

  /* ---- save (debounced) ---- */
  useEffect(() => {
    if (firstLoad.current) { firstLoad.current = masters !== null && entries !== null && orders !== null && launchPlan !== null ? false : true; return; }
    if (masters === null || entries === null || orders === null || launchPlan === null) return;
    setSaveState("saving");
    if (saveTimer.current) clearTimeout(saveTimer.current);
    saveTimer.current = setTimeout(async () => {
      try {
        await window.storage.set("bybrand:masters", JSON.stringify(masters), false);
        await window.storage.set("bybrand:entries", JSON.stringify(entries), false);
        await window.storage.set("bybrand:orders", JSON.stringify(orders), false);
        await window.storage.set("bybrand:launchplan", JSON.stringify(launchPlan), false);
        setSaveState("saved");
      } catch (err) {
        setSaveState("idle");
      }
    }, 500);
    return () => clearTimeout(saveTimer.current);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [masters, entries, orders, launchPlan]);

  /* ---- manual backup: export / import ---- */
  const handleExport = useCallback(() => {
    if (!masters || !entries) return;
    const payload = {
      type: "bybrand-backup",
      exportedAt: new Date().toISOString(),
      masters,
      entries,
      orders: orders || [],
      launchPlan: launchPlan || null,
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    const stamp = new Date().toISOString().slice(0, 10);
    a.href = url;
    a.download = `the-buy-backup-${stamp}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }, [masters, entries, orders, launchPlan]);

  const handleImportClick = () => fileInputRef.current && fileInputRef.current.click();

  const handleImportFile = (e) => {
    const file = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const parsed = JSON.parse(reader.result);
        if (!parsed || !parsed.masters || !parsed.entries) throw new Error("bad shape");
        setModal({
          type: "confirm",
          title: "Restore Backup",
          message: `Restore data from this backup file${parsed.exportedAt ? ` (saved ${new Date(parsed.exportedAt).toLocaleString()})` : ""}? This replaces everything currently on screen.`,
          danger: true,
          confirmLabel: "Restore",
          onConfirm: () => {
            setMasters(parsed.masters);
            setEntries(parsed.entries);
            setOrders(parsed.orders || []);
            setLaunchPlan(parsed.launchPlan || { fiscalYear: new Date().getFullYear(), taxRate: 0.10, events: [], eventValues: {}, salesPlan: {} });
            setImportMsg("Backup restored.");
            setTimeout(() => setImportMsg(""), 4000);
          },
        });
      } catch (err) {
        setModal({ type: "alert", title: "Import Failed", message: "This file could not be read as a The Buy backup." });
      }
    };
    reader.readAsText(file);
  };

  const sortedSeasons = useMemo(() => (masters ? sortSeasons(masters.seasons) : []), [masters]);
  const activeBrands = useMemo(
    () => (masters ? masters.brands.filter((b) => showInactive || b.active) : []),
    [masters, showInactive]
  );
  const currencyMap = useMemo(() => {
    const map = {};
    if (masters) masters.currencies.forEach((c) => (map[c.code] = c));
    return map;
  }, [masters]);

  const setEntry = useCallback((brandId, sId, kind, field, value) => {
    setEntries((prev) => {
      const key = entryKey(brandId, sId, kind);
      const cur = prev[key] || {};
      return { ...prev, [key]: { ...cur, [field]: value } };
    });
  }, []);

  const getEntry = useCallback(
    (brandId, sId, kind) => (entries && entries[entryKey(brandId, sId, kind)]) || {},
    [entries]
  );

  /* ---- derived rows for currently selected season ---- */
  const seasonIdx = sortedSeasons.findIndex((s) => s.id === seasonId);
  const currentSeason = sortedSeasons[seasonIdx];
  const prevYearSeason = currentSeason
    ? sortedSeasons.find((s) => s.type === currentSeason.type && s.year === currentSeason.year - 1)
    : null;

  // Computes the full brand-level breakdown for ANY season (not just the
  // selected one) - reused to build both the single-season `rows` below and
  // the horizontally-scrollable multi-season Purchase Plan table.
  const computeRowsForSeason = useCallback((season) => {
    if (!masters || !season) return { rows: [], planTotal: 0, actualTotal: 0, yoyTotal: 0, vsPlanPct: null, yoyPct: null };
    const prevYear = sortedSeasons.find((s) => s.type === season.type && s.year === season.year - 1);
    const rowsForSeason = activeBrands.map((b) => {
      const cur = currencyMap[b.currency] || { code: b.currency };
      let plan = getEntry(b.id, season.id, "plan");
      if (prevYear && (plan.local === undefined || plan.rate === undefined)) {
        const prevPlan = getEntry(b.id, prevYear.id, "plan");
        plan = {
          ...plan,
          local: plan.local !== undefined ? plan.local : prevPlan.local,
          rate: plan.rate !== undefined ? plan.rate : prevPlan.rate,
        };
      }
      const manualActual = getEntry(b.id, season.id, "actual");
      const rollup = rollupOrdersForBrandSeason(orders, b.id, season.id);
      const actual = rollup ? { local: Math.round(rollup.local), rate: rollup.rate } : manualActual;
      const actualSource = rollup ? "orders" : "manual";
      const planJPY = computeJPY(plan.local, cur.code === "JPY" ? 1 : plan.rate, cur.code);
      const actualJPY = rollup ? rollup.jpy : computeJPY(actual.local, cur.code === "JPY" ? 1 : actual.rate, cur.code);

      let yoyActualJPY = null;
      if (prevYear) {
        const prevRollup = rollupOrdersForBrandSeason(orders, b.id, prevYear.id);
        if (prevRollup) {
          yoyActualJPY = prevRollup.jpy;
        } else {
          const pa = getEntry(b.id, prevYear.id, "actual");
          yoyActualJPY = computeJPY(pa.local, cur.code === "JPY" ? 1 : pa.rate, cur.code);
        }
      }
      return { brand: b, currency: cur, plan, actual, actualSource, planJPY, actualJPY, yoyActualJPY };
    });
    const planTotal = rowsForSeason.reduce((s, r) => s + r.planJPY, 0);
    const actualTotal = rowsForSeason.reduce((s, r) => s + r.actualJPY, 0);
    const yoyTotal = rowsForSeason.reduce((s, r) => s + (r.yoyActualJPY || 0), 0);
    return {
      rows: rowsForSeason,
      planTotal,
      actualTotal,
      yoyTotal,
      vsPlanPct: planTotal ? actualTotal / planTotal - 1 : null,
      yoyPct: yoyTotal ? actualTotal / yoyTotal : null,
    };
  }, [masters, activeBrands, sortedSeasons, getEntry, currencyMap, orders]);

  const currentSeasonData = useMemo(() => computeRowsForSeason(currentSeason), [computeRowsForSeason, currentSeason]);
  const rows = currentSeasonData.rows;

  // Every season's breakdown, newest first, for the horizontally-scrollable
  // multi-season Purchase Plan table.
  const allSeasonsData = useMemo(
    () => [...sortedSeasons].reverse().map((season) => ({ season, data: computeRowsForSeason(season) })),
    [sortedSeasons, computeRowsForSeason]
  );

  /* ---- dashboard aggregates across all seasons ---- */
  const trend = useMemo(() => {
    if (!masters) return [];
    return sortedSeasons.map((s) => {
      let plan = 0, actual = 0;
      activeBrands.forEach((b) => {
        const cur = currencyMap[b.currency] || { code: b.currency };
        const p = getEntry(b.id, s.id, "plan");
        const a = getEntry(b.id, s.id, "actual");
        plan += computeJPY(p.local, cur.code === "JPY" ? 1 : p.rate, cur.code);
        actual += computeJPY(a.local, cur.code === "JPY" ? 1 : a.rate, cur.code);
      });
      return { label: s.label, Plan: Math.round(plan), Actual: Math.round(actual) };
    });
  }, [masters, sortedSeasons, activeBrands, currencyMap, getEntry]);

  const brandBreakdown = useMemo(() => {
    return rows
      .map((r) => ({ name: r.brand.name, Actual: Math.round(r.actualJPY) }))
      .filter((r) => r.Actual > 0)
      .sort((a, b) => b.Actual - a.Actual);
  }, [rows]);

  /* ---- master editing ---- */
  const addBrand = () => {
    setModal({
      type: "form",
      title: "Add Brand",
      confirmLabel: "Add",
      fields: [{ key: "name", label: "Brand Name", placeholder: "e.g. Studio Nicholson" }],
      onConfirm: (vals) => {
        const name = (vals.name || "").trim();
        if (!name) return;
        setMasters((m) => ({
          ...m,
          brands: [...m.brands, { id: uid(), name, currency: "EUR", active: true }],
        }));
      },
    });
  };
  const updateBrand = (id, patch) => {
    setMasters((m) => ({ ...m, brands: m.brands.map((b) => (b.id === id ? { ...b, ...patch } : b)) }));
  };
  const removeBrand = (id) => {
    setModal({
      type: "confirm",
      title: "Delete Brand",
      message: "Delete this brand? Any data entered for it will no longer be shown.",
      danger: true,
      confirmLabel: "Delete",
      onConfirm: () => setMasters((m) => ({ ...m, brands: m.brands.filter((b) => b.id !== id) })),
    });
  };
  const addCurrency = () => {
    setModal({
      type: "form",
      title: "Add Currency",
      confirmLabel: "Add",
      fields: [
        { key: "code", label: "Currency Code", placeholder: "e.g. USD" },
        { key: "name", label: "Currency Name", placeholder: "e.g. US Dollar" },
      ],
      onConfirm: (vals) => {
        const code = (vals.code || "").trim().toUpperCase();
        if (!code) return;
        const name = (vals.name || "").trim() || code;
        setMasters((m) => ({ ...m, currencies: [...m.currencies, { code, name }] }));
      },
    });
  };
  const removeCurrency = (code) => {
    if (code === "JPY") return;
    setMasters((m) => ({ ...m, currencies: m.currencies.filter((c) => c.code !== code) }));
  };
  const addSeason = () => {
    const nextYear = sortedSeasons.length ? sortedSeasons[sortedSeasons.length - 1].year : new Date().getFullYear();
    setModal({
      type: "form",
      title: "Add Season",
      confirmLabel: "Add",
      fields: [
        { key: "year", label: "Year", placeholder: String(nextYear), defaultValue: String(nextYear) },
        { key: "type", label: "Season (SS or FW)", placeholder: "SS", defaultValue: "SS" },
      ],
      onConfirm: (vals) => {
        const y = Number(vals.year) || nextYear;
        const t = (vals.type || "SS").toUpperCase() === "FW" ? "FW" : "SS";
        const id = `${y}-${t}`;
        setMasters((m) => {
          if (m.seasons.find((s) => s.id === id)) return m;
          return { ...m, seasons: [...m.seasons, { id, year: y, type: t, label: `${y} ${t}` }] };
        });
        setSeasonId(id);
      },
    });
  };
  const removeSeason = (id) => {
    setModal({
      type: "confirm",
      title: "Delete Season",
      message: "Delete this season? Any data entered for it will no longer be shown.",
      danger: true,
      confirmLabel: "Delete",
      onConfirm: () => setMasters((m) => ({ ...m, seasons: m.seasons.filter((s) => s.id !== id) })),
    });
  };
  const addItemType = () => {
    setModal({
      type: "form",
      title: "Add Item Type",
      confirmLabel: "Add",
      fields: [{ key: "code", label: "Code", placeholder: "e.g. DR" }],
      onConfirm: (vals) => {
        const code = (vals.code || "").trim().toUpperCase();
        if (!code) return;
        setMasters((m) => {
          const current = m.itemTypes || ITEM_TYPES;
          if (current.includes(code)) return m;
          return { ...m, itemTypes: [...current, code] };
        });
      },
    });
  };
  const updateItemType = (index, value) => {
    setMasters((m) => {
      const current = m.itemTypes || ITEM_TYPES;
      return { ...m, itemTypes: current.map((t, i) => (i === index ? value : t)) };
    });
  };
  const removeItemType = (index) => {
    setMasters((m) => {
      const current = m.itemTypes || ITEM_TYPES;
      return { ...m, itemTypes: current.filter((_, i) => i !== index) };
    });
  };
  const addSizeSystem = () => {
    setModal({
      type: "form",
      title: "Add Size System",
      confirmLabel: "Add",
      fields: [
        { key: "label", label: "Label", placeholder: "e.g. UK Sizes" },
        { key: "sizesText", label: "Sizes (comma-separated)", placeholder: "e.g. 6,8,10,12,14" },
      ],
      onConfirm: (vals) => {
        const label = (vals.label || "").trim();
        const sizesText = (vals.sizesText || "").trim();
        if (!label || !sizesText) return;
        setMasters((m) => {
          const current = m.sizeSystems || DEFAULT_SIZE_SYSTEMS;
          return { ...m, sizeSystems: [...current, { id: uid(), label, sizesText }] };
        });
      },
    });
  };
  const updateSizeSystem = (id, patch) => {
    setMasters((m) => {
      const current = m.sizeSystems || DEFAULT_SIZE_SYSTEMS;
      return { ...m, sizeSystems: current.map((sys) => (sys.id === id ? { ...sys, ...patch } : sys)) };
    });
  };
  const removeSizeSystem = (id) => {
    setMasters((m) => {
      const current = m.sizeSystems || DEFAULT_SIZE_SYSTEMS;
      return { ...m, sizeSystems: current.filter((sys) => sys.id !== id) };
    });
  };

  const addImportTemplate = () => {
    setMasters((m) => {
      const current = m.importTemplates || DEFAULT_IMPORT_TEMPLATES;
      return { ...m, importTemplates: [...current, blankImportTemplate()] };
    });
  };
  const updateImportTemplate = (id, patch) => {
    setMasters((m) => {
      const current = m.importTemplates || DEFAULT_IMPORT_TEMPLATES;
      return { ...m, importTemplates: current.map((t) => (t.id === id ? { ...t, ...patch } : t)) };
    });
  };
  const removeImportTemplate = (id) => {
    setMasters((m) => {
      const current = m.importTemplates || DEFAULT_IMPORT_TEMPLATES;
      return { ...m, importTemplates: current.filter((t) => t.id !== id) };
    });
  };
  const updateImportTemplateColumn = (id, key, value) => {
    setMasters((m) => {
      const current = m.importTemplates || DEFAULT_IMPORT_TEMPLATES;
      return {
        ...m,
        importTemplates: current.map((t) => (t.id === id ? { ...t, columns: { ...t.columns, [key]: value } } : t)),
      };
    });
  };
  const addImportTemplateSizeCol = (id) => {
    setMasters((m) => {
      const current = m.importTemplates || DEFAULT_IMPORT_TEMPLATES;
      return {
        ...m,
        importTemplates: current.map((t) =>
          t.id === id ? { ...t, sizeColumns: [...(t.sizeColumns || []), { size: "", col: "" }] } : t
        ),
      };
    });
  };
  const updateImportTemplateSizeCol = (id, idx, patch) => {
    setMasters((m) => {
      const current = m.importTemplates || DEFAULT_IMPORT_TEMPLATES;
      return {
        ...m,
        importTemplates: current.map((t) =>
          t.id === id
            ? { ...t, sizeColumns: t.sizeColumns.map((sc, i) => (i === idx ? { ...sc, ...patch } : sc)) }
            : t
        ),
      };
    });
  };
  const removeImportTemplateSizeCol = (id, idx) => {
    setMasters((m) => {
      const current = m.importTemplates || DEFAULT_IMPORT_TEMPLATES;
      return {
        ...m,
        importTemplates: current.map((t) =>
          t.id === id ? { ...t, sizeColumns: t.sizeColumns.filter((_, i) => i !== idx) } : t
        ),
      };
    });
  };

  if (loadError) {
    return <div className="bbp-root"><div className="bbp-error">Failed to load data. Please reload the page.</div></div>;
  }
  if (!masters || !entries || !orders || !launchPlan || !minSplashDone) {
    return (
      <div className="bbp-root">
        <Style />
        <Splash />
      </div>
    );
  }

  return (
    <div className="bbp-root">
      <Style />
      <aside className={`bbp-side ${tab === "table" ? "bbp-side--floating" : ""}`} tabIndex={tab === "table" ? 0 : undefined}>
        <div className="bbp-brandmark" role="button" tabIndex={0} onClick={() => setTab("home")} onKeyDown={(e) => { if (e.key === "Enter" || e.key === " ") setTab("home"); }}>
          <div className="bbp-brandmark-eyebrow">T.O</div>
          <div className="bbp-brandmark-title">THE BUY</div>
        </div>
        <nav className="bbp-nav">
          <button className={`bbp-navitem ${tab === "table" ? "is-active" : ""}`} onClick={() => setTab("table")}>
            <span className="bbp-navitem-num">01</span><span className="bbp-navitem-label">Purchase Plan</span>
          </button>
          <button className={`bbp-navitem ${tab === "orders" ? "is-active" : ""}`} onClick={() => setTab("orders")}>
            <span className="bbp-navitem-num">02</span><span className="bbp-navitem-label">Orders</span>
          </button>
          <button className={`bbp-navitem ${tab === "launch" ? "is-active" : ""}`} onClick={() => setTab("launch")}>
            <span className="bbp-navitem-num">03</span><span className="bbp-navitem-label">Launch Plan</span>
          </button>
          <button className={`bbp-navitem ${tab === "payment" ? "is-active" : ""}`} onClick={() => setTab("payment")}>
            <span className="bbp-navitem-num">04</span><span className="bbp-navitem-label">Payment Plan</span>
          </button>
          <button className={`bbp-navitem ${tab === "dashboard" ? "is-active" : ""}`} onClick={() => setTab("dashboard")}>
            <span className="bbp-navitem-num">05</span><span className="bbp-navitem-label">Dashboard</span>
          </button>
          <button className={`bbp-navitem ${tab === "masters" ? "is-active" : ""}`} onClick={() => setTab("masters")}>
            <span className="bbp-navitem-num">06</span><span className="bbp-navitem-label">Setup</span>
          </button>
        </nav>
        <div className="bbp-savebox">
          <span className={`bbp-dot bbp-dot--${saveState}`} />
          {saveState === "saving" ? "Saving…" : "Autosaved"}
        </div>
        <div className="bbp-backupbox">
          <button className="bbp-backupbtn" onClick={handleExport}>Export Backup</button>
          <button className="bbp-backupbtn" onClick={handleImportClick}>Import Backup</button>
          <input ref={fileInputRef} type="file" accept="application/json" onChange={handleImportFile} style={{ display: "none" }} />
          {importMsg && <div className="bbp-importmsg">{importMsg}</div>}
        </div>
      </aside>

      <main className={`bbp-main ${tab === "table" ? "bbp-main--flush" : ""}`}>
        {tab === "home" && <div className="bbp-home" />}
        {tab === "table" && (
          <TablePane
            sortedSeasons={sortedSeasons}
            seasonId={seasonId}
            setSeasonId={setSeasonId}
            currentSeason={currentSeason}
            orders={orders}
            allSeasonsData={allSeasonsData}
            showInactive={showInactive}
            setShowInactive={setShowInactive}
            setEntry={setEntry}
            updateBrand={updateBrand}
          />
        )}
        {tab === "orders" && (
          <OrdersPane
            masters={masters}
            sortedSeasons={sortedSeasons}
            orders={orders}
            setOrders={setOrders}
            seasonId={seasonId}
            setSeasonId={setSeasonId}
            setModal={setModal}
          />
        )}
        {tab === "launch" && (
          <LaunchPlanPane
            masters={masters}
            sortedSeasons={sortedSeasons}
            orders={orders}
            launchPlan={launchPlan}
            setLaunchPlan={setLaunchPlan}
            setModal={setModal}
          />
        )}
        {tab === "payment" && (
          <PaymentPlanPane
            masters={masters}
            sortedSeasons={sortedSeasons}
            orders={orders}
            launchPlan={launchPlan}
            setLaunchPlan={setLaunchPlan}
          />
        )}
        {tab === "dashboard" && (
          <DashboardPane
            trend={trend}
            brandBreakdown={brandBreakdown}
            currentSeason={currentSeason}
            sortedSeasons={sortedSeasons}
            seasonId={seasonId}
            setSeasonId={setSeasonId}
          />
        )}
        {tab === "masters" && (
          <MastersPane
            masters={masters}
            addBrand={addBrand}
            updateBrand={updateBrand}
            removeBrand={removeBrand}
            addCurrency={addCurrency}
            removeCurrency={removeCurrency}
            addSeason={addSeason}
            removeSeason={removeSeason}
            sortedSeasons={sortedSeasons}
            addItemType={addItemType}
            updateItemType={updateItemType}
            removeItemType={removeItemType}
            addSizeSystem={addSizeSystem}
            updateSizeSystem={updateSizeSystem}
            removeSizeSystem={removeSizeSystem}
            addImportTemplate={addImportTemplate}
            updateImportTemplate={updateImportTemplate}
            removeImportTemplate={removeImportTemplate}
            updateImportTemplateColumn={updateImportTemplateColumn}
            addImportTemplateSizeCol={addImportTemplateSizeCol}
            updateImportTemplateSizeCol={updateImportTemplateSizeCol}
            removeImportTemplateSizeCol={removeImportTemplateSizeCol}
          />
        )}
      </main>
      <Modal modal={modal} onClose={() => setModal(null)} />
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Table pane                                                           */
/* ------------------------------------------------------------------ */

function TablePane({
  sortedSeasons, seasonId, setSeasonId, currentSeason, orders,
  allSeasonsData,
  showInactive, setShowInactive, setEntry, updateBrand,
}) {
  // Sort state now names a season (or null for the season-independent
  // Brand/Currency columns) alongside the column key, since every season
  // block is independently sortable.
  const [sort, setSort] = useState(null); // { seasonId, key, dir }
  const toggleSort = (sortSeasonId, key) => {
    setSort((prev) => {
      if (prev && prev.seasonId === sortSeasonId && prev.key === key) {
        return { seasonId: sortSeasonId, key, dir: prev.dir === "asc" ? "desc" : "asc" };
      }
      return { seasonId: sortSeasonId, key, dir: "asc" };
    });
  };
  const sortArrow = (sortSeasonId, key) =>
    (sort && sort.seasonId === sortSeasonId && sort.key === key) ? (sort.dir === "asc" ? " ▲" : " ▼") : "";

  const seasonBlocks = useMemo(
    () => allSeasonsData.map(({ season, data }) => ({
      season,
      data,
      byBrand: new Map(data.rows.map((r) => [r.brand.id, r])),
    })),
    [allSeasonsData]
  );

  // Groups seasonBlocks into year blocks (SS + FW side by side), newest
  // year first, matching the "By Brand" Excel ledger's layout.
  const yearBlocks = useMemo(() => {
    const bySeasonId = new Map(seasonBlocks.map((e) => [e.season.id, e]));
    const years = new Map();
    seasonBlocks.forEach(({ season }) => {
      const year = Number(season.year);
      if (!years.has(year)) years.set(year, { year, ss: null, fw: null });
      const g = years.get(year);
      if (season.type === "SS") g.ss = bySeasonId.get(season.id);
      else g.fw = bySeasonId.get(season.id);
    });
    return Array.from(years.values()).sort((a, b) => b.year - a.year);
  }, [seasonBlocks]);

  // Per-season, per-currency rate table (Currency / Plan Rate / vs¥ / YoY):
  // Plan Rate is the average of every brand's plan rate for that currency
  // this season; vs¥ compares it to the average actual rate that season;
  // YoY compares it to the same currency's average plan rate the prior-year
  // same season. JPY is skipped - it has no meaningful "rate".
  const currencyRateTables = useMemo(() => {
    const avg = (arr) => (arr.length ? arr.reduce((a, b) => a + b, 0) / arr.length : null);
    const planRatesByCurrency = (block) => {
      const map = new Map();
      block.data.rows.forEach((r) => {
        const code = r.currency.code;
        if (code === "JPY") return;
        const pr = Number(r.plan.rate);
        if (pr > 0) {
          if (!map.has(code)) map.set(code, []);
          map.get(code).push(pr);
        }
      });
      return map;
    };
    const result = new Map();
    seasonBlocks.forEach((block) => {
      const { season, data } = block;
      const byCurrency = new Map();
      data.rows.forEach((r) => {
        const code = r.currency.code;
        if (code === "JPY") return;
        if (!byCurrency.has(code)) byCurrency.set(code, { planRates: [], actualRates: [] });
        const bucket = byCurrency.get(code);
        const pr = Number(r.plan.rate);
        if (pr > 0) bucket.planRates.push(pr);
        const ar = Number(r.actual.rate);
        if (ar > 0) bucket.actualRates.push(ar);
      });
      const prevYearBlock = seasonBlocks.find((b) => b.season.type === season.type && b.season.year === season.year - 1);
      const prevPlanRates = prevYearBlock ? planRatesByCurrency(prevYearBlock) : new Map();
      const rows = Array.from(byCurrency.entries()).map(([code, { planRates, actualRates }]) => {
        const planRateAvg = avg(planRates);
        const actualRateAvg = avg(actualRates);
        const vsYenPct = planRateAvg && actualRateAvg ? actualRateAvg / planRateAvg - 1 : null;
        const prevAvg = avg(prevPlanRates.get(code) || []);
        const yoyPct = planRateAvg && prevAvg ? planRateAvg / prevAvg - 1 : null;
        return { code, planRateAvg, vsYenPct, yoyPct };
      }).sort((a, b) => a.code.localeCompare(b.code));
      result.set(season.id, rows);
    });
    return result;
  }, [seasonBlocks]);

  const decorateRow = (r, total) => {
    const isJPY = r.currency.code === "JPY";
    const planShare = total.planTotal ? r.planJPY / total.planTotal : null;
    const share = total.actualTotal ? r.actualJPY / total.actualTotal : null;
    const vsPlan = r.planJPY ? r.actualJPY / r.planJPY - 1 : null;
    const yoy = r.yoyActualJPY ? r.actualJPY / r.yoyActualJPY : null;
    return { ...r, isJPY, planShare, share, vsPlan, yoy };
  };

  const brandOrder = useMemo(() => {
    const baseBrands = allSeasonsData[0]?.data.rows.map((r) => r.brand) || [];
    if (!sort) return baseBrands;
    if (sort.seasonId === null) {
      const sorted = [...baseBrands].sort((a, b) => {
        const av = sort.key === "currency" ? String(a.currency || "") : String(a.name || "").toLowerCase();
        const bv = sort.key === "currency" ? String(b.currency || "") : String(b.name || "").toLowerCase();
        return av.localeCompare(bv);
      });
      if (sort.dir === "desc") sorted.reverse();
      return sorted;
    }
    const block = seasonBlocks.find((b) => b.season.id === sort.seasonId);
    if (!block) return baseBrands;
    const NEG = Number.NEGATIVE_INFINITY;
    const getVal = (r) => {
      switch (sort.key) {
        case "planLocal": return r.plan.local || 0;
        case "planRate": return r.isJPY ? NEG : (Number(r.plan.rate) || 0);
        case "planJPY": return r.planJPY || 0;
        case "planShare": return r.planShare ?? NEG;
        case "actLocal": return r.actual.local || 0;
        case "actRate": return r.isJPY ? NEG : (Number(r.actual.rate) || 0);
        case "actJPY": return r.actualJPY || 0;
        case "actShare": return r.share ?? NEG;
        case "vsPlan": return r.vsPlan ?? NEG;
        case "yoy": return r.yoy ?? NEG;
        case "yoyActual": return r.yoyActualJPY || 0;
        default: return 0;
      }
    };
    const decorated = baseBrands
      .map((brand) => {
        const raw = block.byBrand.get(brand.id);
        return raw ? { brand, row: decorateRow(raw, block.data) } : null;
      })
      .filter(Boolean);
    decorated.sort((a, b) => getVal(a.row) - getVal(b.row));
    if (sort.dir === "desc") decorated.reverse();
    return decorated.map((x) => x.brand);
  }, [allSeasonsData, seasonBlocks, sort]);

  // Scrolls the horizontally-scrolling table so the selected season's block
  // lands flush against the right edge of the frozen Brand column (the
  // dropdown is a "jump to" control now, not a filter - every season is
  // always shown).
  const tableWrapRef = useRef(null);
  const brandThRef = useRef(null);
  const seasonHeaderRefs = useRef({});
  useEffect(() => {
    const container = tableWrapRef.current;
    const target = seasonHeaderRefs.current[seasonId];
    const brandTh = brandThRef.current;
    if (!container || !target || !brandTh) return;
    const containerLeft = container.getBoundingClientRect().left;
    const frozenWidth = brandTh.getBoundingClientRect().width;
    const targetLeft = target.getBoundingClientRect().left - containerLeft + container.scrollLeft;
    container.scrollTo({ left: targetLeft - frozenWidth, behavior: "smooth" });
  }, [seasonId]);

  // The 4 thead rows (rate table / season title / summary / column labels)
  // stack via position:sticky, each pinned at the cumulative height of the
  // rows above it. That "cumulative height" used to be 3-4 hand-typed px
  // values - correct only for the exact font size/content they were
  // measured against, and silently wrong (rows overlapping) the moment
  // either changed. Measuring the rows' actual rendered height instead and
  // writing it into CSS custom properties keeps the stack correct no matter
  // what font size, row content, or column count is on screen.
  const headRowRefs = useRef([null, null, null, null]);
  useLayoutEffect(() => {
    const wrap = tableWrapRef.current;
    const rows = headRowRefs.current;
    if (!wrap || rows.some((r) => !r)) return;
    const recalcStickyOffsets = () => {
      let cumulative = 0;
      rows.forEach((row, i) => {
        wrap.style.setProperty(`--pp-head-top-${i + 1}`, `${cumulative}px`);
        cumulative += row.getBoundingClientRect().height;
      });
    };
    recalcStickyOffsets();
    const ro = new ResizeObserver(recalcStickyOffsets);
    rows.forEach((row) => ro.observe(row));
    return () => ro.disconnect();
  }, [yearBlocks, currencyRateTables]);

  // Per-season YoY labels - each season block compares itself against its
  // own prior-year same-season block (e.g. 2027 SS -> 26SS), not a single
  // globally-selected reference season.
  const seasonYoyMeta = (season) => {
    const py = String((season.year - 1) % 100).padStart(2, "0");
    return { yoyLabel: `vs${py}${season.type}`, prevYearActLabel: `${py}${season.type} ACT` };
  };

  return (
    <div className="bbp-pane bbp-pane--flush">
      <div className="bbp-plantoolbar">
        <button
          type="button"
          className="bbp-plantoolbar-editbtn"
          onClick={() => setShowInactive((v) => !v)}
        >
          {showInactive ? "Done" : "Edit brands"}
        </button>
        <select
          className="bbp-plantoolbar-select"
          value={seasonId || ""}
          onChange={(e) => setSeasonId(e.target.value)}
          title="Jump to season"
        >
          {sortedSeasons.map((s) => (
            <option key={s.id} value={s.id}>{formatSeasonLabel(s)}</option>
          ))}
        </select>
      </div>

      <div className="bbp-tablewrap bbp-tablewrap--wide" ref={tableWrapRef}>
        <table className="bbp-table bbp-table--ledger bbp-table--purchaseplan">
          <thead>
            <tr ref={(el) => { headRowRefs.current[0] = el; }}>
              <th
                ref={brandThRef}
                rowSpan={4}
                className="bbp-th-brand bbp-th-sortable"
                onClick={() => toggleSort(null, "brand")}
              >
                Brand{sortArrow(null, "brand")}
              </th>
              <th
                rowSpan={4}
                className="bbp-th-currency bbp-th-groupend bbp-th-sortable"
                onClick={() => toggleSort(null, "currency")}
              >
                Currency{sortArrow(null, "currency")}
              </th>
              {yearBlocks.map((g, gi) => {
                const halves = [g.ss, g.fw].filter(Boolean);
                return (
                  <React.Fragment key={g.year}>
                    {gi > 0 && (
                      <>
                        <th className="bbp-yearspacer" aria-hidden="true"></th>
                        <th className="bbp-yearstart-spacer" aria-hidden="true"></th>
                      </>
                    )}
                    {halves.map(({ season }, idx) => (
                      <React.Fragment key={season.id}>
                        {idx > 0 && <th className="bbp-seasonspacer" aria-hidden="true"></th>}
                        <th colSpan={11} className="bbp-seasonhead-title">
                          ■ {formatSeasonLabel(season, { upper: true })}
                        </th>
                      </React.Fragment>
                    ))}
                  </React.Fragment>
                );
              })}
            </tr>
            <tr ref={(el) => { headRowRefs.current[1] = el; }}>
              {yearBlocks.map((g, gi) => {
                const halves = [g.ss, g.fw].filter(Boolean);
                return (
                  <React.Fragment key={g.year}>
                    {gi > 0 && (
                      <>
                        <th className="bbp-yearspacer" aria-hidden="true"></th>
                        <th className="bbp-yearstart-spacer" aria-hidden="true"></th>
                      </>
                    )}
                    {halves.map(({ season }, idx) => {
                      const rates = currencyRateTables.get(season.id) || [];
                      return (
                        <React.Fragment key={season.id}>
                        {idx > 0 && <th className="bbp-seasonspacer" aria-hidden="true"></th>}
                        <th colSpan={11} className="bbp-ratetable-cell">
                          <div className="bbp-ratetable">
                            <div className="bbp-ratetable-row bbp-ratetable-head">
                              <span>Currency</span><span>Plan Rate</span><span>vs ¥</span><span>YoY</span>
                            </div>
                            {rates.map((r) => (
                              <div className="bbp-ratetable-row" key={r.code}>
                                <span>{r.code}</span>
                                <span>{r.planRateAvg !== null ? r.planRateAvg.toFixed(1) : "—"}</span>
                                <span>{r.vsYenPct !== null ? fmtPct(r.vsYenPct) : "—"}</span>
                                <span>{r.yoyPct !== null ? fmtPct(r.yoyPct) : "—"}</span>
                              </div>
                            ))}
                          </div>
                        </th>
                        </React.Fragment>
                      );
                    })}
                  </React.Fragment>
                );
              })}
            </tr>
            <tr ref={(el) => { headRowRefs.current[2] = el; }}>
              {yearBlocks.map((g, gi) => {
                const annualPlan = (g.ss?.data.planTotal || 0) + (g.fw?.data.planTotal || 0);
                const annualActual = (g.ss?.data.actualTotal || 0) + (g.fw?.data.actualTotal || 0);
                const annualGap = annualActual - annualPlan;
                const cell = (label, value) => (
                  <div className="bbp-seasonhead-cell" key={label}><span>{label}</span><strong>{value}</strong></div>
                );
                const annualCells = [
                  cell("Annual Plan", `¥${fmtJPY(annualPlan)}`),
                  cell("Annual Act", `¥${fmtJPY(annualActual)}`),
                  cell("Annual Gap", `¥${fmtJPY(annualGap)}`),
                ];
                return (
                  <React.Fragment key={g.year}>
                    {gi > 0 && (
                      <>
                        <th className="bbp-yearspacer" aria-hidden="true"></th>
                        <th className="bbp-yearstart-spacer" aria-hidden="true"></th>
                      </>
                    )}
                    {g.ss && (
                      <th colSpan={11} className="bbp-seasonhead-summarycell">
                        <div className="bbp-seasonhead-grid">
                          {annualCells}
                          {cell("SS Plan", `¥${fmtJPY(g.ss.data.planTotal)}`)}
                          {cell("SS Act", `¥${fmtJPY(g.ss.data.actualTotal)}`)}
                          {cell("vs Plan", fmtPct(g.ss.data.vsPlanPct))}
                        </div>
                      </th>
                    )}
                    {g.ss && g.fw && <th className="bbp-seasonspacer" aria-hidden="true"></th>}
                    {g.fw && (
                      <th colSpan={11} className="bbp-seasonhead-summarycell">
                        <div className="bbp-seasonhead-grid">
                          {!g.ss && annualCells}
                          {cell("FW Plan", `¥${fmtJPY(g.fw.data.planTotal)}`)}
                          {cell("FW Act", `¥${fmtJPY(g.fw.data.actualTotal)}`)}
                          {cell("vs Plan", fmtPct(g.fw.data.vsPlanPct))}
                        </div>
                      </th>
                    )}
                  </React.Fragment>
                );
              })}
            </tr>
            <tr ref={(el) => { headRowRefs.current[3] = el; }}>
              {yearBlocks.map((g, gi) => {
                const halves = [g.ss, g.fw].filter(Boolean);
                return (
                  <React.Fragment key={g.year}>
                    {gi > 0 && (
                      <>
                        <th className="bbp-yearspacer" aria-hidden="true"></th>
                        <th className="bbp-yearstart-spacer" aria-hidden="true"></th>
                      </>
                    )}
                    {halves.map(({ season }, idx) => {
                      const meta = seasonYoyMeta(season);
                      const s = (key, label, extraClass = "", refFn) => (
                        <th
                          key={key}
                          ref={refFn}
                          className={`bbp-th-sortable ${extraClass}`.trim()}
                          onClick={() => toggleSort(season.id, key)}
                        >
                          {label}{sortArrow(season.id, key)}
                        </th>
                      );
                      return (
                        <React.Fragment key={season.id}>
                          {idx > 0 && <th className="bbp-seasonspacer" aria-hidden="true"></th>}
                          {s("planLocal", <>Plan<br />Local Amt</>, "", (el) => { seasonHeaderRefs.current[season.id] = el; })}
                          {s("planRate", <>Plan<br />Rate</>)}
                          {s("planJPY", <>Plan<br />JPY</>)}
                          {s("planShare", <>Plan<br />Share</>, "bbp-th-groupend")}
                          {s("actLocal", <>ACT<br />Local Amt</>, "bbp-th-actstart")}
                          {s("actRate", <>ACT<br />Rate</>)}
                          {s("actJPY", <>ACT<br />JPY</>)}
                          {s("actShare", <>ACT<br />Share</>, "bbp-th-groupend")}
                          {s("vsPlan", "vs Plan")}
                          {s("yoy", meta.yoyLabel)}
                          {s("yoyActual", meta.prevYearActLabel)}
                        </React.Fragment>
                      );
                    })}
                  </React.Fragment>
                );
              })}
            </tr>
          </thead>
          <tbody>
            {brandOrder.map((brand) => (
              <tr key={brand.id} className={brand.active ? "" : "bbp-row--inactive"}>
                <td className="bbp-td-brand">
                  {/* Always rendered (just hidden via CSS outside edit mode)
                      so the column's width doesn't jump when toggling. */}
                  <label
                    className={`bbp-brandvis ${showInactive ? "" : "bbp-brandvis--hidden"}`}
                    title={brand.active ? "Hide brand" : "Show brand"}
                  >
                    <input
                      type="checkbox"
                      checked={brand.active}
                      tabIndex={showInactive ? 0 : -1}
                      onChange={(e) => updateBrand(brand.id, { active: e.target.checked })}
                    />
                  </label>
                  {brand.name}
                </td>
                <td className="bbp-td-currency bbp-td-groupend">
                  {(seasonBlocks[0]?.byBrand.get(brand.id) || {}).currency?.code || brand.currency}
                </td>

                {yearBlocks.map((g, gi) => {
                  const halves = [g.ss, g.fw].filter(Boolean);
                  return (
                    <React.Fragment key={g.year}>
                      {gi > 0 && (
                        <>
                          <td className="bbp-yearspacer" aria-hidden="true"></td>
                          <td className="bbp-yearstart-spacer" aria-hidden="true"></td>
                        </>
                      )}
                      {halves.map(({ season, data, byBrand }, idx) => {
                        const raw = byBrand.get(brand.id);
                        const seasonGap = idx > 0 ? <td className="bbp-seasonspacer" aria-hidden="true"></td> : null;
                        if (!raw) return <React.Fragment key={season.id}>{seasonGap}</React.Fragment>;
                        const { isJPY, planShare, share, vsPlan, yoy, ...r } = decorateRow(raw, data);
                        return (
                          <React.Fragment key={season.id}>
                            {seasonGap}
                            <td className="bbp-td-right">
                              <EditableNumber
                                value={r.plan.local}
                                round={0}
                                thousands
                                width={86}
                                onCommit={(v) => setEntry(brand.id, season.id, "plan", "local", v)}
                              />
                            </td>
                            <td className="bbp-td-rate">
                              {isJPY ? <span className="bbp-fixed">—</span> : (
                                <EditableNumber
                                  value={r.plan.rate}
                                  width={56}
                                  align="right"
                                  onCommit={(v) => setEntry(brand.id, season.id, "plan", "rate", v)}
                                />
                              )}
                            </td>
                            <td className="bbp-td-jpy bbp-td-jpy--plan">¥{fmtJPY(r.planJPY)}</td>
                            <td className="bbp-td-num bbp-td-groupend">{fmtPct(planShare)}</td>

                            <td className="bbp-td-right bbp-td-actstart">
                              {r.actualSource === "orders" ? (
                                <span
                                  className="bbp-fromorders bbp-fromorders-boxed"
                                  title={`Rolled up from ${orders.filter((o) => o.brandId === brand.id && o.seasonId === season.id).length} order(s)`}
                                >
                                  {fmtJPY(r.actual.local)}
                                </span>
                              ) : (
                                <EditableNumber
                                  value={r.actual.local}
                                  round={0}
                                  thousands
                                  width={86}
                                  onCommit={(v) => setEntry(brand.id, season.id, "actual", "local", v)}
                                />
                              )}
                            </td>
                            <td className="bbp-td-rate">
                              {r.actualSource === "orders" ? (
                                <span className="bbp-fromorders">{r.actual.rate ? r.actual.rate.toFixed(2) : "—"}</span>
                              ) : isJPY ? <span className="bbp-fixed">—</span> : (
                                <EditableNumber
                                  value={r.actual.rate}
                                  width={56}
                                  align="right"
                                  onCommit={(v) => setEntry(brand.id, season.id, "actual", "rate", v)}
                                />
                              )}
                            </td>
                            <td className="bbp-td-jpy bbp-td-jpy--actual">¥{fmtJPY(r.actualJPY)}</td>

                            <td className="bbp-td-num bbp-td-groupend">{fmtPct(share)}</td>
                            <td className="bbp-td-num">
                              {vsPlan === null ? "—" : <Pill tone={vsPlan >= 0 ? "positive" : "negative"}>{fmtPct(vsPlan)}</Pill>}
                            </td>
                            <td className="bbp-td-num">
                              {yoy === null ? "—" : <Pill tone={yoy >= 1 ? "positive" : "negative"}>{fmtPct(yoy)}</Pill>}
                            </td>
                            <td className="bbp-td-jpy">{r.yoyActualJPY ? `¥${fmtJPY(r.yoyActualJPY)}` : "—"}</td>
                          </React.Fragment>
                        );
                      })}
                    </React.Fragment>
                  );
                })}
              </tr>
            ))}
          </tbody>
          <tfoot>
            <tr>
              <td colSpan={2} className="bbp-td-totallabel">Total</td>
              {yearBlocks.map((g, gi) => {
                const halves = [g.ss, g.fw].filter(Boolean);
                return (
                  <React.Fragment key={g.year}>
                    {gi > 0 && (
                      <>
                        <td className="bbp-yearspacer" aria-hidden="true"></td>
                        <td className="bbp-yearstart-spacer" aria-hidden="true"></td>
                      </>
                    )}
                    {halves.map(({ season, data }, idx) => {
                      return (
                        <React.Fragment key={season.id}>
                          {idx > 0 && <td className="bbp-seasonspacer" aria-hidden="true"></td>}
                          <td></td>
                          <td></td>
                          <td className="bbp-td-jpy bbp-td-jpy--plan">¥{fmtJPY(data.planTotal)}</td>
                          <td className="bbp-td-groupend">100%</td>
                          <td className="bbp-td-actstart"></td>
                          <td></td>
                          <td className="bbp-td-jpy bbp-td-jpy--actual">¥{fmtJPY(data.actualTotal)}</td>
                          <td className="bbp-td-groupend">100%</td>
                          <td>{fmtPct(data.vsPlanPct)}</td>
                          <td>{fmtPct(data.yoyPct)}</td>
                          <td className="bbp-td-jpy">¥{fmtJPY(data.yoyTotal)}</td>
                        </React.Fragment>
                      );
                    })}
                  </React.Fragment>
                );
              })}
            </tr>
          </tfoot>
        </table>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Dashboard pane                                                       */
/* ------------------------------------------------------------------ */

const PIE_COLORS = ["#111110"];

function DashboardPane({ trend, brandBreakdown, currentSeason, sortedSeasons, seasonId, setSeasonId }) {
  return (
    <div className="bbp-pane">
      <header className="bbp-pane-head">
        <div>
          <div className="bbp-eyebrow">Overview</div>
          <h1 className="bbp-title">Dashboard</h1>
        </div>
      </header>

      <section className="bbp-chartcard">
        <h2 className="bbp-chartcard-title">Plan vs Actual by Season (¥)</h2>
        <ResponsiveContainer width="100%" height={320}>
          <ComposedChart data={trend} margin={{ top: 10, right: 20, left: 0, bottom: 0 }}>
            <CartesianGrid stroke="#111110" vertical={false} />
            <XAxis dataKey="label" tick={{ fontSize: 12, fill: "#111110" }} axisLine={{ stroke: "#111110" }} tickLine={false} />
            <YAxis tick={{ fontSize: 12, fill: "#111110" }} axisLine={false} tickLine={false} tickFormatter={(v) => `${Math.round(v / 1000000)}M`} />
            <Tooltip formatter={(v) => `¥${fmtJPY(v)}`} contentStyle={{ fontFamily: "var(--font-mono)", fontSize: 12, border: "1px solid #111110", borderRadius: 0 }} />
            <Legend wrapperStyle={{ fontSize: 12 }} />
            <Bar dataKey="Plan" fill="#111110" radius={[0, 0, 0, 0]} barSize={18} />
            <Line type="monotone" dataKey="Actual" stroke="#111110" strokeWidth={2.5} dot={{ r: 3, fill: "#111110" }} />
          </ComposedChart>
        </ResponsiveContainer>
      </section>

      <section className="bbp-chartcard">
        <div className="bbp-chartcard-headrow">
          <h2 className="bbp-chartcard-title bbp-chartcard-title--flush">
            {currentSeason ? `${currentSeason.label} Actuals by Brand` : "Actuals by Brand"}
          </h2>
          <select className="bbp-select" value={seasonId || ""} onChange={(e) => setSeasonId(e.target.value)}>
            {sortedSeasons.map((s) => (
              <option key={s.id} value={s.id}>{s.label}</option>
            ))}
          </select>
        </div>
        {brandBreakdown.length === 0 ? (
          <div className="bbp-empty">No actuals recorded for this season yet. Enter them from the Purchase Plan tab.</div>
        ) : (
          <ResponsiveContainer width="100%" height={Math.max(280, brandBreakdown.length * 30)}>
            <BarChart data={brandBreakdown} layout="vertical" margin={{ top: 10, right: 30, left: 10, bottom: 0 }}>
              <CartesianGrid stroke="#111110" horizontal={false} />
              <XAxis type="number" tick={{ fontSize: 11, fill: "#111110" }} tickFormatter={(v) => `${Math.round(v / 1000000)}M`} axisLine={false} tickLine={false} />
              <YAxis type="category" dataKey="name" width={160} tick={{ fontSize: 12, fill: "#111110" }} axisLine={false} tickLine={false} />
              <Tooltip formatter={(v) => `¥${fmtJPY(v)}`} contentStyle={{ fontFamily: "var(--font-mono)", fontSize: 12, border: "1px solid #111110", borderRadius: 0 }} />
              <Bar dataKey="Actual" radius={[0, 0, 0, 0]} barSize={14}>
                {brandBreakdown.map((_, i) => <Cell key={i} fill={PIE_COLORS[i % PIE_COLORS.length]} />)}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        )}
      </section>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Orders pane (feeds Actual figures on the Purchase Plan table)        */
/* ------------------------------------------------------------------ */

function fmt2(n) {
  return (Number(n) || 0).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
// <img> for a stored order photo. If the stored data can't be decoded (e.g. an
// older upload that saved an empty "data:," value), shows a visible
// "re-upload" placeholder instead of the browser's broken-image icon.
function SafeImg({ src, onOpen, className }) {
  const [broken, setBroken] = useState(!isUsableImageDataUrl(src));
  useEffect(() => { setBroken(!isUsableImageDataUrl(src)); }, [src]);
  if (broken) {
    return <div className="bbp-imgbroken">Photo unavailable<br />Please re-upload</div>;
  }
  return (
    <img
      src={src}
      alt=""
      className={className}
      onError={() => setBroken(true)}
      onClick={onOpen ? () => onOpen(src) : undefined}
    />
  );
}

function ImageDropZone({ label, value, onChange }) {
  const [dragOver, setDragOver] = useState(false);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const handleFile = async (file) => {
    if (!file) return;
    const looksLikeImage = file.type.startsWith("image/") || isHeicFile(file);
    if (!looksLikeImage) { setError("Not an image"); return; }
    setError("");
    setBusy(true);
    try {
      const dataUrl = await resizeImageFile(file);
      onChange(dataUrl);
    } catch (err) {
      setError("Couldn't load - try again");
    } finally {
      setBusy(false);
    }
  };
  return (
    <div
      className={`bbp-imgzone ${dragOver ? "is-drag" : ""}`}
      onDragOver={(e) => { e.preventDefault(); setDragOver(true); }}
      onDragLeave={() => setDragOver(false)}
      onDrop={(e) => { e.preventDefault(); setDragOver(false); handleFile(e.dataTransfer.files[0]); }}
    >
      {value ? (
        <>
          <SafeImg src={value} className="bbp-imgzone-preview" />
          <button type="button" className="bbp-imgzone-remove" onClick={() => onChange(null)}>×</button>
        </>
      ) : (
        <label className="bbp-imgzone-placeholder">
          <input type="file" accept="image/*" style={{ display: "none" }} onChange={(e) => { handleFile(e.target.files[0]); e.target.value = ""; }} />
          <span>{busy ? "Loading…" : error ? error : `+ ${label}`}</span>
        </label>
      )}
    </div>
  );
}

// Type-to-filter brand picker (replaces the plain <select> everywhere a brand
// is chosen). `brands` is whatever the caller wants selectable - the caller
// decides about hidden brands; this component only searches and ranks them:
// prefix matches first, then other substring matches, each in ABC order, and
// the full ABC list when nothing is typed. Keyboard: Up/Down to move, Enter to
// choose, Esc to close. `emptyLabel` adds a "no brand" row ("All Brands" /
// "— Select Brand —") at the top of the unfiltered list.
function BrandPicker({ brands, value, onChange, emptyLabel, placeholder = "Search brand…", ariaLabel = "Brand" }) {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState("");
  const [active, setActive] = useState(0);
  const inputRef = useRef(null);
  const listRef = useRef(null);

  const selected = brands.find((b) => b.id === value) || null;
  const q = normalizeBrandForSearch(query);

  const rows = useMemo(() => {
    const base = [...brands].sort(compareBrandsForDisplay);
    if (!q) return emptyLabel ? [{ id: "", name: emptyLabel }, ...base] : base;
    const prefix = [], contains = [];
    base.forEach((b) => {
      const n = normalizeBrandForSearch(b.name);
      if (n.startsWith(q)) prefix.push(b);
      else if (n.includes(q)) contains.push(b);
    });
    return [...prefix, ...contains];
  }, [brands, q, emptyLabel]);

  // Opening highlights the current choice; typing highlights the best match.
  useEffect(() => {
    if (!open) return;
    const idx = rows.findIndex((r) => r.id === (value || ""));
    setActive(!q && idx >= 0 ? idx : 0);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open, q]);

  useEffect(() => {
    const list = listRef.current, el = list?.children[active];
    if (!open || !list || !el) return;
    if (el.offsetTop < list.scrollTop) list.scrollTop = el.offsetTop;
    else if (el.offsetTop + el.offsetHeight > list.scrollTop + list.clientHeight) {
      list.scrollTop = el.offsetTop + el.offsetHeight - list.clientHeight;
    }
  }, [active, open]);

  const close = () => { setOpen(false); setQuery(""); };
  const choose = (row) => {
    onChange(row.id);
    close();
    inputRef.current?.blur();
  };
  const onKeyDown = (e) => {
    if (e.key === "ArrowDown") {
      e.preventDefault();
      if (!open) setOpen(true);
      else setActive((a) => Math.min(a + 1, rows.length - 1));
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      if (!open) setOpen(true);
      else setActive((a) => Math.max(a - 1, 0));
    } else if (e.key === "Enter") {
      if (open) { e.preventDefault(); if (rows[active]) choose(rows[active]); }
    } else if (e.key === "Escape") {
      if (open) { e.preventDefault(); close(); inputRef.current?.blur(); }
    }
  };

  const shownName = selected ? selected.name : (!value && emptyLabel ? emptyLabel : "");
  return (
    <div className="bbp-brandpicker">
      <input
        ref={inputRef}
        className="bbp-brandpicker-input"
        type="text"
        role="combobox"
        aria-label={ariaLabel}
        aria-expanded={open}
        aria-autocomplete="list"
        autoComplete="off"
        autoCapitalize="off"
        autoCorrect="off"
        spellCheck={false}
        enterKeyHint="done"
        value={open ? query : shownName}
        placeholder={open ? (shownName || placeholder) : placeholder}
        onFocus={(e) => { setQuery(""); setOpen(true); e.target.select(); }}
        onChange={(e) => { setQuery(e.target.value); if (!open) setOpen(true); }}
        onKeyDown={onKeyDown}
        onBlur={close}
      />
      <span className="bbp-brandpicker-caret" aria-hidden="true">▾</span>
      {open && (
        // mousedown must not blur the input, or the list would close before the click lands.
        <ul className="bbp-brandpicker-list" role="listbox" ref={listRef} onMouseDown={(e) => e.preventDefault()}>
          {rows.length === 0 && <li className="bbp-brandpicker-none">No matching brand</li>}
          {rows.map((r, i) => (
            <li
              key={r.id || "__empty"}
              role="option"
              aria-selected={r.id === (value || "")}
              className={`bbp-brandpicker-item${i === active ? " is-active" : ""}${r.id === (value || "") ? " is-selected" : ""}`}
              onMouseEnter={() => setActive(i)}
              onClick={() => choose(r)}
            >
              {r.name}
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}

function OrdersPane({ masters, sortedSeasons, orders, setOrders, seasonId, setSeasonId, setModal }) {
  const [view, setView] = useState("list");
  const [editingId, setEditingId] = useState(null);
  const [form, setForm] = useState(blankOrderForm());
  const [filterBrandId, setFilterBrandId] = useState("");
  const [exportBrandId, setExportBrandId] = useState("");
  const [exportSeasonId, setExportSeasonId] = useState("");

  // Unsaved-form draft, kept on this device (encrypted, IndexedDB) so work in
  // progress - photos especially - survives iOS discarding a backgrounded tab,
  // a reload, or a dropped connection mid-save. See lib/draftStore.js.
  const [draftSavedAt, setDraftSavedAt] = useState(null);
  const baselineRef = useRef(""); // snapshot of the form as opened, so untouched forms aren't drafted
  const draftGenRef = useRef(0); // bumped on clear so an in-flight write can't resurrect a cleared draft
  useEffect(() => {
    getDraft().then((rec) => setDraftSavedAt(rec?.savedAt || null)).catch(() => {});
  }, []);
  const [visibleCols, setVisibleCols] = useState({
    wsplb: true, erp: true, rp: true, rate: true, cost: true, markup: true, lts: true, memo: true,
  });
  const toggleCol = (key) => setVisibleCols((v) => ({ ...v, [key]: !v[key] }));
  const sizeSystems = masters.sizeSystems || DEFAULT_SIZE_SYSTEMS;
  const importTemplates = masters.importTemplates || DEFAULT_IMPORT_TEMPLATES;

  const [bulkBrandId, setBulkBrandId] = useState("");
  const [bulkSeasonId, setBulkSeasonId] = useState("");
  const [bulkDelivery, setBulkDelivery] = useState("Aug");
  const [bulkFileName, setBulkFileName] = useState("");
  const [bulkParsedRows, setBulkParsedRows] = useState([]);
  const bulkTemplate = importTemplates.find((t) => t.brandId === bulkBrandId) || null;

  const handleBulkFileChange = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    e.target.value = "";
    if (!bulkBrandId) { setModal({ type: "alert", title: "Missing Brand", message: "Please choose a brand first." }); return; }
    if (!bulkSeasonId) { setModal({ type: "alert", title: "Missing Season", message: "Please choose a season first." }); return; }
    if (!bulkTemplate) {
      setModal({
        type: "alert", title: "No Template",
        message: "This brand has no import template. Set one up in Setup → Import Templates.",
      });
      return;
    }
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array" });
      const sheet = wb.Sheets[bulkTemplate.sheetName] || wb.Sheets[wb.SheetNames[0]];
      if (!sheet) throw new Error("Sheet not found");
      const rows = parseTemplateRows(sheet, bulkTemplate);
      setBulkParsedRows(rows);
      setBulkFileName(file.name);
    } catch (err) {
      setBulkParsedRows([]);
      setBulkFileName("");
      setModal({
        type: "alert", title: "Parse Failed",
        message: `Could not read this file (${err && err.message ? err.message : "unknown error"}).`,
      });
    }
  };

  const confirmBulkImport = () => {
    if (!bulkTemplate || bulkParsedRows.length === 0) return;
    const records = bulkParsedRows.map((row) => {
      const form = {
        ...blankOrderForm(),
        brandId: bulkBrandId,
        seasonId: bulkSeasonId,
        delivery: bulkDelivery,
        model: row.model,
        fabric: row.fabric,
        color: row.color,
        sizeSystem: "custom",
        customSizes: bulkTemplate.sizeColumns.map((sc) => sc.size).join(","),
        sizes: row.sizes,
        currency: bulkTemplate.currency,
        exrate: bulkTemplate.exrate,
        wsp: row.wsp,
        afipcPct: bulkTemplate.afipcPct,
        costPct: bulkTemplate.costPct,
        lts: row.lts,
        note: row.note,
      };
      const t = computeOrderTotals(form);
      const id = `${Date.now()}-${uid()}`;
      return {
        ...form,
        id,
        totalUnits: t.totalUnits,
        wsplb: t.wsplb,
        totalWSP: t.totalWSP,
        totalWSPLB: t.totalWSPLB,
        rp: t.rp,
        erp: t.erp,
        markup: t.markup,
      };
    });
    setOrders((prev) => [...prev, ...records]);
    setModal({ type: "alert", title: "Import Complete", message: `${records.length} order(s) were registered.` });
    setBulkParsedRows([]);
    setBulkFileName("");
    setBulkBrandId("");
    setBulkSeasonId("");
    setView("list");
  };

  const brandMap = useMemo(() => {
    const m = {};
    masters.brands.forEach((b) => (m[b.id] = b));
    return m;
  }, [masters.brands]);
  const seasonMap = useMemo(() => {
    const m = {};
    sortedSeasons.forEach((s) => (m[s.id] = s));
    return m;
  }, [sortedSeasons]);

  // ABC order (case/punctuation/full-width-insensitive - see
  // compareBrandsForDisplay), shared by every brand-picker dropdown in this
  // pane so they're all consistent instead of each showing registration
  // order. Only the list filter and the New/Edit Order form additionally
  // drop inactive brands (per Purchase Plan's "Edit brands" show/hide) - the
  // export and bulk-import pickers intentionally keep showing every brand,
  // since a brand can be deactivated mid-season while its past POs/import
  // template still need to stay reachable.
  const sortedBrands = useMemo(
    () => [...masters.brands].sort(compareBrandsForDisplay),
    [masters.brands]
  );
  // The order form keeps whatever brand the order already has selected even
  // if it's since been hidden - otherwise editing (or duplicating) an order
  // for a now-inactive brand would leave its own Brand field with no
  // matching option to show.
  const brandFormOptions = useMemo(
    () => sortedBrands.filter((b) => b.active || b.id === form.brandId),
    [sortedBrands, form.brandId]
  );
  const brandFilterOptions = useMemo(
    () => sortedBrands.filter((b) => b.active || b.id === filterBrandId),
    [sortedBrands, filterBrandId]
  );

  // Same Brand -> Model# -> Color ordering as the list view (see
  // compareOrdersForDisplay) - previously separate/unsorted, which is why
  // the PDF/print export could show color variants of the same model in a
  // different order (or split apart entirely) from the on-screen list.
  const exportOrders = useMemo(() => {
    const filtered = orders.filter((o) => o.brandId === exportBrandId && o.seasonId === exportSeasonId);
    return [...filtered].sort((a, b) => compareOrdersForDisplay(a, b, brandMap));
  }, [orders, exportBrandId, exportSeasonId, brandMap]);
  const [exportImages, setExportImages] = useState({});
  useEffect(() => {
    let cancelled = false;
    (async () => {
      const entries = await Promise.all(
        exportOrders.map(async (o) => [o.id, await loadOrderImages(o.id)])
      );
      if (!cancelled) setExportImages(Object.fromEntries(entries));
    })();
    return () => { cancelled = true; };
  }, [exportOrders]);

  const [listImages, setListImages] = useState({});
  useEffect(() => {
    let cancelled = false;
    (async () => {
      const entries = await Promise.all(
        orders.map(async (o) => [o.id, await loadOrderImages(o.id)])
      );
      if (!cancelled) setListImages(Object.fromEntries(entries));
    })();
    return () => { cancelled = true; };
  }, [orders]);
  const toggleExportCol = (key) => setExportCols((c) => ({ ...c, [key]: !c[key] }));

  // Short, unique per-brand code used in PO numbers (e.g. "BPX"). Collisions
  // (two brands landing on the same code) get a numeric suffix in brand order.
  const brandCodeMap = useMemo(() => {
    const map = {};
    const used = new Set();
    masters.brands.forEach((b) => {
      const base = brandInitials(b.name) || "X";
      let code = base;
      let n = 2;
      while (used.has(code)) { code = `${base}${n}`; n++; }
      used.add(code);
      map[b.id] = code;
    });
    return map;
  }, [masters.brands]);

  // Auto-numbered purchase orders: one counter per brand+season, bumped each
  // time a document is actually issued (Excel/PDF), so re-issuing a revision
  // the same day still gets a distinct, traceable number.
  const [poNumbers, setPoNumbers] = useState({});
  useEffect(() => {
    (async () => {
      try {
        const r = await window.storage.get("bybrand:ponumbers", false);
        if (r && r.value) setPoNumbers(JSON.parse(r.value));
      } catch (err) { /* no PO numbers issued yet */ }
    })();
  }, []);
  const poKey = `${exportBrandId}|${exportSeasonId}`;
  const poNextRev = (poNumbers[poKey] || 0) + 1;
  const poNumber = (brandForPo, seasonForPo, rev) => {
    const yy = seasonForPo ? String(seasonForPo.year % 100).padStart(2, "0") : "";
    const code = brandCodeMap[brandForPo?.id] || "";
    return `${yy}${seasonForPo?.type ?? ""}-${code}-${String(rev).padStart(2, "0")}`;
  };
  const issuePoNumber = async () => {
    const updated = { ...poNumbers, [poKey]: poNextRev };
    setPoNumbers(updated);
    try { await window.storage.set("bybrand:ponumbers", JSON.stringify(updated), false); } catch (err) { /* will retry on next issue */ }
    return poNextRev;
  };


  const startNew = () => {
    setEditingId(null);
    const defaultBrandId = masters.brands.find((b) => b.active)?.id || masters.brands[0]?.id || "";
    const brand = brandMap[defaultBrandId];
    const currency = brand ? brand.currency : "EUR";
    const blank = blankOrderForm();
    const ipc = parseDefaultIpcPct(brand?.defaultIpcPct);
    const next = {
      ...blank,
      brandId: defaultBrandId,
      seasonId: seasonId || sortedSeasons[0]?.id || "",
      currency,
      exrate: DEFAULT_RATES[currency] || 165,
      afipcPct: ipc !== null ? ipc : blank.afipcPct,
    };
    setForm(next);
    baselineRef.current = JSON.stringify({ editingId: null, form: next });
    setView("form");
  };

  const [lightbox, setLightbox] = useState(null);
  const [loadingEditId, setLoadingEditId] = useState(null);
  const startEdit = async (order) => {
    setLoadingEditId(order.id);
    const images = await loadOrderImages(order.id);
    const next = { ...blankOrderForm(), ...order, ...images };
    setEditingId(order.id);
    setForm(next);
    baselineRef.current = JSON.stringify({ editingId: order.id, form: next });
    setLoadingEditId(null);
    setView("form");
  };

  // Same as startEdit, but leaves editingId null so submitOrder treats it as
  // a brand-new order (fresh id, appended rather than overwriting) - nothing
  // is written to `orders` until the user actually saves, so the original
  // order is untouched unless/until they do.
  const duplicateOrder = async (order) => {
    setLoadingEditId(order.id);
    const images = await loadOrderImages(order.id);
    const next = { ...blankOrderForm(), ...order, ...images };
    setEditingId(null);
    setForm(next);
    baselineRef.current = JSON.stringify({ editingId: null, form: next });
    setLoadingEditId(null);
    setView("form");
  };

  /* ---- unsaved-form draft (on-device, encrypted) ---- */
  useEffect(() => {
    if (view !== "form") return undefined;
    const timer = setTimeout(async () => {
      const gen = draftGenRef.current;
      const snapshot = JSON.stringify({ editingId, form });
      if (snapshot === baselineRef.current) return; // nothing entered yet
      try {
        const v = await encryptLocal(snapshot);
        if (gen !== draftGenRef.current) return; // cleared while encrypting
        const savedAt = Date.now();
        await putDraft({ v, savedAt });
        if (gen !== draftGenRef.current) { clearDraft().catch(() => {}); return; }
        setDraftSavedAt(savedAt);
      } catch { /* drafts are best-effort - never block the form */ }
    }, 1000);
    return () => clearTimeout(timer);
  }, [view, form, editingId]);

  const dropDraft = async () => {
    draftGenRef.current += 1;
    setDraftSavedAt(null);
    try { await clearDraft(); } catch { /* nothing to clean up */ }
  };

  const restoreDraft = async () => {
    try {
      const rec = await getDraft();
      const data = JSON.parse(await decryptLocal(rec.v));
      // An edit draft for an order that has since been deleted becomes a new order.
      const stillThere = data.editingId && orders.some((o) => o.id === data.editingId);
      setEditingId(stillThere ? data.editingId : null);
      setForm({ ...blankOrderForm(), ...data.form });
      baselineRef.current = "";
      setView("form");
    } catch {
      setModal({
        type: "alert",
        title: "Draft Unavailable",
        message: "The saved draft could not be restored (it may have been saved under a different password). You can discard it from the list.",
      });
    }
  };

  const handleBrandChange = (brandId) => {
    const brand = brandMap[brandId];
    const currency = brand ? brand.currency : form.currency;
    const ipc = parseDefaultIpcPct(brand?.defaultIpcPct);
    setForm((f) => ({
      ...f,
      brandId,
      currency,
      exrate: DEFAULT_RATES[currency] || f.exrate,
      afipcPct: ipc !== null ? ipc : f.afipcPct,
    }));
  };

  const setSize = (size, qty) => {
    setForm((f) => ({ ...f, sizes: { ...f.sizes, [size]: qty === "" ? "" : Number(qty) } }));
  };

  const totals = computeOrderTotals(form);

  const submitOrder = async () => {
    if (!form.brandId) { setModal({ type: "alert", title: "Missing Brand", message: "Please choose a brand." }); return; }
    if (!form.seasonId) { setModal({ type: "alert", title: "Missing Season", message: "Please choose a season." }); return; }
    if (!form.model.trim()) { setModal({ type: "alert", title: "Missing Model#", message: "Please enter a Model#." }); return; }

    const t = computeOrderTotals(form);
    const id = editingId || `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
    const { rest, images } = splitOrderImages(form);
    const record = {
      ...rest,
      id,
      totalUnits: t.totalUnits,
      wsplb: t.wsplb,
      totalWSP: t.totalWSP,
      totalWSPLB: t.totalWSPLB,
      rp: t.rp,
      erp: t.erp,
      markup: t.markup,
    };
    try {
      await saveOrderImages(id, images);
    } catch (err) {
      setModal({
        type: "alert",
        title: "Photos Didn't Save",
        message: `The order's other details were saved, but its photos could not be (${err && err.message ? err.message : "unknown error"}). This usually means the combined photos are too large - try removing one or two and saving again.`,
      });
    }
    setOrders((prev) => {
      if (editingId) return prev.map((o) => (o.id === editingId ? record : o));
      return [...prev, record];
    });
    // Only now - after the save above actually completed - is the on-device
    // draft safe to drop. If that await hangs or the tab dies first, the draft
    // is still there to restore.
    dropDraft();
    setView("list");
  };

  const deleteOrder = (id) => {
    setModal({
      type: "confirm",
      title: "Delete Order",
      message: "Delete this order? This also removes it from the Actual figures it fed into.",
      danger: true,
      confirmLabel: "Delete",
      onConfirm: () => {
        setOrders((prev) => prev.filter((o) => o.id !== id));
        saveOrderImages(id, {}).catch(() => { /* best-effort cleanup */ });
      },
    });
  };

  // Same Brand -> Model# -> Color ordering used everywhere orders are
  // listed (see compareOrdersForDisplay) - previously this was unsorted,
  // just insertion order, i.e. whatever order they were saved in.
  const visibleOrders = useMemo(() => {
    const filtered = orders.filter((o) => !filterBrandId || o.brandId === filterBrandId);
    return [...filtered].sort((a, b) => compareOrdersForDisplay(a, b, brandMap));
  }, [orders, filterBrandId, brandMap]);

  const sizeList = getOrderSizeList(form, sizeSystems);

  if (view === "export") {
    const brand = brandMap[exportBrandId];
    const season = seasonMap[exportSeasonId];
    const totals = exportOrders.reduce(
      (acc, o) => ({
        units: acc.units + (o.totalUnits || 0),
        wsp: acc.wsp + (o.totalWSP || 0),
        wsplb: acc.wsplb + (o.totalWSPLB || 0),
        erp: acc.erp + (o.erp || 0),
      }),
      { units: 0, wsp: 0, wsplb: 0, erp: 0 }
    );
    // Follow the brand's current Setup currency, not the value frozen onto
    // each order at creation time (same rule as the Orders list).
    const currencyLabel = brand?.currency || exportOrders[0]?.currency || "EUR";
    const accCols = ["acc1", "acc2", "acc3", "acc4"].filter((key) =>
      exportOrders.some((o) => (o[key] && o[key].trim()) || o["img" + key.charAt(0).toUpperCase() + key.slice(1)])
    );

    const sizeCols = collectSizeColumns(exportOrders);

    const handleDownloadXLSX = async () => {
      const po = poNumber(brand, season, poNextRev);
      const wb = XLSX.utils.book_new();
      const rows = [];
      rows.push([`${season?.label || ""} ${brand?.name || ""} Purchase Order`]);
      rows.push([`PO#: ${po}`]);
      const accHeaders = accCols.map((_, i) => `Acc-${i + 1}`);
      const optHeaders = [
        visibleCols.wsplb && "Total WSP+IPC",
        visibleCols.erp && "TTL ERP",
        visibleCols.rp && "RP",
        visibleCols.rate && "Exchange Rate",
        visibleCols.cost && "Cost %",
        visibleCols.markup && "Mark Up",
      ].filter(Boolean);
      rows.push([
        "#", "Delivery", "Item", "Model#", "Main Fabric", "Color",
        ...accHeaders, ...sizeCols, "Total Units", "WSP", "Total WSP",
        ...optHeaders, "Production Note",
        ...(visibleCols.memo ? ["Internal Memo"] : []),
        ...(visibleCols.lts ? ["LTS"] : []),
      ]);
      exportOrders.forEach((o, i) => {
        const optVals = [
          visibleCols.wsplb && o.totalWSPLB,
          visibleCols.erp && o.erp,
          visibleCols.rp && o.rp,
          visibleCols.rate && o.exrate,
          visibleCols.cost && o.costPct,
          visibleCols.markup && (o.markup ? `${o.markup.toFixed(2)}x` : ""),
        ].filter((v) => v !== false);
        rows.push([
          i + 1, o.delivery, o.item, o.model, o.fabric, o.color,
          ...accCols.map((key) => o[key]),
          ...sizeCols.map((s) => (o.sizes && o.sizes[s]) || 0),
          o.totalUnits, o.wsp, o.totalWSP,
          ...optVals, o.note,
          ...(visibleCols.memo ? [o.memo] : []),
          ...(visibleCols.lts ? [o.lts] : []),
        ]);
      });
      const optBlanks = optHeaders.map(() => "");
      rows.push([
        "", "", "TOTAL", "", "", "", ...accCols.map(() => ""), ...sizeCols.map(() => ""), totals.units, "", totals.wsp,
        ...optBlanks.map((_, i) => (optHeaders[i] === "TTL ERP" ? totals.erp : optHeaders[i] === "Total WSP+IPC" ? totals.wsplb : "")),
        "", ...(visibleCols.memo ? [""] : []), ...(visibleCols.lts ? [""] : []),
      ]);
      const ws = XLSX.utils.aoa_to_sheet(rows);
      ws["!cols"] = [
        { wch: 4 }, { wch: 9 }, { wch: 5 }, { wch: 16 }, { wch: 24 }, { wch: 16 },
        ...accCols.map(() => ({ wch: 16 })), ...sizeCols.map(() => ({ wch: 6 })), { wch: 9 }, { wch: 8 }, { wch: 10 },
        ...optHeaders.map(() => ({ wch: 10 })), { wch: 24 },
        ...(visibleCols.memo ? [{ wch: 20 }] : []),
        ...(visibleCols.lts ? [{ wch: 6 }] : []),
      ];
      XLSX.utils.book_append_sheet(wb, ws, "Purchase Order");
      const filename = `${po}.xlsx`.replace(/\s+/g, "_");
      await issuePoNumber();
      XLSX.writeFile(wb, filename);
    };

    return (
      <div className="bbp-pane">
        <header className="bbp-pane-head bbp-noprint">
          <div>
            <div className="bbp-eyebrow">Orders</div>
            <h1 className="bbp-title">Export / Print</h1>
          </div>
          <div className="bbp-headctrls">
            <button className="bbp-btn bbp-btn--ghost" onClick={() => setView("list")}>← Back to List</button>
          </div>
        </header>

        <div className="bbp-ordercard bbp-noprint">
          <div className="bbp-ordergrid bbp-ordergrid--3">
            <div className="bbp-field">
              <label>Brand</label>
              <BrandPicker brands={sortedBrands} value={exportBrandId} onChange={setExportBrandId} />
            </div>
            <div className="bbp-field">
              <label>Season</label>
              <select className="bbp-select" value={exportSeasonId} onChange={(e) => setExportSeasonId(e.target.value)}>
                {sortedSeasons.map((s) => <option key={s.id} value={s.id}>{s.label}</option>)}
              </select>
            </div>
          </div>
        </div>

        <div className="bbp-ordercard bbp-noprint">
          <div className="bbp-colcheckhead">
            <h3>Columns to Include</h3>
            <div className="bbp-colcheckbulk">
              <button
                type="button"
                className="bbp-iconbtn"
                onClick={() => setVisibleCols({ wsplb: true, erp: true, rp: true, rate: true, cost: true, markup: true, lts: true, memo: true })}
              >
                Show All
              </button>
              <button
                type="button"
                className="bbp-iconbtn"
                onClick={() => setVisibleCols({ wsplb: false, erp: false, rp: false, rate: false, cost: false, markup: false, lts: false, memo: false })}
              >
                Hide All
              </button>
            </div>
          </div>
          <div className="bbp-colcheckrow">
            {[
              ["wsplb", "Total WSP+IPC"], ["erp", "TTL ERP"], ["rp", "RP"], ["rate", "Exchange Rate"],
              ["cost", "Cost %"], ["markup", "Mark Up"], ["lts", "LTS"], ["memo", "Internal Memo"],
            ].map(([key, label]) => (
              <label className="bbp-check" key={key}>
                <input type="checkbox" checked={visibleCols[key]} onChange={() => toggleCol(key)} />
                {label}
              </label>
            ))}
          </div>
        </div>

        <div className="bbp-orderactions bbp-noprint">
          <button className="bbp-btn" onClick={handleDownloadXLSX}>Download Excel (.xlsx)</button>
          <button
            className="bbp-btn bbp-btn--ghost"
            onClick={async () => {
              await issuePoNumber();
              // Most browsers' print dialog suggests document.title (with
              // ".pdf" appended) as the default filename for "Save as PDF" -
              // there's no other way to hand the browser a filename here,
              // since this isn't a programmatic PDF export.
              //
              // window.print() is NOT guaranteed to block until the dialog
              // closes (it doesn't here, at least with "Microsoft Print to
              // PDF" as the destination) - restoring the title right after
              // calling it was resetting document.title before the OS print
              // dialog ever read it, so the filename field never actually
              // changed. Wait for the "afterprint" event instead (fires once
              // the print flow - saved or canceled - actually finishes),
              // with a timeout fallback in case some browser/destination
              // combination never fires it.
              const seasonShort = season ? `${String(season.year % 100).padStart(2, "0")}${season.type}` : "";
              const brandPart = sanitizeForFilename(brand?.name) || "Brand";
              const originalTitle = document.title;
              document.title = `Purchase_Order_Submission_-_T_O_Kochi__Japan${seasonShort}_${brandPart}`;
              let restored = false;
              const restoreTitle = () => {
                if (restored) return;
                restored = true;
                document.title = originalTitle;
                window.removeEventListener("afterprint", restoreTitle);
              };
              window.addEventListener("afterprint", restoreTitle);
              setTimeout(restoreTitle, 10000);
              window.print();
            }}
          >
            Save as PDF
          </button>
        </div>

        <div className="bbp-exportpreview">
          <div className="bbp-exportheader">
            <div className="bbp-exportbrandrow">
              <img className="bbp-exportlogo" src={`${import.meta.env.BASE_URL}logo-to.png`} alt="T.O" />
              <div className="bbp-exportdoctype">Purchase Order</div>
            </div>
            <div className="bbp-exportheader-center">
              <div className="bbp-exportbrand">{brand?.name || "—"}</div>
              <div className="bbp-exportsub">{season?.label || "—"}</div>
            </div>
            <div className="bbp-exportmeta">
              <div>PO#: {poNumber(brand, season, poNextRev)}</div>
              <div>DATE: {new Date().toLocaleDateString("ja-JP")}</div>
              <div>ITEMS: {exportOrders.length}</div>
              <div>TOTAL UNITS: {totals.units}</div>
              <div>TOTAL WSP: {currencyLabel} {fmt2(totals.wsp)}</div>
            </div>
          </div>

          <div className="bbp-exportinfo">
            <div className="bbp-exportinfo-col">
              <div className="bbp-exportinfo-label">Ordered by</div>
              <div>T.O Company</div>
              <div>Contact: Shinya Okazaki</div>
              <div>okazaki@to1981.com</div>
              <div>+81-90-8281-1250</div>
            </div>
            <div className="bbp-exportinfo-col">
              <div className="bbp-exportinfo-label">Ship to</div>
              <div>T.O co., ltd.</div>
              <div>#201 Lotus Coat, 3-11-17 Harimayacho, Kochi, Japan 780-0822</div>
              <div>+81-90-8281-1250</div>
            </div>
            <div className="bbp-exportinfo-col">
              <div className="bbp-exportinfo-label">Shipping / Export</div>
              <div>Contact: Saki Sugimura</div>
              <div>saki@to1981.com</div>
              <div>+81 90 9770 3174</div>
            </div>
            <div className="bbp-exportinfo-col">
              <div className="bbp-exportinfo-label">Courier Accounts</div>
              <div>DHL Account: 588199549</div>
              <div>UPS Account: A9998E</div>
            </div>
          </div>

          {exportOrders.length === 0 ? (
            <div className="bbp-empty">No orders for this brand and season yet.</div>
          ) : (
            <>
              <div className="bbp-ordlist bbp-ordlist--compact">
                {exportOrders.map((o, i) => {
                  const imgs = exportImages[o.id] || {};
                  const swatchSlots = [
                    { key: "fabric", label: "Main Fabric", img: imgs.imgFabric, text: o.fabric },
                    ...["acc1", "acc2", "acc3", "acc4"].map((key) => {
                      const imgKey = "img" + key.charAt(0).toUpperCase() + key.slice(1);
                      return { key, label: `Accessories ${key.slice(3)}`, img: imgs[imgKey], text: o[key] };
                    }),
                  ];
                  const cur = currencyLabel; // brand's current Setup currency, not the order's frozen one
                  const pricingItems = [
                    { key: "wsp", label: "WSP", value: o.wsp ? `${cur === "JPY" ? "¥" : cur + " "}${fmt2(o.wsp)}` : "—" },
                    { key: "totalwsp", label: "Total WSP", value: o.totalWSP ? `${cur === "JPY" ? "¥" : cur + " "}${fmt2(o.totalWSP)}` : "—" },
                    visibleCols.erp && { key: "erp", label: "TTL ERP", value: o.erp ? `¥${fmtJPY(o.erp)}` : "—" },
                    visibleCols.rate && { key: "rate", label: "Rate", value: o.exrate || "—" },
                    visibleCols.cost && { key: "cost", label: "Cost %", value: o.costPct ? `${o.costPct}%` : "—" },
                  ].filter(Boolean);
                  const retailItems = [
                    visibleCols.rp && { key: "rp", label: "RP", value: o.rp ? `¥${fmtJPY(o.rp)}` : "—" },
                    visibleCols.wsplb && { key: "wsplb", label: "Total WSP+IPC", value: o.totalWSPLB ? `${cur === "JPY" ? "¥" : cur + " "}${fmt2(o.totalWSPLB)}` : "—" },
                    visibleCols.markup && { key: "markup", label: "Mark Up", value: o.markup ? `${o.markup.toFixed(2)}x` : "—" },
                  ].filter(Boolean);

                  return (
                    <div className="bbp-ordlcard bbp-ordlcard--compact" key={o.id}>
                      <div className="bbp-ordlcard-photo">
                        <div className="bbp-ordlcard-tag">#{i + 1}</div>
                        {imgs.imgModel && (
                          <div className="bbp-ordlcard-img">
                            <SafeImg src={imgs.imgModel} onOpen={setLightbox} />
                          </div>
                        )}
                      </div>

                      <div className="bbp-ordlcard-body">
                        <div className="bbp-ordlcard-headrow">
                          <div className="bbp-ordlcard-headtext">
                            <div className="bbp-ordlcard-eyebrow">{o.item}</div>
                            <div className="bbp-ordlcard-modelrow">
                              <span className="bbp-ordlcard-model">{o.model || "—"}</span>
                              <span className="bbp-ordlcard-color">{o.color || "—"}</span>
                            </div>
                          </div>
                          <div className="bbp-sizechiprow">
                            {(() => {
                              // This order's own size run (same rule as the Orders list) -
                              // not the union of every order's sizes, which put sizes the
                              // order never used on every card. Any ordered size that isn't
                              // in its size system's list (e.g. system changed afterwards)
                              // is appended so the chips always add up to Total.
                              const run = trimSizeRangeToOrdered(getOrderSizeList(o, sizeSystems), o.sizes);
                              const extra = Object.keys(o.sizes || {}).filter((k) => Number(o.sizes[k]) > 0 && !run.includes(k));
                              return extra.length ? [...run, ...sortSizeKeys(extra)] : run;
                            })().map((s) => {
                              const qty = Number(o.sizes?.[s]) || 0;
                              return (
                                <div className="bbp-sizechip" key={s}>
                                  <span className="bbp-sizechip-label">{s}</span>
                                  <span className="bbp-sizechip-qty">{qty > 0 ? qty : "—"}</span>
                                </div>
                              );
                            })}
                            <div className="bbp-sizechip bbp-sizechip--total">
                              <span className="bbp-sizechip-label">Total</span>
                              <span className="bbp-sizechip-qty">{o.totalUnits || 0}</span>
                            </div>
                          </div>
                        </div>

                        <div className="bbp-ordlcard-detailrow">
                          <div className="bbp-ordlcard-detailcol bbp-ordlcard-detailcol--swatches">
                            <div className="bbp-ordlcard-collabel">Details</div>
                            <div className="bbp-ordlcard-swatchgrid">
                              {swatchSlots.map((s, idx) => {
                                if (!s.img && !s.text) return null;
                                return (
                                  <div className="bbp-ordlcard-swatch" key={s.key}>
                                    {s.img && (
                                      <div className="bbp-ordlcard-swatch-img">
                                        <SafeImg src={s.img} onOpen={setLightbox} />
                                      </div>
                                    )}
                                    {(s.text || s.img) && (
                                      <div className="bbp-ordlcard-swatch-txt">
                                        <span className="bbp-ordlcard-badge">{CIRCLED_NUMBERS[idx]}</span>
                                        {s.text || "Additional Detail (Option)"}
                                      </div>
                                    )}
                                  </div>
                                );
                              })}
                            </div>
                          </div>

                          <div className="bbp-ordlcard-detailcol">
                            <div className="bbp-ordlcard-collabel">Pricing</div>
                            {pricingItems.map((n) => (
                              <div className="bbp-ordlcard-numitem" key={n.key}>
                                <span>{n.label}</span>
                                <strong>{n.value}</strong>
                              </div>
                            ))}
                          </div>

                          {retailItems.length > 0 && (
                            <div className="bbp-ordlcard-detailcol">
                              <div className="bbp-ordlcard-collabel">Retail Price</div>
                              {retailItems.map((n) => (
                                <div className="bbp-ordlcard-numitem" key={n.key}>
                                  <span>{n.label}</span>
                                  <strong>{n.value}</strong>
                                </div>
                              ))}
                            </div>
                          )}

                          <div className="bbp-ordlcard-deliv">
                            <div className="bbp-ordlcard-delivitem">
                              <span>Delivery</span>
                              <strong>{o.delivery || "—"}</strong>
                            </div>
                            {visibleCols.lts && (
                              <div className="bbp-ordlcard-delivitem">
                                <span>LTS</span>
                                <strong>{o.lts || "—"}</strong>
                              </div>
                            )}
                          </div>
                        </div>

                        {o.note && <div className="bbp-ordlcard-memo">Note: {o.note}</div>}
                        {visibleCols.memo && o.memo && <div className="bbp-ordlcard-memo">Memo: {o.memo}</div>}
                      </div>
                    </div>
                  );
                })}
              </div>
              <div className="bbp-exporttotals">
                <div>TTL Units: {totals.units}</div>
                <div>Total WSP: {currencyLabel} {fmt2(totals.wsp)}</div>
                {visibleCols.wsplb && <div>Total WSP+IPC: {currencyLabel} {fmt2(totals.wsplb)}</div>}
                {visibleCols.erp && <div className="bbp-exporttotals-main">TTL ERP: ¥{fmtJPY(totals.erp)}</div>}
              </div>
            </>
          )}
        </div>
        {lightbox && (
          <div className="bbp-lightbox" onClick={() => setLightbox(null)}>
            <img src={lightbox} alt="" />
          </div>
        )}
      </div>
    );
  }

  if (view === "bulkimport") {
    return (
      <div className="bbp-pane">
        <header className="bbp-pane-head">
          <div>
            <div className="bbp-eyebrow">Orders</div>
            <h1 className="bbp-title">Bulk Import from Excel</h1>
          </div>
          <div className="bbp-headctrls">
            <button className="bbp-btn bbp-btn--ghost" onClick={() => setView("list")}>← Back to List</button>
          </div>
        </header>

        <section className="bbp-ordercard">
          <h3>Brand &amp; Season</h3>
          <div className="bbp-ordergrid bbp-ordergrid--4">
            <div className="bbp-field">
              <label>Brand</label>
              <BrandPicker
                brands={sortedBrands}
                value={bulkBrandId}
                emptyLabel="— Select Brand —"
                onChange={(id) => { setBulkBrandId(id); setBulkParsedRows([]); setBulkFileName(""); }}
              />
            </div>
            <div className="bbp-field">
              <label>Season</label>
              <select className="bbp-select" value={bulkSeasonId} onChange={(e) => setBulkSeasonId(e.target.value)}>
                {sortedSeasons.map((s) => <option key={s.id} value={s.id}>{s.label}</option>)}
              </select>
            </div>
            <div className="bbp-field">
              <label>Delivery Month</label>
              <select className="bbp-select" value={bulkDelivery} onChange={(e) => setBulkDelivery(e.target.value)}>
                {MONTHS.map((m) => <option key={m} value={m}>{m}</option>)}
              </select>
            </div>
            <div className="bbp-field">
              <label>Excel File</label>
              <input type="file" accept=".xlsx,.xls" onChange={handleBulkFileChange} disabled={!bulkBrandId || !bulkSeasonId} />
            </div>
          </div>
          {bulkBrandId && !bulkTemplate && (
            <div className="bbp-importwarn">
              No import template is set up for this brand yet. Add one in Setup → Import Templates.
            </div>
          )}
          {bulkTemplate && (
            <div className="bbp-importinfo">
              Template: Sheet "{bulkTemplate.sheetName}", header row {bulkTemplate.headerRow}, data from row {bulkTemplate.dataStartRow}.
            </div>
          )}
        </section>

        {bulkParsedRows.length > 0 && (
          <section className="bbp-ordercard">
            <h3>Preview ({bulkParsedRows.length} order(s) from {bulkFileName})</h3>
            <div className="bbp-tablewrap">
              <table className="bbp-table">
                <thead>
                  <tr>
                    <th>Row</th><th>Model#</th><th>Main Fabric</th><th>Color</th>
                    <th>WSP</th><th>Total Qty</th><th>LTS</th><th>Note</th>
                  </tr>
                </thead>
                <tbody>
                  {bulkParsedRows.map((row) => (
                    <tr key={row.rowNum}>
                      <td>{row.rowNum}</td>
                      <td>{row.model}</td>
                      <td>{row.fabric}</td>
                      <td>{row.color}</td>
                      <td className="bbp-td-num">{row.wsp}</td>
                      <td className="bbp-td-num">{Object.values(row.sizes).reduce((a, b) => a + b, 0)}</td>
                      <td>{row.lts}</td>
                      <td>{row.note}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="bbp-orderactions">
              <button className="bbp-btn" onClick={confirmBulkImport}>Register {bulkParsedRows.length} Order(s)</button>
              <button className="bbp-btn bbp-btn--ghost" onClick={() => { setBulkParsedRows([]); setBulkFileName(""); }}>Cancel</button>
            </div>
          </section>
        )}
      </div>
    );
  }

  if (view === "form") {
    return (
      <div className="bbp-pane bbp-orderformpane">
        <header className="bbp-pane-head">
          <div>
            <div className="bbp-eyebrow">Orders</div>
            <h1 className="bbp-title">{editingId ? "Edit Order" : "New Order"}</h1>
          </div>
          <div className="bbp-headctrls">
            <button className="bbp-btn bbp-btn--ghost" onClick={() => setView("list")}>← Back to List</button>
          </div>
        </header>

        {/* Mobile only (see .bbp-ordpricebar CSS) - pins the key computed
            totals to the bottom of the viewport so they stay visible while
            filling in fields further up the form, instead of only being
            reachable by scrolling down to the Pricing section. */}
        <div className="bbp-ordpricebar">
          <div className="bbp-ordpricebar-item"><span>RP</span><strong>¥{fmtJPY(totals.rp)}</strong></div>
          <div className="bbp-ordpricebar-item"><span>Mark Up</span><strong>{totals.markup ? `${totals.markup.toFixed(2)}x` : "—"}</strong></div>
          <div className="bbp-ordpricebar-item"><span>TTL ERP</span><strong>¥{fmtJPY(totals.erp)}</strong></div>
        </div>

        <section className="bbp-ordercard">
          <h3>Brand &amp; Season</h3>
          <div className="bbp-ordergrid bbp-ordergrid--3">
            <div className="bbp-field">
              <label>Brand</label>
              <BrandPicker brands={brandFormOptions} value={form.brandId} onChange={handleBrandChange} />
            </div>
            <div className="bbp-field">
              <label>Season</label>
              <select className="bbp-select" value={form.seasonId} onChange={(e) => setForm((f) => ({ ...f, seasonId: e.target.value }))}>
                {sortedSeasons.map((s) => <option key={s.id} value={s.id}>{s.label}</option>)}
              </select>
            </div>
            <div className="bbp-field">
              <label>Delivery Month</label>
              <select className="bbp-select" value={form.delivery} onChange={(e) => setForm((f) => ({ ...f, delivery: e.target.value }))}>
                {MONTHS.map((m) => <option key={m} value={m}>{m}</option>)}
              </select>
            </div>
          </div>
        </section>

        <section className="bbp-ordercard">
          <h3>Basic Information</h3>
          <div className="bbp-ordergrid bbp-ordergrid--3">
            <div className="bbp-field">
              <label>Item Type</label>
              <select className="bbp-select" value={form.item} onChange={(e) => setForm((f) => ({ ...f, item: e.target.value }))}>
                {(masters.itemTypes || ITEM_TYPES).map((t) => <option key={t} value={t}>{t}</option>)}
              </select>
            </div>
            <div className="bbp-field bbp-field--span2">
              <label>Model#</label>
              <div className="bbp-withimg">
                <ImageDropZone label="Photo" value={form.imgModel} onChange={(v) => setForm((f) => ({ ...f, imgModel: v }))} />
                <input className="bbp-textinput" value={form.model} placeholder="e.g. EV12S09" onChange={(e) => setForm((f) => ({ ...f, model: e.target.value }))} />
              </div>
            </div>
          </div>
        </section>

        <section className="bbp-ordercard">
          <h3>Fabric &amp; Color</h3>
          <div className="bbp-ordergrid bbp-ordergrid--2">
            <div className="bbp-field">
              <label>Main Fabric</label>
              <div className="bbp-withimg">
                <ImageDropZone label="Photo" value={form.imgFabric} onChange={(v) => setForm((f) => ({ ...f, imgFabric: v }))} />
                <textarea className="bbp-textarea" rows={4} value={form.fabric} placeholder="e.g. 70.200.600 SINUSOIDE" onChange={(e) => setForm((f) => ({ ...f, fabric: e.target.value }))} />
              </div>
            </div>
            <div className="bbp-field">
              <label>Color</label>
              <textarea className="bbp-textarea" rows={4} value={form.color} placeholder="e.g. deep teal, hand wash" onChange={(e) => setForm((f) => ({ ...f, color: e.target.value }))} />
            </div>
          </div>
        </section>

        <section className="bbp-ordercard">
          <h3>Garment Accessories</h3>
          <div className="bbp-ordergrid bbp-ordergrid--2">
            {["acc1", "acc2", "acc3", "acc4"].map((key, i) => (
              <div className="bbp-field" key={key}>
                <label>Accessories {i + 1}</label>
                <div className="bbp-withimg">
                  <ImageDropZone label="Photo" value={form["img" + key.charAt(0).toUpperCase() + key.slice(1)]} onChange={(v) => setForm((f) => ({ ...f, ["img" + key.charAt(0).toUpperCase() + key.slice(1)]: v }))} />
                  <textarea className="bbp-textarea" rows={3} value={form[key]} placeholder="e.g. Buttons #6983" onChange={(e) => setForm((f) => ({ ...f, [key]: e.target.value }))} />
                </div>
              </div>
            ))}
          </div>
        </section>

        <section className="bbp-ordercard">
          <h3>Pricing</h3>
          <div className="bbp-ordergrid bbp-ordergrid--4">
            <div className="bbp-field">
              <label>WSP ({form.currency})</label>
              <input type="number" inputMode="decimal" className="bbp-textinput" value={form.wsp} placeholder="0" onChange={(e) => setForm((f) => ({ ...f, wsp: e.target.value }))} />
            </div>
            <div className="bbp-field">
              <label>Exchange Rate (¥ per {form.currency})</label>
              <input
                type="number" inputMode="decimal" className="bbp-textinput" value={form.exrate} disabled={form.currency === "JPY"}
                onChange={(e) => setForm((f) => ({ ...f, exrate: e.target.value }))}
              />
            </div>
            <div className="bbp-field">
              <label>IPC (%)</label>
              <input type="number" inputMode="decimal" className="bbp-textinput" value={form.afipcPct} onChange={(e) => setForm((f) => ({ ...f, afipcPct: e.target.value }))} />
            </div>
            <div className="bbp-field">
              <label>Cost Ratio (%)</label>
              <input type="number" inputMode="decimal" className="bbp-textinput" value={form.costPct} onChange={(e) => setForm((f) => ({ ...f, costPct: e.target.value }))} />
            </div>
          </div>
          <div className="bbp-ordergrid bbp-ordergrid--4" style={{ marginTop: 14 }}>
            <div className="bbp-field"><label>Total WSP</label><div className="bbp-computed">{form.currency === "JPY" ? "¥" : ""}{fmtJPY(totals.totalWSP)}</div></div>
            <div className="bbp-field"><label>RP (auto)</label><div className="bbp-computed">¥{fmtJPY(totals.rp)}</div></div>
            <div className="bbp-field"><label>Mark Up (auto)</label><div className="bbp-computed">{totals.markup ? `${totals.markup.toFixed(2)}x` : "—"}</div></div>
            <div className="bbp-field"><label>TTL ERP (auto)</label><div className="bbp-computed">¥{fmtJPY(totals.erp)}</div></div>
          </div>
        </section>

        <section className="bbp-ordercard">
          <h3>Size Range</h3>
          <div className="bbp-ordergrid bbp-ordergrid--3" style={{ marginBottom: 14 }}>
            <div className="bbp-field">
              <label>Size System</label>
              <select className="bbp-select" value={form.sizeSystem} onChange={(e) => setForm((f) => ({ ...f, sizeSystem: e.target.value }))}>
                {sizeSystems.map((sys) => <option key={sys.id} value={sys.id}>{sys.label}</option>)}
                <option value="custom">Custom</option>
              </select>
            </div>
            {form.sizeSystem === "custom" && (
              <div className="bbp-field bbp-field--span2">
                <label>Custom Sizes (comma-separated)</label>
                <input className="bbp-textinput" value={form.customSizes} placeholder="e.g. 38,40,42,44" onChange={(e) => setForm((f) => ({ ...f, customSizes: e.target.value }))} />
              </div>
            )}
          </div>
          <div className="bbp-sizerow">
            {sizeList.map((s) => (
              <div className="bbp-sizecell" key={s}>
                <label>{s}</label>
                <input type="number" inputMode="numeric" min="0" value={form.sizes[s] ?? ""} placeholder="0" onChange={(e) => setSize(s, e.target.value)} />
              </div>
            ))}
            <div className="bbp-sizetotal">Total: {totals.totalUnits}</div>
          </div>
        </section>

        <section className="bbp-ordercard">
          <h3>LTS</h3>
          <div className="bbp-ordergrid bbp-ordergrid--4">
            <div className="bbp-field">
              <label>LTS</label>
              <select className="bbp-select" value={form.lts} onChange={(e) => setForm((f) => ({ ...f, lts: e.target.value }))}>
                <option value="">— Select —</option>
                {MONTHS.map((m) => <option key={m} value={m}>{m}</option>)}
              </select>
            </div>
          </div>
        </section>

        <section className="bbp-ordercard">
          <h3>Notes</h3>
          <div className="bbp-ordergrid bbp-ordergrid--2">
            <div className="bbp-field">
              <label>Production Note</label>
              <textarea className="bbp-textarea" rows={3} value={form.note} onChange={(e) => setForm((f) => ({ ...f, note: e.target.value }))} />
            </div>
            <div className="bbp-field">
              <label>Internal Memo</label>
              <textarea className="bbp-textarea" rows={3} value={form.memo} onChange={(e) => setForm((f) => ({ ...f, memo: e.target.value }))} />
            </div>
          </div>
        </section>

        <div className="bbp-orderactions">
          <button className="bbp-btn" onClick={submitOrder}>{editingId ? "Update Order" : "Register Order"}</button>
          <button className="bbp-btn bbp-btn--ghost" onClick={() => { dropDraft(); setView("list"); }}>Cancel</button>
        </div>
      </div>
    );
  }

  return (
    <div className="bbp-pane">
      <header className="bbp-pane-head">
        <div>
          <div className="bbp-eyebrow">Orders</div>
          <h1 className="bbp-title">Order List</h1>
        </div>
        <div className="bbp-headctrls">
          <BrandPicker brands={brandFilterOptions} value={filterBrandId} emptyLabel="All Brands" onChange={setFilterBrandId} />
          <button
            className="bbp-btn bbp-btn--ghost"
            onClick={() => {
              setExportBrandId(filterBrandId || masters.brands[0]?.id || "");
              setExportSeasonId(seasonId || sortedSeasons[0]?.id || "");
              setView("export");
            }}
          >
            Export / Print
          </button>
          <button
            className="bbp-btn bbp-btn--ghost"
            onClick={() => {
              setBulkBrandId(filterBrandId || "");
              setBulkSeasonId(seasonId || sortedSeasons[0]?.id || "");
              setBulkParsedRows([]);
              setBulkFileName("");
              setView("bulkimport");
            }}
          >
            Bulk Import from Excel
          </button>
          <button className="bbp-btn" onClick={startNew}>+ New Order</button>
        </div>
      </header>

      {draftSavedAt && (
        <div className="bbp-draftbanner">
          <span>
            Unsaved order draft from {new Date(draftSavedAt).toLocaleString("ja-JP", { month: "numeric", day: "numeric", hour: "2-digit", minute: "2-digit" })}
            {" "}(kept on this device - photos included)
          </span>
          <div className="bbp-draftbanner-actions">
            <button className="bbp-btn" onClick={restoreDraft}>Restore</button>
            <button className="bbp-btn bbp-btn--ghost" onClick={dropDraft}>Discard</button>
          </div>
        </div>
      )}

      {visibleOrders.length === 0 ? (
        <div className="bbp-empty">No orders yet. Register one with “+ New Order”.</div>
      ) : (
        <div className="bbp-ordlist">
          {visibleOrders.map((o) => {
            const imgs = listImages[o.id] || {};
            // Currency shown follows the brand's *current* Setup value, not
            // the currency frozen onto the order when it was created - so
            // switching a brand to JPY in Setup flips its existing orders'
            // WSP display too (the stored number is left as typed; only the
            // symbol / JPY-conversion switch changes).
            const brandCur = brandMap[o.brandId]?.currency || o.currency;
            const orderSizeList = trimSizeRangeToOrdered(getOrderSizeList(o, sizeSystems), o.sizes);
            const swatchSlots = [
              { key: "fabric", label: "Main Fabric", img: imgs.imgFabric, text: o.fabric },
              ...["acc1", "acc2", "acc3", "acc4"].map((key) => {
                const imgKey = "img" + key.charAt(0).toUpperCase() + key.slice(1);
                return { key, label: `Accessories ${key.slice(3)}`, img: imgs[imgKey], text: o[key] };
              }),
            ];
            return (
              <div className="bbp-ordlcard" key={o.id}>
                <div className="bbp-ordlcard-photo">
                  <div className="bbp-ordlcard-tag">・{o.item}</div>
                  {imgs.imgModel && (
                    <div className="bbp-ordlcard-img">
                      <SafeImg src={imgs.imgModel} onOpen={setLightbox} />
                    </div>
                  )}
                </div>

                <div className="bbp-ordlcard-body">
                  <div className="bbp-ordlcard-headrow">
                    <div className="bbp-ordlcard-headtext">
                      <div className="bbp-ordlcard-eyebrow">
                        {brandMap[o.brandId]?.name || "—"} · {seasonMap[o.seasonId]?.label || "—"}
                      </div>
                      <div className="bbp-ordlcard-modelrow">
                        <span className="bbp-ordlcard-model">{o.model || "—"}</span>
                        <span className="bbp-ordlcard-color">{o.color || "—"}</span>
                      </div>
                    </div>
                    <div className="bbp-sizechiprow">
                      {orderSizeList.map((s) => {
                        const qty = Number(o.sizes?.[s]) || 0;
                        return (
                          <div className="bbp-sizechip" key={s}>
                            <span className="bbp-sizechip-label">{s}</span>
                            <span className="bbp-sizechip-qty">{qty > 0 ? qty : "—"}</span>
                          </div>
                        );
                      })}
                      <div className="bbp-sizechip bbp-sizechip--total">
                        <span className="bbp-sizechip-label">Total</span>
                        <span className="bbp-sizechip-qty">{o.totalUnits || 0}</span>
                      </div>
                    </div>
                  </div>

                  <div className="bbp-ordlcard-detailrow">
                    <div className="bbp-ordlcard-detailcol bbp-ordlcard-detailcol--swatches">
                      <div className="bbp-ordlcard-collabel">Details</div>
                      <div className="bbp-ordlcard-swatchgrid">
                        {swatchSlots.map((s, idx) => {
                          if (!s.img && !s.text) return null;
                          return (
                            <div className="bbp-ordlcard-swatch" key={s.key}>
                              {s.img && (
                                <div className="bbp-ordlcard-swatch-img">
                                  <SafeImg src={s.img} onOpen={setLightbox} />
                                </div>
                              )}
                              {(s.text || s.img) && (
                                <div className="bbp-ordlcard-swatch-txt">
                                  <span className="bbp-ordlcard-badge">{CIRCLED_NUMBERS[idx]}</span>
                                  {s.text || "Additional Detail (Option)"}
                                </div>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    </div>

                    <div className="bbp-ordlcard-detailcol">
                      <div className="bbp-ordlcard-collabel">Pricing</div>
                      <div className="bbp-ordlcard-numitem">
                        <span>WSP</span>
                        <strong>{o.wsp ? `${brandCur === "JPY" ? "¥" : brandCur + " "}${fmtJPY(o.wsp)}` : "—"}</strong>
                      </div>
                      <div className="bbp-ordlcard-numitem">
                        <span>Total WSP ({brandCur})</span>
                        <strong>{o.totalWSP ? `${brandCur === "JPY" ? "¥" : brandCur + " "}${fmtJPY(o.totalWSP)}` : "—"}</strong>
                      </div>
                      <div className="bbp-ordlcard-numitem">
                        <span>Total RP (JPY)</span>
                        <strong>{o.erp ? `¥${fmtJPY(o.erp)}` : "—"}</strong>
                      </div>
                      <div className="bbp-ordlcard-numitem">
                        <span>Cost %</span>
                        <strong>{o.costPct ? `${o.costPct}%` : "—"}</strong>
                      </div>
                    </div>

                    <div className="bbp-ordlcard-detailcol">
                      <div className="bbp-ordlcard-collabel">Retail Price</div>
                      <div className="bbp-ordlcard-numitem">
                        <span>RP</span>
                        <strong>{o.rp ? `¥${fmtJPY(o.rp)}` : "—"}</strong>
                      </div>
                      <div className="bbp-ordlcard-numitem">
                        <span>Total WSP+IPC (JPY)</span>
                        <strong>
                          {o.totalWSPLB
                            ? `¥${fmtJPY(o.totalWSPLB * (brandCur === "JPY" ? 1 : (Number(o.exrate) || 0)))}`
                            : "—"}
                        </strong>
                      </div>
                      <div className="bbp-ordlcard-numitem">
                        <span>Mark up</span>
                        <strong>{o.markup ? `${o.markup.toFixed(2)}x` : "—"}</strong>
                      </div>
                    </div>

                    <div className="bbp-ordlcard-deliv">
                      <div className="bbp-ordlcard-delivitem">
                        <span>Delivery</span>
                        <strong>{o.delivery || "—"}</strong>
                      </div>
                      <div className="bbp-ordlcard-delivitem">
                        <span>LTS</span>
                        <strong>{o.lts || "—"}</strong>
                      </div>
                    </div>
                  </div>

                  {o.memo && <div className="bbp-ordlcard-memo">{o.memo}</div>}

                  <div className="bbp-orderrowactions">
                    <button className="bbp-iconbtn" onClick={() => startEdit(o)} disabled={loadingEditId === o.id}>
                      {loadingEditId === o.id ? "Loading…" : "Edit"}
                    </button>
                    <button className="bbp-iconbtn" onClick={() => duplicateOrder(o)} disabled={loadingEditId === o.id}>
                      Copy
                    </button>
                    <button className="bbp-iconbtn" onClick={() => deleteOrder(o.id)}>Delete</button>
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      )}
      {lightbox && (
        <div className="bbp-lightbox" onClick={() => setLightbox(null)}>
          <img src={lightbox} alt="" />
        </div>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Launch Plan pane (monthly store-launch plan by brand, fed by Orders) */
/* ------------------------------------------------------------------ */

function LaunchPlanPane({ masters, sortedSeasons, orders, launchPlan, setLaunchPlan, setModal }) {
  const seasonsById = useMemo(() => {
    const m = {};
    sortedSeasons.forEach((s) => (m[s.id] = s));
    return m;
  }, [sortedSeasons]);

  const monthCols = useMemo(() => fiscalMonthColumns(launchPlan.fiscalYear), [launchPlan.fiscalYear]);

  // brandId -> monthKey -> summed TTL ERP from Orders
  const brandMonthMap = useMemo(() => {
    const map = {};
    (orders || []).forEach((o) => {
      const mk = orderMonthKey(o, seasonsById);
      if (!mk) return;
      if (!map[o.brandId]) map[o.brandId] = {};
      map[o.brandId][mk] = (map[o.brandId][mk] || 0) + (Number(o.erp) || 0);
    });
    return map;
  }, [orders, seasonsById]);

  const events = launchPlan.events || [];
  const eventValues = launchPlan.eventValues || {};
  const salesPlan = launchPlan.salesPlan || {};
  const taxRate = launchPlan.taxRate ?? 0.10;
  const activeBrands = masters.brands.filter((b) => b.active);

  const grandTotalForMonth = (monthKey) => {
    let sum = 0;
    activeBrands.forEach((b) => { sum += (brandMonthMap[b.id]?.[monthKey]) || 0; });
    events.forEach((ev) => { sum += Number(eventValues[ev.id]?.[monthKey]) || 0; });
    return sum;
  };

  const rowTotal = (getVal) => monthCols.reduce((s, c) => s + (Number(getVal(c.key)) || 0), 0);

  const setFiscalYear = (y) => setLaunchPlan((lp) => ({ ...lp, fiscalYear: y }));
  const setTaxRate = (v) => setLaunchPlan((lp) => ({ ...lp, taxRate: v }));
  const setSalesPlanValue = (monthKey, v) =>
    setLaunchPlan((lp) => ({ ...lp, salesPlan: { ...lp.salesPlan, [monthKey]: v === "" ? "" : Number(v) } }));
  const setEventValue = (eventId, monthKey, v) =>
    setLaunchPlan((lp) => ({
      ...lp,
      eventValues: { ...lp.eventValues, [eventId]: { ...(lp.eventValues[eventId] || {}), [monthKey]: v === "" ? "" : Number(v) } },
    }));
  const renameEvent = (eventId, name) =>
    setLaunchPlan((lp) => ({ ...lp, events: lp.events.map((ev) => (ev.id === eventId ? { ...ev, name } : ev)) }));
  const addEvent = () => {
    const id = uid();
    setLaunchPlan((lp) => ({
      ...lp,
      events: [...lp.events, { id, name: "New Event" }],
      eventValues: { ...lp.eventValues, [id]: {} },
    }));
  };
  const removeEvent = (eventId) => {
    setModal({
      type: "confirm",
      title: "Delete Event",
      message: "Delete this event row?",
      danger: true,
      confirmLabel: "Delete",
      onConfirm: () =>
        setLaunchPlan((lp) => {
          const nextValues = { ...lp.eventValues };
          delete nextValues[eventId];
          return { ...lp, events: lp.events.filter((ev) => ev.id !== eventId), eventValues: nextValues };
        }),
    });
  };

  const salesPlanTotal = rowTotal((k) => salesPlan[k]);

  return (
    <div className="bbp-pane">
      <header className="bbp-pane-head">
        <div>
          <div className="bbp-eyebrow">Launch Plan</div>
          <h1 className="bbp-title">FY {launchPlan.fiscalYear} Store Launch Plan</h1>
        </div>
        <div className="bbp-headctrls">
          <label className="bbp-check">
            Fiscal Year
            <input
              type="number" className="bbp-textinput" style={{ width: 80, marginLeft: 8 }}
              value={launchPlan.fiscalYear}
              onChange={(e) => setFiscalYear(Number(e.target.value) || launchPlan.fiscalYear)}
            />
          </label>
          <label className="bbp-check">
            Tax Rate
            <input
              type="number" step="0.01" className="bbp-textinput" style={{ width: 64, marginLeft: 8 }}
              value={taxRate}
              onChange={(e) => setTaxRate(Number(e.target.value) || 0)}
            />
          </label>
        </div>
      </header>

      <div className="bbp-tablewrap">
        <table className="bbp-table bbp-table--ledger">
          <thead>
            <tr>
              <th className="bbp-th-brand">{launchPlan.fiscalYear}</th>
              {monthCols.map((c) => <th key={c.key}>{c.label}</th>)}
              <th>Total</th>
              <th>Tax-in</th>
            </tr>
          </thead>
          <tbody>
            <tr>
              <td className="bbp-td-brand">Sales Plan</td>
              {monthCols.map((c) => (
                <td key={c.key}>
                  <EditableNumber value={salesPlan[c.key]} round={0} thousands width={80} onCommit={(v) => setSalesPlanValue(c.key, v)} />
                </td>
              ))}
              <td className="bbp-td-jpy bbp-td-jpy--plan">¥{fmtJPY(salesPlanTotal)}</td>
              <td className="bbp-td-jpy bbp-td-jpy--plan">¥{fmtJPY(salesPlanTotal * (1 + taxRate))}</td>
            </tr>
            <tr>
              <td className="bbp-td-brand">vs Plan</td>
              {monthCols.map((c) => {
                const plan = Number(salesPlan[c.key]) || 0;
                const actual = grandTotalForMonth(c.key);
                const pct = plan ? actual / plan - 1 : null;
                return (
                  <td key={c.key} className="bbp-td-num">
                    {pct === null ? "—" : <Pill tone={pct >= 0 ? "positive" : "negative"}>{fmtPct(pct)}</Pill>}
                  </td>
                );
              })}
              <td colSpan={2}></td>
            </tr>

            {events.map((ev) => {
              const total = rowTotal((k) => eventValues[ev.id]?.[k]);
              return (
                <tr key={ev.id}>
                  <td className="bbp-td-brand">
                    <div className="bbp-eventlabel">
                      <span className="bbp-eventtag">Event</span>
                      <input
                        className="bbp-eventname"
                        value={ev.name}
                        onChange={(e) => renameEvent(ev.id, e.target.value)}
                      />
                      <button className="bbp-chipclose" onClick={() => removeEvent(ev.id)}>×</button>
                    </div>
                  </td>
                  {monthCols.map((c) => (
                    <td key={c.key}>
                      <EditableNumber value={eventValues[ev.id]?.[c.key]} round={0} thousands width={80} onCommit={(v) => setEventValue(ev.id, c.key, v)} />
                    </td>
                  ))}
                  <td className="bbp-td-jpy">¥{fmtJPY(total)}</td>
                  <td className="bbp-td-jpy">¥{fmtJPY(total * (1 + taxRate))}</td>
                </tr>
              );
            })}
            <tr>
              <td colSpan={monthCols.length + 3}>
                <button className="bbp-btn bbp-btn--ghost" onClick={addEvent}>+ Add Event</button>
              </td>
            </tr>

            {activeBrands.map((b) => {
              const total = rowTotal((k) => brandMonthMap[b.id]?.[k]);
              return (
                <tr key={b.id}>
                  <td className="bbp-td-brand">{b.name}</td>
                  {monthCols.map((c) => (
                    <td key={c.key} className="bbp-td-jpy">
                      {fmtJPY(brandMonthMap[b.id]?.[c.key] || 0)}
                    </td>
                  ))}
                  <td className="bbp-td-jpy">¥{fmtJPY(total)}</td>
                  <td className="bbp-td-jpy">¥{fmtJPY(total * (1 + taxRate))}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Payment Plan pane (Purchase Amount & IPC Amount by brand/month,      */
/* for sharing with accounting)                                         */
/* ------------------------------------------------------------------ */

function PaymentPlanPane({ masters, sortedSeasons, orders, launchPlan, setLaunchPlan }) {
  const seasonsById = useMemo(() => {
    const m = {};
    sortedSeasons.forEach((s) => (m[s.id] = s));
    return m;
  }, [sortedSeasons]);

  const monthCols = useMemo(() => fiscalMonthColumns(launchPlan.fiscalYear), [launchPlan.fiscalYear]);
  const activeBrands = masters.brands.filter((b) => b.active);

  // brandId -> monthKey -> { purchaseJPY, ipcJPY }
  const brandMonthMoney = useMemo(() => {
    const map = {};
    (orders || []).forEach((o) => {
      const mk = orderMonthKey(o, seasonsById);
      if (!mk) return;
      const money = computeOrderMoney(o);
      if (!map[o.brandId]) map[o.brandId] = {};
      if (!map[o.brandId][mk]) map[o.brandId][mk] = { purchaseJPY: 0, ipcJPY: 0 };
      map[o.brandId][mk].purchaseJPY += money.purchaseJPY;
      map[o.brandId][mk].ipcJPY += money.ipcJPY;
    });
    return map;
  }, [orders, seasonsById]);

  const setFiscalYear = (y) => setLaunchPlan((lp) => ({ ...lp, fiscalYear: y }));

  const brandRowTotal = (brandId, field) =>
    monthCols.reduce((s, c) => s + (brandMonthMoney[brandId]?.[c.key]?.[field] || 0), 0);

  const monthGrandTotal = (monthKey, field) =>
    activeBrands.reduce((s, b) => s + (brandMonthMoney[b.id]?.[monthKey]?.[field] || 0), 0);

  const monthGrandTotalAll = (monthKey) => monthGrandTotal(monthKey, "purchaseJPY") + monthGrandTotal(monthKey, "ipcJPY");
  const brandRowTotalAll = (brandId) => brandRowTotal(brandId, "purchaseJPY") + brandRowTotal(brandId, "ipcJPY");

  return (
    <div className="bbp-pane">
      <header className="bbp-pane-head">
        <div>
          <div className="bbp-eyebrow">Payment Plan</div>
          <h1 className="bbp-title">FY {launchPlan.fiscalYear} Payments by Brand</h1>
        </div>
        <div className="bbp-headctrls">
          <label className="bbp-check">
            Fiscal Year
            <input
              type="number" className="bbp-textinput" style={{ width: 80, marginLeft: 8 }}
              value={launchPlan.fiscalYear}
              onChange={(e) => setFiscalYear(Number(e.target.value) || launchPlan.fiscalYear)}
            />
          </label>
        </div>
      </header>

      <div className="bbp-tablewrap">
        <table className="bbp-table bbp-table--payment bbp-table--ledger">
          <thead>
            <tr>
              <th className="bbp-th-brand">{launchPlan.fiscalYear}</th>
              <th></th>
              {monthCols.map((c) => <th key={c.key}>{c.label}</th>)}
              <th>Total (¥)</th>
            </tr>
          </thead>
          <tbody>
            {activeBrands.map((b) => (
              <React.Fragment key={b.id}>
                <tr className="bbp-payrow-first">
                  <td className="bbp-td-brand" rowSpan={3}>{b.name}</td>
                  <td className="bbp-td-sublabel">WSP</td>
                  {monthCols.map((c) => (
                    <td key={c.key} className="bbp-td-jpy">{fmtJPY(brandMonthMoney[b.id]?.[c.key]?.purchaseJPY || 0)}</td>
                  ))}
                  <td className="bbp-td-jpy">¥{fmtJPY(brandRowTotal(b.id, "purchaseJPY"))}</td>
                </tr>
                <tr className="bbp-payrow-mid">
                  <td className="bbp-td-sublabel">IPC</td>
                  {monthCols.map((c) => (
                    <td key={c.key} className="bbp-td-jpy">{fmtJPY(brandMonthMoney[b.id]?.[c.key]?.ipcJPY || 0)}</td>
                  ))}
                  <td className="bbp-td-jpy">¥{fmtJPY(brandRowTotal(b.id, "ipcJPY"))}</td>
                </tr>
                <tr className="bbp-payrow-total">
                  <td className="bbp-td-sublabel">TTL</td>
                  {monthCols.map((c) => {
                    const cell = brandMonthMoney[b.id]?.[c.key];
                    const total = (cell?.purchaseJPY || 0) + (cell?.ipcJPY || 0);
                    return <td key={c.key} className="bbp-td-jpy">¥{fmtJPY(total)}</td>;
                  })}
                  <td className="bbp-td-jpy">¥{fmtJPY(brandRowTotalAll(b.id))}</td>
                </tr>
              </React.Fragment>
            ))}
          </tbody>
          <tfoot>
            <tr className="bbp-payrow-first">
              <td className="bbp-td-totallabel" colSpan={2}>WSP</td>
              {monthCols.map((c) => (
                <td key={c.key} className="bbp-td-jpy">¥{fmtJPY(monthGrandTotal(c.key, "purchaseJPY"))}</td>
              ))}
              <td className="bbp-td-jpy">¥{fmtJPY(monthCols.reduce((s, c) => s + monthGrandTotal(c.key, "purchaseJPY"), 0))}</td>
            </tr>
            <tr className="bbp-payrow-mid">
              <td className="bbp-td-totallabel" colSpan={2}>IPC</td>
              {monthCols.map((c) => (
                <td key={c.key} className="bbp-td-jpy">¥{fmtJPY(monthGrandTotal(c.key, "ipcJPY"))}</td>
              ))}
              <td className="bbp-td-jpy">¥{fmtJPY(monthCols.reduce((s, c) => s + monthGrandTotal(c.key, "ipcJPY"), 0))}</td>
            </tr>
            <tr className="bbp-payrow-total">
              <td className="bbp-td-totallabel" colSpan={2}>TTL</td>
              {monthCols.map((c) => (
                <td key={c.key} className="bbp-td-jpy">¥{fmtJPY(monthGrandTotalAll(c.key))}</td>
              ))}
              <td className="bbp-td-jpy">¥{fmtJPY(monthCols.reduce((s, c) => s + monthGrandTotalAll(c.key), 0))}</td>
            </tr>
          </tfoot>
        </table>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Masters pane                                                         */
/* ------------------------------------------------------------------ */

function MastersPane({
  masters, addBrand, updateBrand, removeBrand,
  addCurrency, removeCurrency, addSeason, removeSeason, sortedSeasons,
  addItemType, updateItemType, removeItemType,
  addSizeSystem, updateSizeSystem, removeSizeSystem,
  addImportTemplate, updateImportTemplate, removeImportTemplate,
  updateImportTemplateColumn, addImportTemplateSizeCol, updateImportTemplateSizeCol, removeImportTemplateSizeCol,
}) {
  const itemTypes = masters.itemTypes || ITEM_TYPES;
  const sizeSystems = masters.sizeSystems || DEFAULT_SIZE_SYSTEMS;
  const importTemplates = masters.importTemplates || DEFAULT_IMPORT_TEMPLATES;
  // ABC order for the template picker, same rule as every other brand
  // dropdown (see compareBrandsForDisplay) - shows every brand regardless of
  // active, since a template for a now-hidden brand may still be in use.
  const sortedBrands = useMemo(
    () => [...masters.brands].sort(compareBrandsForDisplay),
    [masters.brands]
  );
  return (
    <div className="bbp-pane">
      <header className="bbp-pane-head">
        <div>
          <div className="bbp-eyebrow">Setup</div>
          <h1 className="bbp-title">Setup</h1>
        </div>
      </header>

      <section className="bbp-mastersection">
        <div className="bbp-mastersection-head">
          <h2>Brands ({masters.brands.length})</h2>
          <button className="bbp-btn" onClick={addBrand}>+ Add Brand</button>
        </div>
        <div className="bbp-masterlist">
          {masters.brands.map((b) => (
            <div key={b.id} className="bbp-masterrow">
              <input
                className="bbp-input bbp-input--name"
                value={b.name}
                onChange={(e) => updateBrand(b.id, { name: e.target.value })}
              />
              <select className="bbp-select" value={b.currency} onChange={(e) => updateBrand(b.id, { currency: e.target.value })}>
                {masters.currencies.map((c) => <option key={c.code} value={c.code}>{c.code}</option>)}
              </select>
              <label className="bbp-brandipc">
                <span>Default IPC %</span>
                <input
                  className="bbp-input"
                  style={{ width: 72 }}
                  value={b.defaultIpcPct ?? ""}
                  placeholder={b.currency === "JPY" ? "N/A" : "—"}
                  onChange={(e) => updateBrand(b.id, { defaultIpcPct: e.target.value })}
                />
              </label>
              <label className="bbp-check">
                <input type="checkbox" checked={b.active} onChange={(e) => updateBrand(b.id, { active: e.target.checked })} />
                Visible
              </label>
              <button className="bbp-btn bbp-btn--ghost" onClick={() => removeBrand(b.id)}>Delete</button>
            </div>
          ))}
        </div>
      </section>

      <section className="bbp-mastersection">
        <div className="bbp-mastersection-head">
          <h2>Currencies ({masters.currencies.length})</h2>
          <button className="bbp-btn" onClick={addCurrency}>+ Add Currency</button>
        </div>
        <div className="bbp-masterlist">
          {masters.currencies.map((c) => (
            <div key={c.code} className="bbp-masterrow">
              <span className="bbp-currencycode">{c.code}</span>
              <span className="bbp-currencyname">{c.name}</span>
              {c.base ? <Pill tone="neutral">Base currency</Pill> : (
                <button className="bbp-btn bbp-btn--ghost" onClick={() => removeCurrency(c.code)}>Delete</button>
              )}
            </div>
          ))}
        </div>
      </section>

      <section className="bbp-mastersection">
        <div className="bbp-mastersection-head">
          <h2>Seasons ({sortedSeasons.length})</h2>
          <button className="bbp-btn" onClick={addSeason}>+ Add Season</button>
        </div>
        <div className="bbp-masterlist bbp-masterlist--wrap">
          {sortedSeasons.map((s) => (
            <div key={s.id} className="bbp-seasonchip">
              {s.label}
              <button className="bbp-chipclose" onClick={() => removeSeason(s.id)}>×</button>
            </div>
          ))}
        </div>
      </section>

      <section className="bbp-mastersection">
        <div className="bbp-mastersection-head">
          <h2>Item Types ({itemTypes.length})</h2>
          <button className="bbp-btn" onClick={addItemType}>+ Add Item Type</button>
        </div>
        <div className="bbp-masterlist bbp-masterlist--wrap">
          {itemTypes.map((t, i) => (
            <div key={i} className="bbp-seasonchip">
              <input
                className="bbp-input"
                style={{ width: 44, textAlign: "left" }}
                value={t}
                onChange={(e) => updateItemType(i, e.target.value)}
              />
              <button className="bbp-chipclose" onClick={() => removeItemType(i)}>×</button>
            </div>
          ))}
        </div>
      </section>

      <section className="bbp-mastersection">
        <div className="bbp-mastersection-head">
          <h2>Size Systems ({sizeSystems.length})</h2>
          <button className="bbp-btn" onClick={addSizeSystem}>+ Add Size System</button>
        </div>
        <div className="bbp-masterlist">
          {sizeSystems.map((sys) => (
            <div key={sys.id} className="bbp-masterrow">
              <input
                className="bbp-input bbp-input--name"
                value={sys.label}
                onChange={(e) => updateSizeSystem(sys.id, { label: e.target.value })}
              />
              <input
                className="bbp-input"
                style={{ flex: 1, textAlign: "left" }}
                value={sys.sizesText}
                placeholder="e.g. XXS,XS,S,M,L,OS"
                onChange={(e) => updateSizeSystem(sys.id, { sizesText: e.target.value })}
              />
              <button className="bbp-btn bbp-btn--ghost" onClick={() => removeSizeSystem(sys.id)}>Delete</button>
            </div>
          ))}
        </div>
      </section>

      <section className="bbp-mastersection">
        <div className="bbp-mastersection-head">
          <h2>Import Templates ({importTemplates.length})</h2>
          <button className="bbp-btn" onClick={addImportTemplate}>+ Add Template</button>
        </div>
        <div className="bbp-tpllist">
          {importTemplates.map((tpl) => (
            <div key={tpl.id} className="bbp-tplcard">
              <div className="bbp-tplcard-head">
                <div className="bbp-field">
                  <label>Brand</label>
                  <BrandPicker
                    brands={sortedBrands}
                    value={tpl.brandId}
                    emptyLabel="— Select Brand —"
                    onChange={(id) => updateImportTemplate(tpl.id, { brandId: id })}
                  />
                </div>
                <button className="bbp-btn bbp-btn--ghost" onClick={() => removeImportTemplate(tpl.id)}>Delete</button>
              </div>

              <div className="bbp-ordergrid bbp-ordergrid--4">
                <div className="bbp-field">
                  <label>Sheet Name</label>
                  <input
                    className="bbp-textinput"
                    value={tpl.sheetName}
                    onChange={(e) => updateImportTemplate(tpl.id, { sheetName: e.target.value })}
                  />
                </div>
                <div className="bbp-field">
                  <label>Header Row</label>
                  <input
                    type="number" className="bbp-textinput" value={tpl.headerRow}
                    onChange={(e) => updateImportTemplate(tpl.id, { headerRow: Number(e.target.value) || 1 })}
                  />
                </div>
                <div className="bbp-field">
                  <label>Data Start Row</label>
                  <input
                    type="number" className="bbp-textinput" value={tpl.dataStartRow}
                    onChange={(e) => updateImportTemplate(tpl.id, { dataStartRow: Number(e.target.value) || 1 })}
                  />
                </div>
                <div className="bbp-field">
                  <label>Order Flag Column</label>
                  <input
                    className="bbp-textinput" value={tpl.orderFlagCol} placeholder="e.g. T"
                    onChange={(e) => updateImportTemplate(tpl.id, { orderFlagCol: e.target.value.toUpperCase() })}
                  />
                </div>
              </div>

              <div className="bbp-ordergrid bbp-ordergrid--4">
                <div className="bbp-field">
                  <label>Order Flag ≥</label>
                  <input
                    type="number" className="bbp-textinput" value={tpl.orderFlagThreshold}
                    onChange={(e) => updateImportTemplate(tpl.id, { orderFlagThreshold: Number(e.target.value) || 1 })}
                  />
                </div>
                <div className="bbp-field">
                  <label>Currency</label>
                  <select
                    className="bbp-select" value={tpl.currency}
                    onChange={(e) => updateImportTemplate(tpl.id, { currency: e.target.value })}
                  >
                    {masters.currencies.map((c) => <option key={c.code} value={c.code}>{c.code}</option>)}
                  </select>
                </div>
                <div className="bbp-field">
                  <label>Exchange Rate</label>
                  <input
                    type="number" className="bbp-textinput" value={tpl.exrate}
                    onChange={(e) => updateImportTemplate(tpl.id, { exrate: Number(e.target.value) || 0 })}
                  />
                </div>
                <div className="bbp-field">
                  <label>AF・IPC %</label>
                  <input
                    type="number" className="bbp-textinput" value={tpl.afipcPct}
                    onChange={(e) => updateImportTemplate(tpl.id, { afipcPct: Number(e.target.value) || 0 })}
                  />
                </div>
              </div>

              <div className="bbp-ordergrid bbp-ordergrid--4">
                <div className="bbp-field">
                  <label>Cost Ratio %</label>
                  <input
                    type="number" className="bbp-textinput" value={tpl.costPct}
                    onChange={(e) => updateImportTemplate(tpl.id, { costPct: Number(e.target.value) || 0 })}
                  />
                </div>
              </div>

              <div className="bbp-tplsection">
                <div className="bbp-ordlcard-collabel">Column Mapping</div>
                <div className="bbp-ordergrid bbp-ordergrid--4">
                  {[
                    ["model", "Model#"], ["fabricCode", "Fabric Code"], ["description", "Description"], ["color", "Color"],
                    ["unitPrice", "Unit Price"], ["note", "Note"], ["qty", "Qty"], ["ltsMonth", "LTS Month"],
                  ].map(([key, label]) => (
                    <div className="bbp-field" key={key}>
                      <label>{label}</label>
                      <input
                        className="bbp-textinput"
                        value={tpl.columns[key] || ""}
                        placeholder="e.g. B"
                        onChange={(e) => updateImportTemplateColumn(tpl.id, key, e.target.value.toUpperCase())}
                      />
                    </div>
                  ))}
                </div>
              </div>

              <div className="bbp-tplsection">
                <div className="bbp-ordlcard-collabel">Size Columns</div>
                <div className="bbp-tplsizerows">
                  {(tpl.sizeColumns || []).map((sc, i) => (
                    <div className="bbp-tplsizerow" key={i}>
                      <input
                        className="bbp-textinput bbp-tplsizerow-size" value={sc.size} placeholder="Size"
                        onChange={(e) => updateImportTemplateSizeCol(tpl.id, i, { size: e.target.value })}
                      />
                      <input
                        className="bbp-textinput bbp-tplsizerow-col" value={sc.col} placeholder="Col"
                        onChange={(e) => updateImportTemplateSizeCol(tpl.id, i, { col: e.target.value.toUpperCase() })}
                      />
                      <button className="bbp-chipclose" onClick={() => removeImportTemplateSizeCol(tpl.id, i)}>×</button>
                    </div>
                  ))}
                  <button className="bbp-btn bbp-btn--ghost" onClick={() => addImportTemplateSizeCol(tpl.id)}>+ Add Size Column</button>
                </div>
              </div>
            </div>
          ))}
        </div>
      </section>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Styles                                                               */
/* ------------------------------------------------------------------ */

function Style() {
  return (
    <style>{`
      @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600&display=swap');

      .bbp-root {
        --bg: #FAFAF8;
        --surface: #FFFFFF;
        --ink: #111110;
        --ink-soft: #111110;
        --line: #111110;
        --accent: #111110;
        --accent-deep: #111110;
        --plan: #111110;
        --actual: #111110;
        --positive: #111110;
        --negative: #111110;
        --font-serif: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        --font-sans: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        --font-mono: 'Inter', ui-monospace, monospace;

        display: flex;
        min-height: 640px;
        background: var(--bg);
        color: var(--ink);
        font-family: var(--font-sans);
        font-weight: 400;
        border-radius: 0;
        overflow: hidden;
        border: 1px solid var(--line);
        letter-spacing: 0.01em;
      }
      .bbp-root input[type="checkbox"] { accent-color: var(--ink); }
      .bbp-loading, .bbp-error { padding: 40px; font-family: var(--font-sans); color: var(--ink-soft); }

      .bbp-splash {
        width: 100%; min-height: 640px; display: flex; flex-direction: column;
        align-items: center; justify-content: center; gap: 18px; background: var(--bg);
        animation: bbp-splash-in ${SPLASH_MIN_MS}ms ease-out;
      }
      .bbp-splash-eyebrow {
        font-family: var(--font-sans); font-size: 10px; letter-spacing: 0.32em; font-weight: 400;
        color: var(--ink-soft);
      }
      .bbp-splash-title {
        font-family: var(--font-sans); font-size: 22px; font-weight: 300; letter-spacing: 0.5em;
        text-transform: uppercase; color: var(--ink); margin-left: 0.5em;
      }
      .bbp-splash-bar { width: 120px; height: 1px; background: var(--line); margin-top: 8px; overflow: hidden; }
      .bbp-splash-bar-fill { width: 30%; height: 100%; background: var(--ink); animation: bbp-splash-sweep 1.2s ease-in-out infinite; }
      @keyframes bbp-splash-in { from { opacity: 0; } to { opacity: 1; } }
      @keyframes bbp-splash-sweep {
        0% { transform: translateX(-100%); }
        100% { transform: translateX(450%); }
      }

      .bbp-side {
        width: 232px;
        flex-shrink: 0;
        background: var(--bg);
        color: var(--ink);
        display: flex;
        flex-direction: column;
        padding: 36px 28px;
        border-right: 1px solid var(--line);
      }
      .bbp-brandmark { margin-bottom: 56px; cursor: pointer; }
      .bbp-brandmark-eyebrow {
        font-size: 10px; letter-spacing: 0.22em;
        text-transform: uppercase; color: var(--ink-soft); margin-bottom: 10px; font-weight: 400;
      }
      .bbp-brandmark-title {
        font-family: var(--font-sans); font-size: 18px; font-weight: 300;
        letter-spacing: 0.4em; text-transform: uppercase; margin-left: 0.15em;
      }

      .bbp-nav { display: flex; flex-direction: column; gap: 2px; flex: 1; }
      .bbp-navitem {
        display: flex; align-items: center; gap: 10px;
        background: transparent; border: none; border-left: 1px solid transparent; color: var(--ink-soft); text-align: left;
        font-family: var(--font-sans); font-size: 11px; letter-spacing: 0.14em; text-transform: uppercase;
        padding: 12px 0 12px 14px; border-radius: 0; cursor: pointer;
        transition: color 0.15s, border-color 0.15s;
      }
      .bbp-navitem-num { font-size: 10px; color: var(--ink-soft); letter-spacing: 0.05em; flex-shrink: 0; }
      .bbp-navitem:hover { color: var(--ink); }
      .bbp-navitem.is-active { color: var(--ink); border-left-color: var(--ink); }

      /* Purchase Plan only: the sidebar auto-hides to a thin edge strip so the
         table gets the full width; hovering (or focusing) it near the left
         edge slides the full sidebar out over the content, and it retreats
         again the moment the pointer leaves. */
      .bbp-side--floating {
        position: fixed; top: 0; left: 0; bottom: 0; z-index: 100;
        width: 16px; padding: 36px 0 36px 0; overflow: hidden; white-space: nowrap;
        box-shadow: none;
        transition: width 0.15s ease, padding 0.15s ease, box-shadow 0.15s ease;
      }
      .bbp-side--floating::before {
        content: "›"; position: absolute; top: 50%; left: 0; width: 16px; text-align: center;
        transform: translateY(-50%); font-size: 13px; color: var(--ink-soft);
      }
      .bbp-side--floating:hover, .bbp-side--floating:focus-within {
        width: 232px; padding: 36px 28px; box-shadow: 6px 0 28px rgba(17, 17, 16, 0.18);
      }
      .bbp-side--floating:hover::before, .bbp-side--floating:focus-within::before { content: none; }
      .bbp-side--floating .bbp-brandmark,
      .bbp-side--floating .bbp-nav,
      .bbp-side--floating .bbp-savebox,
      .bbp-side--floating .bbp-backupbox {
        opacity: 0; transition: opacity 0.1s ease;
      }
      .bbp-side--floating:hover .bbp-brandmark, .bbp-side--floating:focus-within .bbp-brandmark,
      .bbp-side--floating:hover .bbp-nav, .bbp-side--floating:focus-within .bbp-nav,
      .bbp-side--floating:hover .bbp-savebox, .bbp-side--floating:focus-within .bbp-savebox,
      .bbp-side--floating:hover .bbp-backupbox, .bbp-side--floating:focus-within .bbp-backupbox {
        opacity: 1;
      }

      .bbp-savebox {
        display: flex; align-items: center; gap: 8px;
        font-size: 10px; letter-spacing: 0.1em; text-transform: uppercase; color: var(--ink-soft); margin-top: 20px;
      }
      .bbp-dot { width: 4px; height: 4px; border-radius: 50%; background: var(--line); }
      .bbp-dot--saved { background: var(--ink); }
      .bbp-dot--saving { background: var(--ink-soft); animation: bbp-pulse 1s infinite; }
      @keyframes bbp-pulse { 0%,100%{opacity:1} 50%{opacity:0.3} }

      .bbp-backupbox { margin-top: 14px; padding-top: 14px; border-top: 1px solid var(--line); display: flex; flex-direction: column; gap: 8px; }
      .bbp-backupbtn {
        font-family: var(--font-sans); font-size: 10px; letter-spacing: 0.08em; text-transform: uppercase;
        background: transparent; border: 1px solid var(--ink); color: var(--ink);
        padding: 8px 10px; text-align: left; cursor: pointer; border-radius: 0;
      }
      .bbp-backupbtn:hover { background: var(--ink); color: var(--bg); }
      .bbp-importmsg { font-size: 10px; letter-spacing: 0.05em; color: var(--positive); }
      .bbp-importwarn { margin-top: 14px; font-size: 12px; color: var(--negative); }
      .bbp-importinfo { margin-top: 14px; font-size: 12px; color: var(--ink-soft); }

      .bbp-main { flex: 1; overflow-y: auto; padding: 44px 56px; background: var(--bg); }
      .bbp-main--flush { padding-top: 10px; }
      .bbp-pane { max-width: 1760px; width: 100%; }
      .bbp-pane--flush { max-width: none; }
      .bbp-pane-head { display: flex; justify-content: space-between; align-items: flex-end; margin-bottom: 32px; flex-wrap: wrap; gap: 12px; padding-bottom: 20px; border-bottom: 1px solid var(--line); }
      .bbp-eyebrow { font-size: 10px; letter-spacing: 0.2em; text-transform: uppercase; color: var(--ink-soft); margin-bottom: 8px; font-weight: 400; }
      .bbp-title { font-family: var(--font-serif); font-size: 26px; font-weight: 400; margin: 0; letter-spacing: 0.01em; }

      .bbp-headctrls { display: flex; align-items: center; gap: 20px; }
      .bbp-select {
        font-family: var(--font-sans); font-size: 11px; letter-spacing: 0.08em; text-transform: uppercase; padding: 9px 12px; border-radius: 0;
        border: 1px solid var(--line); background: var(--surface); color: var(--ink);
      }
      /* Type-to-filter brand picker - looks like .bbp-select until opened.
         Black/white only: the highlighted row is inverted, not tinted. */
      .bbp-brandpicker { position: relative; display: inline-block; min-width: 230px; }
      .bbp-field .bbp-brandpicker { display: block; width: 100%; }
      .bbp-brandpicker-input {
        width: 100%; box-sizing: border-box; border-radius: 0; margin: 0;
        font-family: var(--font-sans); font-size: 11px; letter-spacing: 0.08em; text-transform: uppercase;
        padding: 9px 30px 9px 12px; border: 1px solid var(--line); background: var(--surface); color: var(--ink);
      }
      .bbp-brandpicker-input::placeholder { color: var(--ink); opacity: 1; }
      .bbp-brandpicker-input:focus { outline: none; border-color: var(--ink); box-shadow: inset 0 0 0 1px var(--ink); }
      .bbp-brandpicker-caret {
        position: absolute; right: 11px; top: 50%; transform: translateY(-50%);
        font-size: 10px; color: var(--ink); pointer-events: none;
      }
      .bbp-brandpicker-list {
        position: absolute; left: 0; right: 0; top: 100%; z-index: 80; margin: -1px 0 0; padding: 0; list-style: none;
        max-height: 280px; overflow-y: auto; -webkit-overflow-scrolling: touch;
        background: var(--surface); border: 1px solid var(--ink);
      }
      .bbp-brandpicker-item {
        padding: 9px 12px; font-family: var(--font-sans); font-size: 12px; letter-spacing: 0.04em;
        color: var(--ink); cursor: pointer; line-height: 1.3;
      }
      .bbp-brandpicker-item.is-selected { font-weight: 700; }
      .bbp-brandpicker-item.is-active { background: var(--ink); color: var(--bg); }
      .bbp-brandpicker-none { padding: 10px 12px; font-size: 12px; color: var(--ink); }
      .bbp-check { display: flex; align-items: center; gap: 6px; font-size: 11px; letter-spacing: 0.04em; color: var(--ink-soft); }

      /* Small top-right toolbar (Edit brands + season jump select) that
         replaces the old page-header block above the table. */
      .bbp-plantoolbar { display: flex; justify-content: flex-end; align-items: center; gap: 12px; margin-bottom: 6px; }
      .bbp-plantoolbar-editbtn {
        font-family: var(--font-sans); font-size: 9px; letter-spacing: 0.05em; text-transform: uppercase;
        padding: 4px 8px; border: 1px solid var(--line); background: var(--surface); color: var(--ink); cursor: pointer;
      }
      .bbp-plantoolbar-editbtn:hover { border-color: var(--ink); }
      .bbp-plantoolbar-select {
        font-family: var(--font-sans); font-size: 9px; letter-spacing: 0.04em; text-transform: uppercase;
        padding: 4px 6px; border: 1px solid var(--line); background: var(--surface); color: var(--ink);
      }

      .bbp-tablewrap {
        background: var(--surface); border: 1px solid var(--line); border-top: none; border-radius: 0;
        overflow: auto; max-height: 640px;
      }
      .bbp-tablewrap--wide { max-height: 760px; }
      /* Purchase Plan's header is four rows (currency rate table, season
         title, Annual/SS/FW summary, column labels) - give each its own
         sticky offset so all four stay pinned while scrolling vertically,
         instead of overlapping at top:0. The offsets themselves are NOT
         hand-typed px: a ResizeObserver (see the headRowRefs effect in
         TablePane) measures each row's real rendered height and writes it
         into these --pp-head-top-N custom properties, so the stack stays
         correct no matter what font size or content changes the rows'
         actual height. The static px fallbacks only cover the one frame
         before that effect's first measurement runs. */
      .bbp-table--purchaseplan thead tr:nth-child(1) th { top: var(--pp-head-top-1, 0px); z-index: 6; }
      .bbp-table--purchaseplan thead tr:nth-child(2) th { top: var(--pp-head-top-2, 23px); z-index: 5; }
      .bbp-table--purchaseplan thead tr:nth-child(3) th { top: var(--pp-head-top-3, 46px); z-index: 4; }
      .bbp-table--purchaseplan thead tr:nth-child(4) th { top: var(--pp-head-top-4, 88px); z-index: 3; }
      .bbp-table--purchaseplan th.bbp-seasonhead-title {
        text-align: left; font-family: var(--font-serif); white-space: normal;
      }
      .bbp-seasonhead-summarycell { text-align: left; vertical-align: top; white-space: normal; padding: 3px 6px; }
      /* Evenly spaced 3-across grid (2 rows for the SS side: Annual then
         SS-specific; 1 row for FW) filling the full block width, instead of
         a single stretched-out column of rows. */
      .bbp-seasonhead-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 2px 16px; }
      .bbp-seasonhead-cell { display: flex; justify-content: flex-start; align-items: baseline; gap: 4px; font-family: var(--font-mono); white-space: nowrap; }
      .bbp-seasonhead-cell span { text-align: left; letter-spacing: 0.02em; }
      .bbp-seasonhead-cell strong { text-align: left; font-weight: inherit; }
      /* Per-currency Plan Rate / vs¥ / YoY mini-table, one per season,
         above the season title. Same uniform font as the rest of the
         table - only the season title itself is allowed to differ. */
      .bbp-ratetable-cell { text-align: left; vertical-align: top; white-space: normal; padding: 3px 6px; }
      .bbp-ratetable { display: flex; flex-direction: column; gap: 1px; }
      /* minmax(0, 1fr), not plain 1fr: a bare 1fr track is really
         minmax(auto, 1fr), which refuses to shrink a column below its
         content's natural width (e.g. a lone "2.9%" with no break point) -
         so once four of those hit a season block that's scrolled flush
         against the frozen Brand column, the grid pushed itself wider than
         its own <th> and the overflow bled into the frozen column's area.
         minmax(0, 1fr) lets each column actually shrink to fit. */
      .bbp-ratetable-row { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 6px; font-family: var(--font-mono); }
      .bbp-ratetable-row span { text-align: right; letter-spacing: 0.02em; }
      .bbp-ratetable-row span:first-child { text-align: left; }
      .bbp-ratetable-head span { font-family: var(--font-sans); letter-spacing: 0.04em; text-transform: uppercase; font-weight: 700; }
      /* Year blocks are separated by an actual empty column (one per year
         boundary, not one per season - so never between SS and FW of the
         same year) rather than a painted-on band. A real column can't be
         covered by a neighbor's content, doesn't need any padding
         workaround, and is trivially "always white, top to bottom" since
         it's just... an empty white cell in every row, header through
         footer. !important beats the ledger's black thead/Brand/Currency
         background rules, which otherwise outrank a single-class selector. */
      .bbp-yearspacer {
        width: 16px; min-width: 16px; max-width: 16px;
        padding: 0 !important; border: none !important; background: var(--surface) !important;
      }
      /* A second real column, right after the white spacer, marks where the
         year block actually starts. Tried this as a per-cell box-shadow
         first - it looked jagged, breaking at every row's horizontal rule
         instead of reading as one continuous line, and vanished entirely on
         the black header (box-shadow on a black-background cell is
         invisible against its own fill). A solid-filled column has neither
         problem: adjacent cells' backgrounds just abut with no seam, and
         staying black in every row (header included) needs no color-flip
         logic - it merges invisibly into the header's own black fill there,
         and reads as a solid black bar against the white data rows, so the
         white spacer -> black bar -> season data sequence is unbroken top
         to bottom regardless of what's behind it. */
      .bbp-yearstart-spacer {
        width: 3px; min-width: 3px; max-width: 3px;
        padding: 0 !important; border: none !important; background: #000000 !important;
      }
      /* Separation hierarchy, strongest to weakest:
           year boundary   16px white column (+ 3px black bar)
           season boundary  6px white column   <- SS | FW within a year
           PLAN | ACT       2px rule           <- the groupend-style line below
         The season gap is built exactly like the year gap (a real, borderless,
         always-white column in every row, header through total row), just
         narrower, so it reads as a lighter version of the same divider. */
      .bbp-seasonspacer {
        width: 6px; min-width: 6px; max-width: 6px;
        padding: 0 !important; border: none !important; background: var(--surface) !important;
      }
      /* PLAN | ACT: a 2px rule, same technique as .bbp-th-groupend/.bbp-td-groupend
         (white on the black header, black on white data/total rows). The Plan Share
         cell already carries the matching groupend border on its right; this puts
         the same line on the ACT Local Amt cell's left edge too, so the line is still
         drawn in every row even if one neighbour's border is dropped (border-collapse
         merges the two into one shared edge, so it never doubles up). */
      .bbp-table.bbp-table--ledger thead th.bbp-th-actstart { border-left: 2px solid var(--bg); }
      .bbp-table.bbp-table--ledger tbody td.bbp-td-actstart,
      .bbp-table.bbp-table--ledger tfoot td.bbp-td-actstart { border-left: 2px solid #000000; }
      .bbp-td-right { text-align: right; }
      .bbp-table { border-collapse: collapse; width: auto; font-size: 12px; }
      .bbp-table th, .bbp-table td {
        padding: 6px 5px; border-bottom: 1px solid var(--line); border-right: 1px solid var(--line); white-space: nowrap;
      }
      .bbp-table th:last-child, .bbp-table td:last-child { border-right: none; }
      .bbp-table thead th {
        font-family: var(--font-sans); font-weight: 400; font-size: 10px; letter-spacing: 0.08em; text-transform: uppercase;
        color: var(--ink-soft); text-align: center; background: var(--bg); line-height: 1.5;
        position: sticky; top: 0; z-index: 3; box-sizing: border-box;
      }
      .bbp-th-brand { text-align: left !important; position: sticky; left: 0; top: 0; background: var(--bg); z-index: 4; }
      .bbp-table thead th.bbp-th-bold { font-weight: 700; color: var(--ink); }

      .bbp-td-brand { text-align: left; font-weight: 400; position: sticky; left: 0; background: var(--surface); z-index: 1; vertical-align: middle; }
      .bbp-row--inactive .bbp-td-brand { color: var(--ink-soft); font-style: normal; }
      .bbp-td-currency { text-align: center; color: var(--ink-soft); font-family: var(--font-mono); font-size: 10px; letter-spacing: 0.05em; }
      .bbp-td-rate { text-align: right; }
      .bbp-td-num { text-align: right; font-family: var(--font-mono); font-weight: 300; }
      .bbp-td-jpy { text-align: right; font-family: var(--font-mono); font-weight: 400; }
      .bbp-td-jpy--plan { color: var(--ink-soft); }
      .bbp-td-jpy--actual { color: var(--ink); }
      .bbp-table td.bbp-td-bold { font-weight: 700; text-align: right; }
      .bbp-table td.bbp-td-bold .bbp-input { font-weight: 700; }
      .bbp-td-totallabel { text-align: right; font-weight: 500; font-size: 10px; letter-spacing: 0.1em; text-transform: uppercase; color: var(--ink-soft); }
      .bbp-fixed { font-family: var(--font-mono); color: var(--ink-soft); padding: 0 6px; font-weight: 300; }

      .bbp-table tfoot td { font-family: var(--font-mono); border-top: 1px solid var(--ink); border-bottom: none; background: var(--bg); }

      /* Ledger look, matching the original "By Brand" Excel ledger's actual
         fill/font/border styling (read via openpyxl): black header row,
         black Brand + Currency cells (header and data rows alike), plain
         white numeric cells, thin rules between ordinary columns and
         heavier rules at major column-group boundaries. */
      .bbp-table.bbp-table--ledger thead th { background: var(--ink); color: var(--bg); }
      .bbp-table.bbp-table--ledger thead th.bbp-th-bold { color: var(--bg); }
      .bbp-table.bbp-table--ledger .bbp-th-brand,
      .bbp-table.bbp-table--ledger .bbp-td-brand,
      .bbp-table.bbp-table--ledger .bbp-th-currency,
      .bbp-table.bbp-table--ledger .bbp-td-currency { background: var(--ink); color: var(--bg); }
      .bbp-table.bbp-table--ledger .bbp-row--inactive .bbp-td-brand,
      .bbp-table.bbp-table--ledger .bbp-row--inactive .bbp-td-currency { color: rgba(250, 250, 248, 0.55); }
      .bbp-table.bbp-table--ledger thead th.bbp-th-groupend { border-right: 2px solid var(--bg); }
      .bbp-table.bbp-table--ledger tbody td.bbp-td-groupend,
      .bbp-table.bbp-table--ledger tfoot td.bbp-td-groupend { border-right: 2px solid var(--ink); }
      /* Launch Plan's Event row lives in the (now black) Brand column - its
         tag/name-input/close-button default to dark-on-dark text, so flip
         them to light for readability there. */
      .bbp-table.bbp-table--ledger .bbp-td-brand .bbp-eventname { color: var(--bg); }
      .bbp-table.bbp-table--ledger .bbp-td-brand .bbp-eventname:hover { border-color: var(--bg); }
      .bbp-table.bbp-table--ledger .bbp-td-brand .bbp-eventname:focus { border-color: var(--bg); }
      .bbp-table.bbp-table--ledger .bbp-td-brand .bbp-eventtag { color: var(--bg); border-color: var(--bg); }
      .bbp-table.bbp-table--ledger .bbp-td-brand .bbp-chipclose { color: var(--bg); }

      .bbp-th-sortable { cursor: pointer; user-select: none; }
      .bbp-th-sortable:hover { color: var(--accent); }
      .bbp-table.bbp-table--ledger thead th.bbp-th-sortable:hover { color: var(--bg); text-decoration: underline; }
      .bbp-brandvis { display: inline-flex; align-items: center; margin-right: 6px; vertical-align: middle; }
      .bbp-brandvis--hidden { visibility: hidden; }

      /* Purchase Plan table only: one uniform font size/weight everywhere
         (summary, headers, data, brand names, pills) - matched to the vs
         Plan / YoY percentage pills' own size (11px), the one size already
         in use nobody had overridden elsewhere. The season title
         (■ 2027 SPRING/SUMMER) is the sole exception, 4pt larger and bold.
         Matching the shared .bbp-table--ledger's higher specificity (2
         classes) so this reliably wins over the single-class rules
         (.bbp-td-jpy, .bbp-th-bold, etc.) set elsewhere for the other tables.
         The thead sticky offsets don't need updating for this: they're
         measured live off the actual rendered row heights (see the
         headRowRefs/ResizeObserver effect), not hand-typed px. */
      .bbp-table--purchaseplan,
      .bbp-table--purchaseplan th,
      .bbp-table--purchaseplan td,
      .bbp-table--purchaseplan .bbp-input,
      .bbp-table--purchaseplan .bbp-pill { font-size: 11px !important; font-weight: 400 !important; }
      .bbp-table--purchaseplan th.bbp-seasonhead-title { font-size: 15px !important; font-weight: 700 !important; }
      /* Horizontal padding trimmed (vertical untouched, so row/cell height
         doesn't move) to reclaim the width the bigger font needs, so wide
         JPY totals keep fitting on one line without wrapping/overflowing -
         the table is table-layout:auto with nowrap cells, so a column only
         ever grows to fit its content, it never wraps or clips. */
      .bbp-table--purchaseplan th, .bbp-table--purchaseplan td { padding: 4px 2px; }
      /* Data rows (brand rows) get even tighter vertical padding than the
         header, per the ledger's denser row rhythm. */
      .bbp-table--purchaseplan tbody td { padding-top: 2px; padding-bottom: 2px; }

      /* Purchase Plan only: the table's shared --line/--ink tokens are a
         soft near-black (#111110), which reads as "grayish" against the
         data rows' true-white background. Cells with a black (--ink) fill
         (thead, Brand/Currency) already use --bg for their border color and
         are left untouched here; only the white-background cells get
         pushed to true #000000. Width/style untouched - only the color
         changes, so this doesn't affect row height. */
      .bbp-table--purchaseplan tbody td:not(.bbp-td-brand):not(.bbp-td-currency),
      .bbp-table--purchaseplan tfoot td { border-color: #000000 !important; }
      /* Belt-and-suspenders: the rule above already covers these (plain
         "td"), but the group-end divider (Plan Share | ACT Share -> vs
         Plan) is set by its own dedicated 2px rule elsewhere - restating it
         here by name guarantees the color wins with zero ambiguity. */
      .bbp-table--purchaseplan.bbp-table--ledger tbody td.bbp-td-groupend,
      .bbp-table--purchaseplan.bbp-table--ledger tfoot td.bbp-td-groupend { border-right-color: #000000 !important; }

      /* Row highlight on Brand-name hover: 2px lines above/below the row,
         via inset box-shadow (not border) so row height never moves.
         Applied per-cell via :has() rather than a single row-level border,
         so it paints identically on the sticky Brand column too and reads
         as one continuous line across the whole row regardless of scroll
         position - and background-color is untouched, only the lines. Black
         everywhere except the Brand/Currency cells, which keep a black fill
         (ledger styling) - a black line there would vanish against it, so
         those two get the white/--bg line instead, same as the year band. */
      .bbp-table--purchaseplan tbody tr:has(.bbp-td-brand:hover) td {
        box-shadow: inset 0 2px 0 0 #000000, inset 0 -2px 0 0 #000000;
      }
      .bbp-table--purchaseplan tbody tr:has(.bbp-td-brand:hover) td.bbp-td-brand,
      .bbp-table--purchaseplan tbody tr:has(.bbp-td-brand:hover) td.bbp-td-currency,
      .bbp-table--purchaseplan tbody tr:has(.bbp-td-brand:hover) td.bbp-yearstart-spacer {
        box-shadow: inset 0 2px 0 0 var(--bg), inset 0 -2px 0 0 var(--bg) !important;
      }

      .bbp-input {
        border: 1px solid transparent; background: transparent; padding: 3px 4px; border-radius: 0;
        font-size: 12px; font-weight: 300; color: var(--ink); text-align: right;
      }
      .bbp-input:hover { border-bottom: 1px solid var(--line); }
      .bbp-input:focus { outline: none; border-bottom: 1px solid var(--ink); background: transparent; }
      .bbp-input--name { text-align: left; width: 220px; font-weight: 400; }

      .bbp-pill { display: inline-block; padding: 0; border-radius: 0; font-size: 11px; font-family: var(--font-mono); font-weight: 400; background: transparent !important; }
      .bbp-pill--positive { color: var(--positive); }
      .bbp-pill--negative { color: var(--negative); }
      .bbp-pill--neutral { color: var(--ink-soft); }

      .bbp-chartcard { background: var(--surface); border: 1px solid var(--line); border-radius: 0; padding: 28px 30px; margin-bottom: 24px; }
      .bbp-chartcard-title { font-family: var(--font-serif); font-size: 12px; font-weight: 500; letter-spacing: 0.12em; text-transform: uppercase; margin: 0 0 22px; color: var(--ink-soft); }
      .bbp-chartcard-headrow { display: flex; align-items: center; justify-content: space-between; margin-bottom: 22px; gap: 16px; }
      .bbp-chartcard-title--flush { margin-bottom: 0; }
      .bbp-empty { color: var(--ink-soft); font-size: 13px; padding: 30px 0; text-align: center; }

      .bbp-mastersection { background: var(--surface); border: 1px solid var(--line); border-radius: 0; padding: 24px 26px; margin-bottom: 20px; }
      .bbp-mastersection-head { display: flex; justify-content: space-between; align-items: center; margin-bottom: 18px; padding-bottom: 16px; border-bottom: 1px solid var(--line); }
      .bbp-mastersection-head h2 { font-family: var(--font-serif); font-size: 11px; letter-spacing: 0.14em; text-transform: uppercase; margin: 0; font-weight: 500; color: var(--ink-soft); }
      .bbp-masterlist { display: flex; flex-direction: column; gap: 0; max-height: 340px; overflow-y: auto; }
      .bbp-masterlist--wrap { flex-direction: row; flex-wrap: wrap; max-height: none; gap: 10px; }
      .bbp-masterrow { display: flex; align-items: center; gap: 14px; padding: 10px 0; border-bottom: 1px solid var(--line); }
      .bbp-currencycode { font-family: var(--font-mono); font-weight: 500; width: 48px; letter-spacing: 0.05em; }
      .bbp-currencyname { flex: 1; color: var(--ink-soft); font-size: 12px; }
      .bbp-brandipc { display: flex; align-items: center; gap: 6px; font-size: 10px; letter-spacing: 0.04em; color: var(--ink-soft); }

      .bbp-tpllist { display: flex; flex-direction: column; gap: 20px; }
      .bbp-tplcard { border: 1px solid var(--line); padding: 18px 20px; display: flex; flex-direction: column; gap: 16px; }
      .bbp-tplcard-head { display: flex; align-items: flex-end; justify-content: space-between; gap: 16px; }
      .bbp-tplsection { display: flex; flex-direction: column; gap: 10px; padding-top: 14px; border-top: 1px solid var(--line); }
      .bbp-tplsizerows { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }
      .bbp-tplsizerow { display: flex; align-items: center; gap: 4px; border: 1px solid var(--line); padding: 4px 6px; }
      .bbp-tplsizerow-size, .bbp-tplsizerow-col { width: 48px; text-align: center; }

      .bbp-seasonchip {
        display: flex; align-items: center; gap: 10px; background: var(--surface); border: 1px solid var(--line);
        padding: 8px 12px; border-radius: 0; font-family: var(--font-mono); font-size: 11px; letter-spacing: 0.05em;
      }
      .bbp-chipclose { border: none; background: transparent; color: var(--ink-soft); cursor: pointer; font-size: 13px; line-height: 1; font-weight: 300; }

      .bbp-eventlabel { display: flex; align-items: center; gap: 8px; }
      .bbp-eventtag {
        font-size: 8px; letter-spacing: 0.08em; text-transform: uppercase; border: 1px solid var(--line);
        padding: 1px 5px; color: var(--ink-soft); flex-shrink: 0;
      }
      .bbp-eventname {
        border: 1px solid transparent; background: transparent; font-size: 12.5px; color: var(--ink);
        padding: 2px 4px; flex: 1; min-width: 100px;
      }
      .bbp-eventname:hover { border-color: var(--line); }
      .bbp-eventname:focus { outline: none; border-color: var(--ink); }

      .bbp-table--payment td, .bbp-table--payment th { font-size: 11px; }
      .bbp-td-sublabel {
        font-family: var(--font-mono); font-size: 9px; letter-spacing: 0.1em; text-transform: uppercase;
        color: var(--ink-soft); white-space: nowrap; text-align: center;
      }
      .bbp-payrow-first td { border-top: 1px solid var(--ink); border-bottom: 1px dotted var(--line); }
      .bbp-payrow-mid td { border-bottom: 1px dotted var(--line); }
      .bbp-payrow-total td { color: var(--ink); border-bottom: none; }
      .bbp-payrow-total .bbp-td-sublabel { color: var(--ink); }
      .bbp-table tfoot tr.bbp-payrow-first td { border-bottom: 1px dotted var(--line); }
      .bbp-table tfoot tr.bbp-payrow-mid td { border-bottom: 1px dotted var(--line); }
      .bbp-chipclose:hover { color: var(--ink); }

      .bbp-btn {
        font-family: var(--font-sans); font-size: 10px; letter-spacing: 0.12em; text-transform: uppercase; padding: 10px 18px; border-radius: 0;
        border: 1px solid var(--ink); background: var(--ink); color: var(--bg); cursor: pointer; font-weight: 400;
      }
      .bbp-btn:hover { background: var(--bg); color: var(--ink); }
      .bbp-btn--ghost { background: transparent; color: var(--ink-soft); border: 1px solid var(--line); margin-left: auto; }
      .bbp-btn--ghost:hover { border-color: var(--ink); color: var(--ink); background: transparent; }

      .bbp-modal-overlay {
        position: fixed; inset: 0; background: rgba(17,17,16,0.4);
        display: flex; align-items: center; justify-content: center; z-index: 50;
      }
      .bbp-modal {
        background: var(--surface); border: 1px solid var(--ink); border-radius: 0;
        padding: 28px 28px 22px; width: 340px; max-width: 90%;
      }
      .bbp-modal-title { font-size: 12px; letter-spacing: 0.12em; text-transform: uppercase; font-weight: 500; margin-bottom: 14px; }
      .bbp-modal-message { font-size: 13px; line-height: 1.6; color: var(--ink-soft); margin-bottom: 18px; }
      .bbp-modal-field { display: flex; flex-direction: column; gap: 6px; margin-bottom: 16px; }
      .bbp-modal-field label { font-size: 10px; letter-spacing: 0.08em; text-transform: uppercase; color: var(--ink-soft); }
      .bbp-modal-field input {
        font-family: var(--font-sans); font-size: 13px; padding: 9px 10px; border: 1px solid var(--line);
        border-radius: 0; background: var(--bg); color: var(--ink);
      }
      .bbp-modal-field input:focus { outline: none; border-color: var(--ink); }
      .bbp-modal-actions { display: flex; justify-content: flex-end; gap: 10px; margin-top: 6px; }
      .bbp-modal-btn {
        font-family: var(--font-sans); font-size: 10px; letter-spacing: 0.1em; text-transform: uppercase;
        padding: 9px 16px; border-radius: 0; border: 1px solid var(--ink); background: var(--ink); color: var(--bg); cursor: pointer;
      }
      .bbp-modal-btn:hover { opacity: 0.8; }
      .bbp-modal-btn--ghost { background: transparent; color: var(--ink); }
      .bbp-modal-btn--ghost:hover { background: var(--bg); opacity: 1; }
      .bbp-modal-btn--danger { border-color: var(--negative); background: var(--negative); }

      /* Orders tab */
      .bbp-fromorders { font-family: var(--font-mono); display: inline-flex; align-items: center; gap: 6px; }
      .bbp-fromorders-boxed { border: 1px solid var(--ink); padding: 1px 6px; }
      .bbp-ordercard { background: var(--surface); border: 1px solid var(--line); padding: 20px 22px; margin-bottom: 16px; }
      .bbp-ordercard h3 {
        font-family: var(--font-serif); font-size: 11px; letter-spacing: 0.12em; text-transform: uppercase;
        font-weight: 500; color: var(--ink-soft); margin: 0 0 16px; padding-bottom: 10px; border-bottom: 1px solid var(--line);
      }
      .bbp-ordergrid { display: grid; gap: 16px 20px; }
      .bbp-ordergrid--2 { grid-template-columns: 1fr 1fr; }
      .bbp-ordergrid--3 { grid-template-columns: 1fr 1fr 1fr; }
      .bbp-ordergrid--4 { grid-template-columns: 1fr 1fr 1fr 1fr; }
      .bbp-field { display: flex; flex-direction: column; gap: 6px; }
      .bbp-field--span2 { grid-column: span 2; }
      .bbp-field label { font-size: 10px; letter-spacing: 0.08em; text-transform: uppercase; color: var(--ink-soft); }
      .bbp-textinput, .bbp-textarea {
        font-family: var(--font-sans); font-size: 13px; padding: 8px 10px; border: 1px solid var(--line);
        border-radius: 0; background: var(--bg); color: var(--ink); width: 100%; box-sizing: border-box;
      }
      .bbp-textarea { resize: vertical; line-height: 1.5; }
      .bbp-textinput:focus, .bbp-textarea:focus { outline: none; border-color: var(--ink); }
      .bbp-computed {
        font-family: var(--font-mono); font-size: 13px; padding: 8px 10px; border: 1px solid var(--line);
        background: var(--bg); min-height: 34px; box-sizing: border-box;
      }
      .bbp-withimg { display: grid; grid-template-columns: 90px 1fr; gap: 10px; align-items: start; }
      .bbp-imgzone {
        position: relative; border: 1px dashed var(--line); aspect-ratio: 1/1; display: flex;
        align-items: center; justify-content: center; overflow: hidden; background: var(--bg);
      }
      .bbp-imgzone.is-drag { border-color: var(--ink); }
      .bbp-imgzone-placeholder {
        display: flex; align-items: center; justify-content: center; width: 100%; height: 100%;
        cursor: pointer; font-size: 9px; letter-spacing: 0.06em; text-transform: uppercase; color: var(--ink-soft);
        text-align: center; padding: 4px;
      }
      .bbp-imgzone-preview { width: 100%; height: 100%; object-fit: cover; }
      .bbp-imgbroken {
        width: 100%; height: 100%; display: flex; align-items: center; justify-content: center;
        text-align: center; padding: 6px; font-size: 9px; letter-spacing: 0.06em; text-transform: uppercase;
        color: var(--ink-soft); background: var(--bg); line-height: 1.5;
      }
      .bbp-imgzone-remove {
        position: absolute; top: 2px; right: 2px; width: 16px; height: 16px; border: none;
        background: var(--ink); color: var(--bg); font-size: 11px; line-height: 1; cursor: pointer;
      }
      .bbp-sizerow { display: flex; gap: 10px; align-items: center; flex-wrap: wrap; }
      .bbp-sizecell { display: flex; flex-direction: column; align-items: center; gap: 4px; }
      .bbp-sizecell label { font-size: 9px; letter-spacing: 0.06em; text-transform: uppercase; color: var(--ink-soft); }
      .bbp-sizecell input {
        width: 48px; text-align: center; font-family: var(--font-mono); font-size: 12px;
        padding: 6px 4px; border: 1px solid var(--line); background: var(--bg); color: var(--ink);
      }
      .bbp-sizetotal { font-family: var(--font-mono); font-size: 12px; padding: 6px 12px; border: 1px solid var(--line); }
      .bbp-orderactions { display: flex; gap: 10px; margin-top: 4px; margin-bottom: 40px; }
      .bbp-draftbanner {
        display: flex; align-items: center; justify-content: space-between; gap: 14px; flex-wrap: wrap;
        border: 1px solid var(--ink); background: var(--surface); padding: 12px 16px; margin-bottom: 16px;
        font-size: 12px; color: var(--ink);
      }
      .bbp-draftbanner-actions { display: flex; gap: 8px; }
      /* Hidden on desktop - the Pricing section's own computed row is
         already always in view there. Shown fixed-to-viewport on mobile
         only, see the media query below. */
      .bbp-ordpricebar { display: none; }
      .bbp-ordpricebar-item { display: flex; flex-direction: column; align-items: center; gap: 2px; flex: 1; }
      .bbp-ordpricebar-item span { font-size: 9px; letter-spacing: 0.06em; text-transform: uppercase; opacity: 0.75; }
      .bbp-ordpricebar-item strong { font-family: var(--font-mono); font-size: 13px; font-weight: 600; }
      .bbp-orderrowactions { display: flex; gap: 8px; }
      .bbp-iconbtn {
        font-family: var(--font-sans); font-size: 10px; letter-spacing: 0.06em; text-transform: uppercase;
        background: transparent; border: 1px solid var(--line); color: var(--ink); padding: 5px 9px; cursor: pointer;
      }
      .bbp-iconbtn:hover { border-color: var(--ink); }

      .bbp-ordlist { display: flex; flex-direction: column; gap: 16px; }
      .bbp-ordlcard {
        display: flex; align-items: flex-start; gap: 20px; background: var(--surface); border: 1px solid var(--line); padding: 18px;
      }
      .bbp-ordlcard-photo { width: 160px; flex-shrink: 0; }
      .bbp-ordlcard-tag {
        font-family: var(--font-mono); font-size: 11px; letter-spacing: 0.04em; color: var(--ink-soft);
        padding-bottom: 6px; margin-bottom: 8px; border-bottom: 1px solid var(--line);
      }
      .bbp-ordlcard-img {
        width: 160px; height: 190px; border: 1px solid var(--line); background: var(--bg);
        display: flex; align-items: center; justify-content: center; overflow: hidden;
      }
      .bbp-ordlcard-img img { width: 100%; height: 100%; object-fit: cover; cursor: zoom-in; }
      .bbp-ordlcard-body { flex: 1; min-width: 0; display: flex; flex-direction: column; gap: 14px; }
      .bbp-ordlcard-headrow { display: flex; justify-content: space-between; align-items: flex-start; gap: 16px; }
      .bbp-ordlcard-headtext { min-width: 0; }
      .bbp-ordlcard-eyebrow {
        font-size: 10px; letter-spacing: 0.06em; text-transform: uppercase; color: var(--ink-soft); margin-bottom: 4px;
      }
      .bbp-ordlcard-model { font-family: var(--font-serif); font-size: 16px; font-weight: 600; color: var(--ink); }
      .bbp-ordlcard-color { font-size: 12px; color: var(--ink-soft); margin-top: 2px; }
      .bbp-ordlcard-modelrow { display: flex; align-items: baseline; gap: 8px; flex-wrap: wrap; }
      .bbp-ordlcard-modelrow .bbp-ordlcard-color { margin-top: 0; }
      .bbp-ordlcard-deliv { display: flex; flex-direction: column; gap: 10px; flex-shrink: 0; text-align: right; }
      .bbp-ordlcard-delivitem { display: flex; flex-direction: column; gap: 2px; }
      .bbp-ordlcard-delivitem span {
        font-size: 9px; letter-spacing: 0.06em; text-transform: uppercase; color: var(--ink-soft);
      }
      .bbp-ordlcard-delivitem strong { font-family: var(--font-mono); font-size: 13px; color: var(--ink); }

      .bbp-sizechiprow { display: flex; gap: 6px; flex-wrap: wrap; flex-shrink: 0; }
      .bbp-sizechip {
        display: flex; flex-direction: column; align-items: center; gap: 2px; min-width: 40px;
        border: 1px solid var(--line); padding: 5px 8px; background: var(--bg);
      }
      .bbp-sizechip-label { font-size: 9px; letter-spacing: 0.04em; text-transform: uppercase; color: var(--ink-soft); }
      .bbp-sizechip-qty { font-family: var(--font-mono); font-size: 13px; font-weight: 600; color: var(--ink); }
      .bbp-sizechip--total { background: var(--ink); border-color: var(--ink); }
      .bbp-sizechip--total .bbp-sizechip-label, .bbp-sizechip--total .bbp-sizechip-qty { color: var(--bg); }

      .bbp-ordlcard-numitem { display: flex; flex-direction: column; gap: 2px; }
      .bbp-ordlcard-numitem span {
        font-size: 9px; letter-spacing: 0.06em; text-transform: uppercase; color: var(--ink-soft);
      }
      .bbp-ordlcard-numitem strong { font-family: var(--font-mono); font-size: 13px; color: var(--ink); }
      .bbp-ordlcard-memo { font-size: 11px; color: var(--ink-soft); font-style: italic; }

      .bbp-ordlcard-detailrow { display: flex; gap: 22px; flex-wrap: wrap; align-items: flex-start; }
      .bbp-ordlcard-detailcol { display: flex; flex-direction: column; gap: 8px; min-width: 100px; }
      .bbp-ordlcard-detailcol--swatches { flex: 1; min-width: 200px; }
      .bbp-ordlcard-collabel {
        font-size: 9px; letter-spacing: 0.1em; text-transform: uppercase; color: var(--ink-soft);
        font-weight: 600; padding-bottom: 4px; border-bottom: 1px solid var(--line);
      }
      .bbp-ordlcard-swatchgrid { display: flex; gap: 12px; flex-wrap: wrap; }
      .bbp-ordlcard-swatch { width: 130px; flex-shrink: 0; }
      .bbp-ordlcard-swatch-img {
        width: 130px; height: 155px; border: 1px solid var(--line); background: var(--bg);
        display: flex; align-items: center; justify-content: center; overflow: hidden; margin-bottom: 6px;
      }
      .bbp-ordlcard-swatch-img img { width: 100%; height: 100%; object-fit: cover; cursor: zoom-in; }
      .bbp-ordlcard-swatch-txt { font-size: 11px; color: var(--ink-soft); line-height: 1.4; }
      .bbp-ordlcard-badge { font-family: var(--font-mono); color: var(--ink); font-weight: 600; margin-right: 4px; }

      .bbp-lightbox {
        position: fixed; inset: 0; background: rgba(0, 0, 0, 0.85); display: flex; align-items: center;
        justify-content: center; z-index: 300; cursor: zoom-out; padding: 40px; box-sizing: border-box;
      }
      .bbp-lightbox img { max-width: 100%; max-height: 100%; object-fit: contain; box-shadow: 0 8px 40px rgba(0, 0, 0, 0.5); }

      /* Export/Print: compact card, 5 fit per printed page */
      .bbp-ordlist--compact { gap: 0; }
      .bbp-ordlcard--compact {
        gap: 16px; padding: 13px 0; background: transparent; border: none; border-bottom: 1px solid var(--line);
      }
      .bbp-ordlcard--compact .bbp-ordlcard-photo { width: 76px; }
      .bbp-ordlcard--compact .bbp-ordlcard-tag { font-size: 11px; font-weight: 700; color: var(--ink); padding-bottom: 3px; margin-bottom: 4px; }
      .bbp-ordlcard--compact .bbp-ordlcard-img { width: 76px; height: 92px; }
      .bbp-ordlcard--compact .bbp-ordlcard-body { gap: 6px; }
      .bbp-ordlcard--compact .bbp-ordlcard-eyebrow { font-size: 8px; margin-bottom: 1px; }
      .bbp-ordlcard--compact .bbp-ordlcard-model { font-size: 13px; }
      .bbp-ordlcard--compact .bbp-ordlcard-color { font-size: 10px; margin-top: 0; }
      .bbp-ordlcard--compact .bbp-ordlcard-headrow { gap: 10px; }
      .bbp-ordlcard--compact .bbp-ordlcard-deliv { gap: 6px; }
      .bbp-ordlcard--compact .bbp-ordlcard-delivitem span { font-size: 7.5px; }
      .bbp-ordlcard--compact .bbp-ordlcard-delivitem strong { font-size: 11px; }
      .bbp-ordlcard--compact .bbp-sizechiprow { gap: 3px; flex-wrap: nowrap; overflow: hidden; }
      .bbp-ordlcard--compact .bbp-sizechip { min-width: 22px; padding: 2px 4px; }
      .bbp-ordlcard--compact .bbp-sizechip-label { font-size: 6px; }
      .bbp-ordlcard--compact .bbp-sizechip-qty { font-size: 9.5px; }
      .bbp-ordlcard--compact .bbp-ordlcard-detailrow { gap: 12px; }
      .bbp-ordlcard--compact .bbp-ordlcard-detailcol { gap: 4px; min-width: 70px; }
      .bbp-ordlcard--compact .bbp-ordlcard-detailcol--swatches { min-width: 160px; }
      .bbp-ordlcard--compact .bbp-ordlcard-collabel { font-size: 7px; padding-bottom: 2px; }
      .bbp-ordlcard--compact .bbp-ordlcard-swatchgrid { gap: 6px; }
      .bbp-ordlcard--compact .bbp-ordlcard-swatch { width: 76px; }
      .bbp-ordlcard--compact .bbp-ordlcard-swatch-img { width: 76px; height: 92px; margin-bottom: 3px; }
      .bbp-ordlcard--compact .bbp-ordlcard-swatch-txt { font-size: 8px; }
      .bbp-ordlcard--compact .bbp-ordlcard-badge { font-size: 8px; }
      .bbp-ordlcard--compact .bbp-ordlcard-numitem span { font-size: 7px; }
      .bbp-ordlcard--compact .bbp-ordlcard-numitem strong { font-size: 10px; }
      .bbp-ordlcard--compact .bbp-ordlcard-memo { font-size: 9px; }

      /* Export / Print preview */
      .bbp-exportpreview { background: var(--surface); border: 1px solid var(--line); padding: 40px 44px; margin-bottom: 40px; }
      .bbp-exportheader {
        display: grid; grid-template-columns: 1fr auto 1fr; align-items: start; gap: 16px;
        border-bottom: 2px solid var(--ink); padding-bottom: 10px; margin-bottom: 12px;
      }
      .bbp-exportheader-center { text-align: center; align-self: end; }
      .bbp-exportbrand { font-family: var(--font-serif); font-size: 14px; font-weight: 400; letter-spacing: 0.01em; color: var(--ink-soft); }
      .bbp-exportsub { font-size: 8.5px; letter-spacing: 0.1em; text-transform: uppercase; color: var(--ink-soft); margin-top: 2px; }
      .bbp-exportmeta { text-align: right; font-family: var(--font-mono); font-size: 10px; color: var(--ink-soft); line-height: 1.4; }
      .bbp-exportdoctype {
        font-family: var(--font-sans); font-size: 12px; font-weight: 600; letter-spacing: 0.06em;
        text-transform: uppercase; color: var(--ink); margin-top: 4px;
      }
      .bbp-exportbrandrow { display: flex; flex-direction: column; align-items: flex-start; gap: 0; }
      .bbp-exportlogo { height: 22px; width: auto; object-fit: contain; flex-shrink: 0; }
      .bbp-exportinfo {
        display: grid; grid-template-columns: repeat(4, 1fr); gap: 28px;
        margin-bottom: 16px; padding-bottom: 12px; border-bottom: 1px solid var(--line);
        font-size: 10.5px; line-height: 1.5; color: var(--ink-soft);
      }
      .bbp-exportinfo-label {
        font-size: 9px; letter-spacing: 0.08em; text-transform: uppercase; color: var(--ink);
        font-weight: 600; margin-bottom: 3px;
      }
      .bbp-exporttotals {
        display: flex; justify-content: flex-end; gap: 24px; margin-top: 18px; padding-top: 14px;
        border-top: 1px solid var(--ink); font-family: var(--font-mono); font-size: 11px; flex-wrap: wrap;
      }
      .bbp-exporttotals-main { font-weight: 500; }
      .bbp-colcheckrow { display: flex; flex-wrap: wrap; gap: 16px 24px; }
      .bbp-colcheckhead { display: flex; justify-content: space-between; align-items: center; margin-bottom: 16px; padding-bottom: 10px; border-bottom: 1px solid var(--line); }
      .bbp-colcheckhead h3 { margin: 0; padding: 0; border: none; }
      .bbp-colcheckbulk { display: flex; gap: 8px; }

      @media (max-width: 720px) {
        .bbp-root { flex-direction: column; min-height: 0; }
        .bbp-side, .bbp-side--floating {
          position: static; width: auto; flex-direction: row; align-items: center; padding: 14px 16px;
          border-right: none; border-bottom: 1px solid var(--line); gap: 16px; overflow-x: auto; box-shadow: none;
        }
        .bbp-side--floating::before { content: none; }
        .bbp-side--floating .bbp-brandmark, .bbp-side--floating .bbp-nav,
        .bbp-side--floating .bbp-savebox, .bbp-side--floating .bbp-backupbox { opacity: 1; }
        .bbp-brandmark { margin-bottom: 0; flex-shrink: 0; }
        .bbp-brandmark-eyebrow { display: none; }
        .bbp-brandmark-title { font-size: 15px; }
        .bbp-nav { flex-direction: row; flex: none; gap: 4px; }
        .bbp-navitem {
          border-left: none; border-bottom: 1px solid transparent; padding: 6px 8px; font-size: 10px; white-space: nowrap;
        }
        .bbp-navitem.is-active { border-left-color: transparent; border-bottom-color: var(--ink); }
        .bbp-savebox, .bbp-backupbox { display: none; }

        .bbp-main { padding: 20px 16px; }
        .bbp-title { font-size: 20px; }
        .bbp-pane-head { flex-direction: column; align-items: flex-start; }
        .bbp-headctrls { flex-wrap: wrap; width: 100%; gap: 10px; }

        /* Orders list view: keep the exact desktop card layout/min-width
           instead of squeezing it down - squeezing was making brand/color
           text wrap one word per line. A fixed min-width plus horizontal
           scroll on the list keeps every card exactly as wide (and as
           readable) as on desktop; the viewport's own pinch-zoom (nothing
           in this app's viewport meta restricts it) still works normally
           since nothing here sets touch-action or a fixed zoom level.
           Excludes .bbp-ordlcard--compact, the separate PDF-export preview
           list, which is deliberately narrow. */
        .bbp-ordlist { overflow-x: auto; }
        .bbp-ordlist .bbp-ordlcard:not(.bbp-ordlcard--compact) { min-width: 720px; }

        /* Orders form (New/Edit Order) only - scoped through
           .bbp-orderformpane so this doesn't change any other tab's mobile
           forms. Every field already reachable, none hidden/collapsed;
           this is purely about making them comfortable to use with a
           finger: 16px+ text so iOS Safari doesn't auto-zoom on focus
           (auto-zoom is what actually made pinch-zoom feel broken here -
           the OS was zooming and re-zooming on its own every time a field
           was tapped), and larger tap targets throughout. */
        .bbp-orderformpane .bbp-ordergrid--2,
        .bbp-orderformpane .bbp-ordergrid--3,
        .bbp-orderformpane .bbp-ordergrid--4 { grid-template-columns: 1fr; }
        .bbp-orderformpane .bbp-field--span2 { grid-column: span 1; }
        .bbp-orderformpane .bbp-withimg { grid-template-columns: 1fr; }
        .bbp-orderformpane .bbp-imgzone { aspect-ratio: 16/9; }
        .bbp-orderformpane .bbp-imgzone-remove { width: 32px; height: 32px; font-size: 16px; }
        .bbp-orderformpane .bbp-ordercard { padding: 16px; }
        .bbp-orderformpane .bbp-orderactions { flex-direction: column; margin-bottom: 68px; }
        .bbp-orderformpane .bbp-orderactions .bbp-btn { width: 100%; padding: 15px; font-size: 12px; }
        .bbp-orderformpane .bbp-select,
        .bbp-orderformpane .bbp-textinput,
        .bbp-orderformpane .bbp-textarea {
          font-size: 16px; padding: 12px 14px; width: 100%; box-sizing: border-box;
        }
        .bbp-orderformpane .bbp-sizerow { gap: 10px; }
        .bbp-orderformpane .bbp-sizecell input { width: 48px; font-size: 16px; padding: 10px 4px; }
        .bbp-ordpricebar { display: flex; }

        /* Brand picker on phones: full width, 16px+ text so iOS Safari doesn't
           zoom in when it gains focus, and tall rows that are easy to tap. */
        .bbp-brandpicker { display: block; width: 100%; min-width: 0; }
        .bbp-brandpicker-input { font-size: 16px; padding: 12px 34px 12px 14px; }
        .bbp-brandpicker-list { max-height: 45vh; }
        .bbp-brandpicker-item { padding: 14px 14px; font-size: 16px; }

        .bbp-mastersection-head { flex-wrap: wrap; gap: 10px; }
        .bbp-masterrow { flex-wrap: wrap; }
      }

      @page { size: A4; margin: 14mm; }
      @media print {
        .bbp-side, .bbp-noprint { display: none !important; }
        .bbp-main { padding: 0 !important; }
        .bbp-exportpreview { border: none !important; padding: 12mm !important; }
        .bbp-ordlcard { break-inside: avoid; }
        .bbp-exportpreview, .bbp-exportpreview * {
          -webkit-print-color-adjust: exact; print-color-adjust: exact;
        }
      }
    `}</style>
  );
}
