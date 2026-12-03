#!/usr/bin/env python3
"""
AMC Commission Management System — Fliber Wealth (ARN-275255)
==============================================================
One file: PostgreSQL schema + seed data + REST API (FastAPI) + web front end.
All rates are 1st-year trail, % p.a., EXCLUDING GST.

Install (Python 3.10+, PostgreSQL 14+):
    pip install fastapi "uvicorn[standard]" "psycopg[binary]" python-multipart pdfplumber openpyxl anthropic

Set up:
    export DATABASE_URL=postgresql://user:password@localhost:5432/commissions
    export ANTHROPIC_API_KEY=sk-ant-...        # optional: enables automatic reading of AMC letters
    python commission_app.py init --seed --admin "Vikram"    # prints the admin API key ONCE

Run:
    python commission_app.py serve --port 8000
    open http://localhost:8000          (front end; sign in with the API key)
    open http://localhost:8000/docs     (interactive API documentation)

More users:
    python commission_app.py adduser "Ops desk" --role editor     # viewer | editor | admin

Hosting without a terminal (Render, Railway, etc.):
    set DATABASE_URL and ADMIN_API_KEY (any long secret you choose) and start with
    python commission_app.py serve --host 0.0.0.0 --port $PORT
    On start-up the app creates its tables, loads the seed data into an empty database
    and lets you sign in with ADMIN_API_KEY. Set AUTO_SEED=0 to start with no data.
"""

import argparse
import csv
import hashlib
import io
import json
import os
import secrets
from contextlib import asynccontextmanager
from datetime import date, datetime, timedelta, timezone
from decimal import ROUND_HALF_UP, Decimal

import psycopg
from fastapi import Depends, FastAPI, File, Form, Header, HTTPException, Query, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, StreamingResponse
from psycopg.rows import dict_row
from pydantic import BaseModel, Field

# ============================================================== settings
DATABASE_URL = os.environ.get("DATABASE_URL", "postgresql://postgres:postgres@localhost:5432/commissions").replace("+psycopg", "")
ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY")
ANTHROPIC_MODEL = os.environ.get("ANTHROPIC_MODEL", "claude-sonnet-5-5")
MAX_UPLOAD_MB = int(os.environ.get("MAX_UPLOAD_MB", "20"))
MAX_TEXT_CHARS = int(os.environ.get("MAX_TEXT_CHARS", "120000"))
GST_RATE = Decimal(os.environ.get("GST_RATE", "0.18"))
LARGE_CHANGE_PCT = Decimal(os.environ.get("LARGE_CHANGE_PCT", "25"))
CORS_ORIGINS = [o for o in os.environ.get("CORS_ORIGINS", "").split(",") if o]
LEGACY_FROM = date(2026, 1, 1)   # start date for rates carried over from the old Excel with no letter

# ============================================================== schema
SCHEMA_SQL = r"""
CREATE EXTENSION IF NOT EXISTS btree_gist;

CREATE TABLE IF NOT EXISTS app_user (
    id BIGSERIAL PRIMARY KEY, name TEXT NOT NULL, email TEXT UNIQUE,
    role TEXT NOT NULL DEFAULT 'viewer' CHECK (role IN ('viewer','editor','admin')),
    api_key_hash TEXT NOT NULL UNIQUE, active BOOLEAN NOT NULL DEFAULT TRUE,
    created_at TIMESTAMPTZ NOT NULL DEFAULT now());

CREATE TABLE IF NOT EXISTS amc (
    id BIGSERIAL PRIMARY KEY,
    code TEXT NOT NULL UNIQUE CHECK (code ~ '^[a-z0-9][a-z0-9-]*$'),
    name TEXT NOT NULL UNIQUE, rm_name TEXT, rm_email TEXT,
    display_order INT NOT NULL DEFAULT 100,
    tracker_col TEXT,                                   -- column in the legacy Excel tracker
    active BOOLEAN NOT NULL DEFAULT TRUE, notes TEXT,
    created_at TIMESTAMPTZ NOT NULL DEFAULT now(), updated_at TIMESTAMPTZ NOT NULL DEFAULT now());

CREATE TABLE IF NOT EXISTS category (
    id BIGSERIAL PRIMARY KEY, code TEXT NOT NULL UNIQUE, label TEXT NOT NULL,
    asset_class TEXT NOT NULL CHECK (asset_class IN ('equity','hybrid','debt','fof','other')),
    hint TEXT, display_order INT NOT NULL DEFAULT 100,
    tracker_rows INT[] NOT NULL DEFAULT '{}');          -- row(s) in the legacy Excel tracker

CREATE TABLE IF NOT EXISTS structure (                  -- one commission letter from an AMC
    id BIGSERIAL PRIMARY KEY, amc_id BIGINT REFERENCES amc(id),
    period_from DATE, period_to DATE,
    source_filename TEXT NOT NULL, file_sha256 TEXT NOT NULL, file_bytes BYTEA, raw_text TEXT,
    gst_basis TEXT, detected_amc TEXT, extraction JSONB,
    status TEXT NOT NULL DEFAULT 'draft' CHECK (status IN ('draft','applied','discarded','failed')),
    error TEXT,
    uploaded_by BIGINT REFERENCES app_user(id), uploaded_at TIMESTAMPTZ NOT NULL DEFAULT now(),
    applied_by BIGINT REFERENCES app_user(id), applied_at TIMESTAMPTZ,
    CHECK (period_to IS NULL OR period_from IS NULL OR period_to >= period_from));
CREATE UNIQUE INDEX IF NOT EXISTS ux_structure_applied_file ON structure (amc_id, file_sha256) WHERE status = 'applied';

CREATE TABLE IF NOT EXISTS structure_line (             -- rates read from a letter, awaiting review
    id BIGSERIAL PRIMARY KEY,
    structure_id BIGINT NOT NULL REFERENCES structure(id) ON DELETE CASCADE,
    category_id BIGINT REFERENCES category(id), scheme_name TEXT NOT NULL,
    rate NUMERIC(7,4) CHECK (rate >= 0 AND rate <= 5),
    rate_basis TEXT NOT NULL DEFAULT 'ex_gst', note TEXT,
    warnings TEXT[] NOT NULL DEFAULT '{}', accepted BOOLEAN);

CREATE TABLE IF NOT EXISTS commission_rate (            -- the versioned rate book
    id BIGSERIAL PRIMARY KEY,
    amc_id BIGINT NOT NULL REFERENCES amc(id), category_id BIGINT NOT NULL REFERENCES category(id),
    rate NUMERIC(7,4) NOT NULL CHECK (rate >= 0 AND rate <= 5), scheme_name TEXT,
    valid_from DATE NOT NULL, valid_to DATE,            -- valid_to NULL = current
    structure_id BIGINT REFERENCES structure(id),
    method TEXT NOT NULL CHECK (method IN ('upload','manual','seed','import')), note TEXT,
    created_by BIGINT REFERENCES app_user(id), created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
    CHECK (valid_to IS NULL OR valid_to >= valid_from),
    CONSTRAINT no_overlapping_rates EXCLUDE USING gist (
        amc_id WITH =, category_id WITH =,
        daterange(valid_from, COALESCE(valid_to, 'infinity'::date), '[]') WITH &&));
CREATE INDEX IF NOT EXISTS ix_rate_current ON commission_rate (amc_id, category_id) WHERE valid_to IS NULL;

CREATE TABLE IF NOT EXISTS audit_log (
    id BIGSERIAL PRIMARY KEY, at TIMESTAMPTZ NOT NULL DEFAULT now(),
    user_id BIGINT REFERENCES app_user(id), action TEXT NOT NULL, entity TEXT NOT NULL, entity_id TEXT,
    before JSONB, after JSONB, note TEXT);

CREATE OR REPLACE FUNCTION rates_as_of(p_date DATE DEFAULT CURRENT_DATE)
RETURNS TABLE (amc_id BIGINT, category_id BIGINT, rate NUMERIC, scheme_name TEXT, valid_from DATE, structure_id BIGINT, method TEXT)
LANGUAGE sql STABLE AS $$
    SELECT r.amc_id, r.category_id, r.rate, r.scheme_name, r.valid_from, r.structure_id, r.method
    FROM commission_rate r WHERE r.valid_from <= p_date AND (r.valid_to IS NULL OR r.valid_to >= p_date) $$;

CREATE OR REPLACE VIEW v_amc_status AS
SELECT a.id AS amc_id, a.code, a.name, a.rm_name, a.display_order, a.notes,
       s.id AS structure_id, s.period_from, s.period_to, s.source_filename, s.gst_basis,
       CASE WHEN s.id IS NULL OR s.period_to IS NULL THEN 'undated'
            WHEN s.period_to < CURRENT_DATE THEN 'expired'
            WHEN s.period_to < CURRENT_DATE + 15 THEN 'expiring' ELSE 'current' END AS status,
       (SELECT count(*) FROM commission_rate r WHERE r.amc_id = a.id AND r.valid_to IS NULL) AS live_rates
FROM amc a
LEFT JOIN LATERAL (SELECT * FROM structure s WHERE s.amc_id = a.id AND s.status = 'applied'
                   ORDER BY s.period_to DESC NULLS LAST, s.applied_at DESC LIMIT 1) s ON TRUE
WHERE a.active;

CREATE OR REPLACE VIEW v_large_changes AS          -- moves of more than 25 percent vs previous version
SELECT cur.id, a.name AS amc, c.label AS category, prev.rate AS old_rate, cur.rate AS new_rate,
       round((cur.rate - prev.rate) / NULLIF(prev.rate, 0) * 100, 1) AS pct_change, cur.valid_from, cur.method
FROM commission_rate cur
JOIN commission_rate prev ON prev.amc_id = cur.amc_id AND prev.category_id = cur.category_id AND prev.valid_to = cur.valid_from - 1
JOIN amc a ON a.id = cur.amc_id JOIN category c ON c.id = cur.category_id
WHERE prev.rate > 0 AND abs(cur.rate - prev.rate) / prev.rate > 0.25;
"""

# ============================================================== seed (state of 3-Dec-2026)
SEED = json.loads(r'''{"as_of":"2026-12-03","note":"1st-year trail, % p.a., excl. GST. Built from AMC letters received and the legacy Excel tracker.",
 "categories":[
  {"code": "large_cap", "label": "Large Cap", "asset_class": "equity", "hint": "Large cap fund", "tracker_rows": [5], "display_order": 0},
  {"code": "mid_cap", "label": "Mid Cap", "asset_class": "equity", "hint": "Mid cap fund", "tracker_rows": [6], "display_order": 1},
  {"code": "small_cap", "label": "Small Cap", "asset_class": "equity", "hint": "Small cap fund", "tracker_rows": [7], "display_order": 2},
  {"code": "large_mid_cap", "label": "Large & Mid Cap", "asset_class": "equity", "hint": "Large and mid cap fund", "tracker_rows": [8], "display_order": 3},
  {"code": "flexi_cap", "label": "Flexi Cap", "asset_class": "equity", "hint": "Flexi cap fund", "tracker_rows": [9], "display_order": 4},
  {"code": "multi_cap", "label": "Multi Cap", "asset_class": "equity", "hint": "Multi cap fund", "tracker_rows": [10], "display_order": 5},
  {"code": "technology", "label": "Technology", "asset_class": "equity", "hint": "Technology / IT sector fund (active)", "tracker_rows": [11], "display_order": 6},
  {"code": "pharma_healthcare", "label": "Pharma & Healthcare", "asset_class": "equity", "hint": "Pharma or healthcare sector fund", "tracker_rows": [12], "display_order": 7},
  {"code": "banking_financial", "label": "Banking & Financial Services", "asset_class": "equity", "hint": "Banking / financial services / BFSI fund", "tracker_rows": [13], "display_order": 8},
  {"code": "focused", "label": "Focused Equity", "asset_class": "equity", "hint": "Focused fund (max 30 stocks)", "tracker_rows": [14, 24], "display_order": 9},
  {"code": "hybrid_equity", "label": "Hybrid Equity", "asset_class": "hybrid", "hint": "Equity-oriented hybrid; same scheme as Aggressive Hybrid", "tracker_rows": [15], "display_order": 10},
  {"code": "equity_savings", "label": "Equity Savings", "asset_class": "hybrid", "hint": "Equity savings fund", "tracker_rows": [16], "display_order": 11},
  {"code": "multi_asset", "label": "Multi Asset Allocation", "asset_class": "hybrid", "hint": "Multi asset allocation fund", "tracker_rows": [17], "display_order": 12},
  {"code": "value", "label": "Value", "asset_class": "equity", "hint": "Value fund (contra only if no value fund)", "tracker_rows": [18], "display_order": 13},
  {"code": "balanced_advantage", "label": "Balanced Advantage (BAF)", "asset_class": "hybrid", "hint": "Balanced advantage / dynamic asset allocation fund", "tracker_rows": [19], "display_order": 14},
  {"code": "dividend_yield", "label": "Dividend Yield", "asset_class": "equity", "hint": "Dividend yield fund", "tracker_rows": [20], "display_order": 15},
  {"code": "elss", "label": "ELSS / Tax Saver", "asset_class": "equity", "hint": "ELSS tax saver fund", "tracker_rows": [21], "display_order": 16},
  {"code": "conservative_hybrid", "label": "Conservative Hybrid", "asset_class": "hybrid", "hint": "Conservative hybrid / regular savings / debt hybrid", "tracker_rows": [22], "display_order": 17},
  {"code": "aggressive_hybrid", "label": "Aggressive Hybrid", "asset_class": "hybrid", "hint": "Aggressive hybrid / equity & debt fund", "tracker_rows": [23], "display_order": 18},
  {"code": "arbitrage", "label": "Arbitrage", "asset_class": "hybrid", "hint": "Arbitrage fund", "tracker_rows": [25], "display_order": 19},
  {"code": "dynamic_asset_allocation", "label": "Dynamic Asset Allocation", "asset_class": "hybrid", "hint": "Dynamic asset allocation fund (if separate from BAF)", "tracker_rows": [26], "display_order": 20},
  {"code": "fof_us", "label": "FoF (US)", "asset_class": "fof", "hint": "US-focused fund of fund", "tracker_rows": [27], "display_order": 21},
  {"code": "banking_psu", "label": "Banking & PSU Debt", "asset_class": "debt", "hint": "Banking and PSU debt fund", "tracker_rows": [28], "display_order": 22},
  {"code": "gilt", "label": "Gilt", "asset_class": "debt", "hint": "Gilt / government securities fund (not 10-yr constant maturity)", "tracker_rows": [29], "display_order": 23},
  {"code": "corporate_bond", "label": "Corporate Bond", "asset_class": "debt", "hint": "Corporate bond fund", "tracker_rows": [30], "display_order": 24},
  {"code": "ultra_short", "label": "Ultra Short Duration", "asset_class": "debt", "hint": "Ultra short duration fund", "tracker_rows": [31], "display_order": 25},
  {"code": "short_duration", "label": "Short Duration", "asset_class": "debt", "hint": "Short duration fund", "tracker_rows": [32], "display_order": 26},
  {"code": "medium_duration", "label": "Medium Duration", "asset_class": "debt", "hint": "Medium duration fund", "tracker_rows": [33], "display_order": 27},
  {"code": "consumption", "label": "Consumption", "asset_class": "equity", "hint": "Consumption fund", "tracker_rows": [34], "display_order": 28},
  {"code": "gold", "label": "Gold", "asset_class": "fof", "hint": "Gold fund / gold ETF fund of fund", "tracker_rows": [35], "display_order": 29},
  {"code": "liquid", "label": "Liquid", "asset_class": "debt", "hint": "Liquid fund", "tracker_rows": [36], "display_order": 30},
  {"code": "overnight", "label": "Overnight", "asset_class": "debt", "hint": "Overnight fund", "tracker_rows": [37], "display_order": 31},
  {"code": "international", "label": "International", "asset_class": "fof", "hint": "International / overseas equity fund or FoF", "tracker_rows": [38], "display_order": 32}],
 "amcs":[
  {"code": "dsp", "name": "DSP", "rm_name": null, "display_order": 0, "tracker_col": "AR", "notes": null, "rates": [["large_cap", 0.8, "Large Cap Fund"], ["mid_cap", 0.67, "Mid Cap Fund"], ["small_cap", 0.63, "Small Cap Fund"], ["large_mid_cap", 0.69, "Large and Midcap Fund"], ["flexi_cap", 0.77, "Flexi Cap Fund"], ["multi_cap", 0.85, "Multicap Fund"], ["pharma_healthcare", 0.83, "Healthcare Fund"], ["banking_financial", 0.86, "Banking & Financial Services Fund"], ["focused", 0.81, "Focussed Fund"], ["hybrid_equity", 0.65, "Aggressive Hybrid Fund"], ["equity_savings", 0.59, "Equity Savings Fund"], ["multi_asset", 0.58, "Multi Asset Allocation Fund"], ["value", 0.85, "Value Fund"], ["elss", 0.65, "ELSS Tax Saver Fund"], ["conservative_hybrid", 0.59, "Conservative Hybrid Fund"], ["aggressive_hybrid", 0.65, "Aggressive Hybrid Fund"], ["arbitrage", 0.48, "Arbitrage Fund"], ["dynamic_asset_allocation", 0.83, "Dynamic Asset Allocation Fund"], ["fof_us", 0.68, "US Specific Equity Omni FoF"], ["banking_psu", 0.21, "Banking and PSU Debt Fund"], ["gilt", 0.34, "Gilt Fund"], ["corporate_bond", 0.21, "Corporate Bond Fund"], ["ultra_short", 0.5, "Ultra Short Term Fund"], ["short_duration", 0.47, "Short Term Fund"], ["medium_duration", 0.34, "Medium Term Fund"], ["gold", 0.28, "Gold ETF Fund of Fund"], ["liquid", 0.04, "Liquid Fund"], ["overnight", 0.04, "Overnight Fund"]], "structure": {"period_from": "2026-11-01", "period_to": "2026-12-31", "source_filename": "Lookinglaz_Technologies_Llp-2026-11-BRR-6.pdf", "gst_basis": "Year 1,2,3 trail (ex-GST) column used. Replaces Apr-Jun 2026 structure (Gold_Apr_-_Jun_2026.pdf)."}},
  {"code": "icici-prudential", "name": "ICICI Prudential", "rm_name": "Ramkumar", "display_order": 1, "tracker_col": "E", "notes": null, "rates": [["large_cap", 0.285, "Large Cap Fund"], ["mid_cap", 0.542, "Midcap Fund"], ["small_cap", 0.584, "Smallcap Fund"], ["large_mid_cap", 0.439, "Large & Mid Cap Fund"], ["flexi_cap", 0.531, "Flexicap Fund"], ["multi_cap", 0.411, "Multicap Fund"], ["technology", 0.336, "Technology Fund"], ["pharma_healthcare", 0.55, "Pharma Healthcare and Diagnostics (P.H.D.) Fund"], ["banking_financial", 0.404, "Banking & Financial Services Fund"], ["focused", 0.508, "Focused Equity Fund"], ["hybrid_equity", 0.296, "Equity & Debt Fund"], ["equity_savings", 0.338, "Equity Savings Fund"], ["multi_asset", 0.252, "Multi-Asset Fund"], ["value", 0.294, "Value Fund"], ["balanced_advantage", 0.294, "Balanced Advantage Fund"], ["dividend_yield", 0.55, "Dividend Yield Equity Fund"], ["elss", 0.466, "ELSS Tax Saver Fund"], ["conservative_hybrid", 0.39, "Regular Savings Fund"], ["aggressive_hybrid", 0.296, "Equity & Debt Fund"], ["arbitrage", 0.254, "Arbitrage Fund"], ["banking_psu", 0.211, "Banking & PSU Debt Fund"], ["gilt", 0.423, "Gilt Fund"], ["corporate_bond", 0.169, "Corporate Bond Fund"], ["ultra_short", 0.211, "Ultra Short Term Fund"], ["short_duration", 0.423, "Short Term Fund"], ["medium_duration", 0.297, "Medium Term Bond Fund"], ["consumption", 0.583, "Bharat Consumption Fund"], ["gold", 0.296, "Gold ETF FOF"], ["liquid", 0.042, "Liquid Fund"], ["overnight", 0.041, "Overnight Fund"], ["international", 0.405, "US Bluechip Equity Fund"]], "structure": {"period_from": "2026-07-01", "period_to": "2026-09-30", "source_filename": "MFD_PRIME_Commission_Structure_July-Sep26.pdf", "gst_basis": "Base commission excl. GST (incl.-GST columns ignored). 'Additional Trail 1st year' (May 2026 only) excluded."}},
  {"code": "canara-robeco", "name": "Canara Robeco", "rm_name": null, "display_order": 2, "tracker_col": "G", "notes": "Carried over from old tracker. No structure received.", "rates": [["large_cap", 0.75, null], ["mid_cap", 1.0, null], ["small_cap", 0.75, null], ["large_mid_cap", 0.75, null], ["flexi_cap", 0.75, null], ["multi_cap", 1.1, null], ["focused", 0.9, null], ["hybrid_equity", 0.8, null], ["value", 0.9, null], ["elss", 0.9, null], ["conservative_hybrid", 0.95, null], ["banking_psu", 0.2, null], ["gilt", 0.4, null], ["corporate_bond", 0.4, null], ["ultra_short", 0.45, null], ["short_duration", 0.4, null]]},
  {"code": "sbi", "name": "SBI", "rm_name": "Chandan", "display_order": 3, "tracker_col": "I", "notes": "Carried over from old tracker. No structure received.", "rates": [["large_cap", 0.764, null], ["mid_cap", 0.823, null], ["small_cap", 0.777, null], ["large_mid_cap", 0.764, null], ["flexi_cap", 0.823, null], ["multi_cap", 0.823, null], ["technology", 0.976, null], ["banking_financial", 0.89, null], ["focused", 0.744, null], ["hybrid_equity", 0.636, null], ["equity_savings", 0.757, null], ["multi_asset", 0.678, null], ["balanced_advantage", 0.757, null], ["conservative_hybrid", 0.757, null], ["aggressive_hybrid", 0.651, null], ["arbitrage", 0.488, null], ["fof_us", 0.83, null], ["banking_psu", 0.373, null], ["gilt", 0.449, null], ["corporate_bond", 0.356, null], ["ultra_short", 0.195, null], ["short_duration", 0.407, null], ["medium_duration", 0.602, null], ["consumption", 1.067, null], ["gold", 0.153, null], ["liquid", 0.085, null], ["overnight", 0.042, null]]},
  {"code": "kotak", "name": "Kotak", "rm_name": "Vivek", "display_order": 4, "tracker_col": "K", "notes": null, "rates": [["large_cap", 0.67, "Large Cap Fund"], ["mid_cap", 0.53, "Midcap Fund"], ["small_cap", 0.63, "Small Cap Fund"], ["large_mid_cap", 0.62, "Large & Midcap Fund"], ["flexi_cap", 0.5, "Flexicap Fund"], ["multi_cap", 0.61, "Multicap Fund"], ["technology", 0.99, "Technology Fund"], ["pharma_healthcare", 0.99, "Healthcare Fund"], ["banking_financial", 0.84, "Banking and Financial Services Fund"], ["focused", 0.75, "Focused Fund"], ["hybrid_equity", 0.71, "Aggressive Hybrid Fund"], ["equity_savings", 0.66, "Equity Savings Scheme"], ["multi_asset", 0.66, "Multi Asset Allocation Fund"], ["balanced_advantage", 0.63, "Balanced Advantage Fund"], ["dividend_yield", 0.97, "Dividend Yield Fund"], ["elss", 0.7, "ELSS Tax Saver Fund"], ["conservative_hybrid", 0.64, "Debt Hybrid"], ["aggressive_hybrid", 0.71, "Aggressive Hybrid Fund"], ["arbitrage", 0.2, "Arbitrage Fund"], ["fof_us", 0.23, "US Specific Equity Passive FOF"], ["banking_psu", 0.2, "Banking and PSU Debt Fund"], ["gilt", 0.65, "Gilt Investments Fund"], ["corporate_bond", 0.21, "Corporate Bond Fund"], ["ultra_short", 0.23, "Savings Fund"], ["short_duration", 0.49, "Bond Short Term Fund"], ["medium_duration", 0.52, "Medium Term Fund"], ["consumption", 0.85, "Consumption Fund"], ["gold", 0.19, "Gold Fund"], ["liquid", 0.07, "Liquid Fund"], ["overnight", 0.06, "Overnight Fund"]], "structure": {"period_from": "2026-07-01", "period_to": "2026-07-15", "source_filename": "Rate_Card_Report_ARN-275255_01-JUL-2026_to_15-JUL-2026.pdf", "gst_basis": "Stated as Base Rate, exclusive of GST. Lump-sum 1st-year column used (same as Systematic)."}},
  {"code": "mirae-asset", "name": "Mirae Asset", "rm_name": "Sohil", "display_order": 5, "tracker_col": "M", "notes": null, "rates": [["large_cap", 0.64, "Large Cap Fund"], ["mid_cap", 0.76, "Midcap Fund"], ["small_cap", 1.06, "Small Cap Fund"], ["large_mid_cap", 0.64, "Large & Midcap Fund"], ["flexi_cap", 0.97, "Flexi Cap Fund"], ["multi_cap", 0.97, "Multicap Fund"], ["pharma_healthcare", 0.93, "Healthcare Fund"], ["banking_financial", 0.89, "Banking and Financial Services Fund"], ["focused", 0.76, "Focused Fund"], ["hybrid_equity", 0.85, "Aggressive Hybrid Fund"], ["equity_savings", 0.76, "Equity Savings Fund"], ["multi_asset", 1.06, "Multi Asset Allocation Fund"], ["balanced_advantage", 1.06, "Balanced Advantage Fund"], ["elss", 0.68, "ELSS Tax Saver Fund"], ["aggressive_hybrid", 0.85, "Aggressive Hybrid Fund"], ["arbitrage", 0.55, "Arbitrage Fund"], ["banking_psu", 0.34, "Banking and PSU Fund"], ["corporate_bond", 0.34, "Corporate Bond Fund"], ["ultra_short", 0.13, "Ultra Short Duration Fund"], ["short_duration", 0.64, "Short Duration Fund"], ["consumption", 0.93, "Great Consumer Fund"], ["gold", 0.42, "Gold ETF Fund of Fund"], ["liquid", 0.08, "Liquid Fund"], ["overnight", 0.08, "Overnight Fund"]], "structure": {"period_from": "2026-05-01", "period_to": "2026-06-30", "source_filename": "Brokerage_Report_ARN-275255.pdf", "gst_basis": "Stated exclusive of GST. Non-SIP 1st-year column used (SIP rate is higher for Flexi/Multi/Small)."}},
  {"code": "nippon-india", "name": "Nippon India", "rm_name": null, "display_order": 6, "tracker_col": "O", "notes": null, "rates": [["large_cap", 0.3983, "Large Cap Fund"], ["mid_cap", 0.4661, "Growth Mid Cap Fund"], ["small_cap", 0.3983, "Small Cap Fund"], ["large_mid_cap", 0.7881, "Vision Large & Mid Cap Fund"], ["flexi_cap", 0.6949, "Flexi Cap Fund"], ["multi_cap", 0.3983, "Multi Cap Fund"], ["pharma_healthcare", 0.7034, "Pharma Fund"], ["banking_financial", 0.7458, "Banking & Financial Services Fund"], ["focused", 0.7627, "Focused Fund"], ["hybrid_equity", 0.7881, "Aggressive Hybrid Fund"], ["equity_savings", 0.5508, "Equity Savings Fund"], ["multi_asset", 0.5932, "Multi Asset Allocation Fund"], ["value", 0.6949, "Value Fund"], ["balanced_advantage", 0.6949, "Balanced Advantage Fund"], ["elss", 0.6441, "Tax Saver Fund (ELSS)"], ["conservative_hybrid", 0.7627, "Conservative Hybrid Fund"], ["aggressive_hybrid", 0.7881, "Aggressive Hybrid Fund"], ["arbitrage", 0.5085, "Arbitrage Fund"], ["banking_psu", 0.339, "Banking & PSU Fund"], ["gilt", 0.7203, "Gilt Fund"], ["corporate_bond", 0.339, "Corporate Bond Fund"], ["ultra_short", 0.5085, "Ultra Short Duration Fund"], ["short_duration", 0.5085, "Short Duration Fund"], ["medium_duration", 0.5508, "Medium Duration Fund"], ["consumption", 0.8475, "Consumption Fund"], ["gold", 0.14, "Gold Savings Fund"], ["liquid", 0.0847, "Liquid Fund"], ["overnight", 0.0593, "Overnight Fund"], ["international", 0.7119, "US Equity Opportunities Fund (subscriptions suspended)"]], "structure": {"period_from": "2026-04-01", "period_to": "2026-06-30", "source_filename": "Business_Associate-Apr26_to_Jun26.pdf", "gst_basis": "Base commission excl. GST (incl.-GST columns are illustration only)."}},
  {"code": "franklin-templeton", "name": "Franklin Templeton", "rm_name": null, "display_order": 7, "tracker_col": "Q", "notes": "Carried over from old tracker. No structure received.", "rates": [["large_cap", 0.55, null], ["mid_cap", 0.55, null], ["small_cap", 0.55, null], ["large_mid_cap", 0.6, null], ["flexi_cap", 0.55, null], ["technology", 0.65, null], ["focused", 0.55, null], ["hybrid_equity", 1.35, null], ["equity_savings", 0.45, null], ["value", 0.7, null], ["elss", 0.55, null], ["conservative_hybrid", 0.55, null], ["aggressive_hybrid", 0.55, null], ["dynamic_asset_allocation", 0.8, null], ["fof_us", 0.7, null], ["banking_psu", 0.1, null], ["gilt", 0.4, null], ["corporate_bond", 0.35, null]]},
  {"code": "tata", "name": "Tata", "rm_name": "Reshma", "display_order": 8, "tracker_col": "S", "notes": "Carried over from old tracker. No structure received.", "rates": [["large_cap", 1.15, null], ["mid_cap", 1.0, null], ["small_cap", 1.0, null], ["large_mid_cap", 1.0, null], ["flexi_cap", 1.1, null], ["multi_cap", 1.1, null], ["technology", 0.95, null], ["pharma_healthcare", 1.3, null], ["focused", 1.15, null], ["hybrid_equity", 1.05, null], ["equity_savings", 0.45, null], ["balanced_advantage", 0.95, null], ["dividend_yield", 1.3, null], ["elss", 1.0, null], ["arbitrage", 0.55, null], ["banking_psu", 0.35, null], ["gilt", 0.6, null], ["corporate_bond", 0.35, null], ["ultra_short", 0.6, null], ["short_duration", 0.6, null]]},
  {"code": "hdfc", "name": "HDFC", "rm_name": null, "display_order": 9, "tracker_col": "U", "notes": "Carried over from old tracker. No structure received.", "rates": []},
  {"code": "ppfas", "name": "PPFAS", "rm_name": "Amit", "display_order": 10, "tracker_col": "W", "notes": "Carried over from old tracker. No structure received.", "rates": [["flexi_cap", 0.75, null], ["elss", 1.1, null], ["conservative_hybrid", 0.3, null]]},
  {"code": "edelweiss", "name": "Edelweiss", "rm_name": null, "display_order": 11, "tracker_col": "Y", "notes": null, "rates": [["large_cap", 1.06, "Large Cap Fund"], ["mid_cap", 0.76, "Mid Cap Fund"], ["small_cap", 0.89, "Small Cap Fund"], ["large_mid_cap", 0.98, "Large & Mid Cap Fund"], ["flexi_cap", 0.98, "Flexi Cap Fund"], ["multi_cap", 0.98, "Multi Cap Fund"], ["technology", 1.06, "Technology Fund"], ["banking_financial", 1.27, "Financial Services Fund"], ["focused", 1.02, "Focused Equity Fund"], ["hybrid_equity", 0.98, "Aggressive Hybrid Fund"], ["equity_savings", 0.8, "Equity Savings Fund"], ["multi_asset", 0.25, "Multi Asset Allocation Fund"], ["balanced_advantage", 0.85, "Balanced Advantage Fund"], ["elss", 1.19, "ELSS Tax Saver Fund"], ["aggressive_hybrid", 0.98, "Aggressive Hybrid Fund"], ["arbitrage", 0.42, "Arbitrage Fund"], ["banking_psu", 0.3, "Banking and PSU Debt Fund"], ["gilt", 0.55, "Government Securities Fund"], ["consumption", 1.19, "Consumption Fund"], ["gold", 0.34, "Gold ETF Fund of Fund"], ["liquid", 0.04, "Liquid Fund"], ["overnight", 0.04, "Overnight Fund"], ["international", 0.68, "International offshore FoFs (all 0.68)"]], "structure": {"period_from": "2026-04-01", "period_to": "2026-06-30", "source_filename": "GT-Q1FY27.pdf (+ Brokerage_Illustration_-_GT.pdf)", "gst_basis": "Stated exclusive of GST."}},
  {"code": "pgim", "name": "PGIM", "rm_name": null, "display_order": 12, "tracker_col": "AA", "notes": "Carried over from old tracker. No structure received.", "rates": [["large_cap", 1.65, null], ["mid_cap", 1.15, null], ["small_cap", 1.4, null], ["flexi_cap", 1.25, null], ["hybrid_equity", 1.55, null], ["equity_savings", 0.6, null], ["balanced_advantage", 1.4, null], ["elss", 1.65, null], ["arbitrage", 0.7, null], ["gilt", 0.75, null], ["corporate_bond", 0.5, null], ["ultra_short", 0.5, null]]},
  {"code": "sundaram", "name": "Sundaram", "rm_name": null, "display_order": 13, "tracker_col": "AC", "notes": null, "rates": [["large_cap", 0.85, "Large Cap Fund"], ["mid_cap", 0.81, "Mid Cap Fund"], ["small_cap", 0.85, "Small Cap Fund"], ["large_mid_cap", 0.85, "Large And Mid Cap Fund"], ["flexi_cap", 0.85, "Flexi Cap Fund"], ["multi_cap", 0.85, "Multi Cap Fund"], ["banking_financial", 0.97, "Fin. Services Opps Fund"], ["focused", 0.97, "Focused Fund"], ["hybrid_equity", 0.85, "Aggressive Hybrid Fund"], ["equity_savings", 0.97, "Equity Savings Fund"], ["multi_asset", 0.85, "Multi Asset Allocation Fund"], ["value", 0.97, "Value Fund"], ["balanced_advantage", 0.97, "Balanced Advantage Fund"], ["dividend_yield", 0.97, "Dividend Yield Fund"], ["elss", 1.06, "ELSS Tax Saver Fund"], ["conservative_hybrid", 0.93, "Conservative Hybrid Fund"], ["aggressive_hybrid", 0.85, "Aggressive Hybrid Fund"], ["arbitrage", 0.59, "Arbitrage Fund"], ["banking_psu", 0.25, "Banking & PSU Fund"], ["corporate_bond", 0.3, "Corporate Bond Fund"], ["ultra_short", 0.97, "Ultra Short Duration Fund"], ["short_duration", 0.51, "Short Duration Fund"], ["medium_duration", 0.93, "Medium Duration Fund"], ["consumption", 0.97, "Consumption Fund"], ["liquid", 0.17, "Liquid Fund"], ["overnight", 0.08, "Overnight Fund"], ["international", 1.06, "Global Brand Fund"]], "structure": {"period_from": "2026-06-01", "period_to": "2026-06-30", "source_filename": "ARN-275255_01-Jun-2026_30-Jun-2026.pdf", "gst_basis": "Stated exclusive of GST. Equity: Lump-sum < Rs 10 lakh column used (>= 10 lakh and SIP pay more for several funds)."}},
  {"code": "quant", "name": "Quant", "rm_name": null, "display_order": 14, "tracker_col": "AD", "notes": null, "rates": [["large_cap", 0.97, "Large Cap Fund"], ["mid_cap", 0.59, "Mid Cap Fund"], ["small_cap", 0.51, "Small Cap Fund"], ["large_mid_cap", 0.81, "Large and Mid-Cap Fund"], ["flexi_cap", 0.76, "Flexi Cap Fund"], ["multi_cap", 0.55, "Multi Cap Fund"], ["technology", 1.23, "Teck Fund"], ["pharma_healthcare", 1.23, "Healthcare Fund"], ["banking_financial", 0.97, "BFSI Fund"], ["focused", 0.97, "Focused Fund"], ["hybrid_equity", 0.81, "Aggressive Hybrid Fund"], ["equity_savings", 1.16, "Equity Savings Fund"], ["multi_asset", 0.81, "Multi Asset Allocation Fund"], ["value", 0.97, "Value Fund"], ["elss", 0.64, "ELSS Tax Saver Fund"], ["aggressive_hybrid", 0.81, "Aggressive Hybrid Fund"], ["arbitrage", 0.42, "Arbitrage Fund"], ["dynamic_asset_allocation", 0.97, "Dynamic Asset Allocation Fund"], ["gilt", 0.76, "Gilt Fund"], ["consumption", 1.23, "Consumption Fund"], ["liquid", 0.21, "Liquid Plan"], ["overnight", 0.04, "Overnight Fund"]], "structure": {"period_from": "2026-04-01", "period_to": "2026-04-30", "source_filename": "quant_MF_-_Brokerage_Structure_-_April-2026.pdf", "gst_basis": "Stated exclusive of GST. 'Base Plus' tier (AUM > Rs 2 Cr with quant) used, as in existing sheet."}},
  {"code": "mahindra-manulife", "name": "Mahindra Manulife", "rm_name": null, "display_order": 15, "tracker_col": "AF", "notes": "Carried over from old tracker. No structure received.", "rates": [["large_cap", 1.6, null], ["mid_cap", 1.2, null], ["small_cap", 1.15, null], ["large_mid_cap", 1.25, null], ["flexi_cap", 1.4, null], ["multi_cap", 1.15, null], ["focused", 1.4, null], ["hybrid_equity", 1.4, null], ["equity_savings", 1.6, null], ["multi_asset", 1.4, null], ["value", 1.65, null], ["balanced_advantage", 1.4, null], ["aggressive_hybrid", 1.4, null], ["arbitrage", 0.65, null], ["ultra_short", 0.35, null], ["short_duration", 0.9, null], ["consumption", 1.65, null], ["liquid", 0.05, null], ["overnight", 0.35, null]]},
  {"code": "invesco", "name": "Invesco", "rm_name": null, "display_order": 16, "tracker_col": "AG", "notes": "Carried over from old tracker. No structure received.", "rates": []},
  {"code": "baroda-bnp-paribas", "name": "Baroda BNP Paribas", "rm_name": null, "display_order": 17, "tracker_col": "AH", "notes": "Carried over from old tracker. No structure received.", "rates": [["large_cap", 1.2, null], ["mid_cap", 1.35, null], ["small_cap", 1.35, null], ["large_mid_cap", 1.35, null], ["flexi_cap", 1.35, null], ["multi_cap", 1.2, null], ["banking_financial", 1.75, null], ["focused", 1.55, null], ["hybrid_equity", 1.35, null], ["equity_savings", 1.3, null], ["multi_asset", 1.35, null], ["value", 1.35, null], ["balanced_advantage", 1.2, null], ["dividend_yield", 1.35, null], ["conservative_hybrid", 1.4, null], ["aggressive_hybrid", 1.35, null], ["arbitrage", 0.75, null], ["banking_psu", 0.45, null], ["gilt", 0.25, null], ["corporate_bond", 0.25, null], ["ultra_short", 0.12, null], ["liquid", 0.1, null], ["overnight", 0.05, null]]},
  {"code": "jm-financial", "name": "JM Financial", "rm_name": null, "display_order": 18, "tracker_col": "AI", "notes": "Carried over from old tracker. No structure received.", "rates": []},
  {"code": "axis", "name": "Axis", "rm_name": null, "display_order": 19, "tracker_col": "AJ", "notes": "Carried over from old tracker. Only the Terms & Conditions pages were received (May-Jun and Jul-Sep 2026); the rate table is missing.", "rates": [["large_cap", 0.37, null], ["mid_cap", 0.33, null], ["small_cap", 0.33, null], ["large_mid_cap", 0.42, null], ["flexi_cap", 0.51, null], ["multi_cap", 0.53, null], ["focused", 0.47, null], ["hybrid_equity", 0.59, null], ["equity_savings", 0.59, null], ["multi_asset", 0.59, null], ["value", 0.85, null], ["balanced_advantage", 0.68, null], ["conservative_hybrid", 0.68, null], ["aggressive_hybrid", 0.59, null], ["arbitrage", 0.36, null], ["banking_psu", 0.08, null], ["gilt", 0.24, null], ["corporate_bond", 0.34, null], ["ultra_short", 0.51, null], ["short_duration", 0.3, null], ["consumption", 0.59, null], ["gold", 0.11, null], ["liquid", 0.06, null], ["overnight", 0.02, null], ["international", 0.52, null]]},
  {"code": "whiteoak", "name": "WhiteOak", "rm_name": null, "display_order": 20, "tracker_col": "AL", "notes": null, "rates": [["large_cap", 0.9, "Large Cap Fund"], ["mid_cap", 0.7, "Mid Cap Fund (lump sum capped at Rs 1 lakh/PAN/day)"], ["large_mid_cap", 0.85, "Large and Mid Cap Fund"], ["flexi_cap", 0.7, "Flexi Cap Fund"], ["multi_cap", 0.8, "Multi Cap Fund"], ["pharma_healthcare", 1.1, "Pharma and Healthcare Fund"], ["banking_financial", 1.1, "Banking and Financial Services Fund"], ["equity_savings", 1.0, "Equity Savings Fund"], ["multi_asset", 0.7, "Multi Asset Allocation Fund"], ["balanced_advantage", 0.85, "Balanced Advantage Fund"], ["elss", 1.3, "ELSS Tax Saver Fund"], ["arbitrage", 0.55, "Arbitrage Fund"], ["ultra_short", 0.4, "Ultra Short Term Fund"], ["consumption", 1.2, "Consumption Opportunities Fund"], ["liquid", 0.08, "Liquid Fund"]], "structure": {"period_from": "2026-05-01", "period_to": "2026-06-30", "source_filename": "Brokerage_Letter_ARN-275255.pdf", "gst_basis": "Stated exclusive of GST. Supersedes the Feb-Mar 2026 letter."}},
  {"code": "motilal-oswal", "name": "Motilal Oswal", "rm_name": null, "display_order": 21, "tracker_col": "AN", "notes": null, "rates": [["large_cap", 0.54, "Large Cap Fund"], ["mid_cap", 0.35, "Midcap Fund"], ["small_cap", 0.55, "Small Cap Fund"], ["large_mid_cap", 0.56, "Large and Midcap Fund"], ["flexi_cap", 0.5, "Flexi Cap Fund"], ["multi_cap", 0.65, "Multi Cap Fund"], ["banking_financial", 0.95, "Financial Services Fund"], ["focused", 0.65, "Focused Fund"], ["balanced_advantage", 0.91, "Balanced Advantage Fund"], ["elss", 0.66, "ELSS Tax Saver Fund"], ["arbitrage", 0.9, "Arbitrage Fund (0.50 from 1-Jan-2027 on all assets)"], ["fof_us", 0.2, "Nasdaq 100 Fund of Fund"], ["ultra_short", 0.5, "Ultra Short Term Fund"], ["consumption", 0.7, "Consumption Fund"], ["gold", 0.27, "Gold and Silver Passive FoF"], ["liquid", 0.15, "Liquid Fund"]], "structure": {"period_from": "2026-04-01", "period_to": "2026-06-30", "source_filename": "Brokerage_Structure.pdf", "gst_basis": "'Trail' column (bps) is ex-GST; GST shown separately. Converted bps to % (56 bps = 0.56)."}},
  {"code": "uti", "name": "UTI", "rm_name": null, "display_order": 22, "tracker_col": "AP", "notes": null, "rates": [["large_cap", 0.95, "Large Cap Fund"], ["mid_cap", 0.95, "Mid Cap Fund"], ["small_cap", 1.05, "Small Cap Fund"], ["large_mid_cap", 1.0, "Large & Mid Cap Fund"], ["flexi_cap", 0.85, "Flexi Cap Fund"], ["multi_cap", 1.15, "Multi Cap Fund"], ["pharma_healthcare", 1.1, "Healthcare Fund"], ["banking_financial", 1.1, "Banking & Financial Services Fund"], ["focused", 1.05, "Focused Fund"], ["hybrid_equity", 0.95, "Aggressive Hybrid Fund"], ["equity_savings", 1.1, "Equity Savings Fund"], ["multi_asset", 0.9, "Multi Asset Allocation Fund"], ["value", 0.95, "Value Fund"], ["balanced_advantage", 1.05, "Balanced Advantage Fund"], ["dividend_yield", 1.05, "Dividend Yield Fund"], ["elss", 1.05, "ELSS Tax Saver Fund"], ["conservative_hybrid", 1.0, "Conservative Hybrid Fund"], ["aggressive_hybrid", 0.95, "Aggressive Hybrid Fund"], ["arbitrage", 0.6, "Arbitrage Fund"], ["banking_psu", 0.3, "Banking & PSU Fund"], ["gilt", 0.5, "Gilt Fund"], ["corporate_bond", 0.3, "Corporate Bond Fund"], ["ultra_short", 0.7, "Ultra Short Duration Fund"], ["short_duration", 0.5, "Short Duration Fund"], ["medium_duration", 0.95, "Medium Duration Fund"], ["consumption", 1.45, "India Consumer Fund"], ["gold", 0.45, "Gold ETF Fund of Fund"], ["liquid", 0.05, "Liquid Fund"], ["overnight", 0.05, "Overnight Fund"]], "structure": {"period_from": "2026-04-01", "period_to": "2026-06-30", "source_filename": "UTI_Brokerage_Q1_2026-27.pdf", "gst_basis": "Stated exclusive of GST."}},
  {"code": "helios", "name": "Helios", "rm_name": null, "display_order": 23, "tracker_col": "AT", "notes": "Carried over from old tracker. No structure received.", "rates": [["mid_cap", 0.99, null], ["small_cap", 1.07, null], ["large_mid_cap", 1.07, null], ["flexi_cap", 0.76, null], ["banking_financial", 1.2, null], ["equity_savings", 1.2, null], ["arbitrage", 0.45, null], ["overnight", 0.04, null]]}]}''')


# ============================================================== database helpers
def connect() -> psycopg.Connection:
    return psycopg.connect(DATABASE_URL, row_factory=dict_row)


def get_db():
    conn = connect()
    try:
        yield conn
    finally:
        conn.close()                       # uncommitted work is rolled back


def q(c, sql, *args):
    return c.execute(sql, args).fetchall()


def q1(c, sql, *args):
    return c.execute(sql, args).fetchone()


def audit(c, uid, action, entity, entity_id, before=None, after=None, note=None):
    c.execute("INSERT INTO audit_log (user_id, action, entity, entity_id, before, after, note) VALUES (%s,%s,%s,%s,%s,%s,%s)",
              (uid, action, entity, str(entity_id), json.dumps(before, default=str) if before is not None else None,
               json.dumps(after, default=str) if after is not None else None, note))


def d4(x) -> Decimal:
    return Decimal(str(x)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


# ============================================================== auth
ROLE_RANK = {"viewer": 0, "editor": 1, "admin": 2}


def hash_key(key: str) -> str:
    return hashlib.sha256(key.encode()).hexdigest()


def current_user(x_api_key: str = Header(..., alias="X-API-Key"), c=Depends(get_db)) -> dict:
    u = q1(c, "SELECT id, name, email, role FROM app_user WHERE api_key_hash = %s AND active", hash_key(x_api_key))
    if not u:
        raise HTTPException(401, "Invalid or inactive API key")
    return u


def require(role: str):
    def check(u: dict = Depends(current_user)) -> dict:
        if ROLE_RANK[u["role"]] < ROLE_RANK[role]:
            raise HTTPException(403, f"Needs the {role} role")
        return u
    return check


# ============================================================== text extraction from letters
class UnreadableFile(ValueError):
    pass


def extract_text(filename: str, data: bytes) -> str:
    name = filename.lower()
    if name.endswith(".pdf") or data[:4] == b"%PDF":
        import pdfplumber
        parts = []
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            for i, page in enumerate(pdf.pages, 1):
                raw = page.extract_text(layout=True) or ""
                lines = ["  ".join(s for s in l.split("   ") if s.strip()).strip() for l in raw.splitlines()]
                body = "\n".join(l for l in lines if l)
                tables = []
                for t in page.extract_tables() or []:   # ruled tables read better cell by cell
                    rows = [" | ".join((x or "").replace("\n", " ").strip() for x in row) for row in t]
                    rows = [r for r in rows if r.replace("|", "").strip()]
                    if len(rows) > 1:
                        tables.append("\n".join(rows))
                if tables:
                    body += "\n[tables on this page, cell by cell]\n" + "\n\n".join(tables)
                parts.append(body + f"\n--- end of page {i} ---")
        text = "\n".join(parts)
    elif name.endswith((".xlsx", ".xlsm")):
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
        out = []
        for ws in wb.worksheets:
            out.append(f"## Sheet: {ws.title}")
            for row in ws.iter_rows(values_only=True):
                cells = ["" if v is None else str(v) for v in row]
                if any(x.strip() for x in cells):
                    out.append(" | ".join(cells).rstrip(" |"))
        text = "\n".join(out)
    elif name.endswith(".csv"):
        rows = csv.reader(io.StringIO(data.decode("utf-8-sig", errors="replace")))
        text = "\n".join(" | ".join(r) for r in rows if any(x.strip() for x in r))
    elif name.endswith((".txt", ".eml", ".html", ".htm")):
        text = data.decode("utf-8", errors="replace")
    else:
        raise UnreadableFile("Unsupported file type: use PDF, XLSX, CSV or TXT")
    if len(text.replace("--- end of page", "").strip()) < 40:
        raise UnreadableFile("No readable text found. For a scanned letter, key the rates in by hand.")
    return text


# ============================================================== Claude extraction
EXTRACT_TOOL = {
    "name": "record_commission_rates",
    "description": "Record the first-year trail commission rates found in an AMC brokerage letter.",
    "input_schema": {
        "type": "object",
        "properties": {
            "amc_name": {"type": "string"},
            "period_from": {"type": ["string", "null"], "description": "YYYY-MM-DD"},
            "period_to": {"type": ["string", "null"], "description": "YYYY-MM-DD"},
            "gst_basis": {"type": "string", "description": "One sentence: ex- or incl-GST, and which column or tier was used"},
            "lines": {"type": "array", "items": {"type": "object", "properties": {
                "category": {"type": ["string", "null"], "description": "Category code, or null if none fits"},
                "scheme_name": {"type": "string"},
                "rate": {"type": "number", "description": "First-year trail exactly as printed"},
                "basis": {"type": "string", "enum": ["ex_gst", "incl_gst", "bps"]},
                "note": {"type": "string"}},
                "required": ["category", "scheme_name", "rate", "basis"]}},
        },
        "required": ["amc_name", "gst_basis", "lines"],
    },
}
EXTRACT_SYSTEM = """You extract mutual fund distributor commission (trail brokerage) rates from AMC letters sent to an Indian mutual fund distributor.
Rules:
- Report the FIRST-YEAR trail rate for each scheme exactly as printed, and say in `basis` whether that number is % excluding GST, % including GST, or basis points. Prefer an ex-GST column whenever the letter has one. Do not convert numbers yourself.
- Map each scheme to one category code. One line per category: the AMC's actively managed scheme for it. Use an index fund or FoF only when no active scheme fits, and say so in `note`. Schemes that fit no category may be returned with category null.
- Where rates differ by tier (AUM band, ticket size, T30/B30, SIP vs lump sum), use the standard lump-sum / base tier and list the other tiers in `note`.
- Ignore one-off, special, additional or new-investor incentives.
- Never invent a number that is not in the document. Dates as YYYY-MM-DD."""

EXTRACTOR = None    # tests can replace this with any object that has .extract(text, filename, categories, amc_names) -> dict


def claude_extract(text: str, filename: str, categories: list[dict], amc_names: list[str]) -> dict:
    if EXTRACTOR is not None:
        return EXTRACTOR.extract(text, filename, categories, amc_names)
    if not ANTHROPIC_API_KEY:
        raise RuntimeError("ANTHROPIC_API_KEY is not set")
    import anthropic
    client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY, timeout=180)
    cats = "\n".join(f"{c['code']}: {c['label']} — {c['hint'] or ''}" for c in categories)
    prompt = (f"Known AMC names: {', '.join(amc_names)}\n\nCategory codes:\n{cats}\n\nFile name: {filename}\n\n"
              f"<letter>\n{text[:MAX_TEXT_CHARS]}\n</letter>\n\nRecord every rate with the record_commission_rates tool.")
    msg = client.messages.create(model=ANTHROPIC_MODEL, max_tokens=8000, system=EXTRACT_SYSTEM, tools=[EXTRACT_TOOL],
                                 tool_choice={"type": "tool", "name": EXTRACT_TOOL["name"]},
                                 messages=[{"role": "user", "content": prompt}])
    data = next((b.input for b in msg.content if b.type == "tool_use"), None)
    if not data:
        raise RuntimeError("The extractor returned no rates")
    return data


# ============================================================== validation of extracted lines
CEILING = {"equity": Decimal("2.0"), "hybrid": Decimal("2.0"), "fof": Decimal("1.5"), "debt": Decimal("1.2"), "other": Decimal("2.0")}
LOW_TRAIL = {"liquid": Decimal("0.30"), "overnight": Decimal("0.30")}
BLOCKING = ("unknown category", "missing rate", "duplicate category")


def normalise(category, scheme, rate, basis, note, classes: dict, current: dict) -> dict:
    """Convert a printed number to % ex-GST and list warnings for the reviewer."""
    w, out_basis = [], "ex_gst"
    r = None if rate is None else Decimal(str(rate))
    if r is not None and basis == "bps":
        r, out_basis = r / 100, "bps_converted"
    elif r is not None and basis == "incl_gst":
        r, out_basis = r / (1 + GST_RATE), "converted_from_incl_gst"
        w.append("converted from GST-inclusive rate: check the letter has no ex-GST column")
    if r is not None and r > 5:
        r, out_basis = r / 100, "bps_converted"
        w.append("looked like basis points: divided by 100")
    r = d4(r) if r is not None else None
    if r is None:
        w.append("missing rate")
    if not category or category not in classes:
        w.append("unknown category: pick one before applying")
        category = None
    if r is not None and category:
        cls = classes[category]
        if r > CEILING.get(cls, Decimal(2)) or (category in LOW_TRAIL and r > LOW_TRAIL[category]):
            w.append(f"unusually high for {category.replace('_', ' ')}: {r}%")
        old = current.get(category)
        if old:
            pct = (r - old) / old * 100
            if abs(pct) >= LARGE_CHANGE_PCT:
                w.append(f"large change: {old.normalize()} to {r.normalize()} ({pct:+.0f}%)")
    return {"category": category, "scheme_name": (scheme or "(unnamed)").strip(), "rate": r, "rate_basis": out_basis,
            "note": note or None, "warnings": w}


def flag_duplicates(lines: list[dict]):
    cats = [l["category"] for l in lines if l["category"]]
    for l in lines:
        if l["category"] and cats.count(l["category"]) > 1:
            l["warnings"].append("duplicate category: keep one line, reject the others")


# ============================================================== rate book (versioned)
def set_rate(c, amc_id, cat_id, rate, scheme, valid_from: date, method, uid, structure_id=None, note=None) -> str:
    rate = d4(rate)
    later = q1(c, "SELECT valid_from FROM commission_rate WHERE amc_id=%s AND category_id=%s AND valid_from>%s ORDER BY valid_from LIMIT 1",
               amc_id, cat_id, valid_from)
    if later:
        raise HTTPException(409, f"A version starting {later['valid_from']} already exists; change the rate from that date or later")
    cur = q1(c, """SELECT * FROM commission_rate WHERE amc_id=%s AND category_id=%s AND valid_from<=%s
                   AND (valid_to IS NULL OR valid_to>=%s) FOR UPDATE""", amc_id, cat_id, valid_from, valid_from)
    if cur and cur["rate"] == rate:                       # same rate: at most refresh the scheme name
        if scheme and scheme != cur["scheme_name"]:
            c.execute("UPDATE commission_rate SET scheme_name=%s WHERE id=%s", (scheme, cur["id"]))
        return "unchanged"
    before = {k: cur[k] for k in ("rate", "scheme_name", "valid_from", "method")} if cur else None
    if cur and cur["valid_from"] == valid_from:          # same-day correction
        c.execute("""UPDATE commission_rate SET rate=%s, scheme_name=%s, method=%s, note=%s, structure_id=%s, created_by=%s
                     WHERE id=%s""", (rate, scheme, method, note, structure_id, uid, cur["id"]))
        audit(c, uid, "rate.correct", "commission_rate", cur["id"], before, {"rate": rate, "scheme_name": scheme}, note)
        return "corrected"
    if cur:
        c.execute("UPDATE commission_rate SET valid_to=%s WHERE id=%s", (valid_from - timedelta(days=1), cur["id"]))
    new = q1(c, """INSERT INTO commission_rate (amc_id, category_id, rate, scheme_name, valid_from, method, structure_id, note, created_by)
                   VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
             amc_id, cat_id, rate, scheme, valid_from, method, structure_id, note, uid)
    audit(c, uid, "rate.set", "commission_rate", new["id"], before,
          {"rate": rate, "scheme_name": scheme, "valid_from": valid_from, "method": method}, note)
    return "created"


def current_rates(c, amc_id, on: date) -> dict:
    return {r["code"]: r["rate"] for r in q(c, """SELECT cat.code, r.rate FROM rates_as_of(%s) r
                                                 JOIN category cat ON cat.id = r.category_id WHERE r.amc_id = %s""", on, amc_id)}


def amc_by_code(c, code):
    a = q1(c, "SELECT * FROM amc WHERE code = %s", code)
    if not a:
        raise HTTPException(404, f"Unknown AMC '{code}'")
    return a


def cat_by_code(c, code):
    x = q1(c, "SELECT * FROM category WHERE code = %s", code)
    if not x:
        raise HTTPException(404, f"Unknown category '{code}'")
    return x


def match_amc(c, name):
    if not name:
        return None
    n = name.lower().replace("mutual fund", "").replace("asset management", "").replace(" amc", "").strip()
    amcs = q(c, "SELECT * FROM amc WHERE active")
    for a in amcs:
        if n in (a["name"].lower(), a["code"]):
            return a
    for a in amcs:
        first = a["name"].lower().split()[0]
        if n.startswith(first) or first in n.split():
            return a
    return None


# ============================================================== API
@asynccontextmanager
async def lifespan(_app):
    """On hosts with no terminal (e.g. Render): create tables, load the seed data into an
    empty database, and register the admin key from ADMIN_API_KEY. Safe to run every start."""
    if os.environ.get("AUTO_INIT", "1") == "1":
        init_db(seed=os.environ.get("AUTO_SEED", "1") == "1", admin=None, email=None, quiet=True)
        if os.environ.get("ADMIN_API_KEY"):
            ensure_admin_key(os.environ["ADMIN_API_KEY"], os.environ.get("ADMIN_NAME", "Admin"))
    yield


app = FastAPI(lifespan=lifespan, title="AMC Commission Management System", version="1.0.0",
              description="Fliber Wealth (ARN-275255). Rates are 1st-year trail, % p.a., excluding GST. "
                          "Authenticate with the X-API-Key header.")
if CORS_ORIGINS:
    app.add_middleware(CORSMiddleware, allow_origins=CORS_ORIGINS, allow_methods=["*"], allow_headers=["*"])


@app.exception_handler(psycopg.errors.ExclusionViolation)
async def _overlap(_, __):
    from fastapi.responses import JSONResponse
    return JSONResponse({"detail": "Overlapping rate versions for this AMC and category"}, status_code=409)


@app.get("/api/health", tags=["system"])
def health(c=Depends(get_db)):
    q1(c, "SELECT 1")
    return {"status": "ok"}


@app.get("/api/me", tags=["master data"])
def me(u=Depends(current_user)):
    return u


@app.get("/api/categories", tags=["master data"])
def categories(c=Depends(get_db), _=Depends(current_user)):
    return q(c, "SELECT code, label, asset_class, hint FROM category ORDER BY display_order")


@app.get("/api/amcs", tags=["master data"])
def amcs(c=Depends(get_db), _=Depends(current_user)):
    """Active AMCs with their latest applied letter and whether it is still in force."""
    return q(c, "SELECT * FROM v_amc_status ORDER BY display_order, name")


class AmcIn(BaseModel):
    code: str = Field(pattern=r"^[a-z0-9][a-z0-9-]*$")
    name: str
    rm_name: str | None = None
    rm_email: str | None = None
    display_order: int = 100
    notes: str | None = None


class AmcPatch(BaseModel):
    name: str | None = None
    rm_name: str | None = None
    rm_email: str | None = None
    display_order: int | None = None
    active: bool | None = None
    notes: str | None = None


@app.post("/api/amcs", status_code=201, tags=["master data"])
def create_amc(body: AmcIn, c=Depends(get_db), u=Depends(require("admin"))):
    try:
        row = q1(c, "INSERT INTO amc (code, name, rm_name, rm_email, display_order, notes) VALUES (%s,%s,%s,%s,%s,%s) RETURNING *",
                 body.code, body.name, body.rm_name, body.rm_email, body.display_order, body.notes)
    except psycopg.errors.UniqueViolation:
        raise HTTPException(409, "An AMC with this code or name already exists")
    audit(c, u["id"], "amc.create", "amc", body.code, None, body.model_dump())
    c.commit()
    return row


@app.patch("/api/amcs/{code}", tags=["master data"])
def update_amc(code: str, body: AmcPatch, c=Depends(get_db), u=Depends(require("admin"))):
    a = amc_by_code(c, code)
    upd = body.model_dump(exclude_unset=True)
    if upd:
        sets = ", ".join(f"{k} = %s" for k in upd) + ", updated_at = now()"
        c.execute(f"UPDATE amc SET {sets} WHERE id = %s", (*upd.values(), a["id"]))
        audit(c, u["id"], "amc.update", "amc", code, {k: a[k] for k in upd}, upd)
        c.commit()
    return amc_by_code(c, code)


class UserIn(BaseModel):
    name: str
    email: str | None = None
    role: str = Field("viewer", pattern="^(viewer|editor|admin)$")


@app.post("/api/users", status_code=201, tags=["master data"])
def create_user(body: UserIn, c=Depends(get_db), u=Depends(require("admin"))):
    key = "cms_" + secrets.token_urlsafe(32)
    try:
        q1(c, "INSERT INTO app_user (name, email, role, api_key_hash) VALUES (%s,%s,%s,%s) RETURNING id",
           body.name, body.email, body.role, hash_key(key))
    except psycopg.errors.UniqueViolation:
        raise HTTPException(409, "A user with this email already exists")
    audit(c, u["id"], "user.create", "app_user", body.email or body.name, None, {"role": body.role})
    c.commit()
    return {"name": body.name, "role": body.role, "api_key": key, "warning": "Shown once. Store it securely."}


# ---------------------------------------------------------------- matrix and rates
@app.get("/api/matrix", tags=["rates"])
def matrix(as_of: date | None = None, c=Depends(get_db), _=Depends(current_user)):
    """Rate in force for every AMC x category on `as_of` (default today)."""
    as_of = as_of or date.today()
    cells, best = {}, {}
    for r in q(c, """SELECT a.code AS amc, cat.code AS cat, r.rate, r.scheme_name, r.valid_from, r.method
                     FROM rates_as_of(%s) r JOIN amc a ON a.id = r.amc_id JOIN category cat ON cat.id = r.category_id
                     WHERE a.active""", as_of):
        cells.setdefault(r["amc"], {})[r["cat"]] = {k: r[k] for k in ("rate", "scheme_name", "valid_from", "method")}
        top = best.get(r["cat"])
        if top is None or r["rate"] > top[0]:
            best[r["cat"]] = [r["rate"], [r["amc"]]]
        elif r["rate"] == top[0]:
            top[1].append(r["amc"])
    return {"as_of": as_of, "unit": "1st-year trail, % p.a., excl. GST",
            "categories": q(c, "SELECT code, label, asset_class FROM category ORDER BY display_order"),
            "amcs": q(c, "SELECT * FROM v_amc_status ORDER BY display_order, name"),
            "cells": cells, "highest": {k: v[1] for k, v in best.items()}}


class RateSet(BaseModel):
    rate: Decimal = Field(ge=0, le=5)
    scheme_name: str | None = None
    valid_from: date | None = None
    note: str | None = None


@app.put("/api/rates/{amc_code}/{cat_code}", tags=["rates"])
def put_rate(amc_code: str, cat_code: str, body: RateSet, c=Depends(get_db), u=Depends(require("editor"))):
    """Set a rate by hand. Creates a new version from `valid_from` (default today)."""
    a, k = amc_by_code(c, amc_code), cat_by_code(c, cat_code)
    res = set_rate(c, a["id"], k["id"], body.rate, body.scheme_name, body.valid_from or date.today(), "manual", u["id"], note=body.note)
    c.commit()
    return {"result": res}


@app.delete("/api/rates/{amc_code}/{cat_code}", tags=["rates"])
def delete_rate(amc_code: str, cat_code: str, effective: date | None = None, note: str | None = None,
                c=Depends(get_db), u=Depends(require("editor"))):
    """Stop a rate from `effective` (scheme merged or closed). History is kept."""
    a, k = amc_by_code(c, amc_code), cat_by_code(c, cat_code)
    on = effective or date.today()
    cur = q1(c, """SELECT * FROM commission_rate WHERE amc_id=%s AND category_id=%s AND valid_from<=%s
                   AND (valid_to IS NULL OR valid_to>=%s) FOR UPDATE""", a["id"], k["id"], on, on)
    if not cur:
        return {"result": "nothing to clear"}
    if cur["valid_from"] >= on:
        c.execute("DELETE FROM commission_rate WHERE id=%s", (cur["id"],))
    else:
        c.execute("UPDATE commission_rate SET valid_to=%s WHERE id=%s", (on - timedelta(days=1), cur["id"]))
    audit(c, u["id"], "rate.clear", "commission_rate", cur["id"], {"rate": cur["rate"]}, None, note)
    c.commit()
    return {"result": "cleared"}


@app.get("/api/rates/history", tags=["rates"])
def rate_history(amc: str | None = None, category: str | None = None, limit: int = Query(300, le=3000),
                 c=Depends(get_db), _=Depends(current_user)):
    """Every version of every rate, newest first, with the version it replaced."""
    return q(c, """SELECT r.id, a.code AS amc, a.name AS amc_name, cat.code AS category, cat.label AS category_label,
                          r.rate, prev.rate AS previous_rate, r.scheme_name, r.valid_from, r.valid_to, r.method,
                          r.structure_id, s.source_filename, r.note, u.name AS created_by, r.created_at
                   FROM commission_rate r JOIN amc a ON a.id = r.amc_id JOIN category cat ON cat.id = r.category_id
                   LEFT JOIN commission_rate prev ON prev.amc_id = r.amc_id AND prev.category_id = r.category_id
                        AND prev.valid_to = r.valid_from - 1
                   LEFT JOIN structure s ON s.id = r.structure_id LEFT JOIN app_user u ON u.id = r.created_by
                   WHERE (%s::text IS NULL OR a.code = %s) AND (%s::text IS NULL OR cat.code = %s)
                   ORDER BY r.created_at DESC, r.id DESC LIMIT %s""", amc, amc, category, category, limit)


# ---------------------------------------------------------------- commission letters
def structure_out(c, sid: int) -> dict:
    s = q1(c, """SELECT s.id, s.status, a.code AS amc, a.name AS amc_name, s.detected_amc, s.period_from, s.period_to,
                        s.source_filename, s.gst_basis, s.error, s.uploaded_at, s.applied_at, s.amc_id
                 FROM structure s LEFT JOIN amc a ON a.id = s.amc_id WHERE s.id = %s""", sid)
    if not s:
        raise HTTPException(404, "No such structure")
    cur = current_rates(c, s["amc_id"], s["period_from"] or date.today()) if s["amc_id"] else {}
    lines = q(c, """SELECT l.id, cat.code AS category, cat.label AS category_label, l.scheme_name, l.rate, l.rate_basis,
                           l.note, l.warnings, l.accepted
                    FROM structure_line l LEFT JOIN category cat ON cat.id = l.category_id
                    WHERE l.structure_id = %s ORDER BY l.id""", sid)
    for l in lines:
        old = cur.get(l["category"]) if l["category"] else None
        l["current_rate"] = old
        l["change"] = (l["rate"] - old) if (l["rate"] is not None and old is not None) else None
    s.pop("amc_id")
    s["lines"] = lines
    return s


def save_lines(c, sid: int, lines: list[dict]):
    cat_ids = {r["code"]: r["id"] for r in q(c, "SELECT id, code FROM category")}
    for l in lines:
        c.execute("""INSERT INTO structure_line (structure_id, category_id, scheme_name, rate, rate_basis, note, warnings, accepted)
                     VALUES (%s,%s,%s,%s,%s,%s,%s,%s)""",
                  (sid, cat_ids.get(l["category"]), l["scheme_name"], l["rate"], l["rate_basis"], l["note"], l["warnings"],
                   None if l["warnings"] else True))


def parse_date(s):
    try:
        return date.fromisoformat(str(s)[:10]) if s else None
    except ValueError:
        return None


@app.post("/api/structures/upload", status_code=201, tags=["commission letters"])
async def upload(file: UploadFile = File(...), amc: str | None = Form(None), c=Depends(get_db), u=Depends(require("editor"))):
    """Upload an AMC letter. Rates are read, converted to % ex-GST, checked and returned as a DRAFT for review."""
    data = await file.read()
    if len(data) > MAX_UPLOAD_MB * 1024 * 1024:
        raise HTTPException(413, f"File larger than {MAX_UPLOAD_MB} MB")
    sha = hashlib.sha256(data).hexdigest()
    dup = q1(c, "SELECT id FROM structure WHERE file_sha256 = %s AND status = 'applied'", sha)
    if dup:
        raise HTTPException(409, f"This exact file was already applied (structure {dup['id']})")
    a = amc_by_code(c, amc) if amc else None
    fname = file.filename or "upload"
    try:
        text = extract_text(fname, data)
    except UnreadableFile as e:
        c.execute("""INSERT INTO structure (amc_id, source_filename, file_sha256, file_bytes, status, error, uploaded_by)
                     VALUES (%s,%s,%s,%s,'failed',%s,%s)""", (a["id"] if a else None, fname, sha, data, str(e), u["id"]))
        c.commit()
        raise HTTPException(422, str(e))
    sid = q1(c, """INSERT INTO structure (amc_id, source_filename, file_sha256, file_bytes, raw_text, uploaded_by)
                   VALUES (%s,%s,%s,%s,%s,%s) RETURNING id""", a["id"] if a else None, fname, sha, data, text, u["id"])["id"]
    cats = q(c, "SELECT code, label, hint, asset_class FROM category ORDER BY display_order")
    try:
        res = claude_extract(text, fname, cats, [r["name"] for r in q(c, "SELECT name FROM amc WHERE active")])
    except Exception as e:      # no key, timeout, provider error: keep the draft and key rates in by hand
        c.execute("UPDATE structure SET error=%s WHERE id=%s", (f"Automatic reading failed ({e}). Add the rates by hand.", sid))
        c.commit()
        return structure_out(c, sid)
    if not a:
        a = match_amc(c, res.get("amc_name"))
    pf, pt = parse_date(res.get("period_from")), parse_date(res.get("period_to"))
    c.execute("""UPDATE structure SET amc_id=%s, detected_amc=%s, period_from=%s, period_to=%s, gst_basis=%s, extraction=%s
                 WHERE id=%s""", (a["id"] if a else None, res.get("amc_name"), pf, pt, res.get("gst_basis"), json.dumps(res), sid))
    current = current_rates(c, a["id"], pf or date.today()) if a else {}
    classes = {x["code"]: x["asset_class"] for x in cats}
    lines = []
    for l in res.get("lines", []):
        try:
            rate = float(l["rate"]) if l.get("rate") is not None else None
        except (TypeError, ValueError):
            rate = None
        lines.append(normalise(l.get("category"), l.get("scheme_name"), rate, l.get("basis") or "ex_gst", l.get("note"), classes, current))
    flag_duplicates(lines)
    save_lines(c, sid, lines)
    audit(c, u["id"], "structure.upload", "structure", sid, None, {"file": fname, "amc": a["code"] if a else res.get("amc_name"), "lines": len(lines)})
    c.commit()
    return structure_out(c, sid)


class LineIn(BaseModel):
    category: str
    rate: Decimal = Field(ge=0, le=5)
    scheme_name: str = ""
    note: str | None = None


class ManualIn(BaseModel):
    amc: str
    period_from: date | None = None
    period_to: date | None = None
    source: str = "manual entry"
    lines: list[LineIn] = []


def add_lines(c, sid, amc_id, on, lines: list[LineIn]):
    classes = {x["code"]: x["asset_class"] for x in q(c, "SELECT code, asset_class FROM category")}
    cur = current_rates(c, amc_id, on) if amc_id else {}
    out = [normalise(l.category, l.scheme_name, float(l.rate), "ex_gst", l.note, classes, cur) for l in lines]
    flag_duplicates(out)
    save_lines(c, sid, out)


@app.post("/api/structures/manual", status_code=201, tags=["commission letters"])
def manual(body: ManualIn, c=Depends(get_db), u=Depends(require("editor"))):
    """Key in a letter by hand (scanned letters, rates sent by email)."""
    a = amc_by_code(c, body.amc)
    sha = hashlib.sha256(f"{body.amc}|{body.source}|{datetime.now(timezone.utc)}".encode()).hexdigest()
    sid = q1(c, """INSERT INTO structure (amc_id, period_from, period_to, source_filename, file_sha256, gst_basis, uploaded_by)
                   VALUES (%s,%s,%s,%s,%s,'Entered as ex-GST',%s) RETURNING id""",
             a["id"], body.period_from, body.period_to, body.source, sha, u["id"])["id"]
    add_lines(c, sid, a["id"], body.period_from or date.today(), body.lines)
    c.commit()
    return structure_out(c, sid)


@app.post("/api/structures/{sid}/lines", tags=["commission letters"])
def post_lines(sid: int, lines: list[LineIn], c=Depends(get_db), u=Depends(require("editor"))):
    s = q1(c, "SELECT * FROM structure WHERE id=%s", sid)
    if not s or s["status"] != "draft":
        raise HTTPException(409, "Only draft letters can be changed")
    add_lines(c, sid, s["amc_id"], s["period_from"] or date.today(), lines)
    c.commit()
    return structure_out(c, sid)


@app.get("/api/structures", tags=["commission letters"])
def list_structures(status: str | None = None, limit: int = 50, c=Depends(get_db), _=Depends(current_user)):
    return q(c, """SELECT s.id, s.status, a.code AS amc, a.name AS amc_name, s.detected_amc, s.source_filename,
                          s.period_from, s.period_to, s.uploaded_at, s.applied_at, s.error,
                          (SELECT count(*) FROM structure_line l WHERE l.structure_id = s.id) AS lines
                   FROM structure s LEFT JOIN amc a ON a.id = s.amc_id
                   WHERE (%s::text IS NULL OR s.status = %s) ORDER BY s.uploaded_at DESC LIMIT %s""", status, status, limit)


@app.get("/api/structures/{sid}", tags=["commission letters"])
def get_structure(sid: int, c=Depends(get_db), _=Depends(current_user)):
    return structure_out(c, sid)


class LineEdit(BaseModel):
    id: int
    category: str | None = None
    rate: Decimal | None = Field(None, ge=0, le=5)
    scheme_name: str | None = None


class ApplyIn(BaseModel):
    amc: str | None = None
    period_from: date | None = None
    period_to: date | None = None
    effective_from: date | None = None     # default: period_from, else today
    line_ids: list[int] | None = None      # default: lines already accepted
    edits: list[LineEdit] = []             # reviewer's corrections, applied first
    note: str | None = None


@app.post("/api/structures/{sid}/apply", tags=["commission letters"])
def apply(sid: int, body: ApplyIn, c=Depends(get_db), u=Depends(require("editor"))):
    """Write reviewed lines into the rate book as new versions from `effective_from`."""
    s = q1(c, "SELECT * FROM structure WHERE id=%s FOR UPDATE", sid)
    if not s:
        raise HTTPException(404, "No such structure")
    if s["status"] != "draft":
        raise HTTPException(409, f"This letter is already {s['status']}")
    a = amc_by_code(c, body.amc) if body.amc else (q1(c, "SELECT * FROM amc WHERE id=%s", s["amc_id"]) if s["amc_id"] else None)
    if not a:
        raise HTTPException(422, "Choose which AMC this letter belongs to")
    pf, pt = body.period_from or s["period_from"], body.period_to or s["period_to"]
    eff = body.effective_from or pf or date.today()

    for e in body.edits:                                     # reviewer corrections
        upd, warn_drop = {}, []
        if e.category is not None:
            upd["category_id"] = cat_by_code(c, e.category)["id"]
            warn_drop += ["unknown category", "duplicate category"]
        if e.rate is not None:
            upd["rate"] = d4(e.rate)
            warn_drop += ["missing rate"]
        if e.scheme_name is not None:
            upd["scheme_name"] = e.scheme_name
        if upd:
            line = q1(c, "SELECT warnings FROM structure_line WHERE id=%s AND structure_id=%s", e.id, sid)
            if line:
                upd["warnings"] = [w for w in line["warnings"] if not w.startswith(tuple(warn_drop))] if warn_drop else line["warnings"]
                c.execute(f"UPDATE structure_line SET {', '.join(k + '=%s' for k in upd)} WHERE id=%s", (*upd.values(), e.id))

    lines = q(c, """SELECT l.*, cat.code FROM structure_line l LEFT JOIN category cat ON cat.id = l.category_id
                    WHERE l.structure_id=%s ORDER BY l.id""", sid)
    chosen = [l for l in lines if (l["id"] in body.line_ids if body.line_ids is not None else l["accepted"])]
    picked, skipped = [], []
    for l in chosen:
        hard = [w for w in l["warnings"] if w.startswith(("unknown category", "missing rate"))]
        if l["category_id"] is None or l["rate"] is None or hard:
            skipped.append(f"{l['scheme_name']}: {'; '.join(hard) or 'no category or rate'}")
        else:
            picked.append(l)
    codes = [l["code"] for l in picked]
    dupes = sorted({x for x in codes if codes.count(x) > 1})
    if dupes:
        raise HTTPException(422, f"More than one selected line for: {', '.join(dupes)}. Untick the extras.")
    counts = {"created": 0, "corrected": 0, "unchanged": 0}
    for l in picked:
        counts[set_rate(c, a["id"], l["category_id"], l["rate"], l["scheme_name"], eff, "upload", u["id"], sid, body.note)] += 1
    c.execute("UPDATE structure_line SET accepted = (id = ANY(%s)) WHERE structure_id=%s", ([l["id"] for l in picked], sid))
    c.execute("""UPDATE structure SET status='applied', amc_id=%s, period_from=%s, period_to=%s, applied_by=%s, applied_at=now()
                 WHERE id=%s""", (a["id"], pf, pt, u["id"], sid))
    audit(c, u["id"], "structure.apply", "structure", sid, None, {"amc": a["code"], "effective_from": eff, **counts}, body.note)
    try:
        c.commit()
    except psycopg.errors.UniqueViolation:
        raise HTTPException(409, "This file has already been applied for this AMC")
    return {"structure_id": sid, "amc": a["code"], "effective_from": eff,
            "applied": counts["created"] + counts["corrected"], "unchanged": counts["unchanged"], "skipped": skipped}


@app.post("/api/structures/{sid}/discard", tags=["commission letters"])
def discard(sid: int, c=Depends(get_db), u=Depends(require("editor"))):
    s = q1(c, "SELECT status FROM structure WHERE id=%s", sid)
    if not s:
        raise HTTPException(404, "No such structure")
    if s["status"] == "applied":
        raise HTTPException(409, "An applied letter cannot be discarded; set corrected rates instead")
    c.execute("UPDATE structure SET status='discarded' WHERE id=%s", (sid,))
    audit(c, u["id"], "structure.discard", "structure", sid)
    c.commit()
    return {"result": "discarded"}


# ---------------------------------------------------------------- alerts, exports, audit
@app.get("/api/alerts", tags=["reports"])
def alerts(c=Depends(get_db), _=Depends(current_user)):
    """Expired or missing letters, drafts waiting, big moves and scheduled changes."""
    out = []
    for r in q(c, "SELECT name, status, period_to FROM v_amc_status ORDER BY name"):
        if r["status"] == "expired":
            out.append({"kind": "letter_expired", "severity": "high", "amc": r["name"],
                        "message": f"Letter expired on {r['period_to']:%d-%b-%Y}: request the current structure"})
        elif r["status"] == "undated":
            out.append({"kind": "no_letter", "severity": "medium", "amc": r["name"], "message": "No commission letter on file: rates are unsourced"})
        elif r["status"] == "expiring":
            out.append({"kind": "letter_expiring", "severity": "medium", "amc": r["name"], "message": f"Letter expires on {r['period_to']:%d-%b-%Y}"})
    for r in q(c, "SELECT s.id, s.source_filename, a.name FROM structure s LEFT JOIN amc a ON a.id = s.amc_id WHERE s.status='draft'"):
        out.append({"kind": "draft_pending", "severity": "medium", "amc": r["name"], "message": f"Letter {r['id']} ({r['source_filename']}) is waiting for review"})
    for r in q(c, "SELECT * FROM v_large_changes WHERE valid_from >= CURRENT_DATE - 45"):
        out.append({"kind": "large_change", "severity": "low", "amc": r["amc"],
                    "message": f"{r['category']}: {r['old_rate'].normalize()} to {r['new_rate'].normalize()} ({r['pct_change']:+}%) from {r['valid_from']:%d-%b-%Y}"})
    for r in q(c, """SELECT a.name, cat.label, r.rate, r.valid_from FROM commission_rate r JOIN amc a ON a.id = r.amc_id
                     JOIN category cat ON cat.id = r.category_id WHERE r.valid_from > CURRENT_DATE ORDER BY r.valid_from"""):
        out.append({"kind": "scheduled_change", "severity": "low", "amc": r["name"],
                    "message": f"{r['label']} becomes {r['rate'].normalize()}% from {r['valid_from']:%d-%b-%Y}"})
    rank = {"high": 0, "medium": 1, "low": 2}
    return sorted(out, key=lambda x: rank[x["severity"]])


XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _matrix_data(c, as_of):
    amcs_ = q(c, """SELECT a.id, a.code, a.name, a.tracker_col, s.period_to, s.status, s.source_filename
                    FROM amc a JOIN v_amc_status s ON s.amc_id = a.id ORDER BY a.display_order, a.name""")
    cats = q(c, "SELECT id, code, label, tracker_rows FROM category ORDER BY display_order")
    cells = {(r["amc_id"], r["category_id"]): r for r in q(c, "SELECT * FROM rates_as_of(%s)", as_of)}
    return amcs_, cats, cells


@app.get("/api/export/matrix.xlsx", tags=["reports"])
def export_matrix(as_of: date | None = None, c=Depends(get_db), _=Depends(current_user)):
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    as_of = as_of or date.today()
    amcs_, cats, cells = _matrix_data(c, as_of)
    hdr, top_fill = PatternFill("solid", fgColor="1F3A5F"), PatternFill("solid", fgColor="FFF2CC")
    white, body = Font(name="Arial", size=10, bold=True, color="FFFFFF"), Font(name="Arial", size=10)
    wb = Workbook()
    ws = wb.active
    ws.title = "Commission Matrix"
    ws["A1"] = "AMC commission matrix: 1st-year trail, % p.a., excluding GST"
    ws["A1"].font = Font(name="Arial", size=13, bold=True)
    ws["A2"] = f"Rates in force on {as_of:%d-%b-%Y}. Shaded = highest in category. Hover a rate for the scheme."
    ws["A2"].font = Font(name="Arial", size=9, italic=True)
    ws.cell(4, 1, "Category")
    ws.cell(5, 1, "Letter valid to")
    for j, a in enumerate(amcs_, 2):
        ws.cell(4, j, a["name"])
        ws.cell(5, j, a["period_to"].strftime("%d-%b-%y") if a["period_to"] else "no letter")
        if a["status"] in ("expired", "undated"):
            ws.cell(5, j).font = Font(name="Arial", size=9, color="C00000")
    for j in range(1, len(amcs_) + 2):
        ws.cell(4, j).font, ws.cell(4, j).fill = white, hdr
        ws.cell(4, j).alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    for i, k in enumerate(cats, 6):
        ws.cell(i, 1, k["label"]).font = body
        vals = [cells[(a["id"], k["id"])]["rate"] for a in amcs_ if (a["id"], k["id"]) in cells]
        top = max(vals) if len(vals) > 1 else None
        for j, a in enumerate(amcs_, 2):
            r = cells.get((a["id"], k["id"]))
            if r:
                x = ws.cell(i, j, float(r["rate"]))
                x.number_format, x.font = "0.00##", body
                if r["scheme_name"]:
                    x.comment = Comment(r["scheme_name"], "CMS")
                if r["rate"] == top:
                    x.fill = top_fill
    ws.column_dimensions["A"].width = 30
    for j in range(2, len(amcs_) + 2):
        ws.column_dimensions[get_column_letter(j)].width = 12
    ws.row_dimensions[4].height = 30
    ws.freeze_panes = "B6"
    st = wb.create_sheet("AMC Status")
    st.append(["AMC", "Letter valid to", "Status", "Source"])
    for a in amcs_:
        st.append([a["name"], a["period_to"], a["status"], a["source_filename"]])
    for x in st[1]:
        x.font, x.fill = white, hdr
    st.column_dimensions["A"].width, st.column_dimensions["D"].width = 24, 60
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return StreamingResponse(buf, media_type=XLSX, headers={"Content-Disposition": f'attachment; filename="AMC Commission Matrix {as_of}.xlsx"'})


@app.post("/api/export/tracker", tags=["reports"])
async def export_tracker(template: UploadFile = File(...), as_of: date | None = Form(None), c=Depends(get_db), _=Depends(current_user)):
    """Fill the legacy Excel tracker in place (AMC columns x category rows), keeping its layout and formatting."""
    from openpyxl import load_workbook
    amcs_, cats, cells = _matrix_data(c, as_of or date.today())
    wb = load_workbook(io.BytesIO(await template.read()))
    ws, n = wb.worksheets[0], 0
    for a in amcs_:
        if not a["tracker_col"]:
            continue
        for k in cats:
            r = cells.get((a["id"], k["id"]))
            for row in (k["tracker_rows"] or []) if r else []:
                ws[f"{a['tracker_col']}{row}"] = float(r["rate"])
                n += 1
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return StreamingResponse(buf, media_type=XLSX, headers={
        "Content-Disposition": f'attachment; filename="{template.filename or "tracker.xlsx"}"', "X-Cells-Written": str(n)})


@app.get("/api/audit", tags=["reports"])
def audit_trail(limit: int = Query(100, le=1000), c=Depends(get_db), _=Depends(current_user)):
    return q(c, """SELECT l.at, u.name AS user_name, l.action, l.entity, l.entity_id, l.before, l.after, l.note
                   FROM audit_log l LEFT JOIN app_user u ON u.id = l.user_id ORDER BY l.at DESC LIMIT %s""", limit)


# ---------------------------------------------------------------- front end
@app.get("/", response_class=HTMLResponse, include_in_schema=False)
def index():
    return INDEX_HTML


INDEX_HTML = r'''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>AMC Commission Tracker</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Inter+Tight:wght@500;600;700&family=Inter:wght@400;500;600&display=swap" rel="stylesheet">
<style>
:root{color-scheme:light dark;--bg:light-dark(#eef1f3,#16191c);--panel:light-dark(#d5dbe0,#22272b);--card:light-dark(#fff,#1c2024);
--ink:light-dark(#111,#eef1f3);--mute:light-dark(#56606a,#9aa4ad);--line:light-dark(#c3cad0,#343b41);--red:#e8251a;--redbg:light-dark(#fde4e2,#3a1714);
--amber:light-dark(#fff3cd,#3b3216);--blue:light-dark(#0b57d0,#8ab4ff);--top:light-dark(#111,#eef1f3);--topink:light-dark(#fff,#111);--green:light-dark(#138a36,#5cd38a)}
*{box-sizing:border-box;min-width:0}
body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 Inter,system-ui,sans-serif}
h1,h2,h3{font-family:"Inter Tight",Inter,sans-serif;font-weight:600;margin:0}
h1{font-size:clamp(26px,3.5vw,36px);line-height:1.1}h2{font-size:20px;margin:0 0 10px}h3{font-size:16px;margin:16px 0 8px}
.band{padding:clamp(16px,3vw,32px) max(4vw,16px)}
header.band{background:var(--panel);padding-bottom:0}
.top{display:flex;justify-content:space-between;gap:12px;align-items:flex-start;flex-wrap:wrap}
.sub{color:var(--mute);margin:4px 0 14px}
.who{font-size:14px;display:flex;gap:8px;align-items:center}
.strip{display:flex;flex-wrap:wrap;gap:1px;background:var(--line);border:1px solid var(--line);margin-bottom:14px}
.kpi{flex:1 1 130px;background:var(--card);padding:8px 12px;cursor:default}
.kpi b{display:block;font:600 26px/1.15 "Inter Tight",sans-serif}.kpi span{font-size:12.5px;color:var(--mute)}
.kpi.alert b{color:var(--red)}
nav{display:flex;gap:4px;flex-wrap:wrap}
nav button{border:0;background:transparent;font:600 15px "Inter Tight",sans-serif;padding:11px 15px;min-height:44px;cursor:pointer;color:var(--mute);border-radius:6px 6px 0 0}
nav button[aria-selected=true]{background:var(--bg);color:var(--ink)}
button,.btn{font:600 14px Inter,sans-serif;min-height:38px;padding:7px 13px;border-radius:6px;border:1px solid var(--line);background:var(--card);color:var(--ink);cursor:pointer}
button.pri{background:var(--top);color:var(--topink);border-color:var(--top)}
button.danger{color:var(--red)}
button:disabled{opacity:.5;cursor:not-allowed}
:focus-visible{outline:3px solid var(--red);outline-offset:1px}
input,select,textarea{font:15px Inter,sans-serif;padding:7px 9px;border:1px solid var(--line);border-radius:6px;background:var(--card);color:var(--ink);min-height:38px}
.tools{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:12px}
label.chk{display:flex;gap:6px;align-items:center;font-size:14px}
.note{font-size:13px;color:var(--mute)}
.wrap{overflow:auto;max-height:70vh;border:1px solid var(--line);background:var(--card)}
.box{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:14px}
table{border-collapse:separate;border-spacing:0;width:100%;font-size:13.5px}
th,td{padding:6px 8px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
thead th{background:var(--panel);font:600 13px "Inter Tight",sans-serif;position:sticky;top:0;z-index:1}
.num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
#mx th,#mx td{border-right:1px solid var(--line);white-space:nowrap}
#mx thead th{text-align:right;min-width:72px;white-space:normal;line-height:1.2;vertical-align:bottom;z-index:2}
#mx thead th small{display:block;font:500 11px Inter;color:var(--mute)}
#mx thead th.exp small{color:var(--red)}
#mx .cat{position:sticky;left:0;background:var(--panel);z-index:1;text-align:left;font:500 13.5px Inter;min-width:170px}
#mx thead .cat{z-index:3}
#mx td{text-align:right;font-variant-numeric:tabular-nums;cursor:pointer}
#mx td:hover{background:var(--amber)}
#mx td.hi{background:var(--top);color:var(--topink);font-weight:600}
#mx td.legacy{color:var(--mute);font-style:italic}
.pill{display:inline-block;font-size:12px;padding:1px 8px;border-radius:99px;background:var(--panel);white-space:nowrap}
.pill.red{background:var(--redbg);color:var(--red);font-weight:600}.pill.amb{background:var(--amber)}
.warn{color:var(--red);font-size:12.5px}
.up{color:var(--green);font-weight:600}.dn{color:var(--red);font-weight:600}
.grid2{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:18px}
.drop{border:2px dashed var(--line);border-radius:8px;padding:22px;text-align:center;background:var(--card)}
.drop.over{border-color:var(--red)}
dialog{border:1px solid var(--line);border-radius:10px;background:var(--card);color:var(--ink);width:min(560px,94vw);padding:20px}
dialog::backdrop{background:#0009}
.f{display:grid;gap:3px;margin-bottom:10px}.f label{font-size:13px;color:var(--mute)}
.row{display:flex;gap:8px;flex-wrap:wrap;justify-content:flex-end;margin-top:12px}
#toast{position:fixed;bottom:16px;left:50%;transform:translateX(-50%);background:var(--top);color:var(--topink);padding:10px 16px;border-radius:8px;opacity:0;transition:opacity .2s;pointer-events:none;max-width:92vw;z-index:9}
#toast.on{opacity:1}
#login{max-width:420px;margin:12vh auto}
.ro .edit{display:none!important}
[hidden]{display:none!important}
@media(max-width:760px){.grid2{grid-template-columns:minmax(0,1fr)}}
@media (prefers-reduced-motion:reduce){#toast{transition:none}}
</style>
</head>
<body>

<section id="login" class="band" hidden>
  <div class="box">
    <h2>AMC commission tracker</h2>
    <p class="note">Fliber Wealth, ARN-275255. Sign in with your API key. An admin creates keys with
      <code>python commission_app.py adduser "Name" --role editor</code>.</p>
    <form id="loginForm">
      <div class="f"><label for="key">API key</label><input id="key" type="password" autocomplete="current-password" required></div>
      <label class="chk"><input type="checkbox" id="remember" checked> Remember on this computer</label>
      <div class="row"><button class="pri">Sign in</button></div>
      <p class="warn" id="loginErr"></p>
    </form>
  </div>
</section>

<div id="app" hidden>
<header class="band">
  <div class="top">
    <div><h1>AMC commission tracker</h1>
      <p class="sub">First-year trail, % p.a., excluding GST · Fliber Wealth, ARN-275255</p></div>
    <div class="who"><span id="who"></span><button id="signout">Sign out</button></div>
  </div>
  <div class="strip" id="kpis"></div>
  <nav role="tablist" id="tabs">
    <button role="tab" data-v="matrix" aria-selected="true">Matrix</button>
    <button role="tab" data-v="letters" aria-selected="false">Letters</button>
    <button role="tab" data-v="amcs" aria-selected="false">AMCs</button>
    <button role="tab" data-v="history" aria-selected="false">History</button>
    <button role="tab" data-v="alerts" aria-selected="false">Alerts</button>
  </nav>
</header>

<main class="band">
  <!-- MATRIX -->
  <section id="v-matrix">
    <div class="tools">
      <label>Rates on <input type="date" id="asOf"></label>
      <input type="search" id="q" placeholder="Filter AMCs or categories" aria-label="Filter" style="flex:1 1 200px">
      <label class="chk"><input type="checkbox" id="hl" checked> Highlight highest</label>
      <button id="expMatrix">Export matrix (.xlsx)</button>
      <label class="btn" style="display:inline-flex;align-items:center">Fill my old tracker…<input type="file" id="tpl" accept=".xlsx" hidden></label>
    </div>
    <div class="wrap"><table id="mx"></table></div>
    <p class="note">Black = highest in the category. Grey italics = carried over from the old Excel with no letter on file. Red date = the AMC's letter has expired. Hover for the scheme; click to edit or see its history.</p>
  </section>

  <!-- LETTERS -->
  <section id="v-letters" hidden>
    <div class="grid2">
      <div class="edit">
        <h2>Upload an AMC letter</h2>
        <div class="drop" id="drop">
          <p><b>PDF, Excel or CSV</b> commission structure</p>
          <div class="tools" style="justify-content:center">
            <select id="upAmc" aria-label="AMC (optional)"><option value="">AMC: detect from letter</option></select>
            <input type="file" id="upFile" accept=".pdf,.xlsx,.csv,.txt" aria-label="Choose file">
          </div>
          <p class="note" id="upStat">Rates are read, converted to % ex-GST and checked. Nothing changes until you apply.</p>
        </div>
        <div class="tools" style="margin-top:10px"><select id="manAmc" aria-label="AMC"></select><button id="manNew">Key in a letter by hand</button></div>
      </div>
      <div>
        <h2>Recent letters</h2>
        <div class="box" style="padding:0;max-height:320px;overflow:auto"><table id="stList"></table></div>
      </div>
    </div>

    <div id="review" hidden style="margin-top:22px">
      <h2 id="rvTitle">Review</h2>
      <p class="note" id="rvInfo"></p>
      <div class="tools">
        <label>AMC <select id="rvAmc"></select></label>
        <label>Valid from <input type="date" id="rvFrom"></label>
        <label>to <input type="date" id="rvTo"></label>
        <label>Rates take effect <input type="date" id="rvEff"></label>
      </div>
      <div class="box" style="padding:0;overflow:auto"><table id="rvTab"></table></div>
      <div class="tools edit" style="margin-top:10px" id="addLineRow">
        <select id="alCat" aria-label="Category"></select>
        <input id="alRate" inputmode="decimal" placeholder="Rate %" style="width:7em" aria-label="Rate">
        <input id="alScheme" placeholder="Scheme name" style="flex:1 1 200px" aria-label="Scheme">
        <button id="alAdd">Add line</button>
      </div>
      <div class="row edit"><input id="rvNote" placeholder="Note for the history (optional)" style="flex:1 1 260px"><button id="rvDiscard" class="danger">Discard letter</button><button id="rvApply" class="pri">Apply ticked rates</button></div>
    </div>
  </section>

  <!-- AMCS -->
  <section id="v-amcs" hidden>
    <div class="tools admin"><button id="addAmc">Add AMC</button><button id="addUser">Add user</button></div>
    <div class="box" style="padding:0;overflow:auto"><table id="amcTab"></table></div>
  </section>

  <!-- HISTORY -->
  <section id="v-history" hidden>
    <div class="tools"><select id="hAmc"><option value="">All AMCs</option></select><select id="hCat"><option value="">All categories</option></select><span class="note" id="hNote"></span></div>
    <div class="box" style="padding:0;overflow:auto;max-height:72vh"><table id="hTab"></table></div>
  </section>

  <!-- ALERTS -->
  <section id="v-alerts" hidden>
    <div class="box" style="padding:0;overflow:auto"><table id="alTab"></table></div>
  </section>
</main>
</div>

<dialog id="dlg"><form method="dialog" id="dForm">
  <h2 id="dTitle"></h2><p class="note" id="dSub"></p>
  <div class="edit">
    <div class="grid2"><div class="f"><label for="dRate">Rate, % ex-GST</label><input id="dRate" inputmode="decimal" required></div>
    <div class="f"><label for="dFrom">Effective from</label><input type="date" id="dFrom" required></div></div>
    <div class="f"><label for="dScheme">Scheme name</label><input id="dScheme"></div>
    <div class="f"><label for="dNote">Reason (kept in history)</label><input id="dNote" placeholder="e.g. RM email 3-Dec, special rate"></div>
  </div>
  <h3>History</h3><div id="dHist" class="note"></div>
  <div class="row"><button value="cancel" formnovalidate>Close</button><button id="dEnd" type="button" class="danger edit">End this rate</button><button value="save" class="pri edit">Save</button></div>
</form></dialog>

<dialog id="dlgA"><form method="dialog" id="aForm">
  <h2 id="aTitle">AMC</h2>
  <div class="f" id="aCodeRow"><label for="aCode">Code (lower-case, hyphens)</label><input id="aCode" pattern="[a-z0-9][a-z0-9-]*"></div>
  <div class="f"><label for="aName">Name</label><input id="aName" required></div>
  <div class="grid2"><div class="f"><label for="aRm">Relationship manager</label><input id="aRm"></div><div class="f"><label for="aRmE">RM email</label><input id="aRmE" type="email"></div></div>
  <div class="f"><label for="aNotes">Notes</label><textarea id="aNotes" rows="2"></textarea></div>
  <div class="row"><button value="cancel" formnovalidate>Cancel</button><button value="save" class="pri">Save</button></div>
</form></dialog>

<dialog id="dlgU"><form method="dialog" id="uForm">
  <h2>Add user</h2>
  <div class="f"><label for="uName">Name</label><input id="uName" required></div>
  <div class="f"><label for="uEmail">Email</label><input id="uEmail" type="email"></div>
  <div class="f"><label for="uRole">Role</label><select id="uRole"><option>viewer</option><option selected>editor</option><option>admin</option></select></div>
  <p class="note" id="uKey"></p>
  <div class="row"><button value="cancel" formnovalidate>Close</button><button id="uCreate" type="button" class="pri">Create and show key</button></div>
</form></dialog>

<div id="toast" role="status"></div>

<script>
{
const $ = s => document.querySelector(s);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const pad = n => String(n).padStart(2, "0");
const today = () => { const d = new Date(); return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()); };
const MON = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
const ds = s => { if (!s) return ""; const [y, m, d] = String(s).slice(0, 10).split("-"); return +d + "-" + MON[+m - 1] + "-" + y.slice(2); };
const fmt = v => { if (v == null || v === "" || isNaN(v)) return ""; const s = (+v).toFixed(4).replace(/0+$/, ""); const [a, b = ""] = s.split("."); return a + "." + b.padEnd(2, "0"); };
let KEY = null, ME = null, M = null, CATS = [], AMCS = [], CUR = null, EDIT = null;
function toast(m) { const t = $("#toast"); t.textContent = m; t.classList.add("on"); clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.remove("on"), 4000); }

async function api(path, o = {}) {
  const headers = { "X-API-Key": KEY, ...(o.json ? { "Content-Type": "application/json" } : {}) };
  const r = await fetch("/api" + path, { method: o.method || (o.json || o.body ? "POST" : "GET"), headers, body: o.json ? JSON.stringify(o.json) : o.body });
  if (r.status === 401) { signOut(); throw new Error("Your key was not accepted"); }
  if (!r.ok) { let d = r.status + " " + r.statusText; try { const j = await r.json(); d = typeof j.detail === "string" ? j.detail : JSON.stringify(j.detail); } catch (e) {} throw new Error(d); }
  return (r.headers.get("content-type") || "").includes("json") ? r.json() : r;
}
async function download(resp, fallback) {
  const blob = await resp.blob(), cd = resp.headers.get("content-disposition") || "", m = cd.match(/filename="([^"]+)"/);
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = m ? m[1] : fallback; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}
const can = role => ME && { viewer: 0, editor: 1, admin: 2 }[ME.role] >= { viewer: 0, editor: 1, admin: 2 }[role];

/* ---------------- sign in ---------------- */
function signOut() { try { localStorage.removeItem("cms-key"); } catch (e) {} KEY = ME = null; $("#app").hidden = true; $("#login").hidden = false; }
$("#signout").onclick = signOut;
$("#loginForm").onsubmit = async e => { e.preventDefault(); KEY = $("#key").value.trim(); await start(true); };
async function start(fromForm) {
  try { ME = await api("/me"); } catch (e) { $("#loginErr").textContent = fromForm ? e.message : ""; $("#login").hidden = false; return; }
  if (fromForm && $("#remember").checked) { try { localStorage.setItem("cms-key", KEY); } catch (e) {} }
  $("#login").hidden = true; $("#app").hidden = false;
  $("#who").textContent = ME.name + " · " + ME.role;
  document.body.classList.toggle("ro", !can("editor"));
  document.querySelectorAll(".admin").forEach(x => x.hidden = !can("admin"));
  $("#asOf").value = today();
  CATS = await api("/categories");
  const co = CATS.map(c => `<option value="${esc(c.code)}">${esc(c.label)}</option>`).join("");
  $("#alCat").innerHTML = co; $("#hCat").innerHTML = `<option value="">All categories</option>` + co;
  await Promise.all([loadMatrix(), loadAlerts(), loadLetters()]);
  const h = location.hash.slice(1); if (["letters", "amcs", "history", "alerts"].includes(h)) show(h);
}

/* ---------------- tabs ---------------- */
function show(v) {
  document.querySelectorAll("#tabs button").forEach(b => b.setAttribute("aria-selected", b.dataset.v === v));
  ["matrix", "letters", "amcs", "history", "alerts"].forEach(x => $("#v-" + x).hidden = x !== v);
  history.replaceState(null, "", "#" + v);
  if (v === "history") loadHistory(); if (v === "amcs") renderAmcs(); if (v === "letters") loadLetters();
}
$("#tabs").onclick = e => { const b = e.target.closest("button"); if (b) show(b.dataset.v); };

/* ---------------- matrix ---------------- */
async function loadMatrix() {
  M = await api("/matrix?as_of=" + ($("#asOf").value || today()));
  AMCS = M.amcs;
  const o = AMCS.map(a => `<option value="${esc(a.code)}">${esc(a.name)}</option>`).join("");
  $("#upAmc").innerHTML = `<option value="">AMC: detect from letter</option>` + o;
  $("#manAmc").innerHTML = o; $("#rvAmc").innerHTML = `<option value="">Choose AMC…</option>` + o;
  const hv = $("#hAmc").value; $("#hAmc").innerHTML = `<option value="">All AMCs</option>` + o; $("#hAmc").value = hv;
  renderMatrix(); renderKpis();
}
function renderMatrix() {
  const q = $("#q").value.trim().toLowerCase(); let cols = AMCS, rows = M.categories;
  if (q) { const ca = AMCS.filter(a => a.name.toLowerCase().includes(q)), cr = rows.filter(c => c.label.toLowerCase().includes(q)); if (ca.length) cols = ca; else if (cr.length) rows = cr; }
  const hl = $("#hl").checked;
  let h = `<thead><tr><th class="cat">Category</th>` + cols.map(a => `<th class="${a.status === "current" ? "" : "exp"}">${esc(a.name)}<small>${a.period_to ? (a.status === "expired" ? "expired " : "to ") + ds(a.period_to) : "no letter"}</small></th>`).join("") + `</tr></thead><tbody>`;
  for (const c of rows) {
    const top = new Set(M.highest[c.code] || []);
    h += `<tr><th class="cat" scope="row">${esc(c.label)}</th>` + cols.map(a => { const r = M.cells[a.code]?.[c.code]; const cl = [];
      if (r && hl && top.has(a.code)) cl.push("hi"); if (r && r.method === "import") cl.push("legacy");
      return `<td class="${cl.join(" ")}" data-a="${esc(a.code)}" data-c="${esc(c.code)}" title="${esc(r ? (r.scheme_name || "") + " · since " + ds(r.valid_from) : "No rate")}">${r ? fmt(r.rate) : ""}</td>`; }).join("") + "</tr>";
  }
  $("#mx").innerHTML = h + "</tbody>";
}
function renderKpis() {
  const st = s => AMCS.filter(a => a.status === s).length, n = Object.values(M.cells).reduce((t, x) => t + Object.keys(x).length, 0);
  const k = [[AMCS.length, "AMCs"], [st("current") + st("expiring"), "Letters in force"], [st("expired"), "Letters expired", 1], [st("undated"), "AMCs with no letter", 1], [n, "Rates on " + ds(M.as_of)], [ALERTS.filter(a => a.kind === "draft_pending").length, "Letters awaiting review", 1]];
  $("#kpis").innerHTML = k.map(([v, l, a]) => `<div class="kpi${a && v ? " alert" : ""}"><b>${v}</b><span>${l}</span></div>`).join("");
}
["#q", "#hl"].forEach(s => $(s).addEventListener("input", renderMatrix));
$("#asOf").onchange = loadMatrix;
$("#mx").onclick = async e => {
  const td = e.target.closest("td[data-a]"); if (!td) return;
  const a = AMCS.find(x => x.code === td.dataset.a), c = M.categories.find(x => x.code === td.dataset.c), r = M.cells[a.code]?.[c.code];
  EDIT = { a: a.code, c: c.code };
  $("#dTitle").textContent = a.name + " · " + c.label;
  $("#dSub").textContent = r ? `${fmt(r.rate)}% since ${ds(r.valid_from)} (${r.method})` + (r.scheme_name ? " · " + r.scheme_name : "") : "No rate on " + ds(M.as_of);
  $("#dRate").value = r ? fmt(r.rate) : ""; $("#dScheme").value = r?.scheme_name || ""; $("#dNote").value = ""; $("#dFrom").value = today();
  $("#dEnd").hidden = !r; $("#dHist").textContent = "Loading…";
  $("#dlg").showModal();
  const h = await api(`/rates/history?amc=${a.code}&category=${c.code}&limit=12`);
  $("#dHist").innerHTML = h.length ? h.map(v => `${ds(v.valid_from)} → ${v.valid_to ? ds(v.valid_to) : "now"}: <b>${fmt(v.rate)}</b> (${esc(v.method)}${v.source_filename ? ", " + esc(v.source_filename) : ""}${v.created_by ? ", " + esc(v.created_by) : ""})${v.note ? " · " + esc(v.note) : ""}`).join("<br>") : "No history.";
};
$("#dlg").addEventListener("close", async () => {
  if ($("#dlg").returnValue !== "save" || !EDIT) return;
  try {
    const r = await api(`/rates/${EDIT.a}/${EDIT.c}`, { method: "PUT", json: { rate: $("#dRate").value.replace("%", ""), scheme_name: $("#dScheme").value || null, valid_from: $("#dFrom").value, note: $("#dNote").value || null } });
    toast(r.result === "unchanged" ? "No change" : "Saved"); await loadMatrix();
  } catch (e) { toast("Not saved: " + e.message); }
});
$("#dEnd").onclick = async () => {
  try { await api(`/rates/${EDIT.a}/${EDIT.c}?effective=${$("#dFrom").value}&note=${encodeURIComponent($("#dNote").value)}`, { method: "DELETE" }); $("#dlg").close(); toast("Rate ended"); await loadMatrix(); }
  catch (e) { toast(e.message); }
};
$("#expMatrix").onclick = async () => { try { await download(await api("/export/matrix.xlsx?as_of=" + $("#asOf").value), "matrix.xlsx"); } catch (e) { toast(e.message); } };
$("#tpl").onchange = async e => {
  const f = e.target.files[0]; if (!f) return; const fd = new FormData(); fd.append("template", f); fd.append("as_of", $("#asOf").value);
  try { const r = await api("/export/tracker", { body: fd }); toast(r.headers.get("X-Cells-Written") + " cells written"); await download(r, f.name); } catch (err) { toast(err.message); }
  e.target.value = "";
};

/* ---------------- letters ---------------- */
async function loadLetters() {
  const list = await api("/structures?limit=40");
  $("#stList").innerHTML = `<thead><tr><th>#</th><th>AMC</th><th>File</th><th>Period</th><th>Status</th></tr></thead><tbody>` +
    (list.map(s => `<tr data-s="${s.id}" style="cursor:pointer"><td>${s.id}</td><td>${esc(s.amc_name || s.detected_amc || "?")}</td><td>${esc(s.source_filename)}</td><td>${ds(s.period_from)}${s.period_to ? " – " + ds(s.period_to) : ""}</td><td><span class="pill ${s.status === "draft" ? "amb" : s.status === "failed" ? "red" : ""}">${esc(s.status)}</span></td></tr>`).join("") || `<tr><td colspan="5">No letters yet.</td></tr>`) + "</tbody>";
}
$("#stList").onclick = e => { const tr = e.target.closest("tr[data-s]"); if (tr) openReview(+tr.dataset.s); };
async function openReview(id) { try { CUR = await api("/structures/" + id); drawReview(); $("#review").hidden = false; $("#review").scrollIntoView({ behavior: "smooth" }); } catch (e) { toast(e.message); } }
function drawReview() {
  const s = CUR, draft = s.status === "draft";
  $("#rvTitle").textContent = `Letter ${s.id}: ${s.source_filename}`;
  $("#rvInfo").textContent = [s.status.toUpperCase(), s.detected_amc && "read as " + s.detected_amc, s.gst_basis, s.error].filter(Boolean).join(" · ");
  $("#rvAmc").value = s.amc || ""; $("#rvFrom").value = s.period_from || ""; $("#rvTo").value = s.period_to || ""; $("#rvEff").value = s.period_from || today();
  ["#rvAmc", "#rvFrom", "#rvTo", "#rvEff", "#rvApply", "#rvDiscard", "#alAdd"].forEach(x => $(x).disabled = !draft);
  const co = c => `<option value="">— pick —</option>` + CATS.map(k => `<option value="${k.code}" ${k.code === c ? "selected" : ""}>${esc(k.label)}</option>`).join("");
  $("#rvTab").innerHTML = `<thead><tr><th>Apply</th><th>Category</th><th>Scheme</th><th class="num">Now</th><th class="num">New %</th><th class="num">Change</th><th>Checks</th></tr></thead><tbody>` +
    (s.lines.map(l => { const d = l.change; return `<tr data-l="${l.id}">
      <td><input type="checkbox" class="ok" ${l.accepted ? "checked" : ""} ${draft ? "" : "disabled"} aria-label="Apply"></td>
      <td><select class="cat" ${draft ? "" : "disabled"}>${co(l.category)}</select></td>
      <td>${esc(l.scheme_name)}${l.note ? `<div class="note">${esc(l.note)}</div>` : ""}</td>
      <td class="num">${fmt(l.current_rate)}</td>
      <td class="num"><input class="rate" value="${fmt(l.rate)}" inputmode="decimal" style="width:6.5em;text-align:right" ${draft ? "" : "disabled"} aria-label="Rate"></td>
      <td class="num ${d > 0 ? "up" : d < 0 ? "dn" : ""}">${l.current_rate == null ? "new" : d == 0 ? "same" : (d > 0 ? "+" : "") + fmt(d)}</td>
      <td>${(l.warnings || []).map(w => `<div class="warn">${esc(w)}</div>`).join("") || (l.rate_basis !== "ex_gst" ? `<span class="note">${esc(l.rate_basis)}</span>` : "")}</td></tr>`; }).join("") || `<tr><td colspan="7">No lines yet. Add them below.</td></tr>`) + "</tbody>";
}
async function uploadFile(f) {
  if (!f) return; const fd = new FormData(); fd.append("file", f); if ($("#upAmc").value) fd.append("amc", $("#upAmc").value);
  $("#upStat").textContent = `Reading ${f.name}… this can take up to a minute.`;
  try { CUR = await api("/structures/upload", { body: fd }); $("#upStat").textContent = `${CUR.lines.length} rates read from ${f.name}. Review them below.`; drawReview(); $("#review").hidden = false; $("#review").scrollIntoView({ behavior: "smooth" }); loadLetters(); loadAlerts(); }
  catch (e) { $("#upStat").textContent = "Could not read the letter: " + e.message; }
  $("#upFile").value = "";
}
$("#upFile").onchange = e => uploadFile(e.target.files[0]);
const dz = $("#drop");
dz.ondragover = e => { e.preventDefault(); dz.classList.add("over"); }; dz.ondragleave = () => dz.classList.remove("over");
dz.ondrop = e => { e.preventDefault(); dz.classList.remove("over"); uploadFile(e.dataTransfer.files[0]); };
$("#manNew").onclick = async () => { try { CUR = await api("/structures/manual", { json: { amc: $("#manAmc").value, source: "manual entry " + today(), lines: [] } }); drawReview(); $("#review").hidden = false; loadLetters(); } catch (e) { toast(e.message); } };
$("#alAdd").onclick = async () => {
  try { CUR = await api(`/structures/${CUR.id}/lines`, { json: [{ category: $("#alCat").value, rate: $("#alRate").value, scheme_name: $("#alScheme").value }] }); $("#alRate").value = $("#alScheme").value = ""; drawReview(); }
  catch (e) { toast(e.message); }
};
$("#rvApply").onclick = async () => {
  const ids = [], edits = [];
  document.querySelectorAll("#rvTab tr[data-l]").forEach(tr => {
    const id = +tr.dataset.l, l = CUR.lines.find(x => x.id === id), cat = tr.querySelector(".cat").value, rate = tr.querySelector(".rate").value;
    if (tr.querySelector(".ok").checked) ids.push(id);
    const e = { id }; if (cat && cat !== l.category) e.category = cat; if (rate !== "" && +rate !== +l.rate) e.rate = rate;
    if (Object.keys(e).length > 1) edits.push(e);
  });
  if (!ids.length) { toast("Tick at least one rate to apply."); return; }
  try {
    const r = await api(`/structures/${CUR.id}/apply`, { json: { amc: $("#rvAmc").value || null, period_from: $("#rvFrom").value || null, period_to: $("#rvTo").value || null, effective_from: $("#rvEff").value || null, line_ids: ids, edits, note: $("#rvNote").value || null } });
    toast(`Applied ${r.applied} rates from ${ds(r.effective_from)}` + (r.unchanged ? `, ${r.unchanged} unchanged` : "") + (r.skipped.length ? `, ${r.skipped.length} skipped` : ""));
    await openReview(CUR.id); await Promise.all([loadMatrix(), loadAlerts(), loadLetters()]);
  } catch (e) { toast("Not applied: " + e.message); }
};
$("#rvDiscard").onclick = async () => { try { await api(`/structures/${CUR.id}/discard`, { method: "POST" }); $("#review").hidden = true; loadLetters(); loadAlerts(); toast("Letter discarded"); } catch (e) { toast(e.message); } };

/* ---------------- AMCs & users ---------------- */
let aEdit = null;
async function renderAmcs() {
  const list = await api("/amcs");
  $("#amcTab").innerHTML = `<thead><tr><th>AMC</th><th>RM</th><th>Letter valid</th><th>Status</th><th class="num">Rates</th><th>Source</th><th>Notes</th></tr></thead><tbody>` +
    list.map(a => `<tr data-a="${esc(a.code)}" style="cursor:${can("admin") ? "pointer" : "default"}"><td><b>${esc(a.name)}</b></td><td>${esc(a.rm_name)}</td><td>${a.period_from ? ds(a.period_from) + " – " + ds(a.period_to) : ""}</td>
    <td><span class="pill ${a.status === "current" ? "" : a.status === "expiring" ? "amb" : "red"}">${esc(a.status)}</span></td><td class="num">${a.live_rates}</td><td>${esc(a.source_filename)}</td><td>${esc(a.gst_basis || a.notes)}</td></tr>`).join("") + "</tbody>";
}
$("#amcTab").onclick = e => { const tr = e.target.closest("tr[data-a]"); if (!tr || !can("admin")) return; const a = AMCS.find(x => x.code === tr.dataset.a); openAmc(a); };
$("#addAmc").onclick = () => openAmc(null);
function openAmc(a) {
  aEdit = a; $("#aTitle").textContent = a ? "Edit " + a.name : "Add AMC"; $("#aCodeRow").hidden = !!a;
  $("#aCode").value = ""; $("#aName").value = a?.name || ""; $("#aRm").value = a?.rm_name || ""; $("#aRmE").value = ""; $("#aNotes").value = a?.notes || "";
  $("#dlgA").showModal();
}
$("#dlgA").addEventListener("close", async () => {
  if ($("#dlgA").returnValue !== "save") return;
  const body = { name: $("#aName").value, rm_name: $("#aRm").value || null, rm_email: $("#aRmE").value || null, notes: $("#aNotes").value || null };
  try {
    if (aEdit) await api("/amcs/" + aEdit.code, { method: "PATCH", json: body });
    else await api("/amcs", { json: { code: $("#aCode").value, ...body } });
    toast("Saved"); await loadMatrix(); renderAmcs();
  } catch (e) { toast(e.message); }
});
$("#addUser").onclick = () => { $("#uKey").textContent = ""; $("#uName").value = $("#uEmail").value = ""; $("#dlgU").showModal(); };
$("#uCreate").onclick = async () => {
  try { const r = await api("/users", { json: { name: $("#uName").value, email: $("#uEmail").value || null, role: $("#uRole").value } });
    $("#uKey").innerHTML = `Key for ${esc(r.name)} (${esc(r.role)}), shown once:<br><code style="user-select:all">${esc(r.api_key)}</code>`; }
  catch (e) { $("#uKey").textContent = e.message; }
};

/* ---------------- history & alerts ---------------- */
async function loadHistory() {
  const p = new URLSearchParams({ limit: 600 }); if ($("#hAmc").value) p.set("amc", $("#hAmc").value); if ($("#hCat").value) p.set("category", $("#hCat").value);
  const h = await api("/rates/history?" + p);
  $("#hNote").textContent = h.length + " versions";
  $("#hTab").innerHTML = `<thead><tr><th>Entered</th><th>AMC</th><th>Category</th><th class="num">Old</th><th class="num">New</th><th>Valid</th><th>How</th><th>Source / note</th><th>By</th></tr></thead><tbody>` +
    h.map(v => { const d = v.previous_rate == null ? null : v.rate - v.previous_rate;
      return `<tr><td>${ds(v.created_at)}</td><td>${esc(v.amc_name)}</td><td>${esc(v.category_label)}</td><td class="num">${fmt(v.previous_rate)}</td><td class="num ${d > 0 ? "up" : d < 0 ? "dn" : ""}">${fmt(v.rate)}</td>
      <td>${ds(v.valid_from)} → ${v.valid_to ? ds(v.valid_to) : "now"}</td><td>${esc(v.method)}</td><td>${esc([v.source_filename, v.note].filter(Boolean).join(" · "))}</td><td>${esc(v.created_by)}</td></tr>`; }).join("") + "</tbody>";
}
["#hAmc", "#hCat"].forEach(s => $(s).onchange = loadHistory);
let ALERTS = [];
async function loadAlerts() {
  ALERTS = await api("/alerts");
  $("#alTab").innerHTML = `<thead><tr><th>Priority</th><th>AMC</th><th>What</th></tr></thead><tbody>` +
    (ALERTS.map(a => `<tr><td><span class="pill ${a.severity === "high" ? "red" : a.severity === "medium" ? "amb" : ""}">${a.severity}</span></td><td>${esc(a.amc)}</td><td>${esc(a.message)}</td></tr>`).join("") || `<tr><td colspan="3">Nothing needs attention.</td></tr>`) + "</tbody>";
  if (M) renderKpis();
}

/* ---------------- boot ---------------- */
try { KEY = localStorage.getItem("cms-key"); } catch (e) {}
if (KEY) start(false); else $("#login").hidden = false;
}
</script>
</body>
</html>
'''


# ============================================================== command line
def init_db(seed: bool, admin: str | None, email: str | None, quiet: bool = False):
    say = (lambda *a: None) if quiet else print
    with connect() as c:
        c.execute("SELECT pg_advisory_lock(424242)")      # one initialiser at a time
        c.execute(SCHEMA_SQL)
        c.commit()
        say("Schema ready.")
        if seed:
            if q1(c, "SELECT 1 FROM amc LIMIT 1"):
                say("Seed skipped: AMCs already exist.")
            else:
                cat_ids = {}
                for i, k in enumerate(SEED["categories"]):
                    cat_ids[k["code"]] = q1(c, """INSERT INTO category (code, label, asset_class, hint, display_order, tracker_rows)
                                                 VALUES (%s,%s,%s,%s,%s,%s) RETURNING id""",
                                            k["code"], k["label"], k["asset_class"], k["hint"], i, k["tracker_rows"])["id"]
                n = 0
                for a in SEED["amcs"]:
                    aid = q1(c, """INSERT INTO amc (code, name, rm_name, display_order, tracker_col, notes)
                                   VALUES (%s,%s,%s,%s,%s,%s) RETURNING id""",
                             a["code"], a["name"], a["rm_name"], a["display_order"], a["tracker_col"], a["notes"])["id"]
                    sid, vf, method, note = None, LEGACY_FROM, "import", "Carried over from legacy Excel tracker; no letter on file"
                    if a.get("structure"):
                        s = a["structure"]
                        sid = q1(c, """INSERT INTO structure (amc_id, period_from, period_to, source_filename, file_sha256,
                                       gst_basis, status, applied_at) VALUES (%s,%s,%s,%s,%s,%s,'applied',now()) RETURNING id""",
                                 aid, s["period_from"], s["period_to"], s["source_filename"], "seed:" + s["source_filename"],
                                 s["gst_basis"])["id"]
                        vf, method, note = date.fromisoformat(s["period_from"]), "seed", None
                    for cat, rate, scheme in a["rates"]:
                        to = date(2026, 12, 31) if (a["code"], cat) == ("motilal-oswal", "arbitrage") else None
                        c.execute("""INSERT INTO commission_rate (amc_id, category_id, rate, scheme_name, valid_from, valid_to,
                                     method, structure_id, note) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
                                  (aid, cat_ids[cat], Decimal(str(rate)), scheme, vf, to, method, sid, note))
                        n += 1
                        if to:   # known future change in the Motilal letter
                            c.execute("""INSERT INTO commission_rate (amc_id, category_id, rate, scheme_name, valid_from, method,
                                         structure_id, note) VALUES (%s,%s,0.50,'Arbitrage Fund','2027-01-01','seed',%s,%s)""",
                                      (aid, cat_ids[cat], sid, "All arbitrage assets repriced to 50 bps + GST from 1-Jan-2027"))
                c.commit()
                say(f"Seeded {len(SEED['categories'])} categories, {len(SEED['amcs'])} AMCs and {n} rates (as of {SEED['as_of']}).")
        c.execute("SELECT pg_advisory_unlock(424242)")
        c.commit()
    if admin:
        add_user(admin, "admin", email)


def ensure_admin_key(key: str, name: str = "Admin"):
    """Register an admin whose key is supplied by the host's environment (idempotent)."""
    if len(key) < 16:
        raise RuntimeError("ADMIN_API_KEY must be at least 16 characters")
    with connect() as c:
        if not q1(c, "SELECT 1 FROM app_user WHERE api_key_hash = %s", hash_key(key)):
            c.execute("INSERT INTO app_user (name, role, api_key_hash) VALUES (%s, 'admin', %s)", (name, hash_key(key)))
            c.commit()


def add_user(name: str, role: str, email: str | None = None):
    key = "cms_" + secrets.token_urlsafe(32)
    with connect() as c:
        c.execute("INSERT INTO app_user (name, email, role, api_key_hash) VALUES (%s,%s,%s,%s)", (name, email, role, hash_key(key)))
        c.commit()
    print(f"\nUser '{name}' ({role}) created. API key, shown once:\n\n    {key}\n")


def main():
    p = argparse.ArgumentParser(description="AMC Commission Management System")
    sub = p.add_subparsers(dest="cmd", required=True)
    i = sub.add_parser("init", help="create tables; optionally load the 3-Dec-2026 data and an admin user")
    i.add_argument("--seed", action="store_true")
    i.add_argument("--admin", metavar="NAME")
    i.add_argument("--email")
    u = sub.add_parser("adduser", help="create a user and print their API key")
    u.add_argument("name")
    u.add_argument("--role", choices=["viewer", "editor", "admin"], default="viewer")
    u.add_argument("--email")
    s = sub.add_parser("serve", help="run the web app and API")
    s.add_argument("--host", default="127.0.0.1")
    s.add_argument("--port", type=int, default=int(os.environ.get("PORT", "8000")))
    a = p.parse_args()
    if a.cmd == "init":
        init_db(a.seed, a.admin, a.email)
    elif a.cmd == "adduser":
        add_user(a.name, a.role, a.email)
    else:
        import uvicorn
        uvicorn.run(app, host=a.host, port=a.port)


if __name__ == "__main__":
    main()
