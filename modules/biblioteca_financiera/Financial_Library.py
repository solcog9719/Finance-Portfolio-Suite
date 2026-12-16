# -*- coding: utf-8 -*-
"""
FINANCIAL LIBRARY PRO
Aplicacion Tkinter para consultar estados financieros de:
1) 7 Magnificas
2) Marketplaces
3) Retail

Lectura exclusivamente (no modifica Google Sheets ni Drive ni abre Excel).
Descarga los datos en lote una sola vez y los conserva en memoria + cache local
(financial_cache.json) para consultarlos sin reconexiones hasta que decidas
pulsar 'Sincronizar Datos'.
"""

import html
import io
import json
import math
import os
from pathlib import Path
import queue
import re
import ssl
import sys
import tempfile
import threading
import tkinter as tk
import unicodedata
import urllib.request
from datetime import datetime, timedelta
from tkinter import filedialog, messagebox, ttk
import webbrowser

try:
    import requests
except ImportError:
    requests = None

try:
    import certifi
except ImportError:
    certifi = None

try:
    import gspread
    from google.auth.transport.requests import Request as GoogleAuthRequest
    from google.oauth2.service_account import Credentials
except ImportError:
    gspread = None
    GoogleAuthRequest = None
    Credentials = None

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
except ImportError:
    Workbook = None
    load_workbook = None

try:
    import numpy as np
except ImportError:
    np = None

try:
    import matplotlib

    matplotlib.use("TkAgg")
    matplotlib.rcParams["font.sans-serif"] = ["Microsoft YaHei", "Yu Gothic", "Segoe UI", "DejaVu Sans"]
    matplotlib.rcParams["axes.unicode_minus"] = False
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    from matplotlib.figure import Figure
except ImportError:
    Figure = None
    FigureCanvasTkAgg = None


APP_TITLE = "Financial Library Pro"
BASE_DIR = Path(__file__).resolve().parent
CACHE_PATH = BASE_DIR / "financial_cache.json"
PRICES_CACHE_PATH = BASE_DIR / "precios_investing_5y.json"
CA_BUNDLE_PATH = BASE_DIR / ".ca_bundle_fl.pem"
PREFS_PATH_FL = BASE_DIR / ".fl_ui_prefs.json"

UI_LANGUAGES = {
    "Español": "es",
    "English": "en",
    "Português": "pt",
    "Français": "fr",
    "Deutsch": "de",
    "Italiano": "it",
    "日本語": "ja",
    "简体中文": "zh",
}

GROUPS_I18N = {
    "es": {"7 Magníficas": "7 Magníficas", "Marketplaces": "Marketplaces", "Retail": "Retail", "Todas": "Todas"},
    "en": {"7 Magníficas": "Magnificent 7", "Marketplaces": "Marketplaces", "Retail": "Retail", "Todas": "All"},
    "pt": {"7 Magníficas": "7 Magníficas", "Marketplaces": "Marketplaces", "Retail": "Varejo", "Todas": "Todas"},
    "fr": {"7 Magníficas": "7 Magnifiques", "Marketplaces": "Marketplaces", "Retail": "Retail / Détail", "Todas": "Toutes"},
    "de": {"7 Magníficas": "Glorreiche 7", "Marketplaces": "Marktplätze", "Retail": "Einzelhandel", "Todas": "Alle"},
    "it": {"7 Magníficas": "Magnifiche 7", "Marketplaces": "Marketplace", "Retail": "Retail", "Todas": "Tutte"},
    "ja": {"7 Magníficas": "マグニフィセント7", "Marketplaces": "マーケットプレイス", "Retail": "小売・生活必需品", "Todas": "すべて"},
    "zh": {"7 Magníficas": "美股七巨头", "Marketplaces": "电商平台", "Retail": "零售消费", "Todas": "全部"},
}

STRINGS_FL = {
    "es": {
        "win_title": "Financial Library Pro",
        "subtitle": "7 Magníficas + Marketplaces + Retail · Cache local en memoria y disco (solo lectura)",
        "lbl_lang": "Idioma UI:",
        "cache_badge": "● Cache local: {n} empresas ({s})",
        "no_cache": "Sin cache local",
        "btn_refresh_co": "Refrescar Empresas",
        "btn_sync_all": "Sincronizar Todo",
        "lbl_group": "Grupo:", "lbl_company": "Empresa:", "lbl_period": "Periodo:",
        "all_periods": "Todos", "all_5y": "Todos (5A)",
        "views_main": ["Datos financieros", "Horizontal", "Vertical", "Ratios"],
        "btn_print": "Imprimir", "btn_export_xlsx": "Exportar XLSX", "btn_copy": "Copiar tabla",
        "tabs": ["Biblioteca", "OUTPUTS FINANCIEROS", "ANALISIS SECTORIAL", "SERIES DE TIEMPO", "PRECIOS 5A (INVESTING)", "EDA Y BETA (ESTADISTICA)"],
        "prev_page": "◀ Anterior", "next_page": "Siguiente ▶",
        "page_lbl": "Página {a} / {b} · {sec}",
        "btn_co_hide": "Empresas ▲", "btn_co_show": "Empresas ▼",
        "series_co_lbl": "Empresas en el gráfico:", "series_vis": "Empresas visibles: {n}",
        "btn_all": "Todas", "btn_none": "Ninguna", "btn_only_cur": "Solo actual",
        "add_other": "Agregar de otro sector:", "btn_add": "+ Agregar",
        "btn_px_all": "Actualizar Todos (5A Investing)", "btn_px_miss": "Descargar Faltantes", "btn_px_exp": "Exportar Precios XLSX",
        "px_cols": ["Fecha Semana", "Cierre", "Apertura", "Máximo", "Mínimo", "Volumen", "Var. %"],
        "px_close": "Cierre Semanal", "px_title": "{d} ({s}) — Precio Semanal 5 Años (Investing.com)",
        "px_kpi": "{d} ({ex}:{s})  ·  Cierre: {c}  ·  Retorno 5A: {r}  ·  Rango 5A: {mn} - {mx}  ·  {n} semanas (Act. {u})",
        "px_no_data": "Sin precios semanales en cache para {s}",
        "eda_period": "Período EDA:", "eda_bench": "Benchmark (β):", "eda_group": "Ranking Grupo:",
        "eda_viz": "Visualización:", "btn_sync_bench": "Sync Benchmark", "btn_exp_eda": "Exportar EDA XLSX",
        "eda_views": ["Resumen Empresa", "Beta y Riesgo-Retorno", "CAPM / SML Damodaran", "Boxplot Anual", "Matriz Correlación"],
        "damo_lbl": "Damodaran CAPM:", "btn_apply_rf": "Aplicar Rf/Rm", "btn_sync_nyu": "Sync Damodaran (NYU)",
        "presets": ["Hist. Geom. (1928-2025)", "Hist. Aritm. (1928-2025)", "Actual Ene-2026 (Implícito)", "Personalizado"],
        "kpi_beta": "BETA (β)", "kpi_ke": "CAPM (Ke)", "kpi_aj": "ALPHA JENSEN", "kpi_r2": "R² / CORR.",
        "kpi_cum": "RETORNO ACUM.", "kpi_cagr": "CAGR ANUAL", "kpi_vol": "VOLATILIDAD AN.",
        "kpi_sh_var": "SHARPE (Rf) / VaR95", "kpi_dd_sk": "MAX DD / SKEW",
        "sub_ann": "EDA Anual y Completo (Empresa Activa)",
        "sub_all": "Beta y Estadística · Todas las Empresas (Doble clic para ver)",
        "ann_headers": ["Período", "Sem.", "P. Ini", "P. Fin", "Ret. Acum.", "CAGR", "Media Sem.", "Mediana", "Vol. Anual", "Min / Max Sem.", "Skew", "Curtosis", "VaR 95%", "Max DD", "Sharpe(Rf)", "Beta (β)", "CAPM Ke", "Alpha Jen.", "Treynor", "R²"],
        "all_headers": ["Ticker", "Empresa", "Sector", "Sem.", "Ret. Acum.", "CAGR", "Vol. Anual", "Sharpe(Rf)", "Max DD", "VaR 95%", "Skew", "Curtosis", "Beta (β)", "CAPM Ke", "Alpha Jen.", "Treynor", "R²", "Corr."],
        "full_5y": "COMPLETO (5A)", "concept": "Concepto", "hist_mean": "Media histórica", "sect_mean": "Media sectorial",
        "out_cols": ["Análisis", "Concepto", "Media"], "ready": "Listo.",
        "ch_hist": "{s} ({y}) · Distribución Retornos Sem. (Skew {sk:+.2f}, Kurt {ku:+.2f})",
        "ch_reg": "Regresión de Mercado ({b})", "ch_cumdd": "{s} · Crecimiento Acumulado vs Drawdown",
        "ch_yr_rv": "{s} · Retorno y Volatilidad por Año",
        "ch_rank_b": "Ranking Beta (β) vs {b} · {g} ({y})", "ch_risk_ret": "Mapa Riesgo vs Retorno · {g} ({y})",
        "ch_sml": "Security Market Line (SML) · {g} ({y})", "ch_aj": "Alpha de Jensen (CAGR - CAPM Ke) · {y}",
        "ch_box1": "{s} · Distribución Semanal por Año (Boxplot)", "ch_box2": "Top 12 Sharpe · Dispersión Semanal ({y})",
        "ch_corr": "Matriz de Correlación de Retornos Semanales ({y})", "corr_lbl": "Correlación Pearson",
        "na": "N/D", "base_pfx": "Base: {b}", "var_sfx": " · var.", "out_sub": "Promedios por empresa",
        "m_horiz": "Media horizontal", "m_vert": "Media vertical ({b})", "m_ratio": "Media ratio",
        "no_comp": "Sin empresas en cache", "sync_ser": "Sincroniza para ver series de tiempo",
        "pick_ser": "Selecciona al menos una empresa arriba para graficar",
        "ser_act": "{n} activas (clic para agregar/quitar)",
        "sec_acc": "CUENTAS CONTABLES", "sec_rat": "RATIOS FINANCIEROS", "sec_seg": "SEGMENTACIÓN: cuentas contables base",
    },
    "en": {
        "win_title": "Financial Library Pro",
        "subtitle": "Magnificent 7 + Marketplaces + Retail · In-memory & disk cache (read-only)",
        "lbl_lang": "UI Language:",
        "cache_badge": "● Local cache: {n} companies ({s})",
        "no_cache": "No local cache",
        "btn_refresh_co": "Refresh Companies",
        "btn_sync_all": "Sync All",
        "lbl_group": "Group:", "lbl_company": "Company:", "lbl_period": "Period:",
        "all_periods": "All", "all_5y": "All (5Y)",
        "views_main": ["Financial Data", "Horizontal", "Vertical", "Ratios"],
        "btn_print": "Print", "btn_export_xlsx": "Export XLSX", "btn_copy": "Copy Table",
        "tabs": ["Library", "FINANCIAL OUTPUTS", "SECTOR ANALYSIS", "TIME SERIES", "5Y PRICES (INVESTING)", "EDA & BETA (STATS)"],
        "prev_page": "◀ Previous", "next_page": "Next ▶",
        "page_lbl": "Page {a} / {b} · {sec}",
        "btn_co_hide": "Companies ▲", "btn_co_show": "Companies ▼",
        "series_co_lbl": "Companies on chart:", "series_vis": "Visible companies: {n}",
        "btn_all": "All", "btn_none": "None", "btn_only_cur": "Current only",
        "add_other": "Add from another sector:", "btn_add": "+ Add",
        "btn_px_all": "Update All (5Y Investing)", "btn_px_miss": "Download Missing", "btn_px_exp": "Export Prices XLSX",
        "px_cols": ["Week Date", "Close", "Open", "High", "Low", "Volume", "Chg %"],
        "px_close": "Weekly Close", "px_title": "{d} ({s}) — 5-Year Weekly Price (Investing.com)",
        "px_kpi": "{d} ({ex}:{s})  ·  Close: {c}  ·  5Y Return: {r}  ·  5Y Range: {mn} - {mx}  ·  {n} weeks (Upd. {u})",
        "px_no_data": "No cached weekly prices for {s}",
        "eda_period": "EDA Period:", "eda_bench": "Benchmark (β):", "eda_group": "Ranking Group:",
        "eda_viz": "Chart View:", "btn_sync_bench": "Sync Benchmark", "btn_exp_eda": "Export EDA XLSX",
        "eda_views": ["Company Summary", "Beta & Risk-Return", "CAPM / SML Damodaran", "Annual Boxplot", "Correlation Matrix"],
        "damo_lbl": "Damodaran CAPM:", "btn_apply_rf": "Apply Rf/Rm", "btn_sync_nyu": "Sync Damodaran (NYU)",
        "presets": ["Hist. Geom. (1928-2025)", "Hist. Arith. (1928-2025)", "Current Jan-2026 (Implied)", "Custom"],
        "kpi_beta": "BETA (β)", "kpi_ke": "CAPM (Ke)", "kpi_aj": "JENSEN ALPHA", "kpi_r2": "R² / CORR.",
        "kpi_cum": "CUM. RETURN", "kpi_cagr": "ANNUAL CAGR", "kpi_vol": "ANNUAL VOL.",
        "kpi_sh_var": "SHARPE (Rf) / VaR95", "kpi_dd_sk": "MAX DD / SKEW",
        "sub_ann": "Annual & Full-Period EDA (Active Company)",
        "sub_all": "Beta & Statistics · All Companies (Double-click to view)",
        "ann_headers": ["Period", "Wks", "P. Start", "P. End", "Cum. Ret.", "CAGR", "Mean Wk", "Median", "Ann. Vol.", "Min / Max Wk", "Skew", "Kurtosis", "VaR 95%", "Max DD", "Sharpe(Rf)", "Beta (β)", "CAPM Ke", "Jensen α", "Treynor", "R²"],
        "all_headers": ["Ticker", "Company", "Sector", "Wks", "Cum. Ret.", "CAGR", "Ann. Vol.", "Sharpe(Rf)", "Max DD", "VaR 95%", "Skew", "Kurtosis", "Beta (β)", "CAPM Ke", "Jensen α", "Treynor", "R²", "Corr."],
        "full_5y": "FULL (5Y)", "concept": "Concept", "hist_mean": "Historical Mean", "sect_mean": "Sector Average",
        "out_cols": ["Analysis", "Concept", "Mean"], "ready": "Ready.",
        "ch_hist": "{s} ({y}) · Weekly Return Distribution (Skew {sk:+.2f}, Kurt {ku:+.2f})",
        "ch_reg": "Market Regression ({b})", "ch_cumdd": "{s} · Cumulative Growth vs Drawdown",
        "ch_yr_rv": "{s} · Annual Return vs Volatility",
        "ch_rank_b": "Beta (β) Ranking vs {b} · {g} ({y})", "ch_risk_ret": "Risk vs Return Map · {g} ({y})",
        "ch_sml": "Security Market Line (SML) · {g} ({y})", "ch_aj": "Jensen Alpha (CAGR - CAPM Ke) · {y}",
        "ch_box1": "{s} · Weekly Distribution by Year (Boxplot)", "ch_box2": "Top 12 Sharpe · Weekly Dispersion ({y})",
        "ch_corr": "Weekly Return Correlation Matrix ({y})", "corr_lbl": "Pearson Correlation",
        "na": "N/A", "base_pfx": "Base: {b}", "var_sfx": " · YoY", "out_sub": "Company Averages",
        "m_horiz": "Horizontal Mean", "m_vert": "Vertical Mean ({b})", "m_ratio": "Ratio Mean",
        "no_comp": "No cached companies", "sync_ser": "Sync data to view time series",
        "pick_ser": "Select at least one company above to plot",
        "ser_act": "{n} active (click to toggle)",
        "sec_acc": "FINANCIAL ACCOUNTS", "sec_rat": "FINANCIAL RATIOS", "sec_seg": "SEGMENTATION: base accounts",
    },
    "pt": {
        "win_title": "Financial Library Pro",
        "subtitle": "7 Magníficas + Marketplaces + Varejo · Cache local em memória e disco (somente leitura)",
        "lbl_lang": "Idioma UI:", "cache_badge": "● Cache local: {n} empresas ({s})", "no_cache": "Sem cache local",
        "btn_refresh_co": "Atualizar Empresas", "btn_sync_all": "Sincronizar Tudo",
        "lbl_group": "Grupo:", "lbl_company": "Empresa:", "lbl_period": "Período:",
        "all_periods": "Todos", "all_5y": "Todos (5A)",
        "views_main": ["Dados Financeiros", "Horizontal", "Vertical", "Indicadores"],
        "btn_print": "Imprimir", "btn_export_xlsx": "Exportar XLSX", "btn_copy": "Copiar tabela",
        "tabs": ["Biblioteca", "OUTPUTS FINANCEIROS", "ANÁLISE SETORIAL", "SÉRIES TEMPORAIS", "PREÇOS 5A (INVESTING)", "EDA E BETA (ESTATÍSTICA)"],
        "prev_page": "◀ Anterior", "next_page": "Próxima ▶", "page_lbl": "Página {a} / {b} · {sec}",
        "btn_co_hide": "Empresas ▲", "btn_co_show": "Empresas ▼",
        "series_co_lbl": "Empresas no gráfico:", "series_vis": "Empresas visíveis: {n}",
        "btn_all": "Todas", "btn_none": "Nenhuma", "btn_only_cur": "Só atual",
        "add_other": "Adicionar de outro setor:", "btn_add": "+ Adicionar",
        "btn_px_all": "Atualizar Todos (5A Investing)", "btn_px_miss": "Baixar Faltantes", "btn_px_exp": "Exportar Preços XLSX",
        "px_cols": ["Data Semana", "Fechamento", "Abertura", "Máxima", "Mínima", "Volume", "Var. %"],
        "px_close": "Fechamento Semanal", "px_title": "{d} ({s}) — Preço Semanal 5 Anos (Investing.com)",
        "px_kpi": "{d} ({ex}:{s})  ·  Fech.: {c}  ·  Retorno 5A: {r}  ·  Faixa 5A: {mn} - {mx}  ·  {n} sem. ({u})",
        "px_no_data": "Sem preços semanais em cache para {s}",
        "eda_period": "Período EDA:", "eda_bench": "Benchmark (β):", "eda_group": "Grupo Ranking:",
        "eda_viz": "Visualização:", "btn_sync_bench": "Sync Benchmark", "btn_exp_eda": "Exportar EDA XLSX",
        "eda_views": ["Resumo Empresa", "Beta e Risco-Retorno", "CAPM / SML Damodaran", "Boxplot Anual", "Matriz Correlação"],
        "damo_lbl": "Damodaran CAPM:", "btn_apply_rf": "Aplicar Rf/Rm", "btn_sync_nyu": "Sync Damodaran (NYU)",
        "presets": ["Hist. Geom. (1928-2025)", "Hist. Aritm. (1928-2025)", "Atual Jan-2026 (Implícito)", "Personalizado"],
        "kpi_beta": "BETA (β)", "kpi_ke": "CAPM (Ke)", "kpi_aj": "ALPHA JENSEN", "kpi_r2": "R² / CORR.",
        "kpi_cum": "RETORNO ACUM.", "kpi_cagr": "CAGR ANUAL", "kpi_vol": "VOLATILIDADE AN.",
        "kpi_sh_var": "SHARPE (Rf) / VaR95", "kpi_dd_sk": "MAX DD / SKEW",
        "sub_ann": "EDA Anual e Completo (Empresa Ativa)", "sub_all": "Beta e Estatística · Todas as Empresas (Duplo clique)",
        "ann_headers": ["Período", "Sem.", "P. Ini", "P. Fim", "Ret. Acum.", "CAGR", "Média Sem.", "Mediana", "Vol. Anual", "Mín / Máx Sem.", "Skew", "Curtose", "VaR 95%", "Max DD", "Sharpe(Rf)", "Beta (β)", "CAPM Ke", "Alpha Jen.", "Treynor", "R²"],
        "all_headers": ["Ticker", "Empresa", "Setor", "Sem.", "Ret. Acum.", "CAGR", "Vol. Anual", "Sharpe(Rf)", "Max DD", "VaR 95%", "Skew", "Curtose", "Beta (β)", "CAPM Ke", "Alpha Jen.", "Treynor", "R²", "Corr."],
        "full_5y": "COMPLETO (5A)", "concept": "Conceito", "hist_mean": "Média histórica", "sect_mean": "Média setorial",
        "out_cols": ["Análise", "Conceito", "Média"], "ready": "Pronto.",
        "ch_hist": "{s} ({y}) · Distribuição Retornos Sem. (Skew {sk:+.2f}, Kurt {ku:+.2f})",
        "ch_reg": "Regressão de Mercado ({b})", "ch_cumdd": "{s} · Retorno Acumulado vs Drawdown",
        "ch_yr_rv": "{s} · Retorno vs Volatilidade Anual",
        "ch_rank_b": "Ranking Beta (β) vs {b} · {g} ({y})", "ch_risk_ret": "Mapa Risco vs Retorno · {g} ({y})",
        "ch_sml": "Security Market Line (SML) · {g} ({y})", "ch_aj": "Alpha de Jensen (CAGR - CAPM Ke) · {y}",
        "ch_box1": "{s} · Distribuição Semanal por Ano (Boxplot)", "ch_box2": "Top 12 Sharpe · Dispersão Semanal ({y})",
        "ch_corr": "Matriz de Correlação de Retornos Semanais ({y})", "corr_lbl": "Correlação Pearson",
        "na": "N/D", "base_pfx": "Base: {b}", "var_sfx": " · var.", "out_sub": "Médias por empresa",
        "m_horiz": "Média horizontal", "m_vert": "Média vertical ({b})", "m_ratio": "Média indicador",
        "no_comp": "Sem empresas em cache", "sync_ser": "Sincronize para ver séries",
        "pick_ser": "Selecione ao menos uma empresa acima",
        "ser_act": "{n} ativas (clique para alternar)",
        "sec_acc": "CONTAS CONTÁBEIS", "sec_rat": "INDICADORES FINANCEIROS", "sec_seg": "SEGMENTAÇÃO: contas base",
    },
    "fr": {
        "win_title": "Financial Library Pro",
        "subtitle": "7 Magnifiques + Marketplaces + Retail · Cache local mémoire et disque (lecture seule)",
        "lbl_lang": "Langue UI :", "cache_badge": "● Cache local : {n} sociétés ({s})", "no_cache": "Pas de cache",
        "btn_refresh_co": "Actualiser Sociétés", "btn_sync_all": "Tout Synchroniser",
        "lbl_group": "Groupe :", "lbl_company": "Société :", "lbl_period": "Période :",
        "all_periods": "Tous", "all_5y": "Tous (5A)",
        "views_main": ["Données Fin.", "Horizontal", "Vertical", "Ratios"],
        "btn_print": "Imprimer", "btn_export_xlsx": "Exporter XLSX", "btn_copy": "Copier table",
        "tabs": ["Bibliothèque", "OUTPUTS FINANCIERS", "ANALYSE SECTORIELLE", "SÉRIES TEMPORELLES", "PRIX 5A (INVESTING)", "EDA & BÊTA (STATS)"],
        "prev_page": "◀ Précédent", "next_page": "Suivant ▶", "page_lbl": "Page {a} / {b} · {sec}",
        "btn_co_hide": "Sociétés ▲", "btn_co_show": "Sociétés ▼",
        "series_co_lbl": "Sociétés affichées :", "series_vis": "Visibles : {n}",
        "btn_all": "Toutes", "btn_none": "Aucune", "btn_only_cur": "Actuelle",
        "add_other": "Ajouter autre secteur :", "btn_add": "+ Ajouter",
        "btn_px_all": "Tout MàJ (5A Investing)", "btn_px_miss": "Télécharger Manquants", "btn_px_exp": "Exporter Prix XLSX",
        "px_cols": ["Date Sem.", "Clôture", "Ouvert.", "Plus Haut", "Plus Bas", "Volume", "Var. %"],
        "px_close": "Clôture Hebdo", "px_title": "{d} ({s}) — Prix Hebdo 5 Ans (Investing.com)",
        "px_kpi": "{d} ({ex}:{s})  ·  Clôture : {c}  ·  Rend. 5A : {r}  ·  Plage : {mn} - {mx}  ·  {n} sem. ({u})",
        "px_no_data": "Aucun prix hebdo en cache pour {s}",
        "eda_period": "Période EDA :", "eda_bench": "Indice (β) :", "eda_group": "Groupe :",
        "eda_viz": "Vue :", "btn_sync_bench": "Sync Indice", "btn_exp_eda": "Exporter EDA XLSX",
        "eda_views": ["Synthèse Société", "Bêta & Risque-Rend.", "MEDAF / SML Damodaran", "Boxplot Annuel", "Matrice Corrélation"],
        "damo_lbl": "MEDAF Damodaran :", "btn_apply_rf": "Appliquer Rf/Rm", "btn_sync_nyu": "Sync Damodaran (NYU)",
        "presets": ["Hist. Géom. (1928-2025)", "Hist. Arithm. (1928-2025)", "Actuel Jan-2026 (Implicite)", "Personnalisé"],
        "kpi_beta": "BÊTA (β)", "kpi_ke": "MEDAF (Ke)", "kpi_aj": "ALPHA JENSEN", "kpi_r2": "R² / CORR.",
        "kpi_cum": "REND. CUMULÉ", "kpi_cagr": "CAGR ANNUEL", "kpi_vol": "VOLATILITÉ AN.",
        "kpi_sh_var": "SHARPE (Rf) / VaR95", "kpi_dd_sk": "MAX DD / SKEW",
        "sub_ann": "EDA Annuel et Complet (Société Active)", "sub_all": "Bêta & Statistiques · Toutes Sociétés (Double clic)",
        "ann_headers": ["Période", "Sem.", "P. Déb", "P. Fin", "Rend. Cum.", "CAGR", "Moy. Heb.", "Médiane", "Vol. An.", "Min / Max Heb.", "Skew", "Kurtosis", "VaR 95%", "Max DD", "Sharpe(Rf)", "Bêta (β)", "Ke", "Alpha Jen.", "Treynor", "R²"],
        "all_headers": ["Ticker", "Société", "Secteur", "Sem.", "Rend. Cum.", "CAGR", "Vol. An.", "Sharpe(Rf)", "Max DD", "VaR 95%", "Skew", "Kurtosis", "Bêta (β)", "Ke", "Alpha Jen.", "Treynor", "R²", "Corr."],
        "full_5y": "COMPLET (5A)", "concept": "Concept", "hist_mean": "Moyenne hist.", "sect_mean": "Moyenne secteur",
        "out_cols": ["Analyse", "Concept", "Moyenne"], "ready": "Prêt.",
        "ch_hist": "{s} ({y}) · Distribution Hebdo (Skew {sk:+.2f}, Kurt {ku:+.2f})",
        "ch_reg": "Régression Marché ({b})", "ch_cumdd": "{s} · Rendement Cumulé vs Drawdown",
        "ch_yr_rv": "{s} · Rendement vs Volatilité par An",
        "ch_rank_b": "Classement Bêta (β) vs {b} · {g} ({y})", "ch_risk_ret": "Risque vs Rendement · {g} ({y})",
        "ch_sml": "Droite de Marché SML · {g} ({y})", "ch_aj": "Alpha de Jensen (CAGR - Ke) · {y}",
        "ch_box1": "{s} · Distribution Hebdo par An (Boxplot)", "ch_box2": "Top 12 Sharpe · Dispersion ({y})",
        "ch_corr": "Matrice de Corrélation Hebdomadaire ({y})", "corr_lbl": "Corrélation Pearson",
        "na": "N/D", "base_pfx": "Base : {b}", "var_sfx": " · var.", "out_sub": "Moyennes par société",
        "m_horiz": "Moyenne horizontale", "m_vert": "Moyenne verticale ({b})", "m_ratio": "Moyenne ratio",
        "no_comp": "Aucune société en cache", "sync_ser": "Synchronisez pour voir les séries",
        "pick_ser": "Sélectionnez au moins une société ci-dessus",
        "ser_act": "{n} actives (cliquer pour basculer)",
        "sec_acc": "COMPTES FINANCIERS", "sec_rat": "RATIOS FINANCIERS", "sec_seg": "SEGMENTATION : comptes de base",
    },
    "de": {
        "win_title": "Financial Library Pro",
        "subtitle": "Glorreiche 7 + Marktplätze + Einzelhandel · Lokaler Speicher- & Disk-Cache",
        "lbl_lang": "Sprache:", "cache_badge": "● Lokaler Cache: {n} Unternehmen ({s})", "no_cache": "Kein lokaler Cache",
        "btn_refresh_co": "Unternehmen Aktual.", "btn_sync_all": "Alles Synchronisieren",
        "lbl_group": "Gruppe:", "lbl_company": "Firma:", "lbl_period": "Zeitraum:",
        "all_periods": "Alle", "all_5y": "Alle (5J)",
        "views_main": ["Finanzdaten", "Horizontal", "Vertikal", "Kennzahlen"],
        "btn_print": "Drucken", "btn_export_xlsx": "XLSX Export", "btn_copy": "Tabelle kopieren",
        "tabs": ["Bibliothek", "FINANZ-OUTPUTS", "SEKTORANALYSE", "ZEITREIHEN", "5J PREISE (INVESTING)", "EDA & BETA (STATISTIK)"],
        "prev_page": "◀ Zurück", "next_page": "Weiter ▶", "page_lbl": "Seite {a} / {b} · {sec}",
        "btn_co_hide": "Firmen ▲", "btn_co_show": "Firmen ▼",
        "series_co_lbl": "Firmen im Diagramm:", "series_vis": "Sichtbar: {n}",
        "btn_all": "Alle", "btn_none": "Keine", "btn_only_cur": "Nur aktuell",
        "add_other": "Anderer Sektor:", "btn_add": "+ Hinzufügen",
        "btn_px_all": "Alle Aktual. (5J Investing)", "btn_px_miss": "Fehlende laden", "btn_px_exp": "Preise XLSX Export",
        "px_cols": ["Wochendatum", "Schluss", "Eröffnung", "Hoch", "Tief", "Volumen", "Änd. %"],
        "px_close": "Wochenschluss", "px_title": "{d} ({s}) — 5-Jahres-Wochenkurs (Investing.com)",
        "px_kpi": "{d} ({ex}:{s})  ·  Schluss: {c}  ·  5J Rendite: {r}  ·  Spanne: {mn} - {mx}  ·  {n} Wo. ({u})",
        "px_no_data": "Keine Wochenkurse im Cache für {s}",
        "eda_period": "EDA Zeitraum:", "eda_bench": "Benchmark (β):", "eda_group": "Ranking Gruppe:",
        "eda_viz": "Ansicht:", "btn_sync_bench": "Sync Benchmark", "btn_exp_eda": "EDA XLSX Export",
        "eda_views": ["Firmen-Übersicht", "Beta & Risiko-Rendite", "CAPM / SML Damodaran", "Jahres-Boxplot", "Korrelationsmatrix"],
        "damo_lbl": "Damodaran CAPM:", "btn_apply_rf": "Rf/Rm anwenden", "btn_sync_nyu": "Sync Damodaran (NYU)",
        "presets": ["Hist. Geom. (1928-2025)", "Hist. Arith. (1928-2025)", "Aktuell Jan-2026 (Impl.)", "Benutzerdefiniert"],
        "kpi_beta": "BETA (β)", "kpi_ke": "CAPM (Ke)", "kpi_aj": "JENSEN ALPHA", "kpi_r2": "R² / KORR.",
        "kpi_cum": "KUM. RENDITE", "kpi_cagr": "JAHRES-CAGR", "kpi_vol": "JAHRES-VOLA",
        "kpi_sh_var": "SHARPE (Rf) / VaR95", "kpi_dd_sk": "MAX DD / SKEW",
        "sub_ann": "Jährliche & Gesamt-EDA (Aktive Firma)", "sub_all": "Beta & Statistik · Alle Firmen (Doppelklick)",
        "ann_headers": ["Zeitraum", "Wo.", "Start", "Ende", "Kum. Rend.", "CAGR", "Ø Wo.", "Median", "J.-Vola", "Min / Max Wo.", "Skew", "Kurtosis", "VaR 95%", "Max DD", "Sharpe(Rf)", "Beta (β)", "CAPM Ke", "Jensen α", "Treynor", "R²"],
        "all_headers": ["Ticker", "Firma", "Sektor", "Wo.", "Kum. Rend.", "CAGR", "J.-Vola", "Sharpe(Rf)", "Max DD", "VaR 95%", "Skew", "Kurtosis", "Beta (β)", "CAPM Ke", "Jensen α", "Treynor", "R²", "Korr."],
        "full_5y": "GESAMT (5J)", "concept": "Position", "hist_mean": "Hist. Schnitt", "sect_mean": "Sektor-Schnitt",
        "out_cols": ["Analyse", "Position", "Schnitt"], "ready": "Bereit.",
        "ch_hist": "{s} ({y}) · Wochenrendite-Verteilung (Skew {sk:+.2f}, Kurt {ku:+.2f})",
        "ch_reg": "Marktregression ({b})", "ch_cumdd": "{s} · Kumuliertes Wachstum vs Drawdown",
        "ch_yr_rv": "{s} · Jahresrendite vs Volatilität",
        "ch_rank_b": "Beta-Ranking (β) vs {b} · {g} ({y})", "ch_risk_ret": "Risiko vs Rendite · {g} ({y})",
        "ch_sml": "Security Market Line (SML) · {g} ({y})", "ch_aj": "Jensen Alpha (CAGR - CAPM Ke) · {y}",
        "ch_box1": "{s} · Wochenverteilung nach Jahr (Boxplot)", "ch_box2": "Top 12 Sharpe · Streuung ({y})",
        "ch_corr": "Korrelationsmatrix der Wochenrenditen ({y})", "corr_lbl": "Pearson-Korrelation",
        "na": "k.A.", "base_pfx": "Basis: {b}", "var_sfx": " · Veränd.", "out_sub": "Unternehmensdurchschnitte",
        "m_horiz": "Horizontaler Schnitt", "m_vert": "Vertikaler Schnitt ({b})", "m_ratio": "Kennzahl-Schnitt",
        "no_comp": "Keine Firmen im Cache", "sync_ser": "Synchronisieren für Zeitreihen",
        "pick_ser": "Mindestens eine Firma oben wählen",
        "ser_act": "{n} aktiv (Klick zum Umschalten)",
        "sec_acc": "FINANZKONTEN", "sec_rat": "FINANZKENNZAHLEN", "sec_seg": "SEGMENTIERUNG: Basiskonten",
    },
    "it": {
        "win_title": "Financial Library Pro",
        "subtitle": "Magnifiche 7 + Marketplace + Retail · Cache locale in memoria e su disco",
        "lbl_lang": "Lingua UI:", "cache_badge": "● Cache locale: {n} aziende ({s})", "no_cache": "Nessuna cache",
        "btn_refresh_co": "Aggiorna Aziende", "btn_sync_all": "Sincronizza Tutto",
        "lbl_group": "Gruppo:", "lbl_company": "Azienda:", "lbl_period": "Periodo:",
        "all_periods": "Tutti", "all_5y": "Tutti (5A)",
        "views_main": ["Dati Finanziari", "Orizzontale", "Verticale", "Indici"],
        "btn_print": "Stampa", "btn_export_xlsx": "Esporta XLSX", "btn_copy": "Copia tabella",
        "tabs": ["Biblioteca", "OUTPUT FINANZIARI", "ANALISI SETTORIALE", "SERIE STORICHE", "PREZZI 5A (INVESTING)", "EDA & BETA (STATISTICA)"],
        "prev_page": "◀ Prec.", "next_page": "Succ. ▶", "page_lbl": "Pagina {a} / {b} · {sec}",
        "btn_co_hide": "Aziende ▲", "btn_co_show": "Aziende ▼",
        "series_co_lbl": "Aziende nel grafico:", "series_vis": "Visibili: {n}",
        "btn_all": "Tutte", "btn_none": "Nessuna", "btn_only_cur": "Solo attuale",
        "add_other": "Aggiungi altro settore:", "btn_add": "+ Aggiungi",
        "btn_px_all": "Aggiorna Tutti (5A Investing)", "btn_px_miss": "Scarica Mancanti", "btn_px_exp": "Esporta Prezzi XLSX",
        "px_cols": ["Data Sett.", "Chiusura", "Apertura", "Massimo", "Minimo", "Volume", "Var. %"],
        "px_close": "Chiusura Sett.", "px_title": "{d} ({s}) — Prezzo Settimanale 5 Anni (Investing.com)",
        "px_kpi": "{d} ({ex}:{s})  ·  Chiusura: {c}  ·  Rend. 5A: {r}  ·  Range: {mn} - {mx}  ·  {n} sett. ({u})",
        "px_no_data": "Nessun prezzo settimanale in cache per {s}",
        "eda_period": "Periodo EDA:", "eda_bench": "Benchmark (β):", "eda_group": "Gruppo Ranking:",
        "eda_viz": "Vista:", "btn_sync_bench": "Sync Benchmark", "btn_exp_eda": "Esporta EDA XLSX",
        "eda_views": ["Riepilogo Azienda", "Beta & Rischio-Rend.", "CAPM / SML Damodaran", "Boxplot Annuale", "Matrice Correlazione"],
        "damo_lbl": "Damodaran CAPM:", "btn_apply_rf": "Applica Rf/Rm", "btn_sync_nyu": "Sync Damodaran (NYU)",
        "presets": ["Stor. Geom. (1928-2025)", "Stor. Aritm. (1928-2025)", "Attuale Gen-2026 (Impl.)", "Personalizzato"],
        "kpi_beta": "BETA (β)", "kpi_ke": "CAPM (Ke)", "kpi_aj": "ALFA JENSEN", "kpi_r2": "R² / CORR.",
        "kpi_cum": "REND. CUMUL.", "kpi_cagr": "CAGR ANNUO", "kpi_vol": "VOLATILITÀ AN.",
        "kpi_sh_var": "SHARPE (Rf) / VaR95", "kpi_dd_sk": "MAX DD / SKEW",
        "sub_ann": "EDA Annuale e Completo (Azienda Attiva)", "sub_all": "Beta & Statistiche · Tutte le Aziende (Doppio clic)",
        "ann_headers": ["Periodo", "Sett.", "P. Ini", "P. Fin", "Rend. Cum.", "CAGR", "Media Sett.", "Mediana", "Vol. An.", "Min / Max Sett.", "Skew", "Curtosi", "VaR 95%", "Max DD", "Sharpe(Rf)", "Beta (β)", "CAPM Ke", "Alfa Jen.", "Treynor", "R²"],
        "all_headers": ["Ticker", "Azienda", "Settore", "Sett.", "Rend. Cum.", "CAGR", "Vol. An.", "Sharpe(Rf)", "Max DD", "VaR 95%", "Skew", "Curtosi", "Beta (β)", "CAPM Ke", "Alfa Jen.", "Treynor", "R²", "Corr."],
        "full_5y": "COMPLETO (5A)", "concept": "Voce", "hist_mean": "Media storica", "sect_mean": "Media settoriale",
        "out_cols": ["Analisi", "Voce", "Media"], "ready": "Pronto.",
        "ch_hist": "{s} ({y}) · Distribuzione Rendimenti Sett. (Skew {sk:+.2f}, Kurt {ku:+.2f})",
        "ch_reg": "Regressione di Mercato ({b})", "ch_cumdd": "{s} · Crescita Cumulata vs Drawdown",
        "ch_yr_rv": "{s} · Rendimento vs Volatilità Annua",
        "ch_rank_b": "Classifica Beta (β) vs {b} · {g} ({y})", "ch_risk_ret": "Mappa Rischio vs Rendimento · {g} ({y})",
        "ch_sml": "Security Market Line (SML) · {g} ({y})", "ch_aj": "Alfa di Jensen (CAGR - CAPM Ke) · {y}",
        "ch_box1": "{s} · Distribuzione Settimanale per Anno (Boxplot)", "ch_box2": "Top 12 Sharpe · Dispersione ({y})",
        "ch_corr": "Matrice di Correlazione Rendimenti Settimanali ({y})", "corr_lbl": "Correlazione Pearson",
        "na": "N/D", "base_pfx": "Base: {b}", "var_sfx": " · var.", "out_sub": "Medie per azienda",
        "m_horiz": "Media orizzontale", "m_vert": "Media verticale ({b})", "m_ratio": "Media indice",
        "no_comp": "Nessuna azienda in cache", "sync_ser": "Sincronizza per le serie storiche",
        "pick_ser": "Seleziona almeno un'azienda sopra",
        "ser_act": "{n} attive (clicca per attivare)",
        "sec_acc": "CONTI FINANZIARI", "sec_rat": "INDICI FINANZIARI", "sec_seg": "SEGMENTAZIONE: conti base",
    },
    "ja": {
        "win_title": "Financial Library Pro",
        "subtitle": "M7 + マーケットプレイス + 小売 · ローカルメモリ/ディスクキャッシュ (読取専用)",
        "lbl_lang": "表示言語:", "cache_badge": "● ローカルキャッシュ: {n}社 ({s})", "no_cache": "キャッシュなし",
        "btn_refresh_co": "企業更新", "btn_sync_all": "全同期",
        "lbl_group": "グループ:", "lbl_company": "企業:", "lbl_period": "期間:",
        "all_periods": "全期間", "all_5y": "全期間 (5年)",
        "views_main": ["財務データ", "水平分析", "垂直分析", "財務指標"],
        "btn_print": "印刷", "btn_export_xlsx": "XLSX出力", "btn_copy": "表コピー",
        "tabs": ["ライブラリ", "財務アウトプット", "セクター分析", "時系列グラフ", "5年株価 (INVESTING)", "EDA・ベータ分析"],
        "prev_page": "◀ 前へ", "next_page": "次へ ▶", "page_lbl": "ページ {a} / {b} · {sec}",
        "btn_co_hide": "企業一覧 ▲", "btn_co_show": "企業一覧 ▼",
        "series_co_lbl": "表示企業:", "series_vis": "表示中: {n}社",
        "btn_all": "すべて", "btn_none": "解除", "btn_only_cur": "選択中のみ",
        "add_other": "他セクター追加:", "btn_add": "+ 追加",
        "btn_px_all": "全更新 (5年 Investing)", "btn_px_miss": "不足分取得", "btn_px_exp": "株価 XLSX出力",
        "px_cols": ["週次日付", "終値", "始値", "高値", "安値", "出来高", "騰落率 %"],
        "px_close": "週次終値", "px_title": "{d} ({s}) — 5年間週次株価 (Investing.com)",
        "px_kpi": "{d} ({ex}:{s})  ·  終値: {c}  ·  5年リターン: {r}  ·  5年レンジ: {mn} - {mx}  ·  {n}週 ({u})",
        "px_no_data": "{s} の週次株価キャッシュがありません",
        "eda_period": "EDA期間:", "eda_bench": "ベンチマーク(β):", "eda_group": "グループ:",
        "eda_viz": "表示:", "btn_sync_bench": "指数同期", "btn_exp_eda": "EDA XLSX出力",
        "eda_views": ["企業サマリー", "ベータ・リスク収益", "CAPM / SML (Damodaran)", "年別ボックスプロット", "相関行列"],
        "damo_lbl": "Damodaran CAPM:", "btn_apply_rf": "Rf/Rm適用", "btn_sync_nyu": "Damodaran同期 (NYU)",
        "presets": ["長期幾何平均 (1928-2025)", "長期算術平均 (1928-2025)", "最新 2026年1月 (暗黙ERP)", "カスタム"],
        "kpi_beta": "ベータ (β)", "kpi_ke": "CAPM (Ke)", "kpi_aj": "ジェンセンα", "kpi_r2": "R² / 相関",
        "kpi_cum": "累積リターン", "kpi_cagr": "年率CAGR", "kpi_vol": "年率ボラ",
        "kpi_sh_var": "シャープ(Rf) / VaR95", "kpi_dd_sk": "最大DD / 歪度",
        "sub_ann": "年別・全期間 EDA (選択企業)", "sub_all": "ベータ・統計 · 全企業 (ダブルクリックで切替)",
        "ann_headers": ["期間", "週数", "開始値", "終了値", "累積収益", "CAGR", "週平均", "中央値", "年率ボラ", "週次最小/最大", "歪度", "尖度", "VaR 95%", "最大DD", "Sharpe(Rf)", "Beta (β)", "CAPM Ke", "Jensen α", "Treynor", "R²"],
        "all_headers": ["ティッカー", "企業", "セクター", "週数", "累積収益", "CAGR", "年率ボラ", "Sharpe(Rf)", "最大DD", "VaR 95%", "歪度", "尖度", "Beta (β)", "CAPM Ke", "Jensen α", "Treynor", "R²", "相関"],
        "full_5y": "全期間 (5年)", "concept": "項目", "hist_mean": "過去平均", "sect_mean": "セクター平均",
        "out_cols": ["分析", "項目", "平均"], "ready": "準備完了。",
        "ch_hist": "{s} ({y}) · 週次リターン分布 (歪度 {sk:+.2f}, 尖度 {ku:+.2f})",
        "ch_reg": "市場回帰分析 ({b})", "ch_cumdd": "{s} · 累積リターン vs ドローダウン",
        "ch_yr_rv": "{s} · 年別リターン vs ボラティリティ",
        "ch_rank_b": "ベータ (β) ランキング vs {b} · {g} ({y})", "ch_risk_ret": "リスク vs リターン · {g} ({y})",
        "ch_sml": "証券市場線 (SML) · {g} ({y})", "ch_aj": "ジェンセン・アルファ (CAGR - Ke) · {y}",
        "ch_box1": "{s} · 年別週次リターン分布 (Boxplot)", "ch_box2": "Sharpe上位12社 · 分布比較 ({y})",
        "ch_corr": "週次リターン相関行列 ({y})", "corr_lbl": "ピアソン相関係数",
        "na": "N/A", "base_pfx": "基準: {b}", "var_sfx": " · 増減率", "out_sub": "企業別平均値",
        "m_horiz": "水平平均", "m_vert": "垂直平均 ({b})", "m_ratio": "指標平均",
        "no_comp": "キャッシュに企業がありません", "sync_ser": "同期して時系列を表示",
        "pick_ser": "上から1社以上選択してください",
        "ser_act": "{n}社 表示中 (クリックで切替)",
        "sec_acc": "財務勘定科目", "sec_rat": "財務指標", "sec_seg": "セグメント比較: 主要科目",
    },
    "zh": {
        "win_title": "Financial Library Pro",
        "subtitle": "美股七巨头 + 电商平台 + 零售消费 · 本地内存与磁盘缓存（只读）",
        "lbl_lang": "界面语言:", "cache_badge": "● 本地缓存: {n} 家公司 ({s})", "no_cache": "无本地缓存",
        "btn_refresh_co": "刷新新增公司", "btn_sync_all": "全部同步",
        "lbl_group": "行业分组:", "lbl_company": "公司:", "lbl_period": "期间:",
        "all_periods": "全部", "all_5y": "全部 (5年)",
        "views_main": ["财务数据", "水平分析", "垂直分析", "财务比率"],
        "btn_print": "打印", "btn_export_xlsx": "导出 XLSX", "btn_copy": "复制表格",
        "tabs": ["财务库", "财务输出汇总", "行业对比分析", "时间序列图表", "5年股价 (INVESTING)", "EDA 与 Beta 统计"],
        "prev_page": "◀ 上一页", "next_page": "下一页 ▶", "page_lbl": "第 {a} / {b} 页 · {sec}",
        "btn_co_hide": "公司列表 ▲", "btn_co_show": "公司列表 ▼",
        "series_co_lbl": "图表显示公司:", "series_vis": "当前可见: {n} 家",
        "btn_all": "全选", "btn_none": "清空", "btn_only_cur": "仅当前",
        "add_other": "添加其他行业:", "btn_add": "+ 添加",
        "btn_px_all": "更新全部 (5年 Investing)", "btn_px_miss": "下载缺失项", "btn_px_exp": "导出股价 XLSX",
        "px_cols": ["周日期", "收盘价", "开盘价", "最高价", "最低价", "成交量", "涨跌幅 %"],
        "px_close": "周收盘价", "px_title": "{d} ({s}) — 近5年周线价格 (Investing.com)",
        "px_kpi": "{d} ({ex}:{s})  ·  收盘: {c}  ·  5年收益: {r}  ·  5年区间: {mn} - {mx}  ·  {n}周 ({u})",
        "px_no_data": "{s} 暂无本地周线价格缓存",
        "eda_period": "EDA 期间:", "eda_bench": "基准指数 (β):", "eda_group": "排名分组:",
        "eda_viz": "图表视图:", "btn_sync_bench": "同步基准指数", "btn_exp_eda": "导出 EDA XLSX",
        "eda_views": ["公司统计概览", "Beta 与风险收益", "CAPM / SML 模型", "年度箱线图", "相关性矩阵"],
        "damo_lbl": "Damodaran CAPM:", "btn_apply_rf": "应用 Rf/Rm", "btn_sync_nyu": "同步 Damodaran (NYU)",
        "presets": ["历史几何平均 (1928-2025)", "历史算术平均 (1928-2025)", "最新 2026年1月 (隐含ERP)", "自定义"],
        "kpi_beta": "BETA (β)", "kpi_ke": "CAPM (Ke)", "kpi_aj": "詹森 Alpha", "kpi_r2": "R² / 相关性",
        "kpi_cum": "累计收益率", "kpi_cagr": "年化 CAGR", "kpi_vol": "年化波动率",
        "kpi_sh_var": "夏普(Rf) / VaR95", "kpi_dd_sk": "最大回撤 / 偏度",
        "sub_ann": "年度与全周期 EDA (当前公司)", "sub_all": "Beta 与统计排名 · 全部公司 (双击切换)",
        "ann_headers": ["期间", "周数", "期初价", "期末价", "累计收益", "CAGR", "周均值", "中位数", "年化波动", "周最小/最大", "偏度", "峰度", "VaR 95%", "最大回撤", "Sharpe(Rf)", "Beta (β)", "CAPM Ke", "Jensen α", "Treynor", "R²"],
        "all_headers": ["代码", "公司", "行业", "周数", "累计收益", "CAGR", "年化波动", "Sharpe(Rf)", "最大回撤", "VaR 95%", "偏度", "峰度", "Beta (β)", "CAPM Ke", "Jensen α", "Treynor", "R²", "相关"],
        "full_5y": "全周期 (5年)", "concept": "项目", "hist_mean": "历史均值", "sect_mean": "行业均值",
        "out_cols": ["分析维度", "项目", "均值"], "ready": "就绪。",
        "ch_hist": "{s} ({y}) · 周收益率分布 (偏度 {sk:+.2f}, 峰度 {ku:+.2f})",
        "ch_reg": "市场回归分析 ({b})", "ch_cumdd": "{s} · 累计收益与最大回撤",
        "ch_yr_rv": "{s} · 年度收益与波动率对比",
        "ch_rank_b": "Beta (β) 排名 vs {b} · {g} ({y})", "ch_risk_ret": "风险 vs 收益散点图 · {g} ({y})",
        "ch_sml": "证券市场线 (SML) · {g} ({y})", "ch_aj": "詹森 Alpha (CAGR - CAPM Ke) · {y}",
        "ch_box1": "{s} · 各年度周收益分布 (箱线图)", "ch_box2": "夏普前12名 · 周收益离散度 ({y})",
        "ch_corr": "周收益率相关性矩阵 ({y})", "corr_lbl": "皮尔逊相关系数",
        "na": "N/A", "base_pfx": "基准: {b}", "var_sfx": " · 同比", "out_sub": "公司历史均值",
        "m_horiz": "水平分析均值", "m_vert": "垂直分析均值 ({b})", "m_ratio": "比率均值",
        "no_comp": "缓存中暂无公司", "sync_ser": "请同步数据以查看时间序列",
        "pick_ser": "请在上方至少选择一家公司",
        "ser_act": "已选 {n} 家（点击切换）",
        "sec_acc": "财务会计科目", "sec_rat": "财务比率指标", "sec_seg": "行业分段：核心科目对比",
    },
}

TERMS_I18N = {
    "ESTADO DE SITUACIÓN FINANCIERA": {
        "es": "ESTADO DE SITUACIÓN FINANCIERA", "en": "BALANCE SHEET", "pt": "BALANÇO PATRIMONIAL",
        "fr": "BILAN FINANCIER", "de": "BILANZ", "it": "STATO PATRIMONIALE",
        "ja": "貸借対照表", "zh": "资产负债表",
    },
    "Activo total": {
        "es": "Activo total", "en": "Total Assets", "pt": "Ativo Total",
        "fr": "Total Actif", "de": "Bilanzsumme (Aktiva)", "it": "Totale Attivo",
        "ja": "総資産", "zh": "总资产",
    },
    "Activos circulantes": {
        "es": "Activos circulantes", "en": "Current Assets", "pt": "Ativo Circulante",
        "fr": "Actif Circulant", "de": "Umlaufvermögen", "it": "Attivo Corrente",
        "ja": "流動資産", "zh": "流动资产",
    },
    "Activos no circulantes": {
        "es": "Activos no circulantes", "en": "Non-Current Assets", "pt": "Ativo Não Circulante",
        "fr": "Actif Non Courant", "de": "Anlagevermögen", "it": "Attivo Non Corrente",
        "ja": "固定資産", "zh": "非流动资产",
    },
    "Capital contable": {
        "es": "Capital contable", "en": "Shareholders' Equity", "pt": "Patrimônio Líquido",
        "fr": "Capitaux Propres", "de": "Eigenkapital", "it": "Patrimonio Netto",
        "ja": "株主資本", "zh": "股东权益",
    },
    "Utilidades retenidas": {
        "es": "Utilidades retenidas", "en": "Retained Earnings", "pt": "Lucros Retidos",
        "fr": "Bénéfices Non Répartis", "de": "Gewinnrücklagen", "it": "Utili Portati a Nuovo",
        "ja": "利益剰余金", "zh": "留存收益",
    },
    "Pasivos totales (calculado)": {
        "es": "Pasivos totales (calculado)", "en": "Total Liabilities (calc.)", "pt": "Passivo Total (calc.)",
        "fr": "Total Passif (calculé)", "de": "Gesamtverbindlichkeiten", "it": "Totale Passività (calc.)",
        "ja": "負債合計 (算出)", "zh": "总负债（计算值）",
    },
    "Pasivos no circulantes": {
        "es": "Pasivos no circulantes", "en": "Non-Current Liabilities", "pt": "Passivo Não Circulante",
        "fr": "Passif Non Courant", "de": "Langfristige Verbindlichkeiten", "it": "Passività Non Correnti",
        "ja": "固定負債", "zh": "非流动负债",
    },
    "Pasivos circulantes (calculado)": {
        "es": "Pasivos circulantes (calculado)", "en": "Current Liabilities (calc.)", "pt": "Passivo Circulante (calc.)",
        "fr": "Passif Courant (calculé)", "de": "Kurzfristige Verbindlichkeiten", "it": "Passività Correnti (calc.)",
        "ja": "流動負債 (算出)", "zh": "流动负债（计算值）",
    },
    "Deuda financiera circulante": {
        "es": "Deuda financiera circulante", "en": "Short-Term Financial Debt", "pt": "Dívida Financeira CP",
        "fr": "Dette Financière CT", "de": "Kurzfr. Finanzschulden", "it": "Debito Finanziario BT",
        "ja": "短期有利子負債", "zh": "短期有息负债",
    },
    "Deuda financiera no circulante": {
        "es": "Deuda financiera no circulante", "en": "Long-Term Financial Debt", "pt": "Dívida Financeira LP",
        "fr": "Dette Financière LT", "de": "Langfr. Finanzschulden", "it": "Debito Finanziario MLT",
        "ja": "長期有利子負債", "zh": "长期有息负债",
    },
    "Capitalización total (fila 135)": {
        "es": "Capitalización total (fila 135)", "en": "Market Capitalization", "pt": "Valor de Mercado",
        "fr": "Capitalisation Boursière", "de": "Marktkapitalisierung", "it": "Capitalizzazione di Mercato",
        "ja": "時価総額", "zh": "总市值",
    },
    "ESTADO DE RESULTADOS": {
        "es": "ESTADO DE RESULTADOS", "en": "INCOME STATEMENT", "pt": "DEMONSTRAÇÃO DO RESULTADO",
        "fr": "COMPTE DE RÉSULTAT", "de": "GEWINN- UND VERLUSTRECHNUNG", "it": "CONTO ECONOMICO",
        "ja": "損益計算書", "zh": "利润表",
    },
    "Ingresos operativos": {
        "es": "Ingresos operativos", "en": "Operating Revenue", "pt": "Receita Operacional",
        "fr": "Chiffre d'Affaires", "de": "Umsatzerlöse", "it": "Ricavi Operativi",
        "ja": "営業収益・売上高", "zh": "营业收入",
    },
    "Utilidad bruta": {
        "es": "Utilidad bruta", "en": "Gross Profit", "pt": "Lucro Bruto",
        "fr": "Marge Brute", "de": "Bruttoergebnis", "it": "Utile Lordo",
        "ja": "売上総利益", "zh": "毛利润",
    },
    "Utilidad operativa": {
        "es": "Utilidad operativa", "en": "Operating Income (EBIT)", "pt": "Lucro Operacional (EBIT)",
        "fr": "Résultat Opérationnel", "de": "Betriebsergebnis (EBIT)", "it": "Utile Operativo (EBIT)",
        "ja": "営業利益", "zh": "营业利润 (EBIT)",
    },
    "Utilidad antes de impuestos": {
        "es": "Utilidad antes de impuestos", "en": "Pre-Tax Income (EBT)", "pt": "LAIR (EBT)",
        "fr": "Résultat Avant Impôts", "de": "Ergebnis vor Steuern", "it": "Utile Ante Imposte",
        "ja": "税引前利益", "zh": "税前利润",
    },
    "Utilidad neta": {
        "es": "Utilidad neta", "en": "Net Income", "pt": "Lucro Líquido",
        "fr": "Résultat Net", "de": "Jahresüberschuss", "it": "Utile Netto",
        "ja": "純利益", "zh": "净利润",
    },
    "UPA": {
        "es": "UPA", "en": "EPS", "pt": "LPA (EPS)",
        "fr": "BNPA (EPS)", "de": "Ergebnis je Aktie (EPS)", "it": "Utile per Azione (EPS)",
        "ja": "1株当たり利益 (EPS)", "zh": "每股收益 (EPS)",
    },
    "Ingreso financiero": {
        "es": "Ingreso financiero", "en": "Financial Income", "pt": "Receita Financeira",
        "fr": "Produits Financiers", "de": "Finanzerträge", "it": "Proventi Finanziari",
        "ja": "金融収益", "zh": "财务收入",
    },
    "Gastos financieros": {
        "es": "Gastos financieros", "en": "Financial Expenses", "pt": "Despesas Financeiras",
        "fr": "Charges Financières", "de": "Finanzaufwendungen", "it": "Oneri Finanziari",
        "ja": "金融費用", "zh": "财务费用",
    },
    "EBITDA": {
        "es": "EBITDA", "en": "EBITDA", "pt": "EBITDA",
        "fr": "EBITDA", "de": "EBITDA", "it": "EBITDA",
        "ja": "EBITDA", "zh": "息税折旧摊销前利润 (EBITDA)",
    },
    "FLUJO DE EFECTIVO": {
        "es": "FLUJO DE EFECTIVO", "en": "CASH FLOW STATEMENT", "pt": "FLUXO DE CAIXA",
        "fr": "FLUX DE TRÉSORERIE", "de": "KAPITALFLUSSRECHNUNG", "it": "RENDICONTO FINANZIARIO",
        "ja": "キャッシュフロー計算書", "zh": "现金流量表",
    },
    "CFO - Flujo operativo": {
        "es": "CFO - Flujo operativo", "en": "CFO - Operating Cash Flow", "pt": "CFO - Fluxo Operacional",
        "fr": "CFO - Flux Opérationnel", "de": "Operativer Cashflow (CFO)", "it": "CFO - Flusso Operativo",
        "ja": "営業キャッシュフロー (CFO)", "zh": "经营活动现金流 (CFO)",
    },
    "CFI - Flujo de inversión": {
        "es": "CFI - Flujo de inversión", "en": "CFI - Investing Cash Flow", "pt": "CFI - Fluxo de Investimento",
        "fr": "CFI - Flux d'Investissement", "de": "Investitions-Cashflow (CFI)", "it": "CFI - Flusso di Investimento",
        "ja": "投資キャッシュフロー (CFI)", "zh": "投资活动现金流 (CFI)",
    },
    "CFF - Flujo de financiación": {
        "es": "CFF - Flujo de financiación", "en": "CFF - Financing Cash Flow", "pt": "CFF - Fluxo de Financiamento",
        "fr": "CFF - Flux de Financement", "de": "Finanzierungs-Cashflow (CFF)", "it": "CFF - Flusso Finanziario",
        "ja": "財務キャッシュフロー (CFF)", "zh": "筹资活动现金流 (CFF)",
    },
    "Liquidez corriente": {
        "es": "Liquidez corriente", "en": "Current Ratio", "pt": "Liquidez Corrente",
        "fr": "Ratio de Liquidité Générale", "de": "Liquidität 3. Grades", "it": "Indice di Liquidità Corrente",
        "ja": "流動比率", "zh": "流动比率",
    },
    "Capital de trabajo": {
        "es": "Capital de trabajo", "en": "Working Capital", "pt": "Capital de Giro",
        "fr": "Fonds de Roulement", "de": "Working Capital", "it": "Capitale Circolante Netto",
        "ja": "運転資本", "zh": "营运资金",
    },
    "D/E (deuda financiera / patrimonio)": {
        "es": "D/E (deuda financiera / patrimonio)", "en": "Debt-to-Equity (D/E)", "pt": "D/E (Dívida / Patrimônio)",
        "fr": "Dette Financière / Fonds Propres", "de": "Verschuldungsgrad (D/E)", "it": "Debito / Patrimonio (D/E)",
        "ja": "D/Eレシオ (有利子負債/自己資本)", "zh": "产权比率 (有息负债/股东权益)",
    },
    "Endeudamiento a corto plazo": {
        "es": "Endeudamiento a corto plazo", "en": "Short-Term Debt / Equity", "pt": "Endividamento de Curto Prazo",
        "fr": "Endettement CT / Capitaux", "de": "Kurzfr. Verschuldung / EK", "it": "Indebitamento a Breve / PN",
        "ja": "短期負債対自己資本比率", "zh": "短期债务权益比",
    },
    "Endeudamiento a largo plazo": {
        "es": "Endeudamiento a largo plazo", "en": "Long-Term Debt / Equity", "pt": "Endividamento de Longo Prazo",
        "fr": "Endettement LT / Capitaux", "de": "Langfr. Verschuldung / EK", "it": "Indebitamento a MLT / PN",
        "ja": "長期負債対自己資本比率", "zh": "长期债务权益比",
    },
    "Índice de endeudamiento (pasivos / activos)": {
        "es": "Índice de endeudamiento (pasivos / activos)", "en": "Debt Ratio (Liabilities / Assets)", "pt": "Índice de Endividamento (P/A)",
        "fr": "Taux d'Endettement (Passif / Actif)", "de": "Fremdkapitalquote", "it": "Indice di Indebitamento (P/A)",
        "ja": "負債比率 (総負債 / 総資産)", "zh": "资产负债率 (总负债 / 总资产)",
    },
    "Multiplicador de capital (activos / patrimonio)": {
        "es": "Multiplicador de capital (activos / patrimonio)", "en": "Equity Multiplier (Assets / Equity)", "pt": "Multiplicador de Capital (A/PL)",
        "fr": "Levier Financier (Actif / CP)", "de": "Kapitalmultiplikator (A/EK)", "it": "Moltiplicatore di Capitale (A/PN)",
        "ja": "財務レバレッジ (総資産 / 自己資本)", "zh": "权益乘数 (总资产 / 股东权益)",
    },
    "Costo de la deuda": {
        "es": "Costo de la deuda", "en": "Cost of Debt", "pt": "Custo da Dívida",
        "fr": "Coût de la Dette", "de": "Fremdkapitalkostensatz", "it": "Costo del Debito",
        "ja": "負債コスト", "zh": "债务成本",
    },
    "Margen bruto": {
        "es": "Margen bruto", "en": "Gross Margin", "pt": "Margem Bruta",
        "fr": "Marge Brute (%)", "de": "Bruttomarge", "it": "Margine Lordo",
        "ja": "売上総利益率", "zh": "毛利率",
    },
    "Margen operativo": {
        "es": "Margen operativo", "en": "Operating Margin", "pt": "Margem Operacional",
        "fr": "Marge Opérationnelle", "de": "Operative Marge (EBIT)", "it": "Margine Operativo",
        "ja": "営業利益率", "zh": "营业利润率",
    },
    "Margen EBITDA": {
        "es": "Margen EBITDA", "en": "EBITDA Margin", "pt": "Margem EBITDA",
        "fr": "Marge EBITDA", "de": "EBITDA-Marge", "it": "Margine EBITDA",
        "ja": "EBITDAマージン", "zh": "EBITDA 利润率",
    },
    "Margen neto": {
        "es": "Margen neto", "en": "Net Profit Margin", "pt": "Margem Líquida",
        "fr": "Marge Nette", "de": "Nettoumsatzrendite", "it": "Margine Netto",
        "ja": "純利益率", "zh": "净利润率",
    },
    "ROI (utilidad operativa / capital invertido)": {
        "es": "ROI (utilidad operativa / capital invertido)", "en": "ROIC / ROI (EBIT / Invested Cap.)", "pt": "ROI (EBIT / Capital Investido)",
        "fr": "ROI (EBIT / Capital Investi)", "de": "ROI (EBIT / Investiertes Kapital)", "it": "ROI (EBIT / Capitale Investito)",
        "ja": "ROI (営業利益 / 投下資本)", "zh": "投资回报率 ROI (EBIT / 投入资本)",
    },
    "ROE (utilidad neta / patrimonio promedio)": {
        "es": "ROE (utilidad neta / patrimonio promedio)", "en": "ROE (Net Income / Avg. Equity)", "pt": "ROE (Lucro Líquido / PL Médio)",
        "fr": "ROE (Résultat Net / CP Moyens)", "de": "Eigenkapitalrendite (ROE)", "it": "ROE (Utile Netto / PN Medio)",
        "ja": "自己資本利益率 (ROE)", "zh": "净资产收益率 (ROE)",
    },
    "Rotación de activos (ventas / activos promedio)": {
        "es": "Rotación de activos (ventas / activos promedio)", "en": "Asset Turnover (Sales / Avg. Assets)", "pt": "Giro do Ativo (Vendas / Ativo Médio)",
        "fr": "Rotation des Actifs", "de": "Kapitalumschlag", "it": "Rotazione dell'Attivo",
        "ja": "総資産回転率", "zh": "总资产周转率",
    },
    "Múltiplo de ventas (capitalización / ventas)": {
        "es": "Múltiplo de ventas (capitalización / ventas)", "en": "Price / Sales (P/S)", "pt": "Preço / Vendas (P/S)",
        "fr": "Multiple de Ventes (P/S)", "de": "Kurs-Umsatz-Verhältnis (KUV)", "it": "Multiplo Vendite (P/S)",
        "ja": "株価売上高倍率 (PSR)", "zh": "市销率 (P/S)",
    },
    "Múltiplo de utilidad (capitalización / utilidad neta)": {
        "es": "Múltiplo de utilidad (capitalización / utilidad neta)", "en": "Price / Earnings (P/E)", "pt": "Preço / Lucro (P/L)",
        "fr": "Multiple des Bénéfices (P/E)", "de": "Kurs-Gewinn-Verhältnis (KGV)", "it": "Prezzo / Utili (P/E)",
        "ja": "株価収益率 (PER)", "zh": "市盈率 (P/E)",
    },
    "Múltiplo de flujo operativo (capitalización / CFO)": {
        "es": "Múltiplo de flujo operativo (capitalización / CFO)", "en": "Price / Operating Cash Flow (P/CFO)", "pt": "Preço / CFO (P/CFO)",
        "fr": "Multiple de Cash-Flow (P/CFO)", "de": "Kurs-Cashflow-Verhältnis (KCV)", "it": "Prezzo / CFO (P/CFO)",
        "ja": "株価キャッシュフロー倍率 (PCFR)", "zh": "市现率 (P/CFO)",
    },
}


def _cargar_ui_lang_pref():
    try:
        if PREFS_PATH_FL.exists():
            data = json.loads(PREFS_PATH_FL.read_text(encoding="utf-8"))
            lang = data.get("ui_lang", "Español")
            if lang in UI_LANGUAGES:
                return lang
    except Exception:
        pass
    return "Español"


def _guardar_ui_lang_pref(lang_name):
    try:
        PREFS_PATH_FL.write_text(json.dumps({"ui_lang": lang_name}, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass


AI_STRINGS_FL = {
    "es": {
        "ai_btn_open": "🤖 Chat IA · Guía",
        "ai_btn_close": "✕ Ocultar Chat IA",
        "ai_title": "GUÍA IA · CHAT",
        "ai_sub": "Escribe lo que buscas: te llevo y te señalo dónde está todo",
        "ai_send": "Enviar",
        "ai_tour": "🧭 Tour (6 pasos)",
        "ai_prev": "◀ Ant.",
        "ai_next": "Sig. ▶",
        "ai_you": "Tú",
        "ai_bot": "Guía IA",
        "ai_sys": "Ubicación",
        "ai_spot_default": "💡 Pregunta dónde está cualquier dato o pulsa «Tour» para recorrer toda la app.",
        "ai_moved_lbl": "📍 Te llevé a: {dest}",
        "ai_hint_lbl": "👆 Mira el botón resaltado en amarillo: {ctrl}",
        "ai_think_status": "🤖 Guía IA analizando tu pregunta...",
        "ai_step_lbl": "Paso {a}/{b}: {tit}",
        "ai_quick": [
            ("🧭 Tour completo", "Hazme un tour guiado por toda la app"),
            ("📊 Ver Ratios", "Muéstrame los ratios financieros de esta empresa"),
            ("📈 Beta y CAPM", "¿Dónde veo el Beta, CAPM y qué significan?"),
            ("🔗 Correlación", "Llévame a la matriz de correlación"),
            ("💰 Precios 5A", "Muéstrame los precios de los últimos 5 años"),
            ("📥 Exportar Excel", "¿Dónde exporto la información a Excel?"),
        ],
        "ai_greeting": (
            "¡Hola! Soy tu Guía IA.\n"
            "No necesitas saber usar la app: escríbeme qué buscas "
            "(ej: «¿dónde veo las ganancias de Google?», «¿cuál empresa tiene más riesgo Beta?», "
            "«¿cómo exporto a Excel?») y te llevo directo señalando cada botón y fila en pantalla."
        ),
        "ai_tour_steps": [
            ("biblioteca", "views", "1/6 · Biblioteca Contable", "Aquí ves los estados financieros reales de cada empresa (Balance General, Resultados y Flujo de Efectivo). Usa Sector y Empresa arriba a la izquierda, y cambia entre Datos, Horizontal (% crecimiento), Vertical (% composición) y Ratios (rentabilidad y liquidez)."),
            ("outputs", "notebook", "2/6 · Outputs Financieros", "Resume automáticamente en una sola tabla el promedio histórico del Análisis Horizontal, Análisis Vertical y todos los Ratios de la empresa que elegiste."),
            ("sectorial", "group", "3/6 · Análisis Sectorial", "Compara todas las empresas de un mismo sector lado a lado junto con el promedio del sector para ver cuál destaca."),
            ("series", "series_chips", "4/6 · Series de Tiempo", "Muestra gráficos históricos comparando varias empresas a la vez en 11 páginas. Arriba puedes activar, quitar o sumar empresas de otros sectores."),
            ("precios", "px_sync", "5/6 · Precios 5A (Investing)", "Muestra la evolución semanal de la acción en los últimos 5 años con promedios móviles SMA 20w y 50w, más los botones para descargar precios de Investing.com."),
            ("eda", "eda_views", "6/6 · EDA, Beta y CAPM Damodaran", "Analiza riesgo y retorno: Beta frente al S&P 500 o Nasdaq, retorno esperado CAPM (Ke) con parámetros de Damodaran, línea SML, Boxplot y Matriz de Correlación."),
        ],
    },
    "en": {
        "ai_btn_open": "🤖 AI Chat · Guide",
        "ai_btn_close": "✕ Hide AI Chat",
        "ai_title": "AI GUIDE · CHAT",
        "ai_sub": "Ask in chat: I take you there and highlight every control",
        "ai_send": "Send",
        "ai_tour": "🧭 Tour (6 steps)",
        "ai_prev": "◀ Prev",
        "ai_next": "Next ▶",
        "ai_you": "You",
        "ai_bot": "AI Guide",
        "ai_sys": "Location",
        "ai_spot_default": "💡 Ask where any metric is or click «Tour» to walk through the whole app.",
        "ai_moved_lbl": "📍 Moved to: {dest}",
        "ai_hint_lbl": "👆 Look at the highlighted button in yellow: {ctrl}",
        "ai_think_status": "🤖 AI Guide analyzing your request...",
        "ai_step_lbl": "Step {a}/{b}: {tit}",
        "ai_quick": [
            ("🧭 Full Tour", "Give me a guided tour of the whole app"),
            ("📊 View Ratios", "Show me the financial ratios of this company"),
            ("📈 Beta & CAPM", "Where do I see Beta, CAPM and what do they mean?"),
            ("🔗 Correlation", "Take me to the correlation matrix"),
            ("💰 5Y Prices", "Show me the 5-year weekly prices"),
            ("📥 Export Excel", "Where do I export the data to Excel?"),
        ],
        "ai_greeting": (
            "Hi! I am your AI Guide.\n"
            "You don't need to know the app beforehand: ask me anything here "
            "(e.g., \"where do I see Google's net profit?\", \"which company has the highest Beta risk?\", "
            "\"how do I export to Excel?\") and I'll take you straight there and highlight the controls."
        ),
        "ai_tour_steps": [
            ("biblioteca", "views", "1/6 · Financial Library", "View full financial statements (Balance Sheet, Income Statement, Cash Flow). Pick Group and Company at top-left, then switch between Financial Data, Horizontal, Vertical, and Ratios."),
            ("outputs", "notebook", "2/6 · Financial Outputs", "Automatically summarizes historical averages for Horizontal, Vertical, and Ratio metrics of the selected company."),
            ("sectorial", "group", "3/6 · Sector Analysis", "Compares every company in the chosen sector side by side along with the sector average."),
            ("series", "series_chips", "4/6 · Time Series", "Multi-company historical charts across 11 pages. Use the top bar to toggle or add companies from other sectors."),
            ("precios", "px_sync", "5/6 · 5Y Prices (Investing)", "Displays 5-year weekly stock prices with SMA 20w & 50w moving averages plus Investing.com sync controls."),
            ("eda", "eda_views", "6/6 · EDA, Beta & Damodaran CAPM", "Analyzes risk & return: Beta vs S&P 500/Nasdaq, Damodaran CAPM Ke, SML chart, Boxplot, and Correlation Matrix."),
        ],
    },
    "pt": {
        "ai_btn_open": "🤖 Chat IA · Guia",
        "ai_btn_close": "✕ Ocultar Chat",
        "ai_title": "GUIA IA · CHAT",
        "ai_sub": "Digite o que procura: eu levo você e mostro onde está tudo",
        "ai_send": "Enviar",
        "ai_tour": "🧭 Tour (6 passos)",
        "ai_prev": "◀ Ant.",
        "ai_next": "Próx. ▶",
        "ai_you": "Você",
        "ai_bot": "Guia IA",
        "ai_sys": "Local",
        "ai_spot_default": "💡 Pergunte onde fica qualquer dado ou clique em «Tour» para conhecer todo o app.",
        "ai_moved_lbl": "📍 Levei você para: {dest}",
        "ai_hint_lbl": "👆 Veja o botão destacado em amarelo: {ctrl}",
        "ai_think_status": "🤖 Guia IA analisando seu pedido...",
        "ai_step_lbl": "Passo {a}/{b}: {tit}",
        "ai_quick": [
            ("🧭 Tour", "Faça um tour guiado por todo o aplicativo"),
            ("📊 Índices", "Mostre os índices financeiros desta empresa"),
            ("📈 Beta / CAPM", "Onde vejo o Beta e CAPM e o que significam?"),
            ("🔗 Correlação", "Leve-me para a matriz de correlação"),
            ("💰 Preços 5A", "Mostre os preços dos últimos 5 anos"),
            ("📥 Excel", "Onde exporto os dados para Excel?"),
        ],
        "ai_greeting": (
            "Olá! Sou seu Guia IA.\n"
            "Você não precisa conhecer o app: escreva aqui o que procura "
            "e eu levo você direto à tela certa destacando os botões."
        ),
        "ai_tour_steps": [
            ("biblioteca", "views", "1/6 · Biblioteca Contábil", "Veja Balanço, DRE e Fluxo de Caixa. Escolha Grupo e Empresa acima e alterne entre Dados, Horizontal, Vertical e Índices."),
            ("outputs", "notebook", "2/6 · Outputs Financeiros", "Resume as médias históricas de análise Horizontal, Vertical e Índices da empresa ativa."),
            ("sectorial", "group", "3/6 · Análise Setorial", "Compara todas as empresas do setor lado a lado com a média do setor."),
            ("series", "series_chips", "4/6 · Séries Temporais", "Gráficos históricos de várias empresas em 11 páginas. Ative ou adicione empresas acima."),
            ("precios", "px_sync", "5/6 · Preços 5A (Investing)", "Cotações semanais de 5 anos com médias móveis SMA 20w e 50w e download do Investing.com."),
            ("eda", "eda_views", "6/6 · EDA, Beta e CAPM Damodaran", "Beta, CAPM Ke com Damodaran, SML, Boxplot e Matriz de Correlação."),
        ],
    },
    "fr": {
        "ai_btn_open": "🤖 Chat IA · Guide",
        "ai_btn_close": "✕ Masquer Chat",
        "ai_title": "GUIDE IA · CHAT",
        "ai_sub": "Écrivez votre question : je vous guide et montre chaque outil",
        "ai_send": "Envoyer",
        "ai_tour": "🧭 Visite (6 étapes)",
        "ai_prev": "◀ Préc.",
        "ai_next": "Suiv. ▶",
        "ai_you": "Vous",
        "ai_bot": "Guide IA",
        "ai_sys": "Lieu",
        "ai_spot_default": "💡 Demandez où trouver une donnée ou cliquez sur «Visite» pour explorer l'app.",
        "ai_moved_lbl": "📍 Ouvert : {dest}",
        "ai_hint_lbl": "👆 Regardez le bouton surligné en jaune : {ctrl}",
        "ai_think_status": "🤖 Le Guide IA analyse votre demande...",
        "ai_step_lbl": "Étape {a}/{b} : {tit}",
        "ai_quick": [
            ("🧭 Visite", "Fais-moi une visite guidée de l'application"),
            ("📊 Ratios", "Montre-moi les ratios financiers"),
            ("📈 Bêta / CAPM", "Où voir le Bêta et le MEDAF (CAPM) ?"),
            ("🔗 Corrélation", "Ouvre la matrice de corrélation"),
            ("💰 Prix 5A", "Montre les prix sur 5 ans"),
            ("📥 Excel", "Où exporter vers Excel ?"),
        ],
        "ai_greeting": (
            "Bonjour ! Je suis votre Guide IA.\n"
            "Écrivez ici ce que vous cherchez : je vous emmène au bon onglet et je surligne les boutons."
        ),
        "ai_tour_steps": [
            ("biblioteca", "views", "1/6 · Bibliothèque", "Consultez Bilan, Compte de résultat et Flux de trésorerie, plus Horizontal, Vertical et Ratios."),
            ("outputs", "notebook", "2/6 · Synthèse", "Résumé automatique des moyennes historiques de l'entreprise active."),
            ("sectorial", "group", "3/6 · Analyse Sectorielle", "Comparez toutes les entreprises du secteur côte à côte."),
            ("series", "series_chips", "4/6 · Séries Temporelles", "Graphiques multi-entreprises sur 11 pages."),
            ("precios", "px_sync", "5/6 · Cours 5 Ans", "Cours hebdomadaires sur 5 ans avec SMA 20w/50w et synchronisation Investing.com."),
            ("eda", "eda_views", "6/6 · EDA, Bêta & CAPM", "Bêta, MEDAF/CAPM Damodaran, SML, Boîte à moustaches et Corrélation."),
        ],
    },
    "de": {
        "ai_btn_open": "🤖 KI-Chat · Guide",
        "ai_btn_close": "✕ Chat ausblenden",
        "ai_title": "KI-GUIDE · CHAT",
        "ai_sub": "Fragen Sie per Chat: Ich zeige Ihnen genau, wo alles liegt",
        "ai_send": "Senden",
        "ai_tour": "🧭 Tour (6 Schritte)",
        "ai_prev": "◀ Zurück",
        "ai_next": "Weiter ▶",
        "ai_you": "Sie",
        "ai_bot": "KI-Guide",
        "ai_sys": "Bereich",
        "ai_spot_default": "💡 Fragen Sie einfach, wo eine Kennzahl steht, oder starten Sie die «Tour».",
        "ai_moved_lbl": "📍 Geöffnet: {dest}",
        "ai_hint_lbl": "👆 Gelb markierte Schaltfläche beachten: {ctrl}",
        "ai_think_status": "🤖 KI-Guide analysiert Ihre Anfrage...",
        "ai_step_lbl": "Schritt {a}/{b}: {tit}",
        "ai_quick": [
            ("🧭 Tour", "Starte eine geführte Tour durch die ganze App"),
            ("📊 Kennzahlen", "Zeige mir die Finanzkennzahlen (Ratios)"),
            ("📈 Beta / CAPM", "Wo finde ich Beta und CAPM und was bedeutet das?"),
            ("🔗 Korrelation", "Zeige die Korrelationsmatrix"),
            ("💰 5J Kurse", "Zeige die 5-Jahres-Kurse"),
            ("📥 Excel", "Wo kann ich nach Excel exportieren?"),
        ],
        "ai_greeting": (
            "Hallo! Ich bin Ihr KI-Guide.\n"
            "Schreiben Sie einfach, was Sie suchen – ich führe Sie direkt dorthin und markiere die Buttons."
        ),
        "ai_tour_steps": [
            ("biblioteca", "views", "1/6 · Bibliothek", "Bilanz, GuV und Kapitalfluss je Unternehmen – inkl. Horizontal, Vertikal und Kennzahlen."),
            ("outputs", "notebook", "2/6 · Outputs", "Historische Durchschnittswerte für das ausgewählte Unternehmen."),
            ("sectorial", "group", "3/6 · Branchenvergleich", "Alle Unternehmen eines Sektors im direkten Vergleich."),
            ("series", "series_chips", "4/6 · Zeitreihen", "11 Seiten mit historischen Vergleichs-Charts."),
            ("precios", "px_sync", "5/6 · 5J Kurse", "Wöchentliche 5-Jahres-Kurse mit SMA 20w/50w von Investing.com."),
            ("eda", "eda_views", "6/6 · EDA, Beta & CAPM", "Beta, CAPM (Ke) nach Damodaran, SML, Boxplot und Korrelationsmatrix."),
        ],
    },
    "it": {
        "ai_btn_open": "🤖 Chat IA · Guida",
        "ai_btn_close": "✕ Nascondi Chat",
        "ai_title": "GUIDA IA · CHAT",
        "ai_sub": "Scrivi cosa cerchi: ti porto subito dove serve e te lo mostro",
        "ai_send": "Invia",
        "ai_tour": "🧭 Tour (6 passi)",
        "ai_prev": "◀ Prec.",
        "ai_next": "Succ. ▶",
        "ai_you": "Tu",
        "ai_bot": "Guida IA",
        "ai_sys": "Posizione",
        "ai_spot_default": "💡 Chiedi dove trovare qualsiasi dato o clicca «Tour» per vedere tutta l'app.",
        "ai_moved_lbl": "📍 Aperto: {dest}",
        "ai_hint_lbl": "👆 Guarda il pulsante evidenziato in giallo: {ctrl}",
        "ai_think_status": "🤖 La Guida IA sta elaborando...",
        "ai_step_lbl": "Passo {a}/{b}: {tit}",
        "ai_quick": [
            ("🧭 Tour", "Fammi un tour guidato di tutta l'app"),
            ("📊 Indici", "Mostrami gli indici finanziari (Ratios)"),
            ("📈 Beta / CAPM", "Dove trovo Beta e CAPM e cosa significano?"),
            ("🔗 Correlazione", "Portami alla matrice di correlazione"),
            ("💰 Prezzi 5A", "Mostra i prezzi settimanali a 5 anni"),
            ("📥 Excel", "Dove esporto i dati in Excel?"),
        ],
        "ai_greeting": (
            "Ciao! Sono la tua Guida IA.\n"
            "Scrivi cosa cerchi: ti porto nella scheda giusta ed evidenzio i comandi."
        ),
        "ai_tour_steps": [
            ("biblioteca", "views", "1/6 · Biblioteca", "Stato Patrimoniale, Conto Economico e Rendiconto Finanziario con viste Orizzontale, Verticale e Indici."),
            ("outputs", "notebook", "2/6 · Output Finanziari", "Medie storiche dell'azienda attiva."),
            ("sectorial", "group", "3/6 · Analisi Settoriale", "Confronta tutte le aziende del settore con la media di settore."),
            ("series", "series_chips", "4/6 · Serie Storiche", "Grafici multi-azienda su 11 pagine."),
            ("precios", "px_sync", "5/6 · Prezzi 5A", "Prezzi settimanali 5 anni con SMA 20w/50w da Investing.com."),
            ("eda", "eda_views", "6/6 · EDA, Beta e CAPM", "Beta, CAPM Ke Damodaran, SML, Boxplot e Matrice di Correlazione."),
        ],
    },
    "ja": {
        "ai_btn_open": "🤖 AIチャット案内",
        "ai_btn_close": "✕ ガイドを閉じる",
        "ai_title": "AIガイド · チャット",
        "ai_sub": "チャットで質問すると画面を移動しボタンを強調表示",
        "ai_send": "送信",
        "ai_tour": "🧭 ツアー (6段階)",
        "ai_prev": "◀ 前へ",
        "ai_next": "次へ ▶",
        "ai_you": "あなた",
        "ai_bot": "AIガイド",
        "ai_sys": "案内先",
        "ai_spot_default": "💡 見たいデータを聞くか「ツアー」を押すと全画面を案内します。",
        "ai_moved_lbl": "📍 移動先: {dest}",
        "ai_hint_lbl": "👆 黄色の強調ボタンを確認: {ctrl}",
        "ai_think_status": "🤖 AIガイドが回答を作成中...",
        "ai_step_lbl": "ステップ {a}/{b}: {tit}",
        "ai_quick": [
            ("🧭 ツアー", "アプリ全体のガイドツアーを開始して"),
            ("📊 財務指標", "この企業の財務比率（Ratios）を見せて"),
            ("📈 Beta・CAPM", "ベータとCAPMはどこで見られますか？意味も教えて"),
            ("🔗 相関行列", "相関行列の画面を開いて"),
            ("💰 5年株価", "過去5年間の株価チャートを見せて"),
            ("📥 Excel出力", "Excelへはどこから出力しますか？"),
        ],
        "ai_greeting": (
            "こんにちは！AI操作ガイドです。\n"
            "アプリの使い方が分からなくても大丈夫。質問を入力すると該当画面へ移動し、行やボタンを強調して説明します。"
        ),
        "ai_tour_steps": [
            ("biblioteca", "views", "1/6 · 財務ライブラリ", "貸借対照表・損益計算書・キャッシュフロー、水平/垂直分析、財務指標を確認できます。"),
            ("outputs", "notebook", "2/6 · 財務サマリー", "選択中企業の過去平均を一括表示します。"),
            ("sectorial", "group", "3/6 · セクター比較", "同業他社とセクター平均を横に比較できます。"),
            ("series", "series_chips", "4/6 · 時系列グラフ", "11ページで複数企業の推移グラフを比較します。"),
            ("precios", "px_sync", "5/6 · 5年株価", "Investing.comの週次株価と移動平均線(SMA 20w/50w)を表示します。"),
            ("eda", "eda_views", "6/6 · EDA・Beta・CAPM", "ベータ値、DamodaranのCAPM、SML、箱ひげ図、相関行列を分析できます。"),
        ],
    },
    "zh": {
        "ai_btn_open": "🤖 AI对话向导",
        "ai_btn_close": "✕ 隐藏向导",
        "ai_title": "AI向导 · 对话框",
        "ai_sub": "直接输入提问：带您定位界面并高亮对应按钮",
        "ai_send": "发送",
        "ai_tour": "🧭 引导教程 (6步)",
        "ai_prev": "◀ 上一步",
        "ai_next": "下一步 ▶",
        "ai_you": "您",
        "ai_bot": "AI向导",
        "ai_sys": "当前位置",
        "ai_spot_default": "💡 问我任何数据在哪里，或点击「引导教程」快速了解全部功能。",
        "ai_moved_lbl": "📍 已为您切换到: {dest}",
        "ai_hint_lbl": "👆 请看黄色高亮按钮: {ctrl}",
        "ai_think_status": "🤖 AI向导正在为您定位...",
        "ai_step_lbl": "第 {a}/{b} 步: {tit}",
        "ai_quick": [
            ("🧭 全程导览", "带我做一个软件功能导览"),
            ("📊 查看比率", "显示当前公司的财务比率"),
            ("📈 Beta 与 CAPM", "Beta 和 CAPM 在哪里看？是什么意思？"),
            ("🔗 相关性矩阵", "带我去看相关性矩阵"),
            ("💰 5年股价", "显示近5年周线股价"),
            ("📥 导出 Excel", "在哪里导出到 Excel？"),
        ],
        "ai_greeting": (
            "您好！我是您的 AI 向导。\n"
            "即使完全不了解本软件也没关系：直接打字问我（例如“谷歌的利润在哪里看？”、“哪家公司 Beta 风险最高？”、“怎么导出 Excel？”），我会带您跳转并高亮对应行或按钮。"
        ),
        "ai_tour_steps": [
            ("biblioteca", "views", "1/6 · 财务库", "查看资产负债表、利润表和现金流量表，并切换水平分析、垂直分析和财务比率。"),
            ("outputs", "notebook", "2/6 · 财务输出汇总", "自动汇总当前公司各项指标的历史平均值。"),
            ("sectorial", "group", "3/6 · 行业对比分析", "横向对比同行业全部公司及行业均值。"),
            ("series", "series_chips", "4/6 · 时间序列图表", "共11页历史趋势图，可在上方自由增减对比公司。"),
            ("precios", "px_sync", "5/6 · 5年股价", "展示近5年周线股价及 SMA 20w/50w 均线，支持从 Investing.com 更新。"),
            ("eda", "eda_views", "6/6 · EDA、Beta 与 CAPM", "分析 Beta、Damodaran CAPM、SML 证券市场线、箱线图和相关性矩阵。"),
        ],
    },
}


def _norm_ai_txt(texto):
    s = unicodedata.normalize("NFKD", str(texto or ""))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s).strip().lower()


def _extraer_json_ai(raw):
    s = (raw or "").strip()
    if s.startswith("```"):
        s = re.sub(r"^```(?:json)?\s*", "", s, flags=re.IGNORECASE)
        s = re.sub(r"\s*```$", "", s)
    ini = s.find("{")
    fin = s.rfind("}")
    if ini >= 0 and fin > ini:
        s = s[ini : fin + 1]
    return json.loads(s)


def _match_company_in_text(nt, groups_dict):
    # Mapeo amigable de nombres reales -> tab en cache
    friendly = {
        "alphabet": "GOOGLE", "google": "GOOGLE", "googl": "GOOGLE",
        "microsoft": "MSFT", "msft": "MSFT",
        "meta": "META", "facebook": "META",
        "nvidia": "NVDIA", "nvdia": "NVDIA", "nvda": "NVDIA",
        "apple": "APPLE", "aapl": "APPLE",
        "tesla": "TESLA", "tsla": "TESLA",
        "amazon": "AMAZON", "amzn": "AMAZON",
        "upwork": "UPWORK", "upwk": "UPWORK",
        "uber": "UBER", "lyft": "LYFT",
        "airbnb": "AIRBNB", "abnb": "AIRBNB",
        "booking": "BOOKING", "bkng": "BOOKING",
        "expedia": "EXPEDIA", "expe": "EXPEDIA",
        "coca cola": "KO", "cocacola": "KO", "coca-cola": "KO",
        "pepsi": "PEP", "pepsico": "PEP",
        "hershey": "HSY", "kraft": "KHC", "mondelez": "MDLZ", "general mills": "GIS",
        "mercadolibre": "MELI", "mercado libre": "MELI", "meli": "MELI",
        "walmart": "WMT", "wmt": "WMT", "costco": "COST", "target": "TGT",
    }
    found = []
    # Buscar primero por tabs reales en cache
    for g_name, g_data in (groups_dict or {}).items():
        for tab in (g_data.get("tabs") or list(g_data.get("companies", {}).keys())):
            tc = canonical_ticker(tab)
            for cand in {str(tab).lower(), tc.lower()}:
                if len(cand) >= 2 and re.search(rf"(?<![a-z0-9]){re.escape(cand)}(?![a-z0-9])", nt):
                    if (g_name, tab) not in found:
                        found.append((g_name, tab))
    if not found:
        for kw, target_tab in friendly.items():
            if re.search(rf"(?<![a-z0-9]){re.escape(kw)}(?![a-z0-9])", nt):
                for g_name, g_data in (groups_dict or {}).items():
                    tabs = g_data.get("tabs") or list(g_data.get("companies", {}).keys())
                    for tab in tabs:
                        if tab.upper() == target_tab or canonical_ticker(tab) == canonical_ticker(target_tab):
                            if (g_name, tab) not in found:
                                found.append((g_name, tab))
    return found


_ACCOUNT_RULES_FL = [
    (("utilidad neta", "net income", "net profit", "ganancia neta", "lucro liquido", "resultat net", "jahresuberschuss", "utile netto", "純利益", "净利润", "utilidades", "ganancias", "beneficio neto", "profit"),
     "Utilidad neta", "ESTADO DE RESULTADOS",
     "Es la ganancia final que le queda a la empresa después de restar costos, gastos e impuestos.",
     "Bottom-line final profit remaining after all costs, expenses, and taxes."),
    (("utilidad bruta", "gross profit", "ganancia bruta", "lucro bruto", "marge brute", "売上総利益", "毛利"),
     "Utilidad bruta", "ESTADO DE RESULTADOS",
     "Es lo que queda tras restar a las ventas el costo directo de producir o vender.",
     "Revenue minus direct cost of goods/services sold."),
    (("utilidad operativa", "utilidad operacional", "ebit", "operating income", "ganancia operativa", "営業利益", "营业利润"),
     "Utilidad operativa", "ESTADO DE RESULTADOS",
     "Es la ganancia del negocio principal antes de intereses e impuestos (EBIT).",
     "Core operating profit before interest and taxes (EBIT)."),
    (("utilidad antes de impuestos", "antes de impuestos", "ebt", "pretax"),
     "Utilidad antes de impuestos", "ESTADO DE RESULTADOS",
     "Es la utilidad previa al pago del impuesto de renta.",
     "Profit before income taxes."),
    (("ingresos operativos", "ingresos", "ventas", "revenue", "facturacion", "sales", "receita", "chiffre d'affaires", "umsatz", "ricavi", "売上高", "营业收入"),
     "Ingresos operativos", "ESTADO DE RESULTADOS",
     "Es el total de dinero que facturó la empresa por vender sus productos o servicios.",
     "Total top-line revenue generated from core operations."),
    (("ebitda",),
     "EBITDA", "ESTADO DE RESULTADOS",
     "Mide la generación operativa de caja antes de intereses, impuestos, depreciación y amortización.",
     "Operating profit before interest, taxes, depreciation, and amortization."),
    (("upa", "eps", "utilidad por accion", "beneficio por accion", "earnings per share"),
     "UPA", "ESTADO DE RESULTADOS",
     "Es la utilidad neta dividida entre cada acción en circulación (Earnings Per Share).",
     "Net income attributable per share (EPS)."),
    (("ingreso financiero", "intereses ganados", "financial income"),
     "Ingreso financiero", "ESTADO DE RESULTADOS",
     "Son los ingresos obtenidos por rendimientos financieros o intereses a favor.",
     "Interest or financial investment income earned."),
    (("gastos financieros", "gasto financiero", "intereses pagados", "financial expense"),
     "Gastos financieros", "ESTADO DE RESULTADOS",
     "Son los intereses que paga la empresa por su deuda financiera.",
     "Interest expense paid on financial debt."),
    (("activo total", "total activos", "activos totales", "total assets", "bilanzsumme", "総資産", "总资产", "activos"),
     "Activo total", "ESTADO DE SITUACIÓN FINANCIERA",
     "Es todo lo que posee la empresa sumando activos de corto y largo plazo.",
     "Total resources owned by the company (current + non-current assets)."),
    (("activos circulantes", "activo circulante", "activos corrientes", "current assets", "流動資産", "流动资产"),
     "Activos circulantes", "ESTADO DE SITUACIÓN FINANCIERA",
     "Son los bienes y derechos líquidos o convertibles en efectivo en menos de 1 año.",
     "Assets expected to convert to cash within 12 months."),
    (("activos no circulantes", "activo no circulante", "activos fijos", "non current assets", "固定資産", "非流动资产"),
     "Activos no circulantes", "ESTADO DE SITUACIÓN FINANCIERA",
     "Son los bienes de largo plazo (propiedades, planta, equipo, intangibles, inversiones LP).",
     "Long-term assets such as property, equipment, and intangibles."),
    (("capital contable", "patrimonio", "shareholders equity", "equity", "patrimonio neto", "patrimonio liquido", "eigenkapital", "株主資本", "股东权益"),
     "Capital contable", "ESTADO DE SITUACIÓN FINANCIERA",
     "Es el valor neto que pertenece a los accionistas (Activos menos Pasivos).",
     "Net value belonging to shareholders (Assets minus Liabilities)."),
    (("utilidades retenidas", "retained earnings", "ganancias retenidas", "利益剰余金", "留存收益"),
     "Utilidades retenidas", "ESTADO DE SITUACIÓN FINANCIERA",
     "Son las ganancias acumuladas de años anteriores que no se repartieron en dividendos.",
     "Cumulative historical profits kept in the business instead of paid as dividends."),
    (("pasivos totales", "total pasivos", "total liabilities", "pasivos"),
     "Pasivos totales (calculado)", "ESTADO DE SITUACIÓN FINANCIERA",
     "Es el total de obligaciones y deudas que tiene la empresa con terceros.",
     "Total financial and operational obligations owed by the company."),
    (("pasivos circulantes", "pasivo circulante", "pasivos corrientes", "current liabilities"),
     "Pasivos circulantes (calculado)", "ESTADO DE SITUACIÓN FINANCIERA",
     "Son las deudas y cuentas por pagar que vencen en menos de 1 año.",
     "Obligations due within 12 months."),
    (("pasivos no circulantes", "pasivo no circulante", "non current liabilities"),
     "Pasivos no circulantes", "ESTADO DE SITUACIÓN FINANCIERA",
     "Son las obligaciones con vencimiento superior a 1 año.",
     "Long-term liabilities due beyond 12 months."),
    (("deuda financiera circulante", "deuda corto plazo", "deuda a corto plazo", "short term debt"),
     "Deuda financiera circulante", "ESTADO DE SITUACIÓN FINANCIERA",
     "Es la deuda bancaria o financiera que vence en el corto plazo (< 1 año).",
     "Short-term financial debt due within 1 year."),
    (("deuda financiera no circulante", "deuda largo plazo", "deuda a largo plazo", "deuda financiera", "deuda", "debt"),
     "Deuda financiera no circulante", "ESTADO DE SITUACIÓN FINANCIERA",
     "Es la deuda bancaria o bonos a largo plazo (> 1 año); arriba de ella ves la deuda financiera circulante.",
     "Long-term financial debt (> 1 year); short-term debt appears right above it."),
    (("capitalizacion", "market cap", "valor de mercado", "時価総額", "总市值"),
     "Capitalización total (fila 135)", "ESTADO DE SITUACIÓN FINANCIERA",
     "Es el valor bursátil total de la empresa en el mercado.",
     "Total stock-market equity value of the company."),
    (("flujo operativo", "cfo", "operating cash flow", "flujo de operacion", "営業キャッシュフロー", "经营活动现金流"),
     "CFO - Flujo operativo", "FLUJO DE EFECTIVO",
     "Es el efectivo real que entró o salió por la operación diaria del negocio.",
     "Actual cash generated or consumed by core day-to-day operations."),
    (("flujo de inversion", "cfi", "investing cash flow", "capex", "投資キャッシュフロー", "投资活动现金流"),
     "CFI - Flujo de inversión", "FLUJO DE EFECTIVO",
     "Muestra el efectivo usado en comprar o vender activos fijos e inversiones (CAPEX).",
     "Cash spent on or received from long-term investments and CAPEX."),
    (("flujo de financiacion", "cff", "financing cash flow", "財務キャッシュフロー", "筹资活动现金流"),
     "CFF - Flujo de financiación", "FLUJO DE EFECTIVO",
     "Muestra el efectivo por emitir/pagar deuda, recompra de acciones o pago de dividendos.",
     "Cash flows from issuing/repaying debt, buybacks, or dividends."),
]


def _buscar_cuenta_especifica(nt):
    for kws, canon_lbl, stmt_canon, exp_es, exp_en in _ACCOUNT_RULES_FL:
        for kw in kws:
            if re.search(rf"(?<![a-z0-9]){re.escape(kw)}(?![a-z0-9])", nt):
                return canon_lbl, stmt_canon, exp_es, exp_en
    return None


def _leer_serie_cuenta_cache(groups_dict, target_g, target_t, canon_lbl, lang="es", period_filter=None):
    g_data = (groups_dict or {}).get(target_g or "", {})
    res = g_data.get("companies", {}).get(target_t or "")
    if not res:
        return ""
    periods = res.get("periods", [])
    vals = res.get("data", {}).get(canon_lbl, [])
    if not periods or not vals:
        return ""
    pairs = []
    for idx, p in enumerate(periods):
        if period_filter and str(period_filter) != "Todos" and str(p) != str(period_filter):
            continue
        v = vals[idx] if idx < len(vals) else None
        if isinstance(v, (int, float)):
            pairs.append(f"{p}: {fmt(v, lang=lang)}")
    if not pairs:
        return ""
    return " | ".join(pairs[-5:])


def _fallback_interpretar_guia(texto, ctx):
    nt = _norm_ai_txt(texto)
    lang = ctx.get("lang", "es")
    groups = ctx.get("cache_groups", {})
    found_cos = _match_company_in_text(nt, groups)

    acciones = {
        "tab": None, "grupo": None, "empresa": None, "periodo": None,
        "vista_bib": None, "vista_eda": None, "benchmark": None,
        "damodaran_preset": None, "empresas_series": None,
        "comando": None, "idioma_ui": None, "resaltar": None, "fila_tabla": None,
    }

    target_g = ctx.get("group")
    target_t = ctx.get("company")
    if found_cos:
        target_g, target_t = found_cos[0][0], found_cos[0][1]
        acciones["grupo"] = target_g
        acciones["empresa"] = target_t

    # Detección de grupo explícito
    if any(k in nt for k in ("magnific", "7 mag", "tecnolog", "tech", "glorreiche", "美股七巨头", "マグニ")):
        acciones["grupo"] = "7 Magníficas"
    elif any(k in nt for k in ("marketplace", "marktplatz", "マーケット", "电商")):
        acciones["grupo"] = "Marketplaces"
    elif any(k in nt for k in ("retail", "varejo", "einzelhandel", "detail", "小売", "零售")):
        acciones["grupo"] = "Retail"

    # Detección de año específico
    m_yr = re.search(r"\b(201\d|202\d)\b", nt)
    if m_yr:
        acciones["periodo"] = m_yr.group(1)

    # Cambio de idioma UI por orden
    if any(k in nt for k in ("idioma", "language", "langue", "sprache", "lingua", "言語", "语言")) or any(
        k in nt for k in ("a ingles", "to english", "en ingles", "in english", "a espanol", "to spanish", "em portugues", "auf deutsch", "en francais", "in italiano", "日本語", "中文")
    ):
        lang_kw = [
            (("ingles", "english", "anglais", "englisch", "inglese", "英語", "英语"), "en"),
            (("espanol", "spanish", "espagnol", "spanisch", "spagnolo", "スペイン語", "西班牙语"), "es"),
            (("portugues", "portuguese", "portugais", "portugiesisch", "portoghese", "ポルトガル語", "葡萄牙语"), "pt"),
            (("frances", "french", "francais", "franzosisch", "francese", "フランス語", "法语"), "fr"),
            (("aleman", "german", "allemand", "deutsch", "tedesco", "ドイツ語", "德语"), "de"),
            (("italiano", "italian", "italien", "italienisch", "イタリア語", "意大利语"), "it"),
            (("japones", "japanese", "japonais", "japanisch", "giapponese", "日本語", "日语"), "ja"),
            (("chino", "chinese", "chinois", "chinesisch", "cinese", "中国語", "中文"), "zh"),
        ]
        for kws, lc in lang_kw:
            if any(k in nt for k in kws):
                acciones["idioma_ui"] = lc
                acciones["resaltar"] = "lang"
                break

    # Tour o ayuda inicial
    if any(k in nt for k in ("tour", "guia", "empezar", "no entiendo", "no se usar", "donde esta todo", "como funciona", "ayuda", "help", "visite", "einstieg", "guide me", "tutorial", "ツアー", "导览")):
        acciones["comando"] = "tour_start"
        resp = {
            "es": "¡Perfecto! Acabo de iniciar el Tour Guiado de 6 pasos. Te mostraré cada pestaña una por una y resaltaré los botones clave en amarillo. Usa «Sig. ▶» aquí al lado para avanzar.",
            "en": "Great! I just started the 6-step Guided Tour. I'll walk you through every tab and highlight the key buttons in yellow. Click «Next ▶» here to advance.",
            "pt": "Perfeito! Iniciei o Tour Guiado em 6 passos. Vou mostrar cada aba e destacar os botões principais em amarelo.",
            "fr": "Parfait ! J'ai lancé la visite guidée en 6 étapes avec mise en surbrillance des boutons clés.",
            "de": "Perfekt! Ich habe die 6-stufige geführte Tour gestartet und markiere alle wichtigen Schaltflächen.",
            "it": "Perfetto! Ho avviato il Tour Guidato in 6 passaggi evidenziando i comandi principali.",
            "ja": "6ステップのガイドツアーを開始しました。各画面と主要ボタンを順番にハイライト表示します。",
            "zh": "太好了！我已开启6步引导教程，将逐个展示软件界面并用黄色高亮关键按钮。",
        }.get(lang, "Tour started!")
        return {"idioma_detectado": lang, "respuesta_guia": resp, "acciones": acciones, "sugerencias": []}

    # Excel / Exportación
    is_asking_where = any(k in nt for k in ("donde", "como", "where", "how", "onde", "ou", "wo", "dove", "どこ", "哪里", "怎么"))
    if any(k in nt for k in ("excel", "xlsx", "export", "descargar hoja", "download sheet")):
        if "eda" in nt or "beta" in nt or "estad" in nt or "capm" in nt:
            acciones["tab"] = "eda"
            acciones["resaltar"] = "eda_exp"
            if not is_asking_where:
                acciones["comando"] = "export_eda"
            txt = {
                "es": "Para bajar el análisis estadístico completo (Beta, CAPM, correlaciones) a Excel, ve a la pestaña «EDA Y BETA» y pulsa el botón «Exportar EDA XLSX» que acabo de iluminar arriba a la derecha.",
                "en": "To export full statistics (Beta, CAPM, correlations) to Excel, go to «EDA & BETA» and click «Export EDA XLSX» highlighted at the top-right.",
            }.get(lang, "Export EDA XLSX is highlighted at the top-right of EDA & BETA.")
        elif any(k in nt for k in ("precio", "investing", "cotiz", "price", "株価", "股价")):
            acciones["tab"] = "precios"
            acciones["resaltar"] = "px_exp"
            if not is_asking_where:
                acciones["comando"] = "export_prices"
            txt = {
                "es": "En la pestaña «PRECIOS 5A» encontrarás arriba a la derecha el botón «Exportar Precios XLSX» (iluminado en amarillo) para guardar los precios semanales en Excel.",
                "en": "Inside «5Y PRICES», click «Export Prices XLSX» highlighted at the top-right to save weekly prices to Excel.",
            }.get(lang, "Export Prices XLSX is highlighted at top-right of 5Y Prices.")
        else:
            acciones["tab"] = "biblioteca"
            acciones["resaltar"] = "export"
            if not is_asking_where:
                acciones["comando"] = "export_xlsx"
            txt = {
                "es": "Para guardar en Excel la tabla contable o los ratios que estás viendo, pulsa «Exportar XLSX» arriba a la derecha (acabo de iluminarlo en amarillo).",
                "en": "To save the active financial table or ratios to Excel, click «Export XLSX» highlighted at the top-right.",
            }.get(lang, "Click Export XLSX highlighted at the top-right.")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    # Matriz de correlación
    if any(k in nt for k in ("correlac", "correlation", "korrelat", "heatmap", "相関", "相关")):
        acciones["tab"] = "eda"
        acciones["vista_eda"] = "corr"
        acciones["resaltar"] = "eda_views"
        txt = {
            "es": "Te llevé a «EDA y Beta → Matriz de Correlación». Aquí ves qué tanto se mueven juntas las acciones entre sí y frente al índice (-1 opuesto a +1 igual). Puedes cambiar el sector o el año arriba a la izquierda.",
            "en": "I opened «EDA & Beta → Correlation Matrix». It shows how closely stocks move together (-1 opposite to +1 in lockstep). Use the top controls to switch sector or year.",
        }.get(lang, "Opened Correlation Matrix in EDA & Beta.")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    # SML / Damodaran / CAPM
    if any(k in nt for k in ("sml", "security market", "damodaran", "capm", "tasa libre", "costo de capital")) or re.search(r"\b(rf|rm|ke)\b", nt):
        acciones["tab"] = "eda"
        acciones["vista_eda"] = "sml"
        acciones["resaltar"] = "eda_damo"
        if "nyu" in nt or "actualizar damodaran" in nt or "descargar damodaran" in nt:
            acciones["comando"] = "sync_damodaran"
        elif "aritmet" in nt or "arith" in nt:
            acciones["damodaran_preset"] = "Hist. Aritm. (1928-2025)"
        elif "implic" in nt or "2026" in nt:
            acciones["damodaran_preset"] = "Current Jan-2026 (Implied)"
        st_co = ctx.get("eda_active") or {}
        b_txt = fmt(st_co.get("beta"), lang=lang) if st_co else "-"
        ke_txt = fmt(st_co.get("capm_ke"), percent=True, lang=lang) if st_co else "-"
        co_lbl = acciones["empresa"] or ctx.get("company", "")
        txt = {
            "es": f"Te llevé a «CAPM / SML Damodaran». La línea SML compara cuánto riesgo Beta tiene cada empresa frente al retorno esperado Ke según Damodaran (tasa libre Rf + prima de mercado). Para {co_lbl}: Beta = {b_txt} y CAPM Ke = {ke_txt}. Arriba en la barra resaltada puedes cambiar entre promedios históricos o poner tu propio Rf y Rm.",
            "en": f"I opened «CAPM / SML Damodaran». The SML compares each stock's Beta risk against expected CAPM return Ke using Damodaran rates. For {co_lbl}: Beta = {b_txt}, CAPM Ke = {ke_txt}. Use the highlighted Damodaran bar above to switch presets or enter custom Rf/Rm.",
        }.get(lang, f"Opened CAPM / SML Damodaran ({co_lbl}: Beta={b_txt}, Ke={ke_txt}).")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    # Boxplot
    if any(k in nt for k in ("boxplot", "caja", "dispersion", "distribuc", "箱ひげ", "箱线")):
        acciones["tab"] = "eda"
        acciones["vista_eda"] = "boxplot"
        acciones["resaltar"] = "eda_views"
        txt = {
            "es": "Te abrí el «Boxplot Anual» en EDA y Beta: muestra en qué años tuvo mayor variación semanal la empresa elegida y cuáles son las 12 empresas con mejor Sharpe.",
            "en": "Opened «Annual Boxplot» in EDA & Beta showing weekly return spread by year and the top 12 companies by Sharpe ratio.",
        }.get(lang, "Opened Annual Boxplot in EDA & Beta.")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    # Beta / Riesgo / Sharpe / EDA general
    if any(k in nt for k in ("beta", "riesgo", "risk", "sharpe", "volatil", "drawdown", "var ", "eda", "estadist", "alpha", "jensen", "nasdaq", "sp 500", "s&p", "benchmark", "ベータ", "风险")):
        acciones["tab"] = "eda"
        acciones["vista_eda"] = "beta" if any(k in nt for k in ("beta", "riesgo", "risk", "alpha", "mayor", "menor", "highest", "lowest", "ranking")) else "resumen"
        acciones["resaltar"] = "eda_bench"
        if "nasdaq" in nt or "qqq" in nt:
            acciones["benchmark"] = "QQQ"
        elif "spy" in nt:
            acciones["benchmark"] = "SPY"
        elif "portafolio" in nt or "biblioteca" in nt:
            acciones["benchmark"] = "PORTFOLIO"
        elif "s&p" in nt or "sp500" in nt or "sp 500" in nt or "us500" in nt:
            acciones["benchmark"] = "US500"
        top_b = ctx.get("top_beta", [])
        top_s = ctx.get("top_sharpe", [])
        extra = ""
        if top_b and lang == "es":
            extra = f" · Mayor Beta ahora: {top_b[0][0]} ({fmt(top_b[0][1], lang=lang)}); menor Beta: {top_b[-1][0]} ({fmt(top_b[-1][1], lang=lang)})."
        elif top_b and lang == "en":
            extra = f" · Highest Beta: {top_b[0][0]} ({fmt(top_b[0][1], lang=lang)}); lowest Beta: {top_b[-1][0]} ({fmt(top_b[-1][1], lang=lang)})."
        txt = {
            "es": "Te llevé a «EDA y Beta». El Beta mide cuánto se mueve una acción frente al mercado (Beta > 1 = más agresiva/volátil; Beta < 1 = más defensiva). Arriba resalté el selector de Benchmark (S&P 500 o Nasdaq) y abajo tienes las tablas anuales y el ranking completo." + extra,
            "en": "I opened «EDA & Beta». Beta measures sensitivity to the market (Beta > 1 = more volatile; Beta < 1 = more defensive). Above I highlighted the Benchmark selector (S&P 500 or Nasdaq), and below are annual stats plus the full company ranking." + extra,
        }.get(lang, "Opened EDA & Beta." + extra)
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    # Precios 5 años / Investing
    if any(k in nt for k in ("precio", "precios", "investing", "cotiz", "5 ano", "5a", "5y", "sma", "price", "stock", "cours", "kurs", "prezz", "株価", "股价")):
        acciones["tab"] = "precios"
        acciones["resaltar"] = "px_sync"
        if any(k in nt for k in ("descarga", "actualiza", "sincroniz", "download", "update")):
            acciones["comando"] = "sync_prices"
        txt = {
            "es": "Te llevé a «PRECIOS 5A (Investing)». Arriba ves el resumen de cierre, retorno a 5 años y rango mínimo/máximo; en el centro el gráfico semanal con medias móviles (SMA 20w y 50w) y abajo toda la tabla semanal.",
            "en": "Opened «5Y PRICES (Investing)». Top bar shows latest close, 5Y return & range; chart displays weekly prices with SMA 20w/50w; bottom table lists every week.",
        }.get(lang, "Opened 5Y Prices.")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    # Series de tiempo
    if any(k in nt for k in ("serie", "grafico", "grafica", "chart", "time series", "comparar", "compare", "evolucion", "pagina", "時系列", "时间序列")):
        acciones["tab"] = "series"
        acciones["resaltar"] = "series_chips"
        if len(found_cos) >= 2:
            acciones["empresas_series"] = [c[1] for c in found_cos]
        txt = {
            "es": "Te abrí «SERIES DE TIEMPO». Aquí ves gráficos de línea comparando varias empresas en 11 páginas (puedes usar los botones 1..11 o las flechas del teclado). Arriba resalté los chips de empresas para encender, apagar o agregar compañías de otros sectores.",
            "en": "Opened «TIME SERIES». Browse 11 pages of multi-company charts using the top page numbers or arrow keys. Use the highlighted company chips above to toggle or add companies.",
        }.get(lang, "Opened Time Series.")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    # Análisis sectorial
    if any(k in nt for k in ("sectorial", "sector", "industria", "competencia", "peer", "promedio sector", "industry", "セクター", "行业")):
        acciones["tab"] = "sectorial"
        acciones["resaltar"] = "group"
        txt = {
            "es": "Te llevé a «ANÁLISIS SECTORIAL». Esta tabla enfrenta todas las empresas del grupo elegido una al lado de la otra y calcula la Media Sectorial en la última columna. Cambia el sector arriba donde te resalté.",
            "en": "Opened «SECTOR ANALYSIS». It compares all companies in the active group side by side with the Sector Average in the final column. Change sector using the highlighted dropdown above.",
        }.get(lang, "Opened Sector Analysis.")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    # Outputs financieros
    if any(k in nt for k in ("output", "resumen historico", "promedio", "summary", "サマリー", "汇总")):
        acciones["tab"] = "outputs"
        acciones["resaltar"] = "company"
        txt = {
            "es": "Te abrí «OUTPUTS FINANCIEROS». Aquí se condensan en una sola vista todos los promedios históricos (crecimiento horizontal, peso vertical y ratios) de la empresa activa.",
            "en": "Opened «FINANCIAL OUTPUTS», condensing historical Horizontal, Vertical, and Ratio averages for the active company.",
        }.get(lang, "Opened Financial Outputs.")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    # Ratios / Horizontal / Vertical / Balance / Datos
    if any(k in nt for k in ("ratio", "roe", "roa", "margen", "margin", "liquidez", "current", "endeuda", "debt", "dupont", "rentab", "profitab", "比率", "指标")):
        acciones["tab"] = "biblioteca"
        acciones["vista_bib"] = "Ratios"
        acciones["resaltar"] = "views"
        txt = {
            "es": "Te llevé a «Biblioteca → Ratios». Aquí encuentras si la empresa es rentable (Margen Neto, ROE, ROA), si tiene liquidez para pagar sus deudas de corto plazo (Liquidez corriente > 1) y qué tan endeudada está (D/E).",
            "en": "Opened «Library → Ratios». Here you can check profitability (Net Margin, ROE, ROA), short-term liquidity (Current Ratio), and leverage (Debt-to-Equity).",
        }.get(lang, "Opened Financial Ratios.")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    if any(k in nt for k in ("horizontal", "crecim", "variac", "growth", "yoy")):
        acciones["tab"] = "biblioteca"
        acciones["vista_bib"] = "Horizontal"
        acciones["resaltar"] = "views"
        txt = {
            "es": "Te puse en vista «Horizontal»: muestra cuánto creció o cayó cada cuenta año contra año en porcentaje (ej. si los ingresos subieron +15% frente al año anterior).",
            "en": "Switched to «Horizontal» view: shows year-over-year percentage growth or decline for each financial line item.",
        }.get(lang, "Switched to Horizontal view.")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    if any(k in nt for k in ("vertical", "composic", "peso", "estructura", "common size")):
        acciones["tab"] = "biblioteca"
        acciones["vista_bib"] = "Vertical"
        acciones["resaltar"] = "views"
        txt = {
            "es": "Te puse en vista «Vertical»: muestra qué porcentaje del Activo Total representa cada cuenta del Balance, y qué porcentaje de los Ingresos representa cada utilidad o gasto.",
            "en": "Switched to «Vertical» view: shows every Balance Sheet item as % of Total Assets, and Income Statement lines as % of Revenue.",
        }.get(lang, "Switched to Vertical view.")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    if any(k in nt for k in ("refrescar", "nueva empresa", "drive", "sincroniz", "sync", "sheets")):
        acciones["resaltar"] = "refresh" if ("nueva" in nt or "refresc" in nt or "drive" in nt) else "sync"
        txt = {
            "es": "Arriba a la derecha te resalté los dos botones de actualización: «Refrescar Empresas» (verde) busca solo compañías o Excels nuevos agregados en Drive/Sheets sin borrar nada; «Sincronizar Todo» (azul) vuelve a descargar toda la biblioteca desde cero.",
            "en": "Look at the highlighted buttons at top-right: «Refresh Companies» (green) scans only new Drive/Sheets additions, while «Sync All» (blue) reloads the full dataset.",
        }.get(lang, "Top-right sync buttons highlighted.")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": []}

    # Detección de cuenta contable / estado financiero específico
    acct_hit = _buscar_cuenta_especifica(nt)
    if acct_hit is not None:
        canon_lbl, stmt_canon, exp_es, exp_en = acct_hit
        stmt_loc = TERMS_I18N.get(stmt_canon, {}).get(lang, stmt_canon)
        lbl_loc = TERMS_I18N.get(canon_lbl, {}).get(lang, canon_lbl)
        acciones["tab"] = "biblioteca"
        acciones["vista_bib"] = "Datos"
        acciones["resaltar"] = "company" if found_cos else "views"
        acciones["fila_tabla"] = canon_lbl
        vals_txt = _leer_serie_cuenta_cache(groups, target_g, target_t, canon_lbl, lang=lang, period_filter=acciones["periodo"])
        co_lbl = target_t or ctx.get("company", "")
        stmt_order = {
            "ESTADO DE SITUACIÓN FINANCIERA": {"es": "1.ª sección (Balance General)", "en": "1st section (Balance Sheet)"}.get(lang, "1st section"),
            "ESTADO DE RESULTADOS": {"es": "2.ª sección (después del Balance General)", "en": "2nd section (below Balance Sheet)"}.get(lang, "2nd section"),
            "FLUJO DE EFECTIVO": {"es": "3.ª sección (al final de la tabla)", "en": "3rd section (bottom of the table)"}.get(lang, "3rd section"),
        }.get(stmt_canon, "")
        txt_es = (
            f"De los 3 estados financieros, «{lbl_loc}» aparece en «{stmt_loc}» ({stmt_order}) dentro de «Biblioteca → Datos financieros».\n"
            f"• Qué muestra: {exp_es}\n"
            f"• Ya seleccioné e iluminé esa fila en la tabla de {co_lbl}."
            + (f"\n• Valores de {co_lbl}: {vals_txt}" if vals_txt else "")
        )
        txt_en = (
            f"Out of the 3 financial statements, «{lbl_loc}» appears inside «{stmt_loc}» ({stmt_order}) under «Library → Financial Data».\n"
            f"• Meaning: {exp_en}\n"
            f"• I selected and scrolled right to that row for {co_lbl}."
            + (f"\n• {co_lbl} figures: {vals_txt}" if vals_txt else "")
        )
        txt = txt_es if lang == "es" else (txt_en if lang == "en" else txt_en)
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": [], "matched_rule": True}

    # Pregunta general sobre los 3 estados financieros sin cuenta específica
    if any(k in nt for k in ("3 estados", "tres estados", "estado de resultados", "balance general", "estado de situacion", "flujo de efectivo", "income statement", "balance sheet", "cash flow statement")):
        acciones["tab"] = "biblioteca"
        acciones["vista_bib"] = "Datos"
        acciones["resaltar"] = "views"
        if "flujo de efectivo" in nt or "cash flow" in nt:
            acciones["fila_tabla"] = "FLUJO DE EFECTIVO"
        elif "estado de resultados" in nt or "income statement" in nt:
            acciones["fila_tabla"] = "ESTADO DE RESULTADOS"
        else:
            acciones["fila_tabla"] = "ESTADO DE SITUACIÓN FINANCIERA"
        co_lbl = target_t or ctx.get("company", "")
        txt = {
            "es": (
                f"En «Biblioteca → Datos financieros» (empresa {co_lbl}) aparecen los 3 estados financieros en una sola tabla vertical, en este orden:\n"
                "1) ESTADO DE SITUACIÓN FINANCIERA (Balance): Activos, Pasivos, Deuda y Capital contable.\n"
                "2) ESTADO DE RESULTADOS: Ingresos, Utilidad bruta, Utilidad operativa, EBITDA y Utilidad neta.\n"
                "3) FLUJO DE EFECTIVO: CFO (operativo), CFI (inversión) y CFF (financiación).\n"
                "Ya te enfoqué la sección correspondiente en la tabla."
            ),
            "en": (
                f"Inside «Library → Financial Data» ({co_lbl}), all 3 financial statements appear top-to-bottom in one table:\n"
                "1) BALANCE SHEET: Assets, Liabilities, Debt, and Equity.\n"
                "2) INCOME STATEMENT: Revenue, Gross Profit, Operating Income, EBITDA, and Net Income.\n"
                "3) CASH FLOW STATEMENT: CFO, CFI, and CFF.\n"
                "I scrolled directly to that section for you."
            ),
        }.get(lang, f"All 3 financial statements are shown in «Library → Financial Data» for {co_lbl}.")
        return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": [], "matched_rule": True}

    # Balance / catch-all
    acciones["tab"] = "biblioteca"
    acciones["vista_bib"] = "Datos"
    acciones["resaltar"] = "company" if found_cos else "views"
    co_shown = acciones["empresa"] or ctx.get("company", "")
    txt = {
        "es": f"Te muestro los Estados Financieros de {co_shown} en «Biblioteca → Datos financieros» (Balance General, Estado de Resultados y Flujo de Efectivo). Arriba resalté el selector para cambiar empresa o período, y los botones para ver Horizontal, Vertical o Ratios.",
        "en": f"Showing Financial Statements for {co_shown} in «Library → Financial Data» (Balance Sheet, Income Statement, Cash Flow). Use the highlighted controls above to switch company, period, or view.",
    }.get(lang, f"Showing {co_shown} in Financial Library.")
    is_open_q = "?" in texto or any(k in nt for k in ("cual", "como", "donde", "por que", "que es", "que significa", "explica", "what", "which", "where", "why", "how", "explain"))
    wants_open_only = bool(found_cos) and not is_open_q
    return {"idioma_detectado": lang, "respuesta_guia": txt, "acciones": acciones, "sugerencias": [], "matched_rule": wants_open_only}


OLLAMA_TAGS_URL_FL = "http://127.0.0.1:11434/api/tags"
OLLAMA_GEN_URL_FL = "http://127.0.0.1:11434/api/generate"
OLLAMA_DEFAULT_FL = "ollama/qwen2.5:3b"


def _listar_modelos_ollama_fl():
    try:
        req = urllib.request.Request(OLLAMA_TAGS_URL_FL, headers={"Accept": "application/json"})
        with urllib.request.urlopen(req, timeout=2) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        return [f"ollama/{m['name']}" for m in (data.get("models") or []) if m.get("name")]
    except Exception:
        return []


def _calentar_ollama_fl(modelo=OLLAMA_DEFAULT_FL):
    try:
        nombre = modelo.split("ollama/", 1)[1] if str(modelo).startswith("ollama/") else str(modelo)
        carga = json.dumps({"model": nombre, "prompt": "", "keep_alive": "30m"}).encode("utf-8")
        req = urllib.request.Request(OLLAMA_GEN_URL_FL, data=carga, headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            resp.read()
    except Exception:
        pass


def _ollama_generar_rapido(prompt, modelo=OLLAMA_DEFAULT_FL, timeout=30, stream_cb=None):
    nombre = modelo.split("ollama/", 1)[1] if str(modelo).startswith("ollama/") else (modelo or "qwen2.5:3b")
    use_stream = stream_cb is not None
    carga = json.dumps({
        "model": nombre,
        "prompt": prompt,
        "stream": use_stream,
        "keep_alive": "30m",
        "options": {"temperature": 0.2, "num_ctx": 1024, "num_predict": 120},
    }).encode("utf-8")
    req = urllib.request.Request(OLLAMA_GEN_URL_FL, data=carga, headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        if not use_stream:
            data = json.loads(resp.read().decode("utf-8"))
            return (data.get("response") or "").strip()
        parts = []
        for raw_ln in resp:
            ln = raw_ln.decode("utf-8", errors="ignore").strip()
            if not ln:
                continue
            chunk_obj = json.loads(ln)
            tok = chunk_obj.get("response") or ""
            if tok:
                parts.append(tok)
                stream_cb(tok)
            if chunk_obj.get("done"):
                break
        return "".join(parts).strip()


def _construir_prompt_ollama_breve(texto, ctx):
    lang_ui = ctx.get("lang", "es")
    lang_names = {
        "es": "español", "en": "English", "pt": "português", "fr": "français",
        "de": "Deutsch", "it": "italiano", "ja": "日本語", "zh": "简体中文",
    }
    target_lang = lang_names.get(lang_ui, "español")
    s_full = ctx.get("summary", {})
    co = s_full.get("active_company") or ""
    grp = s_full.get("active_group") or ""
    rats = s_full.get("active_latest_ratios") or {}
    rat_str = ", ".join(f"{k}={v}" for k, v in list(rats.items())[:4])
    accts = s_full.get("active_key_accounts") or {}
    acc_str = ", ".join(f"{k}:{list(v.items())[-1][0]}={list(v.items())[-1][1]}" for k, v in list(accts.items())[:4] if v)
    return (
        f"Eres Guía IA de Financial Library Pro. Contexto: sector={grp}, empresa={co}, "
        f"datos=[{acc_str}], ratios=[{rat_str}]. "
        f"Responde en {target_lang} claro para principiantes en máximo 3 frases directas.\n"
        f"Pregunta: {str(texto or '').strip()[:800]}"
    )


def _es_pregunta_abierta_ia(texto):
    nt = _norm_ai_txt(texto)
    return any(k in nt for k in (
        "por que", "porque", "why", "analiza", "analyze", "recomienda", "recommend",
        "conviene", "should i", "better", "mejor inversion", "diferencia entre",
        "explica en detalle", "resumen completo", "explain why", "interpret", "opinas",
    ))


def interpretar_orden_guia_ia(texto, ctx, gwa_mod=None, modelo_ia=OLLAMA_DEFAULT_FL, instant=False):
    """Usa ruta instantánea (<2ms) para navegación y Ollama local rápido (~3s) para preguntas abiertas."""
    fb = _fallback_interpretar_guia(texto, ctx)
    # 1. Ruta instantánea: botones rápidos o comandos directos de navegación/acción
    if instant or (fb.get("matched_rule", True) and not _es_pregunta_abierta_ia(texto)):
        return fb, ""

    lang_ui = ctx.get("lang", "es")
    acciones_base = fb.get("acciones") if fb.get("matched_rule") else {
        "tab": None, "grupo": fb.get("acciones", {}).get("grupo"), "empresa": fb.get("acciones", {}).get("empresa"),
        "periodo": None, "vista_bib": None, "fila_tabla": None, "vista_eda": None, "benchmark": None,
        "damodaran_preset": None, "empresas_series": None, "comando": None, "idioma_ui": None, "resaltar": None,
    }

    try:
        aviso = ""
        if str(modelo_ia).startswith("ollama/") or gwa_mod is None:
            prompt_lean = _construir_prompt_ollama_breve(texto, ctx)
            try:
                resp_txt = _ollama_generar_rapido(prompt_lean, modelo=modelo_ia, timeout=30)
                if not resp_txt:
                    raise ValueError("Empty Ollama response")
                return {
                    "idioma_detectado": lang_ui,
                    "respuesta_guia": resp_txt,
                    "acciones": acciones_base,
                    "sugerencias": [],
                }, ""
            except Exception:
                if gwa_mod is not None and hasattr(gwa_mod, "_ia_generar"):
                    bruto, aviso = gwa_mod._ia_generar(prompt_lean, modelo="opencode/deepseek-v4.1-flash-free", timeout=20)
                    return {"idioma_detectado": lang_ui, "respuesta_guia": bruto.strip(), "acciones": acciones_base, "sugerencias": []}, aviso
                raise
        else:
            prompt_lean = _construir_prompt_ollama_breve(texto, ctx)
            bruto, aviso = gwa_mod._ia_generar(prompt_lean, modelo=modelo_ia, timeout=20)
            return {
                "idioma_detectado": lang_ui,
                "respuesta_guia": bruto.strip() or fb.get("respuesta_guia", ""),
                "acciones": acciones_base,
                "sugerencias": [],
            }, aviso
    except Exception as exc:
        return fb, f"Modo guía local ({exc})."

TICKER_ALIASES = {
    "GOOGLE": "GOOGL",
    "APPLE": "AAPL",
    "TESLA": "TSLA",
    "AMAZON": "AMZN",
    "NVDIA": "NVDA",
    "UPWORK": "UPWK",
    "AIRBNB": "ABNB",
    "BOOKING": "BKNG",
    "EXPEDIA": "EXPE",
}


def canonical_ticker(company_name):
    name = str(company_name or "").strip().upper()
    m = re.match(r"^FINANCIEROS_+([A-Z0-9.\-]+?)(?:_+\d+)?$", name)
    if m:
        name = m.group(1)
    return TICKER_ALIASES.get(name, name)

SHEETS = {
    "7 Magníficas": {
        "source": "spreadsheet",
        "id": "1MFnRkRkvAquj1oCbeaG4uU77wFh0oOpfmFD5mlu8keg",
        "description": "Estados financieros — 7 Magníficas",
        "known_tabs": ["GOOGLE", "MSFT", "META", "NVDIA", "APPLE", "TESLA", "AMAZON"],
    },
    "Marketplaces": {
        "source": "spreadsheet",
        "id": "1m2nm4qCo71rwAElI19AQQMPJ6dA-JfCj8uX-9jNAe3c",
        "description": "Estados financieros — Marketplaces",
        "known_tabs": ["UPWORK", "UBER", "LYFT", "AIRBNB", "BOOKING", "EXPEDIA", "AMAZON"],
    },
    "Retail": {
        "source": "drive_folder",
        "id": "1CqWTx8AhftCgcasze0goh_YNXkyIUBsQ",
        "description": "Estados financieros — Retail",
        "known_tabs": ["GIS", "HSY", "KHC", "KO", "MDLZ", "PEP"],
    },
}

SKIP_TABS = {"RESUMEN", "SECTOR", "ANALISIS SECTORIAL", "ANALISIS_SECTORIAL"}

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]

FIRST_ROW = 4
LAST_ROW = 361
PERIOD_COLUMNS = range(2, 13)  # C:M dentro de A:M

# Tema corporativo (Menu Maestro Pro)
BG = "#0F172A"
PANEL = "#111827"
CARD = "#1F2937"
CARD_HI = "#273449"
TEXT = "#E5E7EB"
MUTED = "#9CA3AF"
ACCENT = "#2563EB"
ACCENT_HI = "#1D4ED8"
OK = "#10B981"
WARN = "#F59E0B"
DANGER = "#EF4444"
CYAN = "#06B6D4"
PURPLE = "#8B5CF6"
BORDER = "#334155"
SECTION_BG = "#1E3A5F"

BENCHMARK_PAIR_IDS = {
    "US500": {"pair_id": "166", "exchange": "NYSE", "description": "S&P 500"},
    "SPY": {"pair_id": "525", "exchange": "NYSE", "description": "SPDR S&P 500 ETF Trust"},
    "QQQ": {"pair_id": "651", "exchange": "NASDAQ", "description": "Invesco QQQ Trust"},
}

EDA_VIEWS = [
    ("Resumen Empresa", "resumen"),
    ("Beta y Riesgo-Retorno", "beta"),
    ("CAPM / SML Damodaran", "sml"),
    ("Boxplot Anual", "boxplot"),
    ("Matriz Correlación", "corr"),
]

DAMODARAN_URL = "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/histretSP.html"

DAMODARAN_PRESETS = {
    "Hist. Geom. (1928-2025)": {"rf": 0.0453, "rm": 0.1002, "nota": "10Y T.Bond & S&P 500 Geom. (98 años)"},
    "Hist. Aritm. (1928-2025)": {"rf": 0.0482, "rm": 0.1186, "nota": "10Y T.Bond & S&P 500 Aritm. (98 años)"},
    "Actual Ene-2026 (Implícito)": {"rf": 0.0418, "rm": 0.0841, "nota": "T.Bond 4.18% + Implied ERP 4.23%"},
    "Personalizado": {"rf": 0.0453, "rm": 0.1002, "nota": "Tasa libre de riesgo y mercado manual"},
}

SERIES_COLORS = [
    "#38BDF8",
    "#10B981",
    "#F59E0B",
    "#EF4444",
    "#A78BFA",
    "#F472B6",
    "#34D399",
    "#FB923C",
    "#60A5FA",
    "#FBBF24",
    "#C084FC",
    "#2DD4BF",
    "#FB7185",
    "#A3E635",
    "#818CF8",
    "#E879F9",
]

METRICS = [
    ("ESTADO DE SITUACIÓN FINANCIERA", None),
    ("Activo total", 10),
    ("Activos circulantes", 11),
    ("Activos no circulantes", 36),
    ("Capital contable", 115),
    ("Utilidades retenidas", 120),
    ("Pasivos totales (calculado)", "TOTAL_LIABILITIES"),
    ("Pasivos no circulantes", "NONCURRENT_LIABILITIES"),
    ("Pasivos circulantes (calculado)", "CURRENT_LIABILITIES"),
    ("Deuda financiera circulante", 81),
    ("Deuda financiera no circulante", 94),
    ("Capitalización total (fila 135)", 135),
    ("", None),
    ("ESTADO DE RESULTADOS", None),
    ("Ingresos operativos", 140),
    ("Utilidad bruta", 144),
    ("Utilidad operativa", 184),
    ("Utilidad antes de impuestos", 201),
    ("Utilidad neta", 205),
    ("UPA", 219),
    ("Ingreso financiero", 235),
    ("Gastos financieros", 236),
    ("EBITDA", 242),
    ("", None),
    ("FLUJO DE EFECTIVO", None),
    ("CFO - Flujo operativo", 245),
    ("CFI - Flujo de inversión", 290),
    ("CFF - Flujo de financiación", 315),
]


def _preparar_ssl_windows():
    """Combina certifi + almacenes ROOT/CA de Windows para evitar SSLCertVerificationError."""
    pems = []
    if certifi is not None:
        try:
            pems.append(Path(certifi.where()).read_text(encoding="utf-8", errors="ignore"))
        except Exception:
            pass
    for store in ("ROOT", "CA"):
        try:
            for cert, encoding, _trust in ssl.enum_certificates(store):
                if encoding == "x509_asn":
                    pems.append(ssl.DER_cert_to_PEM_cert(cert))
        except Exception:
            continue
    if pems:
        CA_BUNDLE_PATH.write_text("\n".join(pems), encoding="utf-8")
        os.environ["REQUESTS_CA_BUNDLE"] = str(CA_BUNDLE_PATH)
        os.environ["SSL_CERT_FILE"] = str(CA_BUNDLE_PATH)


def credentials_path():
    env_path = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS", "").strip()
    if env_path:
        return Path(env_path).expanduser()
    config = Path(__file__).with_name("config.json")
    if config.exists():
        try:
            obj = json.loads(config.read_text(encoding="utf-8"))
            p = obj.get("service_account_json") or obj.get("credentials_file")
            if p:
                return Path(p).expanduser()
        except Exception:
            pass
    candidate = Path(__file__).with_name("service_account.json")
    if candidate.exists():
        return candidate

    shared = Path(
        r"C:\Users\mlope\Desktop\SOLUCIONES\PROYECTOS\CALCULADORA DE REMESAS"
        r"\P2P AUTOMATIC RATES\sheets\excellent-shard-465213-q9-e91815eadf08.json"
    )
    if shared.exists():
        return shared
    return None


def clean_number(value):
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        s = value.strip()
        if s in {"", "-", "—", "N/A", "n/a"}:
            return None
        negative = s.startswith("(") and s.endswith(")")
        s = (
            s.replace("$", "")
            .replace("€", "")
            .replace("£", "")
            .replace("%", "")
            .replace(",", "")
            .replace("(", "")
            .replace(")", "")
            .strip()
        )
        try:
            n = float(s)
            return -n if negative else n
        except ValueError:
            return None
    return None


def safe_div(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and b != 0:
        return a / b
    return None


def fmt(v, percent=False, multiple=False, lang="es", dec=2, currency=False, signed=False):
    na_map = {"en": "N/A", "ja": "N/A", "zh": "N/A", "de": "k.A."}
    if v is None:
        return na_map.get(lang, "N/D")
    if isinstance(v, str):
        return v
    sign_fmt = "+" if signed else ""
    if percent:
        raw = f"{v * 100:{sign_fmt},.{dec}f}%"
    elif multiple:
        raw = f"{v:{sign_fmt},.{dec}f}x"
    elif currency:
        neg = v < 0
        raw_abs = f"{abs(v):,.{dec}f}"
        pref = "-" if neg else ("+" if (signed and v > 0) else "")
        raw = f"{pref}${raw_abs}"
    else:
        raw = f"{v:{sign_fmt},.{dec}f}"

    if lang in ("pt", "de", "it"):
        raw = raw.replace(",", "\x00").replace(".", ",").replace("\x00", ".")
    elif lang == "fr":
        raw = raw.replace(",", " ").replace(".", ",")
        if percent:
            raw = raw[:-1] + " %"
    return raw


def _parse_company_values(group, tab_name, values):
    periods_row = values[3] if len(values) > 3 else []
    periods = []
    for c in PERIOD_COLUMNS:
        label = periods_row[c] if c < len(periods_row) else None
        periods.append(str(label).strip() if label not in (None, "") else f"Periodo {c - 1}")

    def cell(abs_row, abs_col):
        idx = abs_row - FIRST_ROW
        if idx < 0 or idx >= len(values) or abs_col >= len(values[idx]):
            return None
        return clean_number(values[idx][abs_col])

    data = {}
    for label, row in METRICS:
        if row is None:
            continue
        if isinstance(row, int):
            data[label] = [cell(row, c) for c in PERIOD_COLUMNS]
        elif row == "TOTAL_LIABILITIES":
            data[label] = [
                (a - e) if a is not None and e is not None else None
                for a, e in zip(
                    [cell(10, c) for c in PERIOD_COLUMNS],
                    [cell(115, c) for c in PERIOD_COLUMNS],
                )
            ]
        elif row == "NONCURRENT_LIABILITIES":
            vals = []
            for c in PERIOD_COLUMNS:
                parts = [cell(r, c) for r in (94, 97, 113)]
                vals.append(sum(parts) if all(x is not None for x in parts) else None)
            data[label] = vals
        elif row == "CURRENT_LIABILITIES":
            total = data.get("Pasivos totales (calculado)", [])
            noncurrent = data.get("Pasivos no circulantes", [])
            data[label] = [
                (a - b) if a is not None and b is not None else None
                for a, b in zip(total, noncurrent)
            ]

    return {
        "group": group,
        "company": tab_name,
        "periods": periods,
        "data": data,
        "worksheet": tab_name,
    }


def _extract_ticker_from_filename(filename):
    """Extrae el ticker desde nombres como Financieros_GIS_20261213225828.xlsx."""
    m = re.match(r"^Financieros_+([A-Za-z0-9.\-]+?)(?:_+\d+)?\.xlsx$", filename.strip(), re.IGNORECASE)
    if m:
        return m.group(1).upper()
    return Path(filename).stem.upper()


class GoogleSheetsReader:
    def __init__(self):
        if gspread is None or Credentials is None:
            raise RuntimeError("Instala las dependencias: pip install gspread google-auth openpyxl")
        path = credentials_path()
        if not path or not path.is_file():
            raise FileNotFoundError(
                "No se encontro el JSON de la cuenta de servicio. Define "
                "GOOGLE_APPLICATION_CREDENTIALS o coloca service_account.json "
                "junto a Financial_Library.py."
            )
        _preparar_ssl_windows()
        self.creds = Credentials.from_service_account_file(str(path), scopes=SCOPES)
        self.client = gspread.authorize(self.creds)

    def _drive_headers(self):
        if GoogleAuthRequest is not None and not self.creds.valid:
            self.creds.refresh(GoogleAuthRequest())
        elif not self.creds.token:
            import google.auth.transport.requests
            self.creds.refresh(google.auth.transport.requests.Request())
        return {"Authorization": f"Bearer {self.creds.token}"}

    def _list_drive_folder(self, folder_id):
        headers = self._drive_headers()
        resp = requests.get(
            "https://www.googleapis.com/drive/v3/files",
            headers=headers,
            params={
                "q": f"'{folder_id}' in parents and trashed = false",
                "fields": "files(id, name, mimeType, modifiedTime)",
                "includeItemsFromAllDrives": "true",
                "supportsAllDrives": "true",
                "pageSize": 100,
            },
            timeout=30,
        )
        resp.raise_for_status()
        return resp.json().get("files", [])

    def _download_drive_file_company(self, group, file_obj):
        fid = file_obj["id"]
        fname = file_obj.get("name", "")
        mtype = file_obj.get("mimeType", "")

        if mtype == "application/vnd.google-apps.spreadsheet":
            sh = self.client.open_by_key(fid)
            ws = next((w for w in sh.worksheets() if w.title.strip().upper() not in SKIP_TABS), None)
            if ws is None:
                return None, None
            ticker = _extract_ticker_from_filename(fname)
            values = ws.get(f"A{FIRST_ROW}:M{LAST_ROW}", value_render_option="UNFORMATTED_VALUE")
            return ticker, _parse_company_values(group, ticker, values)

        if fname.lower().endswith(".xlsx") or "spreadsheetml.sheet" in mtype:
            dl = requests.get(
                f"https://www.googleapis.com/drive/v3/files/{fid}?alt=media",
                headers=self._drive_headers(),
                timeout=30,
            )
            dl.raise_for_status()
            wb = load_workbook(io.BytesIO(dl.content), data_only=True)
            ws = wb[wb.sheetnames[0]]
            values = [
                list(row)
                for row in ws.iter_rows(
                    min_row=FIRST_ROW,
                    max_row=min(LAST_ROW, ws.max_row),
                    min_col=1,
                    max_col=13,
                    values_only=True,
                )
            ]
            ticker = _extract_ticker_from_filename(fname)
            return ticker, _parse_company_values(group, ticker, values)

        return None, None

    def fetch_drive_folder_batch(self, group, folder_id, existing_group=None):
        """Descarga o refresca archivos de una carpeta Drive. Retorna (tabs, companies, drive_files, nuevas, actualizadas)."""
        if requests is None or load_workbook is None:
            raise RuntimeError("Instala las dependencias: pip install requests openpyxl")

        files = self._list_drive_folder(folder_id)
        prev_companies = dict((existing_group or {}).get("companies", {}))
        prev_meta = dict((existing_group or {}).get("drive_files", {}))

        companies = {}
        drive_files = {}
        nuevas = []
        actualizadas = []

        for f in files:
            fname = f.get("name", "")
            mtype = f.get("mimeType", "")
            if mtype != "application/vnd.google-apps.spreadsheet" and not (
                fname.lower().endswith(".xlsx") or "spreadsheetml.sheet" in mtype
            ):
                continue

            ticker = _extract_ticker_from_filename(fname)
            fid = f["id"]
            mtime = f.get("modifiedTime", "")
            old_m = prev_meta.get(ticker, {})

            if (
                existing_group is not None
                and ticker in prev_companies
                and old_m.get("id") == fid
                and old_m.get("modifiedTime") == mtime
            ):
                companies[ticker] = prev_companies[ticker]
            else:
                parsed_ticker, parsed_data = self._download_drive_file_company(group, f)
                if not parsed_ticker or parsed_data is None:
                    continue
                ticker = parsed_ticker
                companies[ticker] = parsed_data
                if ticker in prev_companies:
                    actualizadas.append(ticker)
                else:
                    nuevas.append(ticker)

            drive_files[ticker] = {"id": fid, "modifiedTime": mtime, "name": fname}

        company_tabs = sorted(companies.keys())
        return company_tabs, companies, drive_files, sorted(nuevas), sorted(actualizadas)

    def fetch_group_batch(self, group):
        """Descarga TODAS las empresas de un grupo (Sheet en lote o carpeta Drive) de una vez."""
        cfg = SHEETS[group]
        if cfg.get("source") == "drive_folder":
            tabs, companies, drive_files, _n, _a = self.fetch_drive_folder_batch(group, cfg["id"], existing_group=None)
            return tabs, companies, drive_files

        sh = self.client.open_by_key(cfg["id"])
        all_tabs = [ws.title for ws in sh.worksheets()]
        company_tabs = [t for t in all_tabs if t.strip().upper() not in SKIP_TABS]
        if not company_tabs:
            return [], {}, {}

        ranges = [f"'{t}'!A{FIRST_ROW}:M{LAST_ROW}" for t in company_tabs]
        resp = sh.values_batch_get(ranges, params={"valueRenderOption": "UNFORMATTED_VALUE"})
        value_ranges = resp.get("valueRanges", [])

        companies = {}
        for idx, tab in enumerate(company_tabs):
            values = value_ranges[idx].get("values", []) if idx < len(value_ranges) else []
            companies[tab] = _parse_company_values(group, tab, values)
        return company_tabs, companies, {}

    def refresh_incremental(self, existing_cache, progress_cb=None):
        """Captura empresas nuevas (o Excels modificados en Drive) sin re-descargar lo que no cambio."""
        prev_groups = (existing_cache or {}).get("groups", {})
        new_cache = {"synced_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "groups": {}}
        nuevas_total = []
        actualizadas_total = []

        groups = list(SHEETS.keys())
        for idx, group in enumerate(groups, start=1):
            if progress_cb:
                progress_cb(f"Revisando nuevas empresas en {group} ({idx}/{len(groups)})...")
            cfg = SHEETS[group]
            prev_g = prev_groups.get(group)

            if cfg.get("source") == "drive_folder":
                tabs, companies, drive_files, nuevas, act = self.fetch_drive_folder_batch(
                    group, cfg["id"], existing_group=prev_g
                )
                new_cache["groups"][group] = {
                    "tabs": tabs,
                    "companies": companies,
                    "drive_files": drive_files,
                }
                nuevas_total.extend((group, t) for t in nuevas)
                actualizadas_total.extend((group, t) for t in act)
            else:
                sh = self.client.open_by_key(cfg["id"])
                all_tabs = [ws.title for ws in sh.worksheets()]
                company_tabs = [t for t in all_tabs if t.strip().upper() not in SKIP_TABS]
                prev_comp = dict((prev_g or {}).get("companies", {}))
                faltantes = [t for t in company_tabs if t not in prev_comp]
                companies = {t: prev_comp[t] for t in company_tabs if t in prev_comp}
                if faltantes:
                    ranges = [f"'{t}'!A{FIRST_ROW}:M{LAST_ROW}" for t in faltantes]
                    resp = sh.values_batch_get(ranges, params={"valueRenderOption": "UNFORMATTED_VALUE"})
                    vrs = resp.get("valueRanges", [])
                    for i, tab in enumerate(faltantes):
                        vals = vrs[i].get("values", []) if i < len(vrs) else []
                        companies[tab] = _parse_company_values(group, tab, vals)
                        nuevas_total.append((group, tab))
                new_cache["groups"][group] = {"tabs": company_tabs, "companies": companies}

        return new_cache, nuevas_total, actualizadas_total

    def fetch_all(self, progress_cb=None):
        """Descarga todos los grupos en una sola sincronizacion y retorna la estructura de cache."""
        cache = {"synced_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "groups": {}}
        groups = list(SHEETS.keys())
        for idx, group in enumerate(groups, start=1):
            if progress_cb:
                progress_cb(f"Descargando {group} ({idx}/{len(groups)}) desde Google...")
            tabs, companies, drive_files = self.fetch_group_batch(group)
            entry = {"tabs": tabs, "companies": companies}
            if drive_files:
                entry["drive_files"] = drive_files
            cache["groups"][group] = entry
        return cache


class InvestingPricesClient:
    """Extrae precios semanales (ultimos 5 anos) directamente desde Investing.com y los guarda en JSON."""

    TVC_SEARCH_URL = (
        "https://tvc4.investing.com/0a4c7a95f3c4213191bb98c7273b2f5f/"
        "1734200000/1/1/8/search"
    )
    HIST_URL = "https://api.investing.com/api/financialdata/historical/{pair_id}"

    def __init__(self):
        if requests is None:
            raise RuntimeError("Instala requests para descargar precios de Investing.com")
        _preparar_ssl_windows()
        self.session = requests.Session()
        self.headers_tvc = {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
            ),
            "Referer": "https://www.investing.com/",
        }
        self.headers_api = {
            **self.headers_tvc,
            "Accept": "application/json, text/plain, */*",
            "domain-id": "www",
        }

    def resolve_pair_id(self, symbol, pair_ids_cache):
        sym = canonical_ticker(symbol)
        if sym in BENCHMARK_PAIR_IDS:
            info = dict(BENCHMARK_PAIR_IDS[sym])
            pair_ids_cache[sym] = info
            return info
        if sym in pair_ids_cache and pair_ids_cache[sym].get("pair_id"):
            return pair_ids_cache[sym]

        resp = self.session.get(
            self.TVC_SEARCH_URL,
            headers=self.headers_tvc,
            params={"limit": 15, "query": sym, "type": "Stock", "exchange": ""},
            timeout=15,
        )
        resp.raise_for_status()
        items = resp.json()
        if not isinstance(items, list) or not items:
            return None

        match = next(
            (
                x for x in items
                if str(x.get("symbol", "")).upper() == sym
                and x.get("exchange") in ("NYSE", "NASDAQ")
            ),
            next(
                (x for x in items if str(x.get("symbol", "")).upper() == sym),
                items[0],
            ),
        )
        info = {
            "pair_id": str(match["ticker"]),
            "exchange": match.get("exchange", ""),
            "description": match.get("description", sym),
        }
        pair_ids_cache[sym] = info
        return info

    @staticmethod
    def _num(val):
        if val is None or val == "":
            return None
        if isinstance(val, (int, float)):
            return float(val)
        s = str(val).replace(",", "").replace("%", "").strip()
        try:
            return float(s)
        except ValueError:
            return None

    def fetch_weekly_5y(self, company_name, pair_ids_cache):
        sym = canonical_ticker(company_name)
        info = self.resolve_pair_id(sym, pair_ids_cache)
        if not info:
            raise ValueError(f"No se encontro '{sym}' en Investing.com")

        end_dt = datetime.now().date()
        start_dt = end_dt - timedelta(days=365 * 5)
        resp = self.session.get(
            self.HIST_URL.format(pair_id=info["pair_id"]),
            headers=self.headers_api,
            params={
                "start-date": start_dt.isoformat(),
                "end-date": end_dt.isoformat(),
                "time-frame": "Weekly",
                "add-missing-rows": "false",
            },
            timeout=20,
        )
        resp.raise_for_status()
        payload = resp.json()
        raw_rows = payload.get("data", []) if isinstance(payload, dict) else []

        rows = []
        for item in raw_rows:
            ts = str(item.get("rowDateTimestamp") or "")[:10]
            if not ts:
                continue
            rows.append({
                "date": ts,
                "open": self._num(item.get("last_open")),
                "high": self._num(item.get("last_max")),
                "low": self._num(item.get("last_min")),
                "close": self._num(item.get("last_close")),
                "volume": self._num(item.get("volumeRaw")),
                "change_pct": self._num(item.get("change_precent")),
            })
        rows.sort(key=lambda r: r["date"])

        return {
            "symbol": sym,
            "pair_id": info["pair_id"],
            "exchange": info.get("exchange", ""),
            "description": info.get("description", sym),
            "updated_at": end_dt.isoformat(),
            "rows": rows,
        }

    def sync_prices(self, company_names, existing_cache=None, force=False, progress_cb=None):
        cache = json.loads(json.dumps(existing_cache)) if existing_cache else {}
        pair_ids = dict(cache.get("pair_ids", {}))
        prices = dict(cache.get("prices", {}))

        # Deduplicar por ticker canonico (ej. AMAZON en ambos grupos = AMZN una sola vez)
        symbols = []
        seen = set()
        for name in list(company_names) + ["US500", "QQQ"]:
            sym = canonical_ticker(name)
            if sym and sym not in seen:
                seen.add(sym)
                symbols.append(sym)

        pendientes = [
            s for s in symbols
            if force or s not in prices or not prices[s].get("rows")
        ]
        errores = []
        for idx, sym in enumerate(pendientes, start=1):
            if progress_cb:
                progress_cb(f"Investing.com ({idx}/{len(pendientes)}): descargando {sym} 5Y semanal...")
            try:
                prices[sym] = self.fetch_weekly_5y(sym, pair_ids)
            except Exception as exc:
                errores.append(f"{sym}: {exc}")

        return {
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "source": "Investing.com (Weekly 5Y)",
            "pair_ids": pair_ids,
            "prices": prices,
        }, len(pendientes) - len(errores), errores


def ratio_definitions(d, i):
    def g(name):
        vals = d.get(name, [])
        return vals[i] if i < len(vals) else None

    assets, equity = g("Activo total"), g("Capital contable")
    current_assets, current_liab = g("Activos circulantes"), g("Pasivos circulantes (calculado)")
    short_debt, long_debt = g("Deuda financiera circulante"), g("Deuda financiera no circulante")
    total_liab = g("Pasivos totales (calculado)")
    revenue, gross = g("Ingresos operativos"), g("Utilidad bruta")
    op_income, net_income, ebitda = g("Utilidad operativa"), g("Utilidad neta"), g("EBITDA")
    fin_exp, cfo = g("Gastos financieros"), g("CFO - Flujo operativo")
    market_cap = g("Capitalización total (fila 135)")

    total_debt = (short_debt + long_debt) if short_debt is not None and long_debt is not None else None

    def average_balance(name):
        vals = d.get(name, [])
        if i > 0 and i < len(vals) and vals[i] is not None and vals[i - 1] is not None:
            return (vals[i] + vals[i - 1]) / 2
        return None

    avg_debt = None
    sd0, ld0 = average_balance("Deuda financiera circulante"), average_balance("Deuda financiera no circulante")
    if sd0 is not None and ld0 is not None:
        avg_debt = sd0 + ld0
    avg_equity = average_balance("Capital contable")
    avg_assets = average_balance("Activo total")
    invested_capital = (equity + total_debt) if equity is not None and total_debt is not None else None

    return [
        ("Liquidez corriente", safe_div(current_assets, current_liab), "x"),
        ("Capital de trabajo", (current_assets - current_liab) if current_assets is not None and current_liab is not None else None, "$"),
        ("D/E (deuda financiera / patrimonio)", safe_div(total_debt, equity), "x"),
        ("Endeudamiento a corto plazo", safe_div(short_debt, equity), "x"),
        ("Endeudamiento a largo plazo", safe_div(long_debt, equity), "x"),
        ("Índice de endeudamiento (pasivos / activos)", safe_div(total_liab, assets), "%"),
        ("Multiplicador de capital (activos / patrimonio)", safe_div(assets, equity), "x"),
        ("Costo de la deuda", safe_div(fin_exp, avg_debt), "%"),
        ("Margen bruto", safe_div(gross, revenue), "%"),
        ("Margen operativo", safe_div(op_income, revenue), "%"),
        ("Margen EBITDA", safe_div(ebitda, revenue), "%"),
        ("Margen neto", safe_div(net_income, revenue), "%"),
        ("ROI (utilidad operativa / capital invertido)", safe_div(op_income, invested_capital), "%"),
        ("ROE (utilidad neta / patrimonio promedio)", safe_div(net_income, avg_equity), "%"),
        ("Rotación de activos (ventas / activos promedio)", safe_div(revenue, avg_assets), "x"),
        ("Múltiplo de ventas (capitalización / ventas)", safe_div(market_cap, revenue), "x"),
        ("Múltiplo de utilidad (capitalización / utilidad neta)", safe_div(market_cap, net_income), "x"),
        ("Múltiplo de flujo operativo (capitalización / CFO)", safe_div(market_cap, cfo), "x"),
    ]


# =============================================================================
# MOTOR DE ANÁLISIS EXPLORATORIO DE DATOS (EDA) Y CÁLCULO DE BETA
# =============================================================================
def extract_weekly_returns(rows):
    """Extrae pares ordenados [(date, close)] y [(date, close, ret_sem)] de filas semanales."""
    valid = [
        (str(r.get("date", ""))[:10], float(r["close"]))
        for r in (rows or [])
        if r.get("date") and isinstance(r.get("close"), (int, float)) and float(r["close"]) > 0
    ]
    valid.sort(key=lambda x: x[0])
    out = []
    for i in range(1, len(valid)):
        _d_prev, p_prev = valid[i - 1]
        d_cur, p_cur = valid[i]
        if p_prev > 0:
            out.append((d_cur, p_cur, p_cur / p_prev - 1.0))
    return valid, out


def build_benchmark_returns(prices_map, bench_code, company_symbols=None):
    """Construye mapa {fecha: retorno_semanal} para el benchmark seleccionado."""
    if bench_code in ("US500", "SPY", "QQQ"):
        entry = (prices_map or {}).get(bench_code, {})
        _, rets = extract_weekly_returns(entry.get("rows", []))
        if rets:
            desc = BENCHMARK_PAIR_IDS.get(bench_code, {}).get("description", bench_code)
            return {d: r for d, _p, r in rets}, f"{bench_code} ({desc})"

    by_date = {}
    syms = company_symbols or [k for k in (prices_map or {}) if k not in BENCHMARK_PAIR_IDS]
    for sym in syms:
        entry = (prices_map or {}).get(sym, {})
        _, rets = extract_weekly_returns(entry.get("rows", []))
        for d, _p, r in rets:
            by_date.setdefault(d, []).append(r)
    eq_map = {d: sum(vs) / len(vs) for d, vs in by_date.items() if vs}
    return eq_map, "Portafolio Biblioteca (Equiponderado)"


def compute_period_stats(rows, bench_ret_map=None, year_filter=None, rf_annual=0.0453, rm_annual=0.1002):
    """Calcula estadisticas descriptivas EDA + Beta/CAPM/Sharpe/Alpha para todos los periodos o un ano."""
    base = _compute_base_stats(rows, year_filter=year_filter)
    return _enrich_capm_stats(base, bench_ret_map, rf_annual=rf_annual, rm_annual=rm_annual)


def _compute_base_stats(rows, year_filter=None):
    valid_prices, all_rets = extract_weekly_returns(rows)
    if year_filter and str(year_filter).isdigit():
        yr = str(year_filter)
        rets_sel = [(d, p, r) for d, p, r in all_rets if d.startswith(yr)]
        prices_yr = [(d, p) for d, p in valid_prices if d.startswith(yr)]
        prev_prices = [(d, p) for d, p in valid_prices if d < f"{yr}-01-01"]
        p_start = prev_prices[-1][1] if prev_prices else (prices_yr[0][1] if prices_yr else None)
        p_end = prices_yr[-1][1] if prices_yr else (rets_sel[-1][1] if rets_sel else None)
    else:
        rets_sel = all_rets
        p_start = valid_prices[0][1] if valid_prices else None
        p_end = valid_prices[-1][1] if valid_prices else None

    n = len(rets_sel)
    if n == 0:
        return None

    dates_r = [d for d, _p, _r in rets_sel]
    r_vals = [r for _d, _p, r in rets_sel]

    if np is not None:
        arr = np.asarray(r_vals, dtype=float)
        cum_curve = np.cumprod(1.0 + arr)
        cum_ret = float(cum_curve[-1] - 1.0)
        peaks = np.maximum.accumulate(np.insert(cum_curve, 0, 1.0))
        dd_curve = (np.insert(cum_curve, 0, 1.0) / peaks) - 1.0
        max_dd = float(np.min(dd_curve))
        mean_w = float(np.mean(arr))
        med_w = float(np.median(arr))
        std_w = float(np.std(arr, ddof=1)) if n >= 2 else 0.0
        min_w = float(np.min(arr))
        max_w = float(np.max(arr))
        q25 = float(np.percentile(arr, 25))
        q75 = float(np.percentile(arr, 75))
        var_95 = float(np.percentile(arr, 5))
        tail = arr[arr <= var_95]
        cvar_95 = float(np.mean(tail)) if len(tail) > 0 else var_95
        if std_w > 1e-12 and n >= 3:
            z = (arr - mean_w) / std_w
            skew = float(np.mean(z ** 3))
            kurt = float(np.mean(z ** 4) - 3.0)
        else:
            skew, kurt = 0.0, 0.0
        cum_list = (cum_curve - 1.0).tolist()
        dd_list = dd_curve[1:].tolist()
    else:
        cum_val = 1.0
        peak = 1.0
        max_dd = 0.0
        cum_list, dd_list = [], []
        for r in r_vals:
            cum_val *= 1.0 + r
            peak = max(peak, cum_val)
            dd = cum_val / peak - 1.0
            max_dd = min(max_dd, dd)
            cum_list.append(cum_val - 1.0)
            dd_list.append(dd)
        cum_ret = cum_val - 1.0
        s_vals = sorted(r_vals)
        mean_w = sum(r_vals) / n
        med_w = s_vals[n // 2] if n % 2 else 0.5 * (s_vals[n // 2 - 1] + s_vals[n // 2])
        std_w = math.sqrt(sum((x - mean_w) ** 2 for x in r_vals) / (n - 1)) if n >= 2 else 0.0
        min_w, max_w = s_vals[0], s_vals[-1]
        q25, q75 = s_vals[int(0.25 * (n - 1))], s_vals[int(0.75 * (n - 1))]
        var_95 = s_vals[max(0, int(0.05 * (n - 1)))]
        tail = [x for x in r_vals if x <= var_95]
        cvar_95 = sum(tail) / len(tail) if tail else var_95
        skew = (sum(((x - mean_w) / std_w) ** 3 for x in r_vals) / n) if std_w > 1e-12 else 0.0
        kurt = (sum(((x - mean_w) / std_w) ** 4 for x in r_vals) / n - 3.0) if std_w > 1e-12 else 0.0

    mean_ann = mean_w * 52.0
    vol_ann = std_w * math.sqrt(52.0)
    cagr = ((1.0 + cum_ret) ** (52.0 / n) - 1.0) if (1.0 + cum_ret) > 0 and n >= 4 else None
    ret_ann_ref = cagr if cagr is not None else mean_ann
    pct_pos = sum(1 for x in r_vals if x > 0) / n

    return {
        "n_weeks": n,
        "price_start": p_start,
        "price_end": p_end,
        "cum_return": cum_ret,
        "cagr": cagr,
        "ret_ann_ref": ret_ann_ref,
        "mean_weekly": mean_w,
        "mean_annual": mean_ann,
        "median_weekly": med_w,
        "std_weekly": std_w,
        "vol_annual": vol_ann,
        "min_weekly": min_w,
        "max_weekly": max_w,
        "q25": q25,
        "q75": q75,
        "iqr": q75 - q25,
        "skew": skew,
        "kurtosis": kurt,
        "var_95": var_95,
        "cvar_95": cvar_95,
        "max_drawdown": max_dd,
        "pct_positive": pct_pos,
        "dates": dates_r,
        "returns": r_vals,
        "cum_curve": cum_list,
        "dd_curve": dd_list,
    }


def _enrich_capm_stats(stats, bench_ret_map, rf_annual=0.0453, rm_annual=0.1002):
    """Agrega Sharpe (con Rf Damodaran), Beta, Alpha reg., CAPM Ke, Alpha Jensen y Treynor."""
    if not stats:
        return None
    vol_ann = stats["vol_annual"]
    ret_ref = stats["ret_ann_ref"]
    stats["sharpe"] = ((ret_ref - rf_annual) / vol_ann) if vol_ann > 1e-12 else None

    beta = alpha_ann = corr = r2 = capm_ke = alpha_jensen = treynor = None
    aligned_m, aligned_a = [], []
    if bench_ret_map:
        for d, r_a in zip(stats["dates"], stats["returns"]):
            r_m = bench_ret_map.get(d)
            if r_m is not None:
                aligned_m.append(r_m)
                aligned_a.append(r_a)
        if len(aligned_m) >= 6:
            ma = sum(aligned_a) / len(aligned_a)
            mm = sum(aligned_m) / len(aligned_m)
            var_m = sum((x - mm) ** 2 for x in aligned_m) / (len(aligned_m) - 1)
            var_a = sum((x - ma) ** 2 for x in aligned_a) / (len(aligned_a) - 1)
            cov_am = sum((xa - ma) * (xm - mm) for xa, xm in zip(aligned_a, aligned_m)) / (len(aligned_a) - 1)
            if var_m > 1e-12:
                beta = cov_am / var_m
                alpha_ann = (ma - beta * mm) * 52.0
                capm_ke = rf_annual + beta * (rm_annual - rf_annual)
                alpha_jensen = ret_ref - capm_ke
                if abs(beta) > 0.05:
                    treynor = (ret_ref - rf_annual) / beta
                if var_a > 1e-12:
                    corr = cov_am / math.sqrt(var_a * var_m)
                    r2 = corr ** 2

    stats.update({
        "beta": beta,
        "alpha_annual": alpha_ann,
        "capm_ke": capm_ke,
        "alpha_jensen": alpha_jensen,
        "treynor": treynor,
        "corr": corr,
        "r2": r2,
        "aligned_m": aligned_m,
        "aligned_a": aligned_a,
    })
    return stats


def fetch_damodaran_histret():
    """Descarga y calcula promedios 1928-presente desde histretSP.html de Aswath Damodaran (NYU Stern)."""
    if requests is None:
        raise RuntimeError("Instala requests para consultar Damodaran.")
    _preparar_ssl_windows()
    resp = requests.get(DAMODARAN_URL, timeout=20)
    resp.raise_for_status()
    raw_rows = re.findall(r"<tr[^>]*>(.*?)</tr>", resp.text, re.S | re.I)
    parsed = [
        [re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", "", c))).strip()
         for c in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", row, re.S | re.I)]
        for row in raw_rows
    ]
    data = [row for row in parsed if row and row[0].isdigit() and 1928 <= int(row[0]) <= 2050]
    if len(data) < 50:
        raise RuntimeError("No se pudo interpretar la tabla histórica de Damodaran.")

    def _p(s):
        return float(str(s).replace("%", "").replace("$", "").replace(",", "").strip()) / 100.0

    sp_vals = [_p(r[1]) for r in data]
    tbond_vals = [_p(r[4]) for r in data]
    tbill_vals = [_p(r[3]) for r in data]
    n = len(data)
    rm_arith = sum(sp_vals) / n
    rm_geom = math.prod(1.0 + v for v in sp_vals) ** (1.0 / n) - 1.0
    rf_arith = sum(tbond_vals) / n
    rf_geom = math.prod(1.0 + v for v in tbond_vals) ** (1.0 / n) - 1.0
    tbill_arith = sum(tbill_vals) / n
    tbill_geom = math.prod(1.0 + v for v in tbill_vals) ** (1.0 / n) - 1.0
    return {
        "start_year": int(data[0][0]),
        "end_year": int(data[-1][0]),
        "n_years": n,
        "rm_arith": rm_arith,
        "rm_geom": rm_geom,
        "rf_arith": rf_arith,
        "rf_geom": rf_geom,
        "tbill_arith": tbill_arith,
        "tbill_geom": tbill_geom,
    }


def compute_company_annual_eda(rows, bench_ret_map=None, rf_annual=0.0453, rm_annual=0.1002):
    """Retorna lista [(periodo, stats_dict)] por cada ano + COMPLETO (5A)."""
    _, all_rets = extract_weekly_returns(rows)
    years = sorted({d[:4] for d, _p, _r in all_rets})
    out = []
    for yr in years:
        st = compute_period_stats(rows, bench_ret_map=bench_ret_map, year_filter=yr, rf_annual=rf_annual, rm_annual=rm_annual)
        if st and st["n_weeks"] >= 2:
            out.append((yr, st))
    full = compute_period_stats(rows, bench_ret_map=bench_ret_map, year_filter=None, rf_annual=rf_annual, rm_annual=rm_annual)
    if full:
        out.append(("COMPLETO (5A)", full))
    return out


def compute_correlation_matrix(prices_map, tickers, year_filter=None, bench_code=None):
    """Calcula matriz de correlacion de retornos semanales alineados por fecha."""
    series = {}
    ordered = list(tickers)
    if bench_code and bench_code in prices_map and bench_code not in ordered:
        ordered.append(bench_code)
    for t in ordered:
        entry = prices_map.get(t, {})
        _, rets = extract_weekly_returns(entry.get("rows", []))
        if year_filter and str(year_filter).isdigit():
            rets = [(d, p, r) for d, p, r in rets if d.startswith(str(year_filter))]
        if len(rets) >= 6:
            series[t] = {d: r for d, _p, r in rets}

    labels = list(series.keys())
    n = len(labels)
    mat = [[None] * n for _ in range(n)]
    for i in range(n):
        mat[i][i] = 1.0
        si = series[labels[i]]
        for j in range(i + 1, n):
            sj = series[labels[j]]
            common = [d for d in si if d in sj]
            if len(common) >= 6:
                xs = [si[d] for d in common]
                ys = [sj[d] for d in common]
                mx, my = sum(xs) / len(xs), sum(ys) / len(ys)
                vx = sum((a - mx) ** 2 for a in xs)
                vy = sum((b - my) ** 2 for b in ys)
                if vx > 1e-12 and vy > 1e-12:
                    c = sum((a - mx) * (b - my) for a, b in zip(xs, ys)) / math.sqrt(vx * vy)
                    mat[i][j] = mat[j][i] = c
    return labels, mat


class FinancialLibraryApp:
    def __init__(self, root):
        self.root = root
        root.title(APP_TITLE)
        root.geometry("1450x860")
        root.minsize(1100, 680)
        root.configure(bg=BG)

        self.cache = {"synced_at": "", "groups": {}}
        self.prices_cache = {"updated_at": "", "pair_ids": {}, "prices": {}}
        self.current_result = None
        self.current_view = "Datos"
        self._sincronizando = False
        self._sincronizando_precios = False
        self._cola_ui = queue.Queue()

        self.ui_lang_var = tk.StringVar(value=_cargar_ui_lang_pref())
        self.group_var = tk.StringVar(value="7 Magníficas")
        self.group_display_var = tk.StringVar()
        self.company_var = tk.StringVar(value="GOOGLE")
        self.period_var = tk.StringVar(value="Todos")
        self.period_display_var = tk.StringVar()
        self.cache_info_var = tk.StringVar(value=self.tr("no_cache"))
        self.status = tk.StringVar(value=self.tr("ready"))

        self.series_per_company = []
        self.series_n_companies = 0
        self.series_pages = []
        self.series_page_index = 0
        self.series_canvas = None
        self.series_selected_by_group = {}
        self.series_extra_by_group = {}
        self.series_known_tabs_by_group = {}
        self.prices_canvas = None
        self.prices_kpi_var = tk.StringVar(value="Sin datos de Investing en cache")

        # Estado EDA y Beta + Damodaran CAPM
        self.eda_period_var = tk.StringVar(value=self.tr("all_5y"))
        self.eda_bench_var = tk.StringVar(value="US500 · S&P 500")
        self.eda_group_var = tk.StringVar(value="Todas")
        self.eda_group_display_var = tk.StringVar()
        self.eda_preset_var = tk.StringVar(value="Hist. Geom. (1928-2025)")
        self.eda_preset_display_var = tk.StringVar()
        self.eda_rf_var = tk.StringVar(value="4.53")
        self.eda_rm_var = tk.StringVar(value="10.02")
        self.eda_erp_var = tk.StringVar(value="ERP: +5.49%")
        self._sincronizando_damodaran = False
        self.eda_view = "resumen"
        self.eda_canvas = None
        self.eda_kpi_labels = {}
        self.eda_view_buttons = {}
        self.eda_sort_col = "beta"
        self.eda_sort_desc = True
        self._eda_all_records = []
        self._eda_annual_records = []

        # Estado Chat Guía IA (sin audio)
        self._gwa_mod = None
        self.ai_drawer_open = True
        self._ai_busy = False
        self._ai_chat_hist = []
        self._ai_tour_idx = -1
        self._ai_flash_jobs = []
        self._ai_models_cached = [OLLAMA_DEFAULT_FL, "opencode/deepseek-v4.1-flash-free"]
        self.var_ai_model = tk.StringVar(value=OLLAMA_DEFAULT_FL)
        self.var_ai_input = tk.StringVar()
        self.ai_spotlight_var = tk.StringVar(value=self.tr_ai("ai_spot_default"))

        self._configurar_estilo()
        self._build_ui()
        self._cargar_precios_local()
        self.root.after(150, self._procesar_cola_ui)
        self.root.after(450, self._cargar_modelos_gwa_async)
        if not self.prices_cache.get("prices", {}).get("US500", {}).get("rows"):
            self.root.after(550, lambda: self.sync_benchmarks_investing(silent=True))

        # Carga inmediata desde disco si existe cache (0 conexiones a Google)
        if self._cargar_cache_local():
            self._seleccionar_desde_cache()
            faltantes = [g for g in SHEETS if g not in self.cache.get("groups", {})]
            if faltantes:
                self.status.set(f"Faltan grupos nuevos en cache ({', '.join(faltantes)}). Sincronizando...")
                self.root.after(250, self.sync_from_sheets)
        else:
            self.status.set("Sin cache local todavia. Sincronizando una vez con Google...")
            self.root.after(250, self.sync_from_sheets)

    # ----------------------------- INTERNACIONALIZACIÓN (8 IDIOMAS) -----------------------------
    def _lang(self):
        return UI_LANGUAGES.get(self.ui_lang_var.get(), "es")

    def tr(self, key, **kw):
        txt = STRINGS_FL.get(self._lang(), STRINGS_FL["es"]).get(key, STRINGS_FL["es"].get(key, key))
        return txt.format(**kw) if (kw and isinstance(txt, str)) else txt

    def tr_ai(self, key, **kw):
        txt = AI_STRINGS_FL.get(self._lang(), AI_STRINGS_FL["es"]).get(key, AI_STRINGS_FL["es"].get(key, key))
        return txt.format(**kw) if (kw and isinstance(txt, str)) else txt

    def tr_group(self, g_canon):
        return GROUPS_I18N.get(self._lang(), GROUPS_I18N["es"]).get(g_canon, g_canon)

    def tr_term(self, term_canon):
        entry = TERMS_I18N.get(term_canon)
        if entry:
            return entry.get(self._lang(), entry.get("es", term_canon))
        return term_canon

    def fmt_num(self, v, percent=False, multiple=False, dec=2, currency=False, signed=False):
        return fmt(v, percent=percent, multiple=multiple, lang=self._lang(), dec=dec, currency=currency, signed=signed)

    def _groups_display(self):
        return [self.tr_group(g) for g in SHEETS.keys()]

    def _eda_groups_display(self):
        return [self.tr_group("Todas")] + self._groups_display()

    def _presets_display(self):
        return list(self.tr("presets"))

    def _sync_display_vars(self):
        self.group_display_var.set(self.tr_group(self.group_var.get()))
        p_cur = self.period_var.get()
        self.period_display_var.set(self.tr("all_periods") if p_cur == "Todos" else p_cur)
        self.eda_group_display_var.set(self.tr_group(self.eda_group_var.get()))
        preset_keys = list(DAMODARAN_PRESETS.keys())
        p_idx = preset_keys.index(self.eda_preset_var.get()) if self.eda_preset_var.get() in preset_keys else 0
        presets_loc = self._presets_display()
        self.eda_preset_display_var.set(presets_loc[p_idx] if p_idx < len(presets_loc) else self.eda_preset_var.get())

    def _refresh_cache_badge(self):
        groups = self.cache.get("groups", {})
        if groups:
            synced = self.cache.get("synced_at", "Local")
            total_emp = sum(len(g.get("companies", {})) for g in groups.values())
            self.cache_info_var.set(self.tr("cache_badge", n=total_emp, s=synced))
        else:
            self.cache_info_var.set(self.tr("no_cache"))

    def cambiar_idioma_ui(self, nuevo_idioma=None):
        if nuevo_idioma and nuevo_idioma in UI_LANGUAGES:
            self.ui_lang_var.set(nuevo_idioma)
        _guardar_ui_lang_pref(self.ui_lang_var.get())
        try:
            tab_idx = self.notebook.index(self.notebook.select())
        except Exception:
            tab_idx = 0
        try:
            eda_sub_idx = self.eda_sub_nb.index(self.eda_sub_nb.select())
        except Exception:
            eda_sub_idx = 0
        if not str(self.eda_period_var.get()).isdigit():
            self.eda_period_var.set(self.tr("all_5y"))
        for jid in getattr(self, "_ai_flash_jobs", []):
            try:
                self.root.after_cancel(jid)
            except Exception:
                pass
        self._ai_flash_jobs = []
        for child in list(self.root.winfo_children()):
            child.destroy()
        self._build_ui()
        if getattr(self, "_ai_tour_idx", -1) < 0:
            self.ai_spotlight_var.set(self.tr_ai("ai_spot_default"))
        else:
            steps = self.tr_ai("ai_tour_steps")
            if 0 <= self._ai_tour_idx < len(steps):
                self.ai_tour_lbl.configure(text=f"{self._ai_tour_idx + 1}/{len(steps)}")
        self._refresh_cache_badge()
        if self.cache.get("groups"):
            self._seleccionar_desde_cache()
        try:
            self.notebook.select(tab_idx)
        except Exception:
            pass
        try:
            self.eda_sub_nb.select(eda_sub_idx)
        except Exception:
            pass
        self.status.set(self.tr("ready"))

    # ----------------------------- ESTILO -----------------------------
    def _configurar_estilo(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(".", background=BG, foreground=TEXT, font=("Segoe UI", 9))
        style.configure("TFrame", background=BG)
        style.configure("Panel.TFrame", background=PANEL)
        style.configure("TLabel", background=BG, foreground=TEXT)
        style.configure("Panel.TLabel", background=PANEL, foreground=TEXT)
        style.configure("Muted.TLabel", background=PANEL, foreground=MUTED)
        style.configure("Title.TLabel", background=PANEL, foreground=TEXT, font=("Segoe UI", 16, "bold"))

        style.configure(
            "TCombobox",
            fieldbackground=PANEL,
            background=CARD,
            foreground=TEXT,
            arrowcolor=TEXT,
            bordercolor=BORDER,
        )
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", PANEL)],
            selectbackground=[("readonly", ACCENT)],
            selectforeground=[("readonly", "white")],
        )
        self.root.option_add("*TCombobox*Listbox.background", CARD)
        self.root.option_add("*TCombobox*Listbox.foreground", TEXT)
        self.root.option_add("*TCombobox*Listbox.selectBackground", ACCENT)
        self.root.option_add("*TCombobox*Listbox.selectForeground", "white")

        style.configure(
            "Treeview",
            background=PANEL,
            fieldbackground=PANEL,
            foreground=TEXT,
            rowheight=26,
            bordercolor=BORDER,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Treeview.Heading",
            background=CARD,
            foreground=TEXT,
            bordercolor=BORDER,
            font=("Segoe UI", 9, "bold"),
        )
        style.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", "white")])
        style.map("Treeview.Heading", background=[("active", CARD_HI)])

        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", background=CARD, foreground=MUTED, padding=(14, 6), font=("Segoe UI", 9, "bold"))
        style.map(
            "TNotebook.Tab",
            background=[("selected", ACCENT)],
            foreground=[("selected", "white")],
        )

    # ----------------------------- UI -----------------------------
    def _build_ui(self):
        self.root.title(self.tr("win_title"))
        self._sync_display_vars()
        top = tk.Frame(self.root, bg=PANEL, padx=16, pady=12)
        top.pack(fill="x")

        hdr = tk.Frame(top, bg=PANEL)
        hdr.pack(fill="x")

        tit = tk.Frame(hdr, bg=PANEL)
        tit.pack(side="left")
        ttk.Label(tit, text="FINANCIAL LIBRARY PRO", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            tit,
            text=self.tr("subtitle"),
            style="Muted.TLabel",
        ).pack(anchor="w", pady=(2, 0))

        right_hdr = tk.Frame(hdr, bg=PANEL)
        right_hdr.pack(side="right")

        tk.Label(right_hdr, text=self.tr("lbl_lang"), bg=PANEL, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 4))
        self.combo_ui_lang = ttk.Combobox(
            right_hdr, textvariable=self.ui_lang_var, values=list(UI_LANGUAGES.keys()), state="readonly", width=10
        )
        self.combo_ui_lang.pack(side="left", padx=(0, 10))
        self.combo_ui_lang.bind("<<ComboboxSelected>>", lambda _e: self.cambiar_idioma_ui())

        tk.Label(
            right_hdr,
            textvariable=self.cache_info_var,
            bg=CARD,
            fg=OK,
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=5,
        ).pack(side="left", padx=(0, 8))

        self.refresh_btn = tk.Button(
            right_hdr,
            text=self.tr("btn_refresh_co"),
            command=self.refresh_new_companies,
            bg=OK,
            fg="white",
            activebackground="#059669",
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=6,
            cursor="hand2",
        )
        self.refresh_btn.pack(side="left", padx=(0, 8))

        self.connect_btn = tk.Button(
            right_hdr,
            text=self.tr("btn_sync_all"),
            command=self.sync_from_sheets,
            bg=ACCENT,
            fg="white",
            activebackground=ACCENT_HI,
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=6,
            cursor="hand2",
        )
        self.connect_btn.pack(side="left", padx=(0, 8))

        self.btn_ai_guide = tk.Button(
            right_hdr,
            text=self.tr_ai("ai_btn_close" if self.ai_drawer_open else "ai_btn_open"),
            command=self.toggle_ai_drawer,
            bg=PURPLE,
            fg="white",
            activebackground="#6D28D9",
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=6,
            cursor="hand2",
        )
        self.btn_ai_guide.pack(side="left")

        tk.Frame(self.root, bg=BORDER, height=1).pack(fill="x")

        controls = tk.Frame(self.root, bg=BG, padx=16, pady=8)
        controls.pack(fill="x")

        tk.Label(controls, text=self.tr("lbl_group"), bg=BG, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")
        self.group_box = tk.Frame(controls, bg=BG, highlightbackground=BG, highlightthickness=1)
        self.group_box.pack(side="left", padx=(6, 14))
        self.group_combo = ttk.Combobox(
            self.group_box,
            textvariable=self.group_display_var,
            values=self._groups_display(),
            state="readonly",
            width=16,
        )
        self.group_combo.pack()
        self.group_combo.bind("<<ComboboxSelected>>", self._group_changed)

        tk.Label(controls, text=self.tr("lbl_company"), bg=BG, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")
        self.company_box = tk.Frame(controls, bg=BG, highlightbackground=BG, highlightthickness=1)
        self.company_box.pack(side="left", padx=(6, 14))
        self.company_combo = ttk.Combobox(
            self.company_box,
            textvariable=self.company_var,
            values=SHEETS["7 Magníficas"]["known_tabs"],
            state="readonly",
            width=18,
        )
        self.company_combo.pack()
        self.company_combo.bind("<<ComboboxSelected>>", self._company_changed)

        tk.Label(controls, text=self.tr("lbl_period"), bg=BG, fg=MUTED, font=("Segoe UI", 9, "bold")).pack(side="left")
        self.period_box = tk.Frame(controls, bg=BG, highlightbackground=BG, highlightthickness=1)
        self.period_box.pack(side="left", padx=(6, 14))
        self.period_combo = ttk.Combobox(
            self.period_box,
            textvariable=self.period_display_var,
            values=[self.tr("all_periods")],
            state="readonly",
            width=15,
        )
        self.period_combo.pack()
        self.period_combo.bind("<<ComboboxSelected>>", self._on_period_combo)

        # Botones de vista y exportacion
        self._view_buttons = {}
        view_keys = ["Datos", "Horizontal", "Vertical", "Ratios"]
        view_labels = self.tr("views_main")
        for idx, view in enumerate(view_keys):
            label = view_labels[idx] if idx < len(view_labels) else view
            btn = tk.Button(
                controls,
                text=label,
                command=lambda v=view: self.show_view(v),
                bg=CARD,
                fg=TEXT,
                activebackground=ACCENT,
                activeforeground="white",
                relief="flat",
                font=("Segoe UI", 9, "bold"),
                padx=10,
                pady=4,
                cursor="hand2",
            )
            btn.pack(side="left", padx=(0, 5))
            self._view_buttons[view] = btn

        self.btn_print_main = tk.Button(
            controls,
            text=self.tr("btn_print"),
            command=self.print_report,
            bg=CARD_HI,
            fg=TEXT,
            activebackground=BORDER,
            activeforeground=TEXT,
            relief="flat",
            font=("Segoe UI", 9),
            padx=10,
            pady=4,
            cursor="hand2",
        )
        self.btn_print_main.pack(side="right", padx=(5, 0))

        self.btn_export_main = tk.Button(
            controls,
            text=self.tr("btn_export_xlsx"),
            command=self.export_xlsx,
            bg=CARD_HI,
            fg=TEXT,
            activebackground=BORDER,
            activeforeground=TEXT,
            relief="flat",
            font=("Segoe UI", 9),
            padx=10,
            pady=4,
            cursor="hand2",
        )
        self.btn_export_main.pack(side="right", padx=(5, 0))

        self.btn_copy_main = tk.Button(
            controls,
            text=self.tr("btn_copy"),
            command=self.copy_table,
            bg=CARD_HI,
            fg=TEXT,
            activebackground=BORDER,
            activeforeground=TEXT,
            relief="flat",
            font=("Segoe UI", 9),
            padx=10,
            pady=4,
            cursor="hand2",
        )
        self.btn_copy_main.pack(side="right", padx=(5, 0))

        self._resaltar_boton_vista()

        self.workspace_row = tk.Frame(self.root, bg=BG)
        self.workspace_row.pack(fill="both", expand=True, padx=16, pady=(0, 8))
        self.workspace_row.rowconfigure(0, weight=1)
        self.workspace_row.columnconfigure(0, weight=1)
        self.workspace_row.columnconfigure(1, weight=0)

        self.notebook = ttk.Notebook(self.workspace_row)
        self.notebook.grid(row=0, column=0, sticky="nsew")
        self._build_ai_drawer(self.workspace_row)
        tab_names = self.tr("tabs")

        # Tab 1: Biblioteca
        tab_bib = ttk.Frame(self.notebook)
        self.notebook.add(tab_bib, text=tab_names[0])
        self.tree = ttk.Treeview(tab_bib, show="headings")
        y = ttk.Scrollbar(tab_bib, orient="vertical", command=self.tree.yview)
        x = ttk.Scrollbar(tab_bib, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y.set, xscrollcommand=x.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        y.grid(row=0, column=1, sticky="ns")
        x.grid(row=1, column=0, sticky="ew")
        tab_bib.rowconfigure(0, weight=1)
        tab_bib.columnconfigure(0, weight=1)

        # Tab 2: OUTPUTS FINANCIEROS
        tab_outputs = ttk.Frame(self.notebook)
        self.notebook.add(tab_outputs, text=tab_names[1])
        self.outputs_tree = ttk.Treeview(tab_outputs, show="headings")
        oy = ttk.Scrollbar(tab_outputs, orient="vertical", command=self.outputs_tree.yview)
        ox = ttk.Scrollbar(tab_outputs, orient="horizontal", command=self.outputs_tree.xview)
        self.outputs_tree.configure(yscrollcommand=oy.set, xscrollcommand=ox.set)
        self.outputs_tree.grid(row=0, column=0, sticky="nsew")
        oy.grid(row=0, column=1, sticky="ns")
        ox.grid(row=1, column=0, sticky="ew")
        tab_outputs.rowconfigure(0, weight=1)
        tab_outputs.columnconfigure(0, weight=1)

        # Tab 3: ANALISIS SECTORIAL
        tab_sector = ttk.Frame(self.notebook)
        self.notebook.add(tab_sector, text=tab_names[2])
        self.sectorial_tree = ttk.Treeview(tab_sector, show="headings")
        sy = ttk.Scrollbar(tab_sector, orient="vertical", command=self.sectorial_tree.yview)
        sx = ttk.Scrollbar(tab_sector, orient="horizontal", command=self.sectorial_tree.xview)
        self.sectorial_tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        self.sectorial_tree.grid(row=0, column=0, sticky="nsew")
        sy.grid(row=0, column=1, sticky="ns")
        sx.grid(row=1, column=0, sticky="ew")
        tab_sector.rowconfigure(0, weight=1)
        tab_sector.columnconfigure(0, weight=1)

        # Tab 4: SERIES DE TIEMPO
        tab_series = ttk.Frame(self.notebook)
        self.notebook.add(tab_series, text=tab_names[3])
        scontrols = tk.Frame(tab_series, bg=PANEL, padx=10, pady=8)
        scontrols.pack(fill="x")

        self.series_page_var = tk.StringVar(value=self.tr("page_lbl", a=1, b=11, sec=""))
        self.btn_series_prev = tk.Button(
            scontrols,
            text=self.tr("prev_page"),
            command=lambda: self.series_go(-1),
            bg=ACCENT,
            fg="white",
            activebackground=ACCENT_HI,
            activeforeground="white",
            disabledforeground=MUTED,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=4,
            cursor="hand2",
        )
        self.btn_series_prev.pack(side="left")

        pills_nav = tk.Frame(scontrols, bg=PANEL)
        pills_nav.pack(side="left", padx=10)
        self.series_page_pills = []
        for p_idx in range(11):
            if p_idx == 6:
                tk.Frame(pills_nav, bg=BORDER, width=2, height=18).pack(side="left", padx=5)
            pb = tk.Button(
                pills_nav,
                text=str(p_idx + 1),
                command=lambda idx=p_idx: self.series_go_page(idx),
                bg=CARD,
                fg=TEXT,
                activebackground=ACCENT_HI,
                activeforeground="white",
                relief="flat",
                font=("Segoe UI", 8, "bold"),
                width=3,
                pady=3,
                cursor="hand2",
            )
            pb.pack(side="left", padx=1)
            self.series_page_pills.append(pb)

        self.btn_series_next = tk.Button(
            scontrols,
            text=self.tr("next_page"),
            command=lambda: self.series_go(1),
            bg=ACCENT,
            fg="white",
            activebackground=ACCENT_HI,
            activeforeground="white",
            disabledforeground=MUTED,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=4,
            cursor="hand2",
        )
        self.btn_series_next.pack(side="left")

        tk.Label(
            scontrols, textvariable=self.series_page_var, bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=12)

        self._series_card_visible = True
        self.btn_toggle_series_card = tk.Button(
            scontrols,
            text=self.tr("btn_co_hide"),
            command=self._toggle_series_card,
            bg=CARD_HI,
            fg=TEXT,
            activebackground=BORDER,
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
            cursor="hand2",
        )
        self.btn_toggle_series_card.pack(side="right")

        self.root.bind("<Left>", self._on_key_prev_page)
        self.root.bind("<Right>", self._on_key_next_page)

        # Tarjeta dinámica para agregar/quitar empresas de la serie de tiempo
        self.series_card = tk.Frame(tab_series, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=10, pady=7)
        self.series_card.pack(fill="x", padx=2, pady=(4, 6))

        card_top = tk.Frame(self.series_card, bg=CARD)
        card_top.pack(fill="x")
        self.series_sel_info_var = tk.StringVar(value=self.tr("series_vis", n=0))
        tk.Label(
            card_top, text=self.tr("series_co_lbl"), bg=CARD, fg="#FFFFFF", font=("Segoe UI", 9, "bold")
        ).pack(side="left")
        tk.Label(
            card_top, textvariable=self.series_sel_info_var, bg=CARD, fg=OK, font=("Segoe UI", 8, "bold")
        ).pack(side="left", padx=(8, 12))

        for lbl_b, cmd_b in [
            (self.tr("btn_all"), self._series_select_all),
            (self.tr("btn_none"), self._series_select_none),
            (self.tr("btn_only_cur"), self._series_select_only_current),
        ]:
            tk.Button(
                card_top,
                text=lbl_b,
                command=cmd_b,
                bg=PANEL,
                fg=TEXT,
                activebackground=ACCENT,
                activeforeground="white",
                relief="flat",
                font=("Segoe UI", 8, "bold"),
                padx=8,
                pady=2,
                cursor="hand2",
            ).pack(side="left", padx=2)

        add_box = tk.Frame(card_top, bg=CARD)
        add_box.pack(side="right")
        tk.Label(add_box, text=self.tr("add_other"), bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(
            side="left", padx=(0, 6)
        )
        self.series_add_var = tk.StringVar()
        self.series_add_combo = ttk.Combobox(
            add_box, textvariable=self.series_add_var, state="readonly", width=24
        )
        self.series_add_combo.pack(side="left")
        tk.Button(
            add_box,
            text=self.tr("btn_add"),
            command=self._series_add_external,
            bg=ACCENT,
            fg="white",
            activebackground=ACCENT_HI,
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=2,
            cursor="hand2",
        ).pack(side="left", padx=(6, 0))

        self.series_chips_frame = tk.Frame(self.series_card, bg=CARD)
        self.series_chips_frame.pack(fill="x", pady=(6, 0))

        self.series_frame = tk.Frame(tab_series, bg=BG)
        self.series_frame.pack(fill="both", expand=True)

        # Tab 5: PRECIOS 5A (INVESTING)
        tab_precios = ttk.Frame(self.notebook)
        self.notebook.add(tab_precios, text=tab_names[4])

        p_ctrl = tk.Frame(tab_precios, bg=PANEL, padx=12, pady=8)
        p_ctrl.pack(fill="x")
        tk.Label(p_ctrl, textvariable=self.prices_kpi_var, bg=PANEL, fg=TEXT, font=("Segoe UI", 9, "bold")).pack(
            side="left"
        )

        self.btn_prices_all = tk.Button(
            p_ctrl,
            text=self.tr("btn_px_all"),
            command=lambda: self.sync_prices_investing(force=True),
            bg=ACCENT,
            fg="white",
            activebackground=ACCENT_HI,
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
            cursor="hand2",
        )
        self.btn_prices_all.pack(side="right", padx=(6, 0))

        self.btn_prices_miss = tk.Button(
            p_ctrl,
            text=self.tr("btn_px_miss"),
            command=lambda: self.sync_prices_investing(force=False),
            bg=OK,
            fg="white",
            activebackground="#059669",
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
            cursor="hand2",
        )
        self.btn_prices_miss.pack(side="right", padx=(6, 0))

        self.btn_prices_exp = tk.Button(
            p_ctrl,
            text=self.tr("btn_px_exp"),
            command=self.export_prices_xlsx,
            bg=CARD_HI,
            fg=TEXT,
            activebackground=BORDER,
            activeforeground=TEXT,
            relief="flat",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
            cursor="hand2",
        )
        self.btn_prices_exp.pack(side="right")

        p_paned = tk.PanedWindow(tab_precios, orient=tk.VERTICAL, bg=BG, sashwidth=6, sashrelief="flat", bd=0)
        p_paned.pack(fill="both", expand=True)

        self.prices_chart_frame = tk.Frame(p_paned, bg=PANEL)
        p_paned.add(self.prices_chart_frame, minsize=260, stretch="always")

        p_tbl_wrap = tk.Frame(p_paned, bg=PANEL)
        p_cols = ("fecha", "cierre", "apertura", "maximo", "minimo", "volumen", "var_pct")
        self.prices_tree = ttk.Treeview(p_tbl_wrap, columns=p_cols, show="headings")
        px_hdrs = self.tr("px_cols")
        for idx, (cid, w, anc) in enumerate([
            ("fecha", 120, "center"),
            ("cierre", 110, "e"),
            ("apertura", 110, "e"),
            ("maximo", 110, "e"),
            ("minimo", 110, "e"),
            ("volumen", 130, "e"),
            ("var_pct", 100, "e"),
        ]):
            self.prices_tree.heading(cid, text=px_hdrs[idx])
            self.prices_tree.column(cid, width=w, anchor=anc)
        py_sb = ttk.Scrollbar(p_tbl_wrap, orient="vertical", command=self.prices_tree.yview)
        self.prices_tree.configure(yscrollcommand=py_sb.set)
        self.prices_tree.pack(side="left", fill="both", expand=True)
        py_sb.pack(side="right", fill="y")
        p_paned.add(p_tbl_wrap, minsize=200, stretch="always")

        # Tab 6: EDA Y BETA (ESTADISTICA)
        self._build_tab_eda()

        foot = tk.Frame(self.root, bg=PANEL, padx=16, pady=6)
        foot.pack(fill="x", side="bottom")
        tk.Label(foot, textvariable=self.status, bg=PANEL, fg=TEXT, font=("Segoe UI", 8)).pack(side="left")

    # ----------------------------- CACHE LOCAL -----------------------------
    def _cargar_cache_local(self):
        if not CACHE_PATH.exists():
            return False
        try:
            raw = json.loads(CACHE_PATH.read_text(encoding="utf-8"))
            if not raw.get("groups"):
                return False
            self.cache = raw
            self._refresh_cache_badge()
            return True
        except Exception:
            return False

    def _guardar_cache_local(self):
        fd, tmp = tempfile.mkstemp(dir=str(BASE_DIR), prefix=".tmp_fl_", suffix=".json")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump(self.cache, f, ensure_ascii=False)
            os.replace(tmp, CACHE_PATH)
        finally:
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass

    # ----------------------------- PRECIOS INVESTING JSON -----------------------------
    def _cargar_precios_local(self):
        if not PRICES_CACHE_PATH.exists():
            return False
        try:
            raw = json.loads(PRICES_CACHE_PATH.read_text(encoding="utf-8"))
            if isinstance(raw, dict) and "prices" in raw:
                self.prices_cache = raw
                return True
        except Exception:
            pass
        return False

    def _guardar_precios_local(self):
        fd, tmp = tempfile.mkstemp(dir=str(BASE_DIR), prefix=".tmp_px_", suffix=".json")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump(self.prices_cache, f, ensure_ascii=False)
            os.replace(tmp, PRICES_CACHE_PATH)
        finally:
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass

    def _all_cached_company_names(self):
        nombres = []
        for g_data in self.cache.get("groups", {}).values():
            nombres.extend(g_data.get("tabs") or list(g_data.get("companies", {}).keys()))
        return nombres

    def sync_prices_investing(self, force=False, silent=False):
        if self._sincronizando_precios:
            return
        nombres = self._all_cached_company_names()
        if not nombres:
            if not silent:
                messagebox.showinfo("Precios 5A", "Primero sincroniza las empresas en cache.")
            return

        self._sincronizando_precios = True
        self.btn_prices_all.configure(state="disabled")
        self.btn_prices_miss.configure(state="disabled")
        self.status.set("Extrayendo precios semanales (5A) desde Investing.com...")

        snapshot = json.loads(json.dumps(self.prices_cache))

        def worker():
            try:
                client = InvestingPricesClient()
                nuevo_px, ok_cnt, errores = client.sync_prices(
                    nombres,
                    existing_cache=snapshot,
                    force=force,
                    progress_cb=lambda m: self._cola_ui.put(lambda msg=m: self.status.set(msg)),
                )
                self._cola_ui.put(lambda p=nuevo_px, o=ok_cnt, e=errores, s=silent: self._prices_ok(p, o, e, s))
            except Exception as exc:
                msg = str(exc)
                self._cola_ui.put(lambda m=msg, s=silent: self._prices_err(m, s))

        threading.Thread(target=worker, daemon=True).start()

    def _prices_ok(self, nuevo_px, ok_cnt, errores, silent):
        self._sincronizando_precios = False
        self.btn_prices_all.configure(state="normal")
        self.btn_prices_miss.configure(state="normal")
        self.prices_cache = nuevo_px
        self._guardar_precios_local()
        self.render_prices()
        self.render_eda()
        total_px = len(self.prices_cache.get("prices", {}))
        self.status.set(
            f"Investing.com: {ok_cnt} activo(s) actualizado(s). Cache local: {total_px} activos en {PRICES_CACHE_PATH.name}."
        )
        if not silent:
            if errores:
                messagebox.showwarning(
                    "Precios Investing (parcial)",
                    f"Actualizados: {ok_cnt}\nErrores ({len(errores)}):\n" + "\n".join(errores[:8]),
                )
            elif ok_cnt > 0:
                messagebox.showinfo(
                    "Precios Investing 5A",
                    f"Se descargaron {ok_cnt} activo(s) desde Investing.com y se guardaron en {PRICES_CACHE_PATH.name}.",
                )

    def _prices_err(self, msg, silent):
        self._sincronizando_precios = False
        self.btn_prices_all.configure(state="normal")
        self.btn_prices_miss.configure(state="normal")
        self.status.set("Error descargando precios desde Investing.com.")
        if not silent:
            messagebox.showerror("Error Investing.com", msg)

    def _set_sync_buttons_state(self, busy):
        if busy:
            self.refresh_btn.configure(state="disabled")
            self.connect_btn.configure(state="disabled")
        else:
            self.refresh_btn.configure(state="normal", text=self.tr("btn_refresh_co"))
            self.connect_btn.configure(state="normal", text=self.tr("btn_sync_all"))

    def refresh_new_companies(self):
        """Busca empresas nuevas o Excels modificados en Drive/Sheets y los imprime en la app."""
        if self._sincronizando:
            return
        self._sincronizando = True
        self._set_sync_buttons_state(True)
        self.refresh_btn.configure(text="Refrescando...")
        self.status.set("Buscando nuevas empresas en Drive y Google Sheets...")

        cache_snapshot = json.loads(json.dumps(self.cache))

        def worker():
            try:
                reader = GoogleSheetsReader()
                nuevo_cache, nuevas, actualizadas = reader.refresh_incremental(
                    cache_snapshot,
                    progress_cb=lambda msg: self._cola_ui.put(lambda m=msg: self.status.set(m)),
                )
                self._cola_ui.put(lambda c=nuevo_cache, n=nuevas, a=actualizadas: self._refresh_ok(c, n, a))
            except Exception as exc:
                msg = str(exc)
                self._cola_ui.put(lambda m=msg: self._sync_error(m))

        threading.Thread(target=worker, daemon=True).start()

    def _refresh_ok(self, nuevo_cache, nuevas, actualizadas):
        self._sincronizando = False
        self._set_sync_buttons_state(False)
        self.cache = nuevo_cache
        self._guardar_cache_local()
        total_emp = sum(len(g.get("companies", {})) for g in self.cache["groups"].values())
        self.cache_info_var.set(f"● Cache local: {total_emp} empresas ({self.cache['synced_at']})")

        if nuevas:
            grupo_actual = self.group_var.get()
            elegida = next(((g, t) for g, t in nuevas if g == grupo_actual), nuevas[0])
            self.group_var.set(elegida[0])
            self.company_var.set(elegida[1])
            self._seleccionar_desde_cache()
            resumen = ", ".join(f"{t} ({g})" for g, t in nuevas)
            self.status.set(f"Capturadas {len(nuevas)} nueva(s) empresa(s): {resumen}")
            # Capturar precios 5A de Investing automaticamente si faltan en precios_investing_5y.json
            prices_map = self.prices_cache.get("prices", {})
            if any(canonical_ticker(t) not in prices_map for _, t in nuevas):
                self.sync_prices_investing(force=False, silent=True)
            messagebox.showinfo(
                "Nuevas Empresas Capturadas",
                f"Se agregaron {len(nuevas)} nueva(s) empresa(s) y se actualizaron en pantalla:\n\n{resumen}",
            )
        elif actualizadas:
            self._seleccionar_desde_cache()
            resumen = ", ".join(f"{t} ({g})" for g, t in actualizadas)
            self.status.set(f"Actualizadas {len(actualizadas)} empresa(s) modificada(s): {resumen}")
        else:
            self._seleccionar_desde_cache()
            self.status.set("Al día: no se encontraron empresas nuevas ni archivos Excel modificados.")

    def sync_from_sheets(self):
        if self._sincronizando:
            return
        self._sincronizando = True
        self._set_sync_buttons_state(True)
        self.connect_btn.configure(text="Sincronizando...")
        self.status.set("Descargando todos los grupos desde Google Sheets y Drive...")

        def worker():
            try:
                reader = GoogleSheetsReader()
                nuevo_cache = reader.fetch_all(
                    progress_cb=lambda msg: self._cola_ui.put(lambda m=msg: self.status.set(m))
                )
                self._cola_ui.put(lambda c=nuevo_cache: self._sync_ok(c))
            except Exception as exc:
                msg = str(exc)
                self._cola_ui.put(lambda m=msg: self._sync_error(m))

        threading.Thread(target=worker, daemon=True).start()

    def _sync_ok(self, nuevo_cache):
        self._sincronizando = False
        self._set_sync_buttons_state(False)
        self.cache = nuevo_cache
        self._guardar_cache_local()
        total_emp = sum(len(g.get("companies", {})) for g in self.cache["groups"].values())
        self.cache_info_var.set(f"● Cache local: {total_emp} empresas ({self.cache['synced_at']})")
        self._seleccionar_desde_cache()
        self.status.set(
            f"Sincronizado: {total_emp} empresas guardadas en memoria y en {CACHE_PATH.name}. "
            "Ya puedes navegar sin reconexiones."
        )

    def _sync_error(self, detail):
        self._sincronizando = False
        self._set_sync_buttons_state(False)
        self.status.set("Error al sincronizar con Google.")
        messagebox.showerror("Error de sincronización", detail)

    def _procesar_cola_ui(self):
        while True:
            try:
                fn = self._cola_ui.get_nowait()
            except queue.Empty:
                break
            try:
                fn()
            except tk.TclError:
                return
        self.root.after(150, self._procesar_cola_ui)

    # ----------------------------- NAVEGACION EN MEMORIA -----------------------------
    def _group_changed(self, _event=None):
        idx = self.group_combo.current()
        keys = list(SHEETS.keys())
        if 0 <= idx < len(keys):
            self.group_var.set(keys[idx])
        self._seleccionar_desde_cache()

    def _on_period_combo(self, _event=None):
        idx = self.period_combo.current()
        if idx == 0:
            self.period_var.set("Todos")
        elif self.current_result:
            periods = self.current_result.get("periods", [])
            if 0 < idx <= len(periods):
                self.period_var.set(periods[idx - 1])
        self.render()

    def _company_changed(self, _event=None):
        group = self.group_var.get()
        comp = self.company_var.get()
        g_data = self.cache.get("groups", {}).get(group, {})
        res = g_data.get("companies", {}).get(comp)
        if res is None:
            self.status.set(f"{comp} no esta en cache todavia. Pulsa 'Sincronizar Sheets'.")
            return
        self._activar_empresa(res, refrescar_grupo=False)

    def _seleccionar_desde_cache(self):
        group = self.group_var.get()
        g_data = self.cache.get("groups", {}).get(group, {})
        tabs = g_data.get("tabs") or SHEETS[group]["known_tabs"]
        self.company_combo.configure(values=tabs)

        comp = self.company_var.get()
        if comp not in tabs:
            comp = tabs[0] if tabs else ""
            self.company_var.set(comp)

        res = g_data.get("companies", {}).get(comp)
        if res is not None:
            self._activar_empresa(res, refrescar_grupo=True)
        else:
            self.current_result = None
            self.status.set(f"Grupo '{group}' sin datos en cache. Pulsa 'Sincronizar Sheets'.")

    def _activar_empresa(self, result, refrescar_grupo=True):
        self.current_result = result
        periods = result.get("periods", [])
        self.period_combo.configure(values=[self.tr("all_periods")] + periods)
        if self.period_var.get() not in (["Todos"] + periods):
            self.period_var.set("Todos")
        self._sync_display_vars()

        self.status.set(
            f"{self.tr_group(result['group'])} · {result['company']} · {len(periods)} periodos"
        )
        self.render(refrescar_grupo=refrescar_grupo)

    def _resaltar_boton_vista(self):
        for view, btn in self._view_buttons.items():
            if view == self.current_view:
                btn.configure(bg=ACCENT, fg="white")
            else:
                btn.configure(bg=CARD, fg=TEXT)

    def show_view(self, view):
        self.current_view = view
        self._resaltar_boton_vista()
        self.render(refrescar_grupo=False)

    def indices(self):
        if not self.current_result:
            return []
        periods = self.current_result.get("periods", [])
        if self.period_var.get() == "Todos":
            return list(range(len(periods)))
        try:
            return [periods.index(self.period_var.get())]
        except ValueError:
            return list(range(len(periods)))

    # ----------------------------- RENDER -----------------------------
    def render(self, refrescar_grupo=False):
        if not self.current_result:
            return
        for item in self.tree.get_children():
            self.tree.delete(item)

        idxs = self.indices()
        periods = self.current_result.get("periods", [])
        concept_lbl = self.tr("concept")
        mean_lbl = self.tr("hist_mean")
        cols = [concept_lbl] + [periods[i] for i in idxs]
        if self.current_view in ("Ratios", "Horizontal", "Vertical"):
            cols += [mean_lbl]
        self.tree["columns"] = cols
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(
                c,
                width=270 if c == concept_lbl else 120,
                minwidth=95,
                anchor="w" if c == concept_lbl else "e",
            )

        if self.current_view == "Datos":
            for label, row in METRICS:
                disp = self.tr_term(label) if label else ""
                if row is None:
                    self.tree.insert("", "end", values=[disp] + [""] * len(idxs), tags=("section",))
                else:
                    vals = self.current_result["data"].get(label, [])
                    self._add(disp, [vals[i] if i < len(vals) else None for i in idxs])
        elif self.current_view == "Horizontal":
            d = self.current_result["data"]
            sfx = self.tr("var_sfx")
            for label, row in METRICS:
                disp = self.tr_term(label) if label else ""
                if row is None:
                    self.tree.insert("", "end", values=[disp] + [""] * (len(idxs) + 1), tags=("section",))
                    continue
                vals = d.get(label, [])
                changes = []
                numeric_changes = []
                for i in idxs:
                    prev = vals[i - 1] if i > 0 and i - 1 < len(vals) else None
                    cur = vals[i] if i < len(vals) else None
                    if isinstance(cur, (int, float)) and isinstance(prev, (int, float)) and prev != 0:
                        ch = cur / prev - 1
                        numeric_changes.append(ch)
                        changes.append(self.fmt_num(ch, percent=True))
                    else:
                        changes.append(self.tr("na"))
                mean_change = (sum(numeric_changes) / len(numeric_changes)) if numeric_changes else None
                changes.append(self.fmt_num(mean_change, percent=True))
                self._add(disp + sfx, changes)
        elif self.current_view == "Vertical":
            d = self.current_result["data"]
            groups = {
                "Activo total": [
                    "Activos circulantes",
                    "Activos no circulantes",
                    "Capital contable",
                    "Utilidades retenidas",
                    "Pasivos totales (calculado)",
                    "Pasivos circulantes (calculado)",
                    "Pasivos no circulantes",
                    "Deuda financiera circulante",
                    "Deuda financiera no circulante",
                    "Capitalización total (fila 135)",
                ],
                "Ingresos operativos": [
                    "Utilidad bruta",
                    "Utilidad operativa",
                    "Utilidad antes de impuestos",
                    "Utilidad neta",
                    "Ingreso financiero",
                    "Gastos financieros",
                    "EBITDA",
                ],
            }
            for base, labels in groups.items():
                self.tree.insert("", "end", values=[self.tr("base_pfx", b=self.tr_term(base))] + [""] * (len(idxs) + 1), tags=("section",))
                basevals = d.get(base, [])
                for label in labels:
                    vals = d.get(label, [])
                    out = []
                    numeric_out = []
                    for i in idxs:
                        v = vals[i] if i < len(vals) else None
                        b = basevals[i] if i < len(basevals) else None
                        if isinstance(v, (int, float)) and isinstance(b, (int, float)) and b:
                            p = v / b
                            numeric_out.append(p)
                            out.append(self.fmt_num(p, percent=True))
                        else:
                            out.append(self.tr("na"))
                    mean_out = (sum(numeric_out) / len(numeric_out)) if numeric_out else None
                    out.append(self.fmt_num(mean_out, percent=True))
                    self._add(self.tr_term(label), out)
        elif self.current_view == "Ratios":
            all_rows = [ratio_definitions(self.current_result["data"], i) for i in range(len(periods))]
            if not all_rows:
                all_rows = [ratio_definitions(self.current_result["data"], 0)]
            for r_idx, (label, _, unit) in enumerate(all_rows[0]):
                vals = []
                for i in idxs:
                    v = all_rows[i][r_idx][1] if i < len(all_rows) else None
                    vals.append(self.fmt_num(v, percent=(unit == "%"), multiple=(unit == "x")))
                valid = [row[r_idx][1] for row in all_rows if isinstance(row[r_idx][1], (int, float))]
                mean = sum(valid) / len(valid) if valid else None
                vals.append(self.fmt_num(mean, percent=(unit == "%"), multiple=(unit == "x")))
                self._add(self.tr_term(label), vals)

        self.tree.tag_configure("section", font=("Segoe UI", 9, "bold"), background=SECTION_BG, foreground="white")
        self.render_outputs()
        self.render_prices()
        self.render_eda()
        if refrescar_grupo:
            self.render_sectorial()
            self.render_series()

    def _per_company_from_cache(self, group):
        g_data = self.cache.get("groups", {}).get(group, {})
        tabs = g_data.get("tabs", [])
        companies = g_data.get("companies", {})
        out = []
        for emp in tabs:
            res = companies.get(emp)
            if not res:
                continue
            n = len(res.get("periods", []))
            rows = [ratio_definitions(res["data"], i) for i in range(n)] or [ratio_definitions(res["data"], 0)]
            out.append((emp, res, rows))
        return out

    def render_sectorial(self):
        t = self.sectorial_tree
        for item in t.get_children():
            t.delete(item)
        if not self.current_result:
            t["columns"] = [self.tr("concept")]
            return

        group = self.current_result["group"]
        per_company = self._per_company_from_cache(group)
        if not per_company:
            t["columns"] = [self.tr("concept")]
            t.insert("", "end", values=[self.tr("no_comp")])
            return

        def num(x):
            return isinstance(x, (int, float))

        nombres = [emp for emp, _, _ in per_company]
        c_lbl = self.tr("concept")
        m_lbl = self.tr("sect_mean")
        cols = [c_lbl] + nombres + [m_lbl]
        t["columns"] = cols
        for c in cols:
            t.heading(c, text=c)
            t.column(c, width=260 if c == c_lbl else 135, minwidth=95, anchor="w" if c == c_lbl else "e")

        template = per_company[0][2][0]
        t.insert("", "end", values=[self.tr("sec_rat")] + [""] * (len(nombres) + 1), tags=("section",))
        t.tag_configure("section", font=("Segoe UI", 9, "bold"), background=SECTION_BG, foreground="white")
        for r_idx, (label, _, unit) in enumerate(template):
            fila = [self.tr_term(label)]
            valores = []
            for _emp, _res, rows in per_company:
                vals_emp = [row[r_idx][1] for row in rows if num(row[r_idx][1])]
                media_emp = sum(vals_emp) / len(vals_emp) if vals_emp else None
                fila.append(self.fmt_num(media_emp, percent=(unit == "%"), multiple=(unit == "x")))
                valores.extend(vals_emp)
            media_sector = sum(valores) / len(valores) if valores else None
            fila.append(self.fmt_num(media_sector, percent=(unit == "%"), multiple=(unit == "x")))
            t.insert("", "end", values=fila)

        t.insert("", "end", values=[self.tr("sec_seg")] + [""] * (len(nombres) + 1), tags=("section",))
        cuentas = [
            "Activo total",
            "Activos circulantes",
            "Pasivos totales (calculado)",
            "Capital contable",
            "Ingresos operativos",
            "Utilidad neta",
            "EBITDA",
            "CFO - Flujo operativo",
            "Capitalización total (fila 135)",
            "Deuda financiera circulante",
            "Deuda financiera no circulante",
        ]
        for label in cuentas:
            fila = [self.tr_term(label)]
            valores = []
            for _emp, res, _rows in per_company:
                vals = [x for x in res["data"].get(label, []) if num(x)]
                media_emp = sum(vals) / len(vals) if vals else None
                fila.append(self.fmt_num(media_emp))
                valores.extend(vals)
            media_sector = sum(valores) / len(valores) if valores else None
            fila.append(self.fmt_num(media_sector))
            t.insert("", "end", values=fila)

    def _sync_series_group_state(self, group):
        """Mantiene sincronizada la seleccion de empresas en SERIES DE TIEMPO e incluye nuevas empresas."""
        g_data = self.cache.get("groups", {}).get(group, {})
        tabs = list(g_data.get("tabs") or list(g_data.get("companies", {}).keys()))
        if group not in self.series_selected_by_group:
            self.series_selected_by_group[group] = set(tabs)
            self.series_known_tabs_by_group[group] = set(tabs)
        else:
            prev_known = self.series_known_tabs_by_group.get(group, set())
            nuevas = [t for t in tabs if t not in prev_known]
            if nuevas:
                self.series_selected_by_group[group].update(nuevas)
            self.series_selected_by_group[group] = {t for t in self.series_selected_by_group[group] if t in tabs}
            self.series_known_tabs_by_group[group] = set(tabs)

        # Actualizar opciones disponibles para "+ Agregar otra empresa" (de cualquier grupo)
        opciones = []
        for g_name, gd in self.cache.get("groups", {}).items():
            for emp in (gd.get("tabs") or list(gd.get("companies", {}).keys())):
                opciones.append(f"{g_name} :: {emp}")
        self.series_add_combo.configure(values=opciones)
        if opciones and self.series_add_var.get() not in opciones:
            self.series_add_var.set(opciones[0])

    def _series_build_chips(self, group, active_color_map):
        for w in self.series_chips_frame.winfo_children():
            w.destroy()

        g_data = self.cache.get("groups", {}).get(group, {})
        tabs = list(g_data.get("tabs") or list(g_data.get("companies", {}).keys()))
        selected = self.series_selected_by_group.get(group, set())
        extras = self.series_extra_by_group.get(group, [])

        items = [("local", group, t) for t in tabs] + [("extra", eg, ec) for eg, ec in extras]
        per_row = 10
        row_frame = None
        for idx, (kind, grp_i, comp_i) in enumerate(items):
            if idx % per_row == 0:
                row_frame = tk.Frame(self.series_chips_frame, bg=CARD)
                row_frame.pack(fill="x", pady=2)

            if kind == "local":
                is_on = comp_i in selected
                color = active_color_map.get((grp_i, comp_i), MUTED)
                txt = f"✓ {comp_i}" if is_on else f"+ {comp_i}"
                cmd = lambda c=comp_i: self._series_toggle_local(c)
            else:
                is_on = True
                color = active_color_map.get((grp_i, comp_i), OK)
                txt = f"✓ {comp_i} ({grp_i[:6]}) ×"
                cmd = lambda g=grp_i, c=comp_i: self._series_remove_extra(g, c)

            btn = tk.Button(
                row_frame,
                text=txt,
                command=cmd,
                bg="#1E293B" if is_on else PANEL,
                fg=color if is_on else MUTED,
                activebackground=CARD_HI,
                activeforeground="#FFFFFF",
                relief="flat",
                highlightbackground=color if is_on else BORDER,
                highlightthickness=1,
                font=("Segoe UI", 8, "bold" if is_on else "normal"),
                padx=8,
                pady=2,
                cursor="hand2",
            )
            btn.pack(side="left", padx=(0, 5))

        total_on = len([t for t in tabs if t in selected]) + len(extras)
        self.series_sel_info_var.set(self.tr("ser_act", n=total_on))

    def _series_toggle_local(self, comp):
        if not self.current_result:
            return
        group = self.current_result["group"]
        sel = self.series_selected_by_group.setdefault(group, set())
        if comp in sel:
            sel.remove(comp)
        else:
            sel.add(comp)
        self.render_series(reset_page=False)

    def _series_remove_extra(self, ext_group, ext_comp):
        if not self.current_result:
            return
        group = self.current_result["group"]
        extras = self.series_extra_by_group.get(group, [])
        self.series_extra_by_group[group] = [(g, c) for g, c in extras if not (g == ext_group and c == ext_comp)]
        self.render_series(reset_page=False)

    def _series_add_external(self):
        if not self.current_result:
            return
        choice = self.series_add_var.get().strip()
        if " :: " not in choice:
            return
        ext_g, ext_c = choice.split(" :: ", 1)
        group = self.current_result["group"]
        if ext_g == group:
            self.series_selected_by_group.setdefault(group, set()).add(ext_c)
        else:
            extras = self.series_extra_by_group.setdefault(group, [])
            if (ext_g, ext_c) not in extras:
                extras.append((ext_g, ext_c))
        self.render_series(reset_page=False)

    def _series_select_all(self):
        if not self.current_result:
            return
        group = self.current_result["group"]
        g_data = self.cache.get("groups", {}).get(group, {})
        tabs = g_data.get("tabs") or list(g_data.get("companies", {}).keys())
        self.series_selected_by_group[group] = set(tabs)
        self.render_series(reset_page=False)

    def _series_select_none(self):
        if not self.current_result:
            return
        group = self.current_result["group"]
        self.series_selected_by_group[group] = set()
        self.series_extra_by_group[group] = []
        self.render_series(reset_page=False)

    def _series_select_only_current(self):
        if not self.current_result:
            return
        group = self.current_result["group"]
        self.series_selected_by_group[group] = {self.current_result["company"]}
        self.series_extra_by_group[group] = []
        self.render_series(reset_page=False)

    def render_series(self, reset_page=True):
        if Figure is None or FigureCanvasTkAgg is None:
            return
        if not self.current_result:
            self.series_pages = []
            self.series_page_index = 0
            self._series_show_page([], [], 0, self.tr("sync_ser"))
            return

        group = self.current_result["group"]
        self._sync_series_group_state(group)
        all_group_companies = self._per_company_from_cache(group)
        selected_set = self.series_selected_by_group.get(group, set())

        # Construir lista filtrada: locales seleccionados + externos agregados
        per_company = []
        active_color_map = {}
        for emp, res, rows in all_group_companies:
            if emp in selected_set:
                color = SERIES_COLORS[len(per_company) % len(SERIES_COLORS)]
                active_color_map[(group, emp)] = color
                per_company.append((emp, res, rows))

        for ext_g, ext_c in self.series_extra_by_group.get(group, []):
            ext_res = self.cache.get("groups", {}).get(ext_g, {}).get("companies", {}).get(ext_c)
            if ext_res:
                n = len(ext_res.get("periods", []))
                rows = [ratio_definitions(ext_res["data"], i) for i in range(n)] or [ratio_definitions(ext_res["data"], 0)]
                color = SERIES_COLORS[len(per_company) % len(SERIES_COLORS)]
                active_color_map[(ext_g, ext_c)] = color
                per_company.append((f"{ext_c} ({ext_g[:4]})", ext_res, rows))

        self._series_build_chips(group, active_color_map)
        n_companies = len(per_company)
        if not per_company:
            self._series_show_page([], [], 0, self.tr("pick_ser"))
            return

        cuentas = [m[0] for m in METRICS if m[1] is not None]
        nombres_ratio = [r[0] for r in per_company[0][2][0]]

        sec_acc = self.tr("sec_acc")
        sec_rat = self.tr("sec_rat")
        secciones = {
            sec_acc: [(sec_acc, lab, None) for lab in cuentas],
            sec_rat: [(sec_rat, lab, idx) for idx, lab in enumerate(nombres_ratio)],
        }
        pages = []
        for seccion, variables in secciones.items():
            for i in range(0, len(variables), 4):
                pages.append((seccion, variables[i : i + 4]))

        self.series_pages = pages
        if reset_page or not pages:
            self.series_page_index = 0
        else:
            self.series_page_index = min(self.series_page_index, len(pages) - 1)
        self._series_show_page(per_company, pages, n_companies)

    def _toggle_series_card(self):
        if self._series_card_visible:
            self.series_card.pack_forget()
            self._series_card_visible = False
            self.btn_toggle_series_card.configure(text=self.tr("btn_co_show"))
        else:
            self.series_card.pack(fill="x", padx=2, pady=(4, 6), before=self.series_frame)
            self._series_card_visible = True
            self.btn_toggle_series_card.configure(text=self.tr("btn_co_hide"))

    def _on_key_prev_page(self, _event=None):
        if self.notebook.index(self.notebook.select()) == 3:
            self.series_go(-1)

    def _on_key_next_page(self, _event=None):
        if self.notebook.index(self.notebook.select()) == 3:
            self.series_go(1)

    def series_go_page(self, idx):
        if not self.series_pages or not (0 <= idx < len(self.series_pages)):
            return
        self.series_page_index = idx
        self._series_show_page(self.series_per_company, self.series_pages, self.series_n_companies)

    def series_go(self, delta):
        if not self.series_pages:
            return
        self.series_go_page(self.series_page_index + delta)

    def _update_series_nav_controls(self, total_pages):
        cur = self.series_page_index
        has_pages = total_pages > 0
        self.btn_series_prev.configure(
            state="normal" if (has_pages and cur > 0) else "disabled",
            bg=ACCENT if (has_pages and cur > 0) else CARD,
        )
        self.btn_series_next.configure(
            state="normal" if (has_pages and cur < total_pages - 1) else "disabled",
            bg=ACCENT if (has_pages and cur < total_pages - 1) else CARD,
        )
        for idx, pb in enumerate(self.series_page_pills):
            if has_pages and idx == cur:
                pb.configure(bg=ACCENT, fg="white")
            else:
                pb.configure(bg=CARD, fg=TEXT if idx < total_pages else MUTED)

    def _series_show_page(self, per_company, pages, n_companies, empty_msg=None):
        if self.series_canvas is not None:
            try:
                self.series_canvas.get_tk_widget().destroy()
            except Exception:
                pass
            self.series_canvas = None

        self.series_per_company = per_company or []
        self.series_n_companies = n_companies

        def num(x):
            return isinstance(x, (int, float))

        fig = Figure(figsize=(12, 6.8), dpi=96, facecolor=BG)

        if empty_msg is not None or not pages:
            ax = fig.add_subplot(111)
            ax.set_facecolor(PANEL)
            ax.set_title(empty_msg or "Sin datos", color=TEXT)
            ax.tick_params(colors=MUTED)
            fig.tight_layout()
            self.series_page_var.set("0 / 0")
            self._update_series_nav_controls(0)
        else:
            seccion, chunk = pages[self.series_page_index]
            if len(chunk) == 1:
                axes = [fig.add_subplot(111)]
            else:
                raw_axes = fig.subplots(2, 2)
                axes = list(raw_axes.ravel()) if hasattr(raw_axes, "ravel") else [raw_axes]

            for ax_i, ax in enumerate(axes):
                ax.set_facecolor(PANEL)
                for spine in ax.spines.values():
                    spine.set_color(BORDER)
                if ax_i >= len(chunk):
                    ax.axis("off")
                    continue
                _sec, label, r_idx = chunk[ax_i]
                for c_idx, (emp, res, rows) in enumerate(self.series_per_company):
                    periods = res["periods"]
                    if r_idx is None:
                        raw = res["data"].get(label, [])
                        numeric = [v if num(v) else float("nan") for v in raw]
                    else:
                        numeric = [(row[r_idx][1] if num(row[r_idx][1]) else float("nan")) for row in rows]
                    color = SERIES_COLORS[c_idx % len(SERIES_COLORS)]
                    ax.plot(periods, numeric, marker="o", ms=3.5, lw=1.6, color=color, label=emp)
                ax.set_title(self.tr_term(label), color=TEXT, fontsize=10, fontweight="bold")
                ax.tick_params(axis="x", colors=MUTED, rotation=35, labelsize=7)
                ax.tick_params(axis="y", colors=MUTED, labelsize=7.5)
                ax.grid(True, color=BORDER, alpha=0.5)

            handles, labels_leg = axes[0].get_legend_handles_labels()
            if n_companies and handles:
                leg = fig.legend(
                    handles,
                    labels_leg,
                    loc="lower center",
                    ncol=min(8, n_companies),
                    fontsize=8,
                    facecolor=CARD,
                    edgecolor=BORDER,
                )
                for txt in leg.get_texts():
                    txt.set_color(TEXT)
            fig.suptitle(f"{seccion} · {self.tr_group(self.current_result['group'])}", color=TEXT, fontsize=11, fontweight="bold")
            bottom_pad = 0.09 if n_companies > 8 else 0.06
            fig.tight_layout(rect=(0, bottom_pad, 1, 0.94))
            self.series_page_var.set(self.tr("page_lbl", a=self.series_page_index + 1, b=len(pages), sec=seccion))
            self._update_series_nav_controls(len(pages))

        canvas = FigureCanvasTkAgg(fig, master=self.series_frame)
        canvas.draw()
        canvas.get_tk_widget().configure(bg=BG, highlightthickness=0)
        canvas.get_tk_widget().pack(fill="both", expand=True)
        self.series_canvas = canvas

    def _add(self, label, vals):
        self.tree.insert("", "end", values=[label] + [v if isinstance(v, str) else self.fmt_num(v) for v in vals])

    def render_outputs(self):
        t = self.outputs_tree
        for item in t.get_children():
            t.delete(item)
        cols = self.tr("out_cols")
        t["columns"] = cols
        for idx, c in enumerate(cols):
            t.heading(c, text=c)
            t.column(c, width=280 if idx == 1 else 180, minwidth=100, anchor="w" if idx < 2 else "e")
        t.insert("", "end", values=[self.tr("tabs")[1], self.tr("out_sub"), ""], tags=("section",))
        t.tag_configure("section", font=("Segoe UI", 9, "bold"), background=SECTION_BG, foreground="white")
        if not self.current_result:
            return
        d = self.current_result["data"]
        n = len(self.current_result.get("periods", []))
        all_idx = list(range(n))

        def num(x):
            return isinstance(x, (int, float))

        def avg(xs):
            xs = [x for x in xs if num(x)]
            return sum(xs) / len(xs) if xs else None

        m_horiz = self.tr("m_horiz")
        for label, row in METRICS:
            if row is None:
                continue
            vals = d.get(label, [])
            changes = []
            for i in all_idx:
                prev = vals[i - 1] if i > 0 and i - 1 < len(vals) else None
                cur = vals[i] if i < len(vals) else None
                if num(cur) and num(prev) and prev != 0:
                    changes.append(cur / prev - 1)
            t.insert("", "end", values=[m_horiz, self.tr_term(label), self.fmt_num(avg(changes), percent=True)])

        groups = {
            "Activo total": [
                "Activos circulantes",
                "Activos no circulantes",
                "Capital contable",
                "Utilidades retenidas",
                "Pasivos totales (calculado)",
                "Pasivos circulantes (calculado)",
                "Pasivos no circulantes",
                "Deuda financiera circulante",
                "Deuda financiera no circulante",
                "Capitalización total (fila 135)",
            ],
            "Ingresos operativos": [
                "Utilidad bruta",
                "Utilidad operativa",
                "Utilidad antes de impuestos",
                "Utilidad neta",
                "Ingreso financiero",
                "Gastos financieros",
                "EBITDA",
            ],
        }
        for base, labels in groups.items():
            basevals = d.get(base, [])
            base_loc = self.tr_term(base)
            for label in labels:
                vals = d.get(label, [])
                pcts = []
                for i in all_idx:
                    v = vals[i] if i < len(vals) else None
                    b = basevals[i] if i < len(basevals) else None
                    if num(v) and num(b) and b:
                        pcts.append(v / b)
                t.insert("", "end", values=[self.tr("m_vert", b=base_loc), self.tr_term(label), self.fmt_num(avg(pcts), percent=True)])

        all_rows = [ratio_definitions(d, i) for i in all_idx] or [ratio_definitions(d, 0)]
        m_ratio = self.tr("m_ratio")
        for r_idx, (label, _, unit) in enumerate(all_rows[0]):
            valid = [row[r_idx][1] for row in all_rows if num(row[r_idx][1])]
            mean = sum(valid) / len(valid) if valid else None
            t.insert(
                "",
                "end",
                values=[m_ratio, self.tr_term(label), self.fmt_num(mean, percent=(unit == "%"), multiple=(unit == "x"))],
            )

    def render_prices(self):
        for item in self.prices_tree.get_children():
            self.prices_tree.delete(item)
        if self.prices_canvas is not None:
            try:
                self.prices_canvas.get_tk_widget().destroy()
            except Exception:
                pass
            self.prices_canvas = None

        if not self.current_result:
            self.prices_kpi_var.set("Selecciona una empresa para ver precios semanales de Investing.com")
            return

        comp = self.current_result["company"]
        sym = canonical_ticker(comp)
        entry = self.prices_cache.get("prices", {}).get(sym)

        if not entry or not entry.get("rows"):
            self.prices_kpi_var.set(self.tr("px_no_data", s=sym))
            if Figure is not None and FigureCanvasTkAgg is not None:
                fig = Figure(figsize=(10, 3.6), dpi=96, facecolor=BG)
                ax = fig.add_subplot(111)
                ax.set_facecolor(PANEL)
                ax.text(0.5, 0.5, self.tr("px_no_data", s=sym), ha="center", va="center", color=MUTED)
                ax.set_xticks([])
                ax.set_yticks([])
                fig.tight_layout()
                self.prices_canvas = FigureCanvasTkAgg(fig, master=self.prices_chart_frame)
                self.prices_canvas.draw()
                self.prices_canvas.get_tk_widget().pack(fill="both", expand=True)
            return

        rows = entry["rows"]
        valid = [r for r in rows if isinstance(r.get("close"), (int, float))]
        if not valid:
            return

        first_c = valid[0]["close"]
        last_c = valid[-1]["close"]
        ret_5y = (last_c / first_c - 1) if first_c else 0.0
        min_5y = min(r["close"] for r in valid)
        max_5y = max(r["close"] for r in valid)
        exch = entry.get("exchange", "")
        desc = entry.get("description", sym)
        self.prices_kpi_var.set(
            self.tr(
                "px_kpi",
                d=desc,
                ex=exch,
                s=sym,
                c=self.fmt_num(last_c, currency=True),
                r=self.fmt_num(ret_5y, percent=True, signed=True),
                mn=self.fmt_num(min_5y, currency=True),
                mx=self.fmt_num(max_5y, currency=True),
                n=len(rows),
                u=entry.get("updated_at", ""),
            )
        )

        # Tabla (mas reciente arriba)
        for r in reversed(rows):
            vol = self.fmt_num(r["volume"], dec=0) if isinstance(r.get("volume"), (int, float)) else self.tr("na")
            chg = self.fmt_num(r["change_pct"] / 100.0, percent=True, signed=True) if isinstance(r.get("change_pct"), (int, float)) else self.tr("na")
            self.prices_tree.insert(
                "",
                "end",
                values=(
                    r["date"],
                    self.fmt_num(r.get("close"), currency=True) if isinstance(r.get("close"), (int, float)) else self.tr("na"),
                    self.fmt_num(r.get("open"), currency=True) if isinstance(r.get("open"), (int, float)) else self.tr("na"),
                    self.fmt_num(r.get("high"), currency=True) if isinstance(r.get("high"), (int, float)) else self.tr("na"),
                    self.fmt_num(r.get("low"), currency=True) if isinstance(r.get("low"), (int, float)) else self.tr("na"),
                    vol,
                    chg,
                ),
            )

        # Grafico semanal con SMA 20w y SMA 50w
        if Figure is not None and FigureCanvasTkAgg is not None:
            fig = Figure(figsize=(10.5, 3.8), dpi=96, facecolor=BG)
            ax = fig.add_subplot(111)
            ax.set_facecolor(PANEL)
            for spine in ax.spines.values():
                spine.set_color(BORDER)

            dates = [datetime.strptime(r["date"], "%Y-%m-%d").date() for r in valid]
            closes = [r["close"] for r in valid]
            ax.plot(dates, closes, color="#38BDF8", linewidth=1.8, label=self.tr("px_close"))
            ax.fill_between(dates, closes, min_5y * 0.96, color="#38BDF8", alpha=0.10)

            def _sma(vals, w):
                out = []
                for idx in range(len(vals)):
                    if idx + 1 < w:
                        out.append(None)
                    else:
                        out.append(sum(vals[idx + 1 - w : idx + 1]) / w)
                return out

            if len(closes) >= 20:
                ax.plot(dates, _sma(closes, 20), color=WARN, linewidth=1.2, linestyle="--", label="SMA 20w")
            if len(closes) >= 50:
                ax.plot(dates, _sma(closes, 50), color=OK, linewidth=1.2, linestyle="-.", label="SMA 50w")

            ax.set_title(self.tr("px_title", d=desc, s=sym), color=TEXT, fontsize=10, fontweight="bold")
            ax.tick_params(colors=TEXT, labelsize=8)
            ax.grid(True, color=BORDER, linestyle="--", alpha=0.35)
            ax.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=8, loc="upper left")
            fig.tight_layout()
            self.prices_canvas = FigureCanvasTkAgg(fig, master=self.prices_chart_frame)
            self.prices_canvas.draw()
            self.prices_canvas.get_tk_widget().pack(fill="both", expand=True)

    def export_prices_xlsx(self):
        prices_map = self.prices_cache.get("prices", {})
        if not prices_map:
            messagebox.showinfo("Exportar Precios", "Primero descarga los precios de Investing.com.")
            return
        if Workbook is None:
            messagebox.showerror("Dependencia", "Instala openpyxl: pip install openpyxl")
            return

        sym = canonical_ticker(self.current_result["company"]) if self.current_result else sorted(prices_map.keys())[0]
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"Precios_Investing_5A_{sym}.xlsx",
        )
        if not path:
            return

        wb = Workbook()
        ws = wb.active
        ws.title = f"Precios_{sym}"[:31]
        ws.append(["Fecha", "Cierre", "Apertura", "Máximo", "Mínimo", "Volumen", "Var %"])
        entry = prices_map.get(sym, {})
        for r in reversed(entry.get("rows", [])):
            ws.append([r.get("date"), r.get("close"), r.get("open"), r.get("high"), r.get("low"), r.get("volume"), r.get("change_pct")])

        # Hoja consolidada con cierres semanales de todos los activos en cache
        ws_all = wb.create_sheet("Cierres_5A_Todos")
        tickers = sorted(prices_map.keys())
        all_dates = sorted(
            {r["date"] for t in tickers for r in prices_map[t].get("rows", [])},
            reverse=True,
        )
        by_date = {t: {r["date"]: r.get("close") for r in prices_map[t].get("rows", [])} for t in tickers}
        ws_all.append(["Fecha"] + tickers)
        for d in all_dates:
            ws_all.append([d] + [by_date[t].get(d) for t in tickers])

        for sheet in (ws, ws_all):
            for cell in sheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="203864")
                cell.alignment = Alignment(horizontal="center")
            sheet.freeze_panes = "B2"

        wb.save(path)
        self.status.set(f"Precios exportados: {path}")
        messagebox.showinfo("Exportación Exitosa", f"Precios semanales 5A guardados en:\n{path}")

    # ----------------------------- EDA Y BETA -----------------------------
    def _build_tab_eda(self):
        tab_eda = ttk.Frame(self.notebook)
        self.notebook.add(tab_eda, text=self.tr("tabs")[5])

        ctrl = tk.Frame(tab_eda, bg=PANEL, padx=12, pady=8)
        ctrl.pack(fill="x")

        tk.Label(ctrl, text=self.tr("eda_period"), bg=PANEL, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        self.eda_period_combo = ttk.Combobox(
            ctrl, textvariable=self.eda_period_var, values=[self.tr("all_5y")], state="readonly", width=12
        )
        self.eda_period_combo.pack(side="left", padx=(4, 10))
        self.eda_period_combo.bind("<<ComboboxSelected>>", lambda _e: self.render_eda())

        tk.Label(ctrl, text=self.tr("eda_bench"), bg=PANEL, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        self.eda_bench_combo = ttk.Combobox(
            ctrl,
            textvariable=self.eda_bench_var,
            values=[
                "US500 · S&P 500",
                "QQQ · Nasdaq 100",
                "SPY · SPDR S&P 500",
                "PORTFOLIO · Biblioteca",
            ],
            state="readonly",
            width=24,
        )
        self.eda_bench_combo.pack(side="left", padx=(4, 10))
        self.eda_bench_combo.bind("<<ComboboxSelected>>", lambda _e: self.render_eda())

        tk.Label(ctrl, text=self.tr("eda_group"), bg=PANEL, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        self.eda_group_combo = ttk.Combobox(
            ctrl,
            textvariable=self.eda_group_display_var,
            values=self._eda_groups_display(),
            state="readonly",
            width=16,
        )
        self.eda_group_combo.pack(side="left", padx=(4, 12))
        self.eda_group_combo.bind("<<ComboboxSelected>>", self._on_eda_group_combo)

        self.btn_eda_exp = tk.Button(
            ctrl,
            text=self.tr("btn_exp_eda"),
            command=self.export_eda_xlsx,
            bg=CARD_HI,
            fg=TEXT,
            activebackground=BORDER,
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 8, "bold"),
            padx=11,
            pady=4,
            cursor="hand2",
        )
        self.btn_eda_exp.pack(side="right", padx=(6, 0))

        self.btn_eda_bench = tk.Button(
            ctrl,
            text=self.tr("btn_sync_bench"),
            command=lambda: self.sync_benchmarks_investing(silent=False),
            bg=OK,
            fg="white",
            activebackground="#059669",
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 8, "bold"),
            padx=11,
            pady=4,
            cursor="hand2",
        )
        self.btn_eda_bench.pack(side="right")

        # Fila 1B: Vistas graficas EDA
        views_bar = tk.Frame(tab_eda, bg=PANEL, padx=12, pady=4)
        views_bar.pack(fill="x")
        tk.Label(views_bar, text=self.tr("eda_viz"), bg=PANEL, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 8))
        eda_lbls = self.tr("eda_views")
        for idx, (_def_lbl, key) in enumerate(EDA_VIEWS):
            label = eda_lbls[idx] if idx < len(eda_lbls) else _def_lbl
            b = tk.Button(
                views_bar,
                text=label,
                command=lambda k=key: self._set_eda_view(k),
                bg=ACCENT if key == self.eda_view else CARD,
                fg="white" if key == self.eda_view else TEXT,
                activebackground=ACCENT_HI,
                activeforeground="white",
                relief="flat",
                font=("Segoe UI", 8, "bold"),
                padx=10,
                pady=4,
                cursor="hand2",
            )
            b.pack(side="left", padx=3)
            self.eda_view_buttons[key] = b

        # Barra 2: Parametros Damodaran (Rf, Rm, ERP y Sync NYU)
        self.damo_bar = tk.Frame(tab_eda, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=12, pady=5)
        damo_bar = self.damo_bar
        damo_bar.pack(fill="x", padx=6, pady=(4, 0))

        tk.Label(damo_bar, text=self.tr("damo_lbl"), bg=CARD, fg=WARN, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 6))
        self.eda_preset_combo = ttk.Combobox(
            damo_bar,
            textvariable=self.eda_preset_display_var,
            values=self._presets_display(),
            state="readonly",
            width=28,
        )
        self.eda_preset_combo.pack(side="left", padx=(0, 10))
        self.eda_preset_combo.bind("<<ComboboxSelected>>", self._on_damodaran_preset_changed)

        tk.Label(damo_bar, text="Rf (%):", bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        ent_rf = tk.Entry(
            damo_bar, textvariable=self.eda_rf_var, bg=BG, fg=TEXT, insertbackground=TEXT,
            relief="flat", highlightbackground=BORDER, highlightthickness=1, width=6, font=("Segoe UI", 9, "bold")
        )
        ent_rf.pack(side="left", padx=(4, 10), ipady=2)
        ent_rf.bind("<Return>", lambda _e: self._apply_damodaran_manual())

        tk.Label(damo_bar, text="Rm (%):", bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left")
        ent_rm = tk.Entry(
            damo_bar, textvariable=self.eda_rm_var, bg=BG, fg=TEXT, insertbackground=TEXT,
            relief="flat", highlightbackground=BORDER, highlightthickness=1, width=6, font=("Segoe UI", 9, "bold")
        )
        ent_rm.pack(side="left", padx=(4, 10), ipady=2)
        ent_rm.bind("<Return>", lambda _e: self._apply_damodaran_manual())

        tk.Label(damo_bar, textvariable=self.eda_erp_var, bg=CARD, fg=OK, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 10))

        self.btn_apply_rf = tk.Button(
            damo_bar,
            text=self.tr("btn_apply_rf"),
            command=self._apply_damodaran_manual,
            bg=ACCENT,
            fg="white",
            activebackground=ACCENT_HI,
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=2,
            cursor="hand2",
        )
        self.btn_apply_rf.pack(side="left", padx=(0, 8))

        self.btn_eda_damo = tk.Button(
            damo_bar,
            text=self.tr("btn_sync_nyu"),
            command=self.sync_damodaran_live,
            bg="#1E3A5F",
            fg="white",
            activebackground=ACCENT_HI,
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 8, "bold"),
            padx=9,
            pady=2,
            cursor="hand2",
        )
        self.btn_eda_damo.pack(side="right")

        # Tira KPI estadistica de la empresa activa
        kpi_bar = tk.Frame(tab_eda, bg=BG, padx=6, pady=5)
        kpi_bar.pack(fill="x")
        kpi_defs = [
            ("beta", self.tr("kpi_beta"), CYAN),
            ("capm_ke", self.tr("kpi_ke"), WARN),
            ("alpha_jensen", self.tr("kpi_aj"), OK),
            ("r2_corr", self.tr("kpi_r2"), TEXT),
            ("cum_ret", self.tr("kpi_cum"), OK),
            ("cagr", self.tr("kpi_cagr"), "#38BDF8"),
            ("vol", self.tr("kpi_vol"), WARN),
            ("sharpe_var", self.tr("kpi_sh_var"), PURPLE),
            ("dd_skew", self.tr("kpi_dd_sk"), DANGER),
        ]
        for key, title, col in kpi_defs:
            card = tk.Frame(kpi_bar, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=8, pady=5)
            card.pack(side="left", fill="x", expand=True, padx=3)
            tk.Label(card, text=title, bg=CARD, fg=MUTED, font=("Segoe UI", 7, "bold"), anchor="w").pack(fill="x")
            lbl = tk.Label(card, text="-", bg=CARD, fg=col, font=("Segoe UI", 11, "bold"), anchor="w")
            lbl.pack(fill="x")
            self.eda_kpi_labels[key] = lbl

        # Contenedor vertical: graficos EDA arriba, tablas Anual + Ranking Beta abajo
        paned = tk.PanedWindow(tab_eda, orient=tk.VERTICAL, bg=BG, sashwidth=6, sashrelief="flat", bd=0)
        paned.pack(fill="both", expand=True)

        self.eda_chart_frame = tk.Frame(paned, bg=PANEL)
        paned.add(self.eda_chart_frame, minsize=290, stretch="always")

        tbl_nb_wrap = tk.Frame(paned, bg=BG)
        self.eda_sub_nb = ttk.Notebook(tbl_nb_wrap)
        self.eda_sub_nb.pack(fill="both", expand=True)

        # Subtab 1: Desglose Anual y Completo de la empresa seleccionada
        f_ann = ttk.Frame(self.eda_sub_nb)
        self.eda_sub_nb.add(f_ann, text=self.tr("sub_ann"))
        ann_cols = (
            "periodo", "semanas", "p_ini", "p_fin", "ret_acum", "cagr",
            "media_sem", "mediana", "vol_anual", "min_max", "skew",
            "kurt", "var95", "max_dd", "sharpe", "beta", "capm_ke", "alpha_jensen", "treynor", "r2",
        )
        self.eda_annual_tree = ttk.Treeview(f_ann, columns=ann_cols, show="headings")
        ann_hdrs = self.tr("ann_headers")
        ann_specs = [
            ("periodo", 105, "w"), ("semanas", 48, "center"), ("p_ini", 74, "e"), ("p_fin", 74, "e"),
            ("ret_acum", 84, "e"), ("cagr", 74, "e"), ("media_sem", 78, "e"), ("mediana", 72, "e"),
            ("vol_anual", 78, "e"), ("min_max", 116, "center"), ("skew", 58, "e"), ("kurt", 64, "e"),
            ("var95", 72, "e"), ("max_dd", 74, "e"), ("sharpe", 70, "e"), ("beta", 66, "e"),
            ("capm_ke", 74, "e"), ("alpha_jensen", 78, "e"), ("treynor", 68, "e"), ("r2", 56, "e"),
        ]
        for idx, (cid, w, anc) in enumerate(ann_specs):
            self.eda_annual_tree.heading(cid, text=ann_hdrs[idx])
            self.eda_annual_tree.column(cid, width=w, anchor=anc, minwidth=48)
        self.eda_annual_tree.tag_configure("full", background="#1E293B", foreground="#FFFFFF", font=("Segoe UI", 9, "bold"))
        ay_sb = ttk.Scrollbar(f_ann, orient="vertical", command=self.eda_annual_tree.yview)
        ax_sb = ttk.Scrollbar(f_ann, orient="horizontal", command=self.eda_annual_tree.xview)
        self.eda_annual_tree.configure(yscrollcommand=ay_sb.set, xscrollcommand=ax_sb.set)
        self.eda_annual_tree.grid(row=0, column=0, sticky="nsew")
        ay_sb.grid(row=0, column=1, sticky="ns")
        ax_sb.grid(row=1, column=0, sticky="ew")
        f_ann.rowconfigure(0, weight=1)
        f_ann.columnconfigure(0, weight=1)

        # Subtab 2: Beta y Estadistica de Todas las Empresas
        f_all = ttk.Frame(self.eda_sub_nb)
        self.eda_sub_nb.add(f_all, text=self.tr("sub_all"))
        all_cols = (
            "ticker", "empresa", "sector", "semanas", "ret_acum", "cagr",
            "vol_anual", "sharpe", "max_dd", "var95", "skew", "kurt",
            "beta", "capm_ke", "alpha_jensen", "treynor", "r2", "corr",
        )
        self.eda_all_tree = ttk.Treeview(f_all, columns=all_cols, show="headings")
        all_hdrs = self.tr("all_headers")
        all_specs = [
            ("ticker", 66, "w"), ("empresa", 120, "w"), ("sector", 115, "w"), ("semanas", 48, "center"),
            ("ret_acum", 84, "e"), ("cagr", 72, "e"), ("vol_anual", 78, "e"), ("sharpe", 70, "e"),
            ("max_dd", 74, "e"), ("var95", 72, "e"), ("skew", 58, "e"), ("kurt", 64, "e"),
            ("beta", 68, "e"), ("capm_ke", 74, "e"), ("alpha_jensen", 78, "e"), ("treynor", 68, "e"),
            ("r2", 58, "e"), ("corr", 58, "e"),
        ]
        for idx, (cid, w, anc) in enumerate(all_specs):
            self.eda_all_tree.heading(cid, text=all_hdrs[idx], command=lambda c=cid: self._sort_eda_all(c))
            self.eda_all_tree.column(cid, width=w, anchor=anc, minwidth=48)
        self.eda_all_tree.bind("<Double-1>", self._on_eda_company_dblclick)
        ly_sb = ttk.Scrollbar(f_all, orient="vertical", command=self.eda_all_tree.yview)
        lx_sb = ttk.Scrollbar(f_all, orient="horizontal", command=self.eda_all_tree.xview)
        self.eda_all_tree.configure(yscrollcommand=ly_sb.set, xscrollcommand=lx_sb.set)
        self.eda_all_tree.grid(row=0, column=0, sticky="nsew")
        ly_sb.grid(row=0, column=1, sticky="ns")
        lx_sb.grid(row=1, column=0, sticky="ew")
        f_all.rowconfigure(0, weight=1)
        f_all.columnconfigure(0, weight=1)

        paned.add(tbl_nb_wrap, minsize=210, stretch="always")

    def sync_benchmarks_investing(self, silent=False):
        if self._sincronizando_precios:
            return
        self._sincronizando_precios = True
        self.btn_eda_bench.configure(state="disabled")
        self.status.set("Descargando benchmarks de mercado (S&P 500 / QQQ) desde Investing.com...")
        snapshot = json.loads(json.dumps(self.prices_cache))

        def worker():
            try:
                client = InvestingPricesClient()
                nuevo_px, ok_cnt, errores = client.sync_prices(
                    ["US500", "QQQ", "SPY"],
                    existing_cache=snapshot,
                    force=True,
                    progress_cb=lambda m: self._cola_ui.put(lambda msg=m: self.status.set(msg)),
                )
                self._cola_ui.put(lambda p=nuevo_px, o=ok_cnt, e=errores, s=silent: self._benchmarks_ok(p, o, e, s))
            except Exception as exc:
                msg = str(exc)
                self._cola_ui.put(lambda m=msg, s=silent: self._benchmarks_err(m, s))

        threading.Thread(target=worker, daemon=True).start()

    def _benchmarks_ok(self, nuevo_px, ok_cnt, errores, silent):
        self._sincronizando_precios = False
        self.btn_eda_bench.configure(state="normal")
        self.prices_cache = nuevo_px
        self._guardar_precios_local()
        self.render_eda()
        self.status.set(f"Benchmarks actualizados desde Investing.com ({ok_cnt} descargados).")
        if not silent and errores:
            messagebox.showwarning("Benchmark Investing", "\n".join(errores))

    def _benchmarks_err(self, msg, silent):
        self._sincronizando_precios = False
        self.btn_eda_bench.configure(state="normal")
        self.status.set("No se pudo descargar el benchmark de Investing.com (usando respaldo local si aplica).")
        if not silent:
            messagebox.showerror("Benchmark Investing", msg)

    def _on_eda_group_combo(self, _evt=None):
        idx = self.eda_group_combo.current()
        keys = ["Todas"] + list(SHEETS.keys())
        if 0 <= idx < len(keys):
            self.eda_group_var.set(keys[idx])
        self.render_eda()

    def _on_damodaran_preset_changed(self, _evt=None):
        idx = self.eda_preset_combo.current()
        keys = list(DAMODARAN_PRESETS.keys())
        if 0 <= idx < len(keys):
            self.eda_preset_var.set(keys[idx])
        p = DAMODARAN_PRESETS.get(self.eda_preset_var.get())
        if p and self.eda_preset_var.get() != "Personalizado":
            self.eda_rf_var.set(f"{p['rf'] * 100:.2f}")
            self.eda_rm_var.set(f"{p['rm'] * 100:.2f}")
            self._update_erp_label(p["rf"], p["rm"])
        self._sync_display_vars()
        self.render_eda()

    def _update_erp_label(self, rf, rm):
        self.eda_erp_var.set(f"ERP (Rm-Rf): {(rm - rf) * 100:+.2f}%")

    def _get_rf_rm(self):
        try:
            rf = float(str(self.eda_rf_var.get()).replace("%", "").replace(",", ".").strip()) / 100.0
        except ValueError:
            rf = 0.0453
        try:
            rm = float(str(self.eda_rm_var.get()).replace("%", "").replace(",", ".").strip()) / 100.0
        except ValueError:
            rm = 0.1002
        self._update_erp_label(rf, rm)
        return rf, rm

    def _apply_damodaran_manual(self):
        rf, rm = self._get_rf_rm()
        self.eda_rf_var.set(f"{rf * 100:.2f}")
        self.eda_rm_var.set(f"{rm * 100:.2f}")
        self.eda_preset_var.set("Personalizado")
        self._sync_display_vars()
        self.render_eda()

    def sync_damodaran_live(self):
        if self._sincronizando_damodaran:
            return
        self._sincronizando_damodaran = True
        self.btn_eda_damo.configure(state="disabled")
        self.status.set("Consultando datos históricos oficiales de Aswath Damodaran (NYU Stern)...")

        def worker():
            try:
                res = fetch_damodaran_histret()
                self._cola_ui.put(lambda d=res: self._damodaran_ok(d))
            except Exception as exc:
                msg = str(exc)
                self._cola_ui.put(lambda m=msg: self._damodaran_err(m))

        threading.Thread(target=worker, daemon=True).start()

    def _damodaran_ok(self, d):
        self._sincronizando_damodaran = False
        self.btn_eda_damo.configure(state="normal")
        DAMODARAN_PRESETS["Hist. Geom. (1928-2025)"].update({"rf": d["rf_geom"], "rm": d["rm_geom"]})
        DAMODARAN_PRESETS["Hist. Aritm. (1928-2025)"].update({"rf": d["rf_arith"], "rm": d["rm_arith"]})
        cur = self.eda_preset_var.get()
        if cur in DAMODARAN_PRESETS and cur != "Personalizado":
            p = DAMODARAN_PRESETS[cur]
            self.eda_rf_var.set(f"{p['rf'] * 100:.2f}")
            self.eda_rm_var.set(f"{p['rm'] * 100:.2f}")
        self.render_eda()
        self.status.set(
            f"Damodaran ({d['start_year']}-{d['end_year']}): S&P500 Geom={d['rm_geom']*100:.2f}% / T.Bond={d['rf_geom']*100:.2f}% "
            f"| Arit={d['rm_arith']*100:.2f}% / T.Bond={d['rf_arith']*100:.2f}%"
        )

    def _damodaran_err(self, msg):
        self._sincronizando_damodaran = False
        self.btn_eda_damo.configure(state="normal")
        self.status.set("No se pudo conectar con NYU Stern (se mantienen parámetros locales de Damodaran).")
        messagebox.showerror("Damodaran NYU", msg)

    def _eda_company_catalog(self):
        """Retorna [(ticker, nombre_tab, grupo_str)] deduplicado por ticker canonico."""
        by_sym = {}
        groups_dict = self.cache.get("groups", {})
        for g_name in SHEETS:
            g_data = groups_dict.get(g_name, {})
            tabs = g_data.get("tabs") or SHEETS[g_name].get("known_tabs", [])
            for comp in tabs:
                sym = canonical_ticker(comp)
                if not sym or sym in BENCHMARK_PAIR_IDS:
                    continue
                if sym not in by_sym:
                    by_sym[sym] = {"ticker": sym, "company": comp, "groups": [g_name], "primary_group": g_name}
                elif g_name not in by_sym[sym]["groups"]:
                    by_sym[sym]["groups"].append(g_name)
        return list(by_sym.values())

    def _set_eda_view(self, view_key):
        self.eda_view = view_key
        for k, btn in self.eda_view_buttons.items():
            btn.configure(bg=ACCENT if k == view_key else CARD, fg="white" if k == view_key else TEXT)
        self.render_eda()

    def _sort_eda_all(self, col):
        if self.eda_sort_col == col:
            self.eda_sort_desc = not self.eda_sort_desc
        else:
            self.eda_sort_col = col
            self.eda_sort_desc = col not in ("ticker", "empresa", "sector")
        self._populate_eda_all_tree()

    def _on_eda_company_dblclick(self, _evt=None):
        sel = self.eda_all_tree.selection()
        if not sel:
            return
        vals = self.eda_all_tree.item(sel[0], "values")
        if not vals:
            return
        sym = vals[0]
        for rec in self._eda_all_records:
            if rec["ticker"] == sym:
                grp = rec["primary_group"]
                comp = rec["company"]
                if grp in SHEETS:
                    self.group_var.set(grp)
                    g_data = self.cache.get("groups", {}).get(grp, {})
                    tabs = g_data.get("tabs") or SHEETS[grp]["known_tabs"]
                    self.company_combo.configure(values=tabs)
                    self.company_var.set(comp)
                    res = g_data.get("companies", {}).get(comp)
                    if res is not None:
                        self._activar_empresa(res, refrescar_grupo=True)
                break

    def _fmt_eda_pct(self, val, dec=2, plus=True):
        return self.fmt_num(val, percent=True, dec=dec, signed=plus)

    def _fmt_eda_num(self, val, dec=2):
        return self.fmt_num(val, dec=dec)

    def _populate_eda_all_tree(self):
        for item in self.eda_all_tree.get_children():
            self.eda_all_tree.delete(item)
        col = self.eda_sort_col

        def _key_fn(r):
            v = r.get(col)
            if v is None:
                return (1, 0 if isinstance(r.get("beta"), (int, float)) else "")
            if isinstance(v, (int, float)):
                return (0, -v if self.eda_sort_desc else v)
            return (0, str(v).lower())

        ordered = sorted(self._eda_all_records, key=_key_fn)
        if self.eda_sort_desc and ordered and isinstance(ordered[0].get(col), str):
            ordered.reverse()

        for r in ordered:
            self.eda_all_tree.insert(
                "",
                "end",
                values=(
                    r["ticker"],
                    r["company"],
                    r["sector"],
                    r["n_weeks"],
                    self._fmt_eda_pct(r["cum_return"]),
                    self._fmt_eda_pct(r["cagr"]),
                    self._fmt_eda_pct(r["vol_annual"], plus=False),
                    self._fmt_eda_num(r["sharpe"]),
                    self._fmt_eda_pct(r["max_drawdown"]),
                    self._fmt_eda_pct(r["var_95"]),
                    self._fmt_eda_num(r["skew"]),
                    self._fmt_eda_num(r["kurtosis"]),
                    self._fmt_eda_num(r["beta"]),
                    self._fmt_eda_pct(r["capm_ke"]),
                    self._fmt_eda_pct(r["alpha_jensen"]),
                    self._fmt_eda_num(r["treynor"]),
                    self._fmt_eda_num(r["r2"]),
                    self._fmt_eda_num(r["corr"]),
                ),
            )

    def render_eda(self):
        if not hasattr(self, "eda_annual_tree"):
            return
        for item in self.eda_annual_tree.get_children():
            self.eda_annual_tree.delete(item)
        for item in self.eda_all_tree.get_children():
            self.eda_all_tree.delete(item)
        if self.eda_canvas is not None:
            try:
                self.eda_canvas.get_tk_widget().destroy()
            except Exception:
                pass
            self.eda_canvas = None

        prices_map = self.prices_cache.get("prices", {})
        catalog = self._eda_company_catalog()
        all_syms = [c["ticker"] for c in catalog]

        years_set = set()
        for sym in all_syms:
            for r in prices_map.get(sym, {}).get("rows", []):
                d = str(r.get("date", ""))[:4]
                if d.isdigit():
                    years_set.add(d)
        period_opts = [self.tr("all_5y")] + sorted(years_set, reverse=True)
        self.eda_period_combo.configure(values=period_opts)
        if self.eda_period_var.get() not in period_opts:
            self.eda_period_var.set(self.tr("all_5y"))

        yr_sel = self.eda_period_var.get()
        year_filter = yr_sel if yr_sel.isdigit() else None

        bench_raw = self.eda_bench_var.get()
        bench_code = bench_raw.split("·")[0].strip() if "·" in bench_raw else "US500"
        bench_ret_map, bench_label = build_benchmark_returns(prices_map, bench_code, all_syms)
        rf_annual, rm_annual = self._get_rf_rm()

        comp = self.current_result["company"] if self.current_result else self.company_var.get()
        sym_act = canonical_ticker(comp)
        rows_act = prices_map.get(sym_act, {}).get("rows", [])

        annual_list = compute_company_annual_eda(
            rows_act, bench_ret_map=bench_ret_map, rf_annual=rf_annual, rm_annual=rm_annual
        )
        self._eda_annual_records = annual_list
        for p_lbl, st in annual_list:
            tag = "full" if p_lbl.startswith("COMPLETO") else ""
            disp_lbl = self.tr("full_5y") if tag else p_lbl
            self.eda_annual_tree.insert(
                "",
                "end",
                tags=(tag,) if tag else (),
                values=(
                    disp_lbl,
                    st["n_weeks"],
                    self.fmt_num(st["price_start"], currency=True),
                    self.fmt_num(st["price_end"], currency=True),
                    self._fmt_eda_pct(st["cum_return"]),
                    self._fmt_eda_pct(st["cagr"]),
                    self._fmt_eda_pct(st["mean_weekly"]),
                    self._fmt_eda_pct(st["median_weekly"]),
                    self._fmt_eda_pct(st["vol_annual"], plus=False),
                    f"{self._fmt_eda_pct(st['min_weekly'], dec=1)} / {self._fmt_eda_pct(st['max_weekly'], dec=1)}",
                    self._fmt_eda_num(st["skew"]),
                    self._fmt_eda_num(st["kurtosis"]),
                    self._fmt_eda_pct(st["var_95"]),
                    self._fmt_eda_pct(st["max_drawdown"]),
                    self._fmt_eda_num(st["sharpe"]),
                    self._fmt_eda_num(st["beta"]),
                    self._fmt_eda_pct(st["capm_ke"]),
                    self._fmt_eda_pct(st["alpha_jensen"]),
                    self._fmt_eda_num(st["treynor"]),
                    self._fmt_eda_num(st["r2"]),
                ),
            )

        st_act = compute_period_stats(
            rows_act, bench_ret_map=bench_ret_map, year_filter=year_filter, rf_annual=rf_annual, rm_annual=rm_annual
        )
        if st_act:
            self.eda_kpi_labels["beta"].config(text=f"{self._fmt_eda_num(st_act['beta'])}  ({bench_code})")
            self.eda_kpi_labels["capm_ke"].config(text=self._fmt_eda_pct(st_act["capm_ke"]))
            aj = st_act["alpha_jensen"]
            self.eda_kpi_labels["alpha_jensen"].config(
                text=self._fmt_eda_pct(aj),
                fg=(OK if (aj is not None and aj >= 0) else DANGER),
            )
            self.eda_kpi_labels["r2_corr"].config(
                text=f"{self._fmt_eda_num(st_act['r2'])} / {self._fmt_eda_num(st_act['corr'])}"
            )
            self.eda_kpi_labels["cum_ret"].config(text=self._fmt_eda_pct(st_act["cum_return"]))
            self.eda_kpi_labels["cagr"].config(text=self._fmt_eda_pct(st_act["cagr"]))
            self.eda_kpi_labels["vol"].config(text=self._fmt_eda_pct(st_act["vol_annual"], plus=False))
            self.eda_kpi_labels["sharpe_var"].config(
                text=f"{self._fmt_eda_num(st_act['sharpe'])} / {self._fmt_eda_pct(st_act['var_95'])}"
            )
            self.eda_kpi_labels["dd_skew"].config(
                text=f"{self._fmt_eda_pct(st_act['max_drawdown'])} / {self._fmt_eda_num(st_act['skew'])}"
            )
        else:
            for lbl in self.eda_kpi_labels.values():
                lbl.config(text="-")

        grp_filter = self.eda_group_var.get()
        records = []
        for c in catalog:
            if grp_filter != "Todas" and grp_filter not in c["groups"]:
                continue
            r_list = prices_map.get(c["ticker"], {}).get("rows", [])
            st = compute_period_stats(
                r_list, bench_ret_map=bench_ret_map, year_filter=year_filter, rf_annual=rf_annual, rm_annual=rm_annual
            )
            if not st:
                continue
            records.append({
                "ticker": c["ticker"],
                "company": c["company"],
                "primary_group": c["primary_group"],
                "sector": " / ".join(c["groups"]),
                **st,
            })
        self._eda_all_records = records
        self._populate_eda_all_tree()

        if Figure is None or FigureCanvasTkAgg is None:
            return

        fig = Figure(figsize=(11.2, 4.3), dpi=96, facecolor=BG)
        if self.eda_view == "resumen":
            self._draw_eda_resumen(fig, sym_act, yr_sel, st_act, annual_list, bench_label)
        elif self.eda_view == "beta":
            self._draw_eda_beta(fig, yr_sel, grp_filter, records, bench_label, sym_act)
        elif self.eda_view == "sml":
            self._draw_eda_sml(fig, yr_sel, grp_filter, records, sym_act, rf_annual, rm_annual)
        elif self.eda_view == "boxplot":
            self._draw_eda_boxplot(fig, sym_act, annual_list, records, yr_sel)
        elif self.eda_view == "corr":
            self._draw_eda_corr(fig, prices_map, records, year_filter, bench_code, yr_sel)

        fig.tight_layout(pad=1.4)
        self.eda_canvas = FigureCanvasTkAgg(fig, master=self.eda_chart_frame)
        self.eda_canvas.draw()
        self.eda_canvas.get_tk_widget().pack(fill="both", expand=True)

    @staticmethod
    def _style_eda_ax(ax):
        ax.set_facecolor(PANEL)
        ax.tick_params(colors=TEXT, labelsize=8)
        for sp in ax.spines.values():
            sp.set_color(BORDER)
        ax.grid(True, color=BORDER, linestyle="--", alpha=0.32)
        ax.set_axisbelow(True)

    def _draw_eda_resumen(self, fig, sym, yr_sel, st, annual_list, bench_label):
        axes = [fig.add_subplot(221), fig.add_subplot(222), fig.add_subplot(223), fig.add_subplot(224)]
        for ax in axes:
            self._style_eda_ax(ax)

        if not st:
            axes[0].text(0.5, 0.5, f"Sin datos de precios para {sym}", ha="center", va="center", color=MUTED)
            return

        ax1 = axes[0]
        rets_pct = [r * 100.0 for r in st["returns"]]
        mu_p = st["mean_weekly"] * 100.0
        sd_p = st["std_weekly"] * 100.0
        var_p = st["var_95"] * 100.0
        bins = min(28, max(10, int(math.sqrt(len(rets_pct)) * 1.4)))
        ax1.hist(rets_pct, bins=bins, density=True, color="#38BDF8", alpha=0.65, edgecolor=BG)
        if sd_p > 1e-6:
            xs = [min(rets_pct) + (max(rets_pct) - min(rets_pct)) * i / 120.0 for i in range(121)]
            pdf = [
                (1.0 / (sd_p * math.sqrt(2.0 * math.pi))) * math.exp(-0.5 * ((x - mu_p) / sd_p) ** 2)
                for x in xs
            ]
            ax1.plot(xs, pdf, color=WARN, linewidth=1.6, label="Normal teórica")
        ax1.axvline(mu_p, color=OK, linestyle="-", linewidth=1.4, label=f"Mean {mu_p:+.2f}%")
        ax1.axvline(var_p, color=DANGER, linestyle="--", linewidth=1.3, label=f"VaR95 {var_p:+.2f}%")
        ax1.set_title(
            self.tr("ch_hist", s=sym, y=yr_sel, sk=st["skew"], ku=st["kurtosis"]),
            color="#FFFFFF", fontsize=9, fontweight="bold",
        )
        ax1.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7, loc="upper left")

        ax2 = axes[1]
        xm = [v * 100.0 for v in st["aligned_m"]]
        ya = [v * 100.0 for v in st["aligned_a"]]
        if xm and st["beta"] is not None:
            ax2.scatter(xm, ya, color=CYAN, alpha=0.6, s=20, edgecolors="none")
            x_min, x_max = min(xm), max(xm)
            alpha_w = (st["alpha_annual"] / 52.0) * 100.0
            ax2.plot(
                [x_min, x_max],
                [alpha_w + st["beta"] * x_min, alpha_w + st["beta"] * x_max],
                color=WARN, linewidth=2.0,
                label=f"β={st['beta']:.2f} | R²={st['r2']:.2f}" if st["r2"] is not None else f"β={st['beta']:.2f}",
            )
            ax2.axhline(0, color=BORDER, linewidth=0.9)
            ax2.axvline(0, color=BORDER, linewidth=0.9)
            ax2.set_xlabel(f"{bench_label} (%)", color=MUTED, fontsize=8)
            ax2.set_ylabel(f"{sym} (%)", color=MUTED, fontsize=8)
            ax2.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=8, loc="upper left")
        else:
            ax2.text(0.5, 0.5, "No aligned benchmark data", ha="center", va="center", color=MUTED)
        ax2.set_title(self.tr("ch_reg", b=bench_label), color="#FFFFFF", fontsize=9, fontweight="bold")

        ax3 = axes[2]
        dates = [datetime.strptime(d, "%Y-%m-%d").date() for d in st["dates"]]
        cum_pct = [c * 100.0 for c in st["cum_curve"]]
        dd_pct = [dd * 100.0 for dd in st["dd_curve"]]
        ax3.plot(dates, cum_pct, color=OK, linewidth=1.7, label=f"Cum. ({st['cum_return']*100:+.1f}%)")
        ax3.fill_between(dates, dd_pct, 0, color=DANGER, alpha=0.28, label=f"DD ({st['max_drawdown']*100:.1f}%)")
        ax3.axhline(0, color=BORDER, linewidth=0.9)
        ax3.set_ylabel("%", color=MUTED, fontsize=8)
        ax3.set_title(self.tr("ch_cumdd", s=sym), color="#FFFFFF", fontsize=9, fontweight="bold")
        ax3.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7, loc="upper left")

        ax4 = axes[3]
        yr_rows = [(lbl, s) for lbl, s in annual_list if not lbl.startswith("COMPLETO")]
        if yr_rows:
            yrs = [lbl for lbl, _s in yr_rows]
            rets_yr = [s["cum_return"] * 100.0 for _lbl, s in yr_rows]
            vols_yr = [s["vol_annual"] * 100.0 for _lbl, s in yr_rows]
            x = list(range(len(yrs)))
            w = 0.36
            ax4.bar([i - w / 2 for i in x], rets_yr, width=w, color=[OK if v >= 0 else DANGER for v in rets_yr], label="Ret %")
            ax4.bar([i + w / 2 for i in x], vols_yr, width=w, color=WARN, alpha=0.85, label="Vol %")
            ax4.set_xticks(x)
            ax4.set_xticklabels(yrs, color=TEXT, fontsize=8)
            ax4.axhline(0, color=BORDER, linewidth=0.9)
            ax4.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7, loc="upper left")
        ax4.set_title(self.tr("ch_yr_rv", s=sym), color="#FFFFFF", fontsize=9, fontweight="bold")

    def _draw_eda_beta(self, fig, yr_sel, grp_filter, records, bench_label, sym_act):
        ax1 = fig.add_subplot(121)
        ax2 = fig.add_subplot(122)
        self._style_eda_ax(ax1)
        self._style_eda_ax(ax2)

        con_beta = sorted([r for r in records if r.get("beta") is not None], key=lambda x: x["beta"])
        if not con_beta:
            ax1.text(0.5, 0.5, "N/D", ha="center", va="center", color=MUTED)
            return

        grp_disp = self.tr_group(grp_filter)
        syms = [r["ticker"] for r in con_beta]
        betas = [r["beta"] for r in con_beta]
        cols_b = [
            "#FFFFFF" if s == sym_act else (DANGER if b > 1.2 else (WARN if b >= 0.8 else OK))
            for s, b in zip(syms, betas)
        ]
        bars = ax1.barh(syms, betas, color=cols_b, height=0.65)
        ax1.axvline(1.0, color="#38BDF8", linestyle="--", linewidth=1.4, label="Beta = 1.00")
        ax1.axvline(0.0, color=BORDER, linewidth=0.9)
        ax1.set_title(self.tr("ch_rank_b", b=bench_label, g=grp_disp, y=yr_sel), color="#FFFFFF", fontsize=9, fontweight="bold")
        ax1.tick_params(axis="y", labelsize=7)
        ax1.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7, loc="lower right")
        for bar, b in zip(bars, betas):
            ax1.text(b + 0.03, bar.get_y() + bar.get_height() / 2, f"{b:.2f}", va="center", ha="left", color=TEXT, fontsize=7)
        ax1.set_xlim(min(min(betas) - 0.15, 0), max(betas) + 0.25)

        xs = [r["vol_annual"] * 100.0 for r in con_beta]
        ys = [(r["cagr"] if r["cagr"] is not None else r["mean_annual"]) * 100.0 for r in con_beta]
        sc = ax2.scatter(xs, ys, c=betas, cmap="coolwarm", s=65, alpha=0.9, edgecolors="#FFFFFF", linewidths=0.6)
        ax2.axhline(0, color=BORDER, linewidth=0.9)
        for r, x, y in zip(con_beta, xs, ys):
            ax2.annotate(r["ticker"], (x, y), xytext=(4, 3), textcoords="offset points", color="#FFFFFF" if r["ticker"] == sym_act else TEXT, fontsize=7, fontweight="bold" if r["ticker"] == sym_act else "normal")
        cb = fig.colorbar(sc, ax=ax2, pad=0.02)
        cb.set_label("Beta (β)", color=TEXT, fontsize=8)
        cb.ax.tick_params(colors=TEXT, labelsize=7)
        ax2.set_xlabel("Vol. (%)", color=MUTED, fontsize=8)
        ax2.set_ylabel("CAGR (%)", color=MUTED, fontsize=8)
        ax2.set_title(self.tr("ch_risk_ret", g=grp_disp, y=yr_sel), color="#FFFFFF", fontsize=9, fontweight="bold")

    def _draw_eda_sml(self, fig, yr_sel, grp_filter, records, sym_act, rf_annual, rm_annual):
        ax1 = fig.add_subplot(121)
        ax2 = fig.add_subplot(122)
        self._style_eda_ax(ax1)
        self._style_eda_ax(ax2)

        con_capm = [r for r in records if r.get("beta") is not None and r.get("capm_ke") is not None]
        if not con_capm:
            ax1.text(0.5, 0.5, "N/D", ha="center", va="center", color=MUTED)
            return

        grp_disp = self.tr_group(grp_filter)
        betas = [r["beta"] for r in con_capm]
        rets = [r["ret_ann_ref"] * 100.0 for r in con_capm]
        alphas = [(r["alpha_jensen"] or 0.0) * 100.0 for r in con_capm]
        cols = [OK if a >= 0 else DANGER for a in alphas]

        ax1.scatter(betas, rets, c=cols, s=65, alpha=0.9, edgecolors="#FFFFFF", linewidths=0.7)
        b_min = min(0.0, min(betas) - 0.15)
        b_max = max(1.2, max(betas) + 0.25)
        erp = rm_annual - rf_annual
        ax1.plot(
            [b_min, b_max],
            [(rf_annual + b_min * erp) * 100.0, (rf_annual + b_max * erp) * 100.0],
            color=WARN,
            linewidth=2.0,
            label=f"SML: Ke = {rf_annual*100:.2f}% + β·({erp*100:.2f}%)",
        )
        ax1.scatter([0.0, 1.0], [rf_annual * 100.0, rm_annual * 100.0], color="#38BDF8", marker="D", s=45, zorder=5)
        ax1.annotate("Rf", (0.0, rf_annual * 100.0), xytext=(4, 4), textcoords="offset points", color="#38BDF8", fontsize=7, fontweight="bold")
        ax1.annotate("Rm", (1.0, rm_annual * 100.0), xytext=(4, -10), textcoords="offset points", color="#38BDF8", fontsize=7, fontweight="bold")

        for r, b, y in zip(con_capm, betas, rets):
            ax1.annotate(
                r["ticker"], (b, y), xytext=(4, 3), textcoords="offset points",
                color="#FFFFFF" if r["ticker"] == sym_act else TEXT,
                fontsize=7, fontweight="bold" if r["ticker"] == sym_act else "normal",
            )
        ax1.axhline(0, color=BORDER, linewidth=0.8)
        ax1.set_xlabel("Beta (β)", color=MUTED, fontsize=8)
        ax1.set_ylabel("CAGR (%)", color=MUTED, fontsize=8)
        ax1.set_title(self.tr("ch_sml", g=grp_disp, y=yr_sel), color="#FFFFFF", fontsize=9, fontweight="bold")
        ax1.legend(facecolor=CARD, edgecolor=BORDER, labelcolor=TEXT, fontsize=7, loc="upper left")

        ord_alpha = sorted(con_capm, key=lambda x: x["alpha_jensen"])
        syms_a = [r["ticker"] for r in ord_alpha]
        vals_a = [r["alpha_jensen"] * 100.0 for r in ord_alpha]
        cols_a = ["#FFFFFF" if s == sym_act else (OK if v >= 0 else DANGER) for s, v in zip(syms_a, vals_a)]
        bars = ax2.barh(syms_a, vals_a, color=cols_a, height=0.65)
        ax2.axvline(0.0, color="#38BDF8", linestyle="--", linewidth=1.2)
        ax2.set_title(self.tr("ch_aj", y=yr_sel), color="#FFFFFF", fontsize=9, fontweight="bold")
        ax2.tick_params(axis="y", labelsize=7)
        ax2.set_xlabel("Alpha (%)", color=MUTED, fontsize=8)
        for bar, v in zip(bars, vals_a):
            ax2.text(
                v + (0.6 if v >= 0 else -0.6),
                bar.get_y() + bar.get_height() / 2,
                f"{v:+.1f}%",
                va="center", ha="left" if v >= 0 else "right", color=TEXT, fontsize=7,
            )
        ax2.set_xlim(min(min(vals_a) - 6, -5), max(max(vals_a) + 6, 5))

    def _draw_eda_boxplot(self, fig, sym_act, annual_list, records, yr_sel):
        ax1 = fig.add_subplot(121)
        ax2 = fig.add_subplot(122)
        self._style_eda_ax(ax1)
        self._style_eda_ax(ax2)

        yr_rows = [(lbl, s) for lbl, s in annual_list if not lbl.startswith("COMPLETO") and s.get("returns")]
        if yr_rows:
            data = [[r * 100.0 for r in s["returns"]] for _l, s in yr_rows]
            labels = [lbl for lbl, _s in yr_rows]
            bp = ax1.boxplot(
                data,
                labels=labels,
                patch_artist=True,
                medianprops={"color": "#FFFFFF", "linewidth": 1.8},
                whiskerprops={"color": MUTED},
                capprops={"color": MUTED},
                flierprops={"marker": "o", "markersize": 4, "markerfacecolor": WARN, "markeredgecolor": WARN},
            )
            for patch in bp["boxes"]:
                patch.set_facecolor("#2563EB")
                patch.set_alpha(0.65)
                patch.set_edgecolor("#38BDF8")
            ax1.axhline(0, color=BORDER, linewidth=1.0)
            ax1.set_ylabel("Retorno Semanal (%)", color=MUTED, fontsize=8)
        else:
            ax1.text(0.5, 0.5, f"Sin retornos para {sym_act}", ha="center", va="center", color=MUTED)
        ax1.set_title(self.tr("ch_box1", s=sym_act), color="#FFFFFF", fontsize=9, fontweight="bold")

        top_recs = sorted(records, key=lambda r: r.get("sharpe") if r.get("sharpe") is not None else -999.0, reverse=True)[:12]
        if top_recs:
            data2 = [[v * 100.0 for v in r["returns"]] for r in top_recs]
            labels2 = [r["ticker"] for r in top_recs]
            bp2 = ax2.boxplot(
                data2,
                labels=labels2,
                patch_artist=True,
                medianprops={"color": "#FFFFFF", "linewidth": 1.6},
                whiskerprops={"color": MUTED},
                capprops={"color": MUTED},
                flierprops={"marker": ".", "markersize": 4, "markerfacecolor": DANGER, "markeredgecolor": DANGER},
            )
            for patch, r in zip(bp2["boxes"], top_recs):
                patch.set_facecolor(OK if r["ticker"] == sym_act else "#0891B2")
                patch.set_alpha(0.65)
                patch.set_edgecolor(TEXT)
            ax2.axhline(0, color=BORDER, linewidth=1.0)
            ax2.tick_params(axis="x", rotation=30, labelsize=7)
        ax2.set_title(self.tr("ch_box2", y=yr_sel), color="#FFFFFF", fontsize=9, fontweight="bold")

    def _draw_eda_corr(self, fig, prices_map, records, year_filter, bench_code, yr_sel):
        ax = fig.add_subplot(111)
        ax.set_facecolor(PANEL)
        tickers = [r["ticker"] for r in records][:16]
        labels, mat = compute_correlation_matrix(
            prices_map,
            tickers,
            year_filter=year_filter,
            bench_code=bench_code if bench_code != "PORTFOLIO" else None,
        )
        n = len(labels)
        if n < 2:
            ax.text(0.5, 0.5, "Se requieren al menos 2 activos con historial para la matriz", ha="center", va="center", color=MUTED)
            return

        grid = [[mat[i][j] if mat[i][j] is not None else 0.0 for j in range(n)] for i in range(n)]
        from matplotlib.colors import LinearSegmentedColormap

        exec_cmap = LinearSegmentedColormap.from_list(
            "exec_corr",
            ["#6B3440", "#35384B", "#1E293B", "#1E4D7A", "#0F766E"],
        )
        im = ax.imshow(grid, cmap=exec_cmap, vmin=-1.0, vmax=1.0, aspect="auto")
        for sp in ax.spines.values():
            sp.set_color(BORDER)
        ax.set_xticks(range(n))
        ax.set_yticks(range(n))
        ax.set_xticks([x - 0.5 for x in range(1, n)], minor=True)
        ax.set_yticks([y - 0.5 for y in range(1, n)], minor=True)
        ax.grid(which="minor", color=BG, linestyle="-", linewidth=1.2)
        ax.tick_params(which="minor", bottom=False, left=False)
        ax.set_xticklabels(labels, color=TEXT, fontsize=7.5, rotation=32, ha="right")
        ax.set_yticklabels(labels, color=TEXT, fontsize=7.5)
        for i in range(n):
            for j in range(n):
                val = mat[i][j]
                txt = f"{val:.2f}" if val is not None else "-"
                txt_col = "#F8FAFC" if (val is not None and abs(val) >= 0.45) else "#CBD5E1"
                ax.text(j, i, txt, ha="center", va="center", color=txt_col, fontsize=7, fontweight="bold")
        cb = fig.colorbar(im, ax=ax, pad=0.02)
        cb.outline.set_edgecolor(BORDER)
        cb.set_label(self.tr("corr_lbl"), color=MUTED, fontsize=8)
        cb.ax.tick_params(colors=TEXT, labelsize=7)
        ax.set_title(self.tr("ch_corr", y=yr_sel), color="#FFFFFF", fontsize=10, fontweight="bold")

    def export_eda_xlsx(self):
        if Workbook is None:
            messagebox.showerror("Dependencia", "Instala openpyxl: pip install openpyxl")
            return
        if not self._eda_all_records and not self._eda_annual_records:
            messagebox.showinfo("Exportar EDA", "No hay datos de EDA para exportar.")
            return

        comp = self.current_result["company"] if self.current_result else self.company_var.get()
        sym = canonical_ticker(comp)
        yr_sel = self.eda_period_var.get()
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"EDA_Beta_{sym}_{yr_sel.replace(' ', '_')}.xlsx",
        )
        if not path:
            return

        wb = Workbook()
        ws1 = wb.active
        ws1.title = f"EDA_Anual_{sym}"[:31]
        ws1.append([
            "Periodo", "Semanas", "P_Inicial", "P_Final", "Retorno_Acum", "CAGR",
            "Media_Sem", "Mediana_Sem", "Vol_Anual", "Min_Sem", "Max_Sem",
            "Skewness", "Curtosis", "VaR_95", "Max_Drawdown", "Sharpe_Rf", "Beta", "CAPM_Ke", "Alpha_Jensen", "Treynor", "R2",
        ])
        for lbl, st in self._eda_annual_records:
            ws1.append([
                lbl, st["n_weeks"], st["price_start"], st["price_end"], st["cum_return"], st["cagr"],
                st["mean_weekly"], st["median_weekly"], st["vol_annual"], st["min_weekly"], st["max_weekly"],
                st["skew"], st["kurtosis"], st["var_95"], st["max_drawdown"], st["sharpe"],
                st["beta"], st["capm_ke"], st["alpha_jensen"], st["treynor"], st["r2"],
            ])

        ws2 = wb.create_sheet("Beta_CAPM_Todas")
        ws2.append([
            "Ticker", "Empresa", "Sector", "Semanas", "Retorno_Acum", "CAGR",
            "Vol_Anual", "Sharpe_Rf", "Max_Drawdown", "VaR_95", "Skewness", "Curtosis",
            "Beta", "CAPM_Ke", "Alpha_Jensen", "Treynor", "R2", "Correlacion",
        ])
        for r in sorted(self._eda_all_records, key=lambda x: x["beta"] if x.get("beta") is not None else -999, reverse=True):
            ws2.append([
                r["ticker"], r["company"], r["sector"], r["n_weeks"], r["cum_return"], r["cagr"],
                r["vol_annual"], r["sharpe"], r["max_drawdown"], r["var_95"], r["skew"], r["kurtosis"],
                r["beta"], r["capm_ke"], r["alpha_jensen"], r["treynor"], r["r2"], r["corr"],
            ])

        rf_annual, rm_annual = self._get_rf_rm()
        ws_d = wb.create_sheet("Damodaran_Parametros")
        ws_d.append(["Parametro", "Valor", "Fuente"])
        ws_d.append(["Preset Seleccionado", self.eda_preset_var.get(), "Aswath Damodaran (NYU Stern)"])
        ws_d.append(["Tasa Libre de Riesgo (Rf)", rf_annual, "US 10Y T.Bond"])
        ws_d.append(["Rentabilidad Mercado (Rm)", rm_annual, "S&P 500 con dividendos"])
        ws_d.append(["Prima de Mercado (ERP = Rm - Rf)", rm_annual - rf_annual, "CAPM Equity Risk Premium"])

        prices_map = self.prices_cache.get("prices", {})
        bench_raw = self.eda_bench_var.get()
        bench_code = bench_raw.split("·")[0].strip() if "·" in bench_raw else "US500"
        year_filter = yr_sel if yr_sel.isdigit() else None
        labels, mat = compute_correlation_matrix(
            prices_map,
            [r["ticker"] for r in self._eda_all_records],
            year_filter=year_filter,
            bench_code=bench_code if bench_code != "PORTFOLIO" else None,
        )
        if labels:
            ws3 = wb.create_sheet("Matriz_Correlacion")
            ws3.append(["Activo"] + labels)
            for lbl, row in zip(labels, mat):
                ws3.append([lbl] + row)

        for sheet in wb.worksheets:
            for cell in sheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="203864")
                cell.alignment = Alignment(horizontal="center")
            sheet.freeze_panes = "B2"

        wb.save(path)
        self.status.set(f"EDA y Beta exportados: {path}")
        messagebox.showinfo("Exportación EDA", f"Archivo guardado correctamente en:\n{path}")

    def table_text(self):
        cols = list(self.tree["columns"])
        lines = ["\t".join(cols)]
        for item in self.tree.get_children():
            lines.append("\t".join(str(v) for v in self.tree.item(item, "values")))
        return "\n".join(lines)

    def copy_table(self):
        if not self.current_result:
            messagebox.showinfo("Copiar", "Primero sincroniza o carga datos desde cache.")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(self.table_text())
        self.status.set("Tabla copiada al portapapeles.")

    def export_xlsx(self):
        if not self.current_result:
            messagebox.showinfo("Exportar", "Primero sincroniza o carga datos desde cache.")
            return
        if Workbook is None:
            messagebox.showerror("Dependencia", "Instala openpyxl: pip install openpyxl")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"{self.current_result['group']}_{self.current_result['company']}_{self.current_view}.xlsx",
        )
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "Reporte"
        ws.append(list(self.tree["columns"]))
        for item in self.tree.get_children():
            ws.append(list(self.tree.item(item, "values")))
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="203864")
            cell.alignment = Alignment(horizontal="center")
        ws.freeze_panes = "B2"
        ws.auto_filter.ref = ws.dimensions
        for col in ws.columns:
            width = min(max(max(len(str(c.value or "")) for c in col) + 2, 14), 42)
            ws.column_dimensions[col[0].column_letter].width = width
        wb.save(path)
        self.status.set(f"Exportado: {path}")
        messagebox.showinfo("Exportacion", "Archivo XLSX creado. Google Sheets no fue modificado.")

    def print_report(self):
        if not self.current_result:
            messagebox.showinfo("Imprimir", "Primero sincroniza o carga datos desde cache.")
            return
        headers = list(self.tree["columns"])
        rows = [list(self.tree.item(i, "values")) for i in self.tree.get_children()]
        th = "".join(f"<th>{html.escape(str(x))}</th>" for x in headers)
        trs = "".join(
            "<tr>" + "".join(f"<td>{html.escape(str(x))}</td>" for x in row) + "</tr>"
            for row in rows
        )
        title = f"{self.current_result['group']} — {self.current_result['company']}"
        page = f"""<!doctype html><html><head><meta charset="utf-8"><title>{html.escape(title)}</title>
        <style>body{{font-family:Arial;margin:24px;color:#222}}table{{border-collapse:collapse;width:100%;font-size:10px}}
        th,td{{border:1px solid #bbb;padding:6px;text-align:right}}th:first-child,td:first-child{{text-align:left}}
        th{{background:#203864;color:white}}tr:nth-child(even){{background:#f2f5f9}}@media print{{body{{margin:10mm}}}}</style>
        </head><body><h1>Financial Library — {html.escape(title)}</h1>
        <p>Vista: {html.escape(self.current_view)} · {datetime.now():%Y-%m-%d %H:%M}</p>
        <table><thead><tr>{th}</tr></thead><tbody>{trs}</tbody></table>
        <script>window.onload=()=>window.print();</script></body></html>"""
        out = Path.home() / "Financial_Library_reporte.html"
        out.write_text(page, encoding="utf-8")
        webbrowser.open(out.as_uri())
        self.status.set("Reporte abierto en el navegador para imprimir.")

    # ----------------------------- GUÍA IA + VOZ GWA -----------------------------
    def _obtener_gwa(self):
        if self._gwa_mod is None:
            app_dir = str(BASE_DIR)
            if app_dir not in sys.path:
                sys.path.insert(0, app_dir)
            import GlobalWorkAssistant as gwa
            self._gwa_mod = gwa
        return self._gwa_mod

    def _cargar_modelos_gwa_async(self):
        def _worker():
            modelos = _listar_modelos_ollama_fl()
            if modelos:
                _calentar_ollama_fl(modelos[0])
            try:
                gwa = self._obtener_gwa()
                oc_m, _oc, _ol = gwa.listar_modelos_ia()
                for m in oc_m:
                    if m not in modelos:
                        modelos.append(m)
            except Exception:
                pass
            if not modelos:
                modelos = [OLLAMA_DEFAULT_FL, "opencode/deepseek-v4.1-flash-free"]
            self._ai_models_cached = modelos

            def _apply():
                try:
                    self.combo_ai_model.configure(values=modelos)
                    if self.var_ai_model.get() not in modelos:
                        self.var_ai_model.set(modelos[0])
                except tk.TclError:
                    pass
            self._cola_ui.put(_apply)
        threading.Thread(target=_worker, daemon=True).start()

    def toggle_ai_drawer(self):
        self.ai_drawer_open = not self.ai_drawer_open
        if self.ai_drawer_open:
            self.ai_drawer.grid()
            self.btn_ai_guide.configure(text=self.tr_ai("ai_btn_close"))
        else:
            self.ai_drawer.grid_remove()
            self.btn_ai_guide.configure(text=self.tr_ai("ai_btn_open"))

    def _build_ai_drawer(self, parent):
        self.ai_drawer = tk.Frame(
            parent,
            bg=PANEL,
            width=335,
            highlightbackground=PURPLE,
            highlightthickness=1,
            padx=10,
            pady=10,
        )
        self.ai_drawer.pack_propagate(False)
        self.ai_drawer.grid(row=0, column=1, sticky="ns", padx=(10, 0))
        if not self.ai_drawer_open:
            self.ai_drawer.grid_remove()

        # Encabezado del copiloto
        hdr_a = tk.Frame(self.ai_drawer, bg=PANEL)
        hdr_a.pack(fill="x")
        tk.Label(hdr_a, text=self.tr_ai("ai_title"), bg=PANEL, fg=CYAN, font=("Segoe UI", 10, "bold")).pack(side="left")
        tk.Button(
            hdr_a, text="✕", command=self.toggle_ai_drawer, bg=PANEL, fg=MUTED,
            activebackground=CARD, activeforeground="white", relief="flat", font=("Segoe UI", 9, "bold"), cursor="hand2",
        ).pack(side="right")
        tk.Label(self.ai_drawer, text=self.tr_ai("ai_sub"), bg=PANEL, fg=MUTED, font=("Segoe UI", 8), wraplength=310, justify="left").pack(anchor="w", pady=(2, 6))

        # Barra compacta de modelo IA y Tour guiado (solo chat, sin audio)
        ctrl_a = tk.Frame(self.ai_drawer, bg=CARD, highlightbackground=BORDER, highlightthickness=1, padx=8, pady=6)
        ctrl_a.pack(fill="x", pady=(0, 6))
        tk.Label(ctrl_a, text="IA:", bg=CARD, fg=MUTED, font=("Segoe UI", 8, "bold")).pack(side="left", padx=(0, 4))
        self.combo_ai_model = ttk.Combobox(
            ctrl_a,
            textvariable=self.var_ai_model,
            values=self._ai_models_cached,
            state="readonly",
            width=18,
        )
        self.combo_ai_model.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.btn_ai_tour = tk.Button(
            ctrl_a, text=self.tr_ai("ai_tour"), command=self._ai_tour_iniciar,
            bg=ACCENT, fg="white", activebackground=ACCENT_HI, activeforeground="white",
            relief="flat", font=("Segoe UI", 8, "bold"), padx=8, pady=3, cursor="hand2",
        )
        self.btn_ai_tour.pack(side="right")

        # Barra de Tour Paso a Paso + Ubicación resaltada
        spot_box = tk.Frame(self.ai_drawer, bg="#172554", highlightbackground=WARN, highlightthickness=1, padx=8, pady=6)
        spot_box.pack(fill="x", pady=(0, 6))
        tk.Label(
            spot_box, textvariable=self.ai_spotlight_var, bg="#172554", fg="#FEF3C7",
            font=("Segoe UI", 8, "bold"), wraplength=300, justify="left", anchor="w",
        ).pack(fill="x")
        tour_nav = tk.Frame(spot_box, bg="#172554")
        tour_nav.pack(fill="x", pady=(4, 0))
        self.btn_tour_prev = tk.Button(
            tour_nav, text=self.tr_ai("ai_prev"), command=lambda: self._ai_tour_mover(-1),
            bg=CARD, fg=TEXT, relief="flat", font=("Segoe UI", 7, "bold"), padx=7, pady=2, cursor="hand2",
        )
        self.btn_tour_prev.pack(side="left", padx=(0, 4))
        self.btn_tour_next = tk.Button(
            tour_nav, text=self.tr_ai("ai_next"), command=lambda: self._ai_tour_mover(1),
            bg=WARN, fg="#111827", relief="flat", font=("Segoe UI", 7, "bold"), padx=7, pady=2, cursor="hand2",
        )
        self.btn_tour_next.pack(side="left")
        self.ai_tour_lbl = tk.Label(tour_nav, text="", bg="#172554", fg=CYAN, font=("Segoe UI", 7, "bold"))
        self.ai_tour_lbl.pack(side="right")

        # Chips rápidos para principiantes
        quick_wrap = tk.Frame(self.ai_drawer, bg=PANEL)
        quick_wrap.pack(fill="x", pady=(0, 6))
        q_items = self.tr_ai("ai_quick")
        for row_i in range(0, len(q_items), 2):
            qr = tk.Frame(quick_wrap, bg=PANEL)
            qr.pack(fill="x", pady=1)
            for lbl_q, prompt_q in q_items[row_i : row_i + 2]:
                tk.Button(
                    qr,
                    text=lbl_q,
                    command=lambda p=prompt_q: self._enviar_texto_ai(p, instant=True),
                    bg=CARD,
                    fg=TEXT,
                    activebackground=ACCENT,
                    activeforeground="white",
                    relief="flat",
                    font=("Segoe UI", 7, "bold"),
                    padx=6,
                    pady=3,
                    cursor="hand2",
                ).pack(side="left", fill="x", expand=True, padx=1)

        # Barra de entrada de texto FIJA ABAJO (siempre visible sin importar el alto de pantalla)
        self.inp_bar = tk.Frame(self.ai_drawer, bg=PANEL)
        self.inp_bar.pack(side="bottom", fill="x", pady=(6, 0))
        self.ent_ai_input = tk.Entry(
            self.inp_bar,
            textvariable=self.var_ai_input,
            bg=BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief="flat",
            highlightbackground=ACCENT,
            highlightcolor=CYAN,
            highlightthickness=2,
            font=("Segoe UI", 9),
        )
        self.ent_ai_input.pack(side="left", fill="x", expand=True, ipady=6, padx=(0, 6))
        self.ent_ai_input.bind("<Return>", lambda _e: self._enviar_texto_ai())

        self.btn_ai_send = tk.Button(
            self.inp_bar,
            text=self.tr_ai("ai_send"),
            command=self._enviar_texto_ai,
            bg=ACCENT,
            fg="white",
            activebackground=ACCENT_HI,
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 8, "bold"),
            padx=12,
            pady=6,
            cursor="hand2",
        )
        self.btn_ai_send.pack(side="right")

        # Historial de chat (height mínimo pequeño para nunca empujar la caja de texto)
        chat_wrap = tk.Frame(self.ai_drawer, bg=BG, highlightbackground=BORDER, highlightthickness=1)
        chat_wrap.pack(fill="both", expand=True)
        self.txt_ai_chat = tk.Text(
            chat_wrap,
            bg=BG,
            fg=TEXT,
            wrap="word",
            height=6,
            font=("Segoe UI", 9),
            relief="flat",
            padx=8,
            pady=8,
            state=tk.DISABLED,
        )
        sb_ai = ttk.Scrollbar(chat_wrap, orient="vertical", command=self.txt_ai_chat.yview)
        self.txt_ai_chat.configure(yscrollcommand=sb_ai.set)
        self.txt_ai_chat.pack(side="left", fill="both", expand=True)
        sb_ai.pack(side="right", fill="y")

        self.txt_ai_chat.tag_configure("user", foreground=CYAN, font=("Segoe UI", 9, "bold"))
        self.txt_ai_chat.tag_configure("agent", foreground=OK, font=("Segoe UI", 9, "bold"))
        self.txt_ai_chat.tag_configure("sys", foreground=WARN, font=("Segoe UI", 8, "bold"))

        if not self._ai_chat_hist:
            self._agregar_chat_ai("agent", self.tr_ai("ai_greeting"), guardar_hist=False)
        else:
            for r_h, t_h in self._ai_chat_hist:
                self._agregar_chat_ai(r_h, t_h, guardar_hist=False)

    def _agregar_chat_ai(self, rol, texto, guardar_hist=True):
        if guardar_hist:
            self._ai_chat_hist.append((rol, texto))
        self.txt_ai_chat.configure(state=tk.NORMAL)
        pref = (
            f"{self.tr_ai('ai_you')}: "
            if rol == "user"
            else (f"{self.tr_ai('ai_bot')}: " if rol == "agent" else f"ℹ {self.tr_ai('ai_sys')}: ")
        )
        self.txt_ai_chat.insert(tk.END, pref, rol)
        self.txt_ai_chat.insert(tk.END, str(texto).strip() + "\n\n")
        self.txt_ai_chat.see(tk.END)
        self.txt_ai_chat.configure(state=tk.DISABLED)

    def _set_ai_busy(self, busy):
        self._ai_busy = busy
        st = tk.DISABLED if busy else tk.NORMAL
        try:
            self.btn_ai_send.configure(text="⏳..." if busy else self.tr_ai("ai_send"))
        except tk.TclError:
            pass
        for w in (self.btn_ai_send, self.btn_ai_tour):
            try:
                w.configure(state=st)
            except tk.TclError:
                pass

    def _construir_contexto_guia(self):
        lang = self._lang()
        groups_map = {}
        for g_name, g_data in self.cache.get("groups", {}).items():
            groups_map[g_name] = g_data.get("tabs") or list(g_data.get("companies", {}).keys())

        cur_ratios = {}
        cur_accounts = {}
        if self.current_result:
            d = self.current_result.get("data", {})
            periods = self.current_result.get("periods", [])
            if periods:
                last_i = len(periods) - 1
                for lbl, val, unit in ratio_definitions(d, last_i):
                    if isinstance(val, (int, float)):
                        cur_ratios[lbl] = self.fmt_num(val, percent=(unit == "%"), multiple=(unit == "x"))
                for lbl, row_def in METRICS:
                    if row_def is None:
                        continue
                    vals = d.get(lbl, [])
                    recent = {periods[i]: self.fmt_num(vals[i]) for i in range(max(0, len(periods) - 3), len(periods)) if i < len(vals) and isinstance(vals[i], (int, float))}
                    if recent:
                        cur_accounts[lbl] = recent

        eda_active = None
        cur_tick = canonical_ticker(self.company_var.get())
        for rec in self._eda_all_records:
            if canonical_ticker(rec.get("ticker")) == cur_tick:
                eda_active = rec
                break

        with_beta = [(r["ticker"], r["beta"]) for r in self._eda_all_records if r.get("beta") is not None]
        with_beta.sort(key=lambda x: x[1], reverse=True)
        with_sharpe = [(r["ticker"], r["sharpe"]) for r in self._eda_all_records if r.get("sharpe") is not None]
        with_sharpe.sort(key=lambda x: x[1], reverse=True)

        summary = {
            "active_group": self.group_var.get(),
            "active_company": self.company_var.get(),
            "active_view": self.current_view,
            "active_period": self.period_var.get(),
            "eda_view": self.eda_view,
            "eda_benchmark": self.eda_bench_var.get(),
            "damodaran_rf": self.eda_rf_var.get(),
            "damodaran_rm": self.eda_rm_var.get(),
            "groups_companies": groups_map,
            "active_latest_ratios": cur_ratios,
            "active_key_accounts": cur_accounts,
            "top_beta": with_beta[:3],
            "low_beta": with_beta[-3:],
            "top_sharpe": with_sharpe[:3],
        }
        return {
            "lang": lang,
            "group": self.group_var.get(),
            "company": self.company_var.get(),
            "cache_groups": self.cache.get("groups", {}),
            "eda_active": eda_active,
            "top_beta": with_beta,
            "top_sharpe": with_sharpe,
            "summary": summary,
        }

    def _enviar_texto_ai(self, texto_override=None, instant=False):
        texto = (texto_override if texto_override is not None else self.var_ai_input.get()).strip()
        if not texto or self._ai_busy:
            return
        if texto_override is None:
            self.var_ai_input.set("")

        self._agregar_chat_ai("user", texto)
        ctx = self._construir_contexto_guia()
        fb_check = _fallback_interpretar_guia(texto, ctx)
        if instant or (fb_check.get("matched_rule", True) and not _es_pregunta_abierta_ia(texto)):
            self._finalizar_respuesta_ai(texto, fb_check, "", user_logged=True)
            return

        self._set_ai_busy(True)
        self.status.set(self.tr_ai("ai_think_status"))
        modelo_ia = self.var_ai_model.get()

        if str(modelo_ia).startswith("ollama/"):
            prompt_lean = _construir_prompt_ollama_breve(texto, ctx)
            acciones_pre = fb_check.get("acciones") if fb_check.get("matched_rule") else {
                "empresa": fb_check.get("acciones", {}).get("empresa"),
                "grupo": fb_check.get("acciones", {}).get("grupo"),
            }
            if acciones_pre:
                self._ejecutar_acciones_guia(acciones_pre)
            self._iniciar_stream_chat_ai()

            def _worker_stream():
                try:
                    full_txt = _ollama_generar_rapido(
                        prompt_lean,
                        modelo=modelo_ia,
                        timeout=30,
                        stream_cb=lambda tok: self._cola_ui.put(lambda t=tok: self._append_stream_chat_ai(t)),
                    )
                    if not full_txt:
                        raise ValueError("Empty Ollama response")
                    self._cola_ui.put(lambda ft=full_txt: self._finalizar_stream_chat_ai(ft))
                except Exception as exc:
                    msg = str(exc)
                    def _fallback_after():
                        self._finalizar_stream_chat_ai(fb_check.get("respuesta_guia", msg))
                        self.status.set(f"Modo local ({msg})")
                    self._cola_ui.put(_fallback_after)

            threading.Thread(target=_worker_stream, daemon=True).start()
            return

        def _worker():
            try:
                gwa = None
                try:
                    gwa = self._obtener_gwa()
                except Exception:
                    pass
                res, aviso = interpretar_orden_guia_ia(texto, ctx, gwa_mod=gwa, modelo_ia=modelo_ia)
                self._cola_ui.put(lambda t=texto, r=res, a=aviso: self._finalizar_respuesta_ai(t, r, a, user_logged=True))
            except Exception as exc:
                msg = str(exc)
                self._cola_ui.put(lambda m=msg: self._ai_error(m))

        threading.Thread(target=_worker, daemon=True).start()

    def _iniciar_stream_chat_ai(self):
        self.txt_ai_chat.configure(state=tk.NORMAL)
        self.txt_ai_chat.insert(tk.END, f"{self.tr_ai('ai_bot')}: ", "agent")
        self.txt_ai_chat.see(tk.END)
        self.txt_ai_chat.configure(state=tk.DISABLED)

    def _append_stream_chat_ai(self, tok):
        try:
            self.txt_ai_chat.configure(state=tk.NORMAL)
            self.txt_ai_chat.insert(tk.END, tok)
            self.txt_ai_chat.see(tk.END)
            self.txt_ai_chat.configure(state=tk.DISABLED)
        except tk.TclError:
            pass

    def _finalizar_stream_chat_ai(self, full_txt):
        self._set_ai_busy(False)
        self._ai_chat_hist.append(("agent", str(full_txt).strip()))
        try:
            self.txt_ai_chat.configure(state=tk.NORMAL)
            self.txt_ai_chat.insert(tk.END, "\n\n")
            self.txt_ai_chat.see(tk.END)
            self.txt_ai_chat.configure(state=tk.DISABLED)
        except tk.TclError:
            pass
        self.status.set(self.tr("ready"))

    def _ai_error(self, msg):
        self._set_ai_busy(False)
        self._agregar_chat_ai("sys", msg)
        self.status.set(msg)

    def _finalizar_respuesta_ai(self, texto_usr, res, aviso, user_logged=False):
        self._set_ai_busy(False)
        if not user_logged:
            self._agregar_chat_ai("user", texto_usr)
        acciones = res.get("acciones") or {}
        dest_txt, ctrl_txt = self._ejecutar_acciones_guia(acciones)
        self._agregar_chat_ai("agent", res.get("respuesta_guia", ""))
        if dest_txt:
            self._agregar_chat_ai("sys", self.tr_ai("ai_moved_lbl", dest=dest_txt), guardar_hist=False)
            self.ai_spotlight_var.set(
                self.tr_ai("ai_moved_lbl", dest=dest_txt)
                + (f"\n{self.tr_ai('ai_hint_lbl', ctrl=ctrl_txt)}" if ctrl_txt else "")
            )
        if aviso and not dest_txt:
            self.status.set(aviso)
        else:
            self.status.set(dest_txt or self.tr("ready"))

    def _ejecutar_acciones_guia(self, acciones):
        if not isinstance(acciones, dict):
            return "", ""

        # 1. Cambio de idioma UI (si se solicitó)
        lang_req = acciones.get("idioma_ui")
        if lang_req:
            inv_lang = {code: name for name, code in UI_LANGUAGES.items()}
            if lang_req in inv_lang and inv_lang[lang_req] != self.ui_lang_var.get():
                self.cambiar_idioma_ui(inv_lang[lang_req])

        # 2. Grupo / Empresa / Período (una sola recarga si realmente cambió)
        grupo = acciones.get("grupo")
        empresa = acciones.get("empresa")
        target_g = self.group_var.get()
        target_t = self.company_var.get()

        if grupo in ("Todas",):
            self.eda_group_var.set("Todas")
            self._sync_display_vars()
        elif grupo in SHEETS and grupo in self.cache.get("groups", {}):
            target_g = grupo

        if empresa:
            for g_n, g_d in self.cache.get("groups", {}).items():
                for t in (g_d.get("tabs") or list(g_d.get("companies", {}).keys())):
                    if t.upper() == str(empresa).upper() or canonical_ticker(t) == canonical_ticker(empresa):
                        target_g, target_t = g_n, t
                        break
                else:
                    continue
                break

        if target_g != self.group_var.get() or target_t != self.company_var.get():
            self.group_var.set(target_g)
            self.company_var.set(target_t)
            self._seleccionar_desde_cache()

        periodo = acciones.get("periodo")
        if periodo and self.current_result:
            if periodo == "Todos" or periodo in self.current_result.get("periods", []):
                self.period_var.set(periodo)
                self._sync_display_vars()
                self.render(refrescar_grupo=False)

        # 3. Vista dentro de Biblioteca
        vista_bib = acciones.get("vista_bib")
        if vista_bib in ("Datos", "Horizontal", "Vertical", "Ratios"):
            self.show_view(vista_bib)

        # 4. Series de tiempo (empresas personalizadas)
        emp_ser = acciones.get("empresas_series")
        if isinstance(emp_ser, list) and emp_ser and self.current_result:
            g_cur = self.group_var.get()
            tabs_g = self.cache.get("groups", {}).get(g_cur, {}).get("tabs", [])
            sel_g = [t for t in tabs_g if any(canonical_ticker(t) == canonical_ticker(x) for x in emp_ser)]
            if sel_g:
                self.series_selected_by_group[g_cur] = sel_g
                self.render_series()

        # 5. Parámetros de EDA y Beta
        bench = acciones.get("benchmark")
        if bench:
            b_map = {
                "US500": "US500 · S&P 500",
                "QQQ": "QQQ · Nasdaq 100",
                "SPY": "SPY · SPDR S&P 500",
                "PORTFOLIO": "PORTFOLIO · Biblioteca",
            }
            if str(bench).upper() in b_map:
                self.eda_bench_var.set(b_map[str(bench).upper()])

        preset = acciones.get("damodaran_preset")
        if preset and preset in DAMODARAN_PRESETS:
            self.eda_preset_var.set(preset)
            self._sync_display_vars()
            self._on_damodaran_preset_changed()

        vista_eda = acciones.get("vista_eda")
        if vista_eda in ("resumen", "beta", "sml", "boxplot", "corr"):
            self._set_eda_view(vista_eda)
        elif bench and not vista_eda:
            self.render_eda()

        # 6. Pestaña destino
        tab_key = acciones.get("tab")
        tab_map = {"biblioteca": 0, "outputs": 1, "sectorial": 2, "series": 3, "precios": 4, "eda": 5}
        dest_parts = []
        if tab_key in tab_map:
            idx_t = tab_map[tab_key]
            try:
                self.notebook.select(self.notebook.tabs()[idx_t])
                dest_parts.append(self.tr("tabs")[idx_t])
            except Exception:
                pass
        if tab_key == "biblioteca" and vista_bib:
            v_keys = ["Datos", "Horizontal", "Vertical", "Ratios"]
            dest_parts.append(self.tr("views_main")[v_keys.index(vista_bib)])
        if tab_key == "eda" and vista_eda:
            e_keys = [k for _, k in EDA_VIEWS]
            if vista_eda in e_keys:
                dest_parts.append(self.tr("eda_views")[e_keys.index(vista_eda)])
        if empresa:
            dest_parts.append(self.company_var.get())

        # 7. Selección automática y scroll hacia la fila contable solicitada (ej. Utilidad neta)
        fila_canon = acciones.get("fila_tabla")
        if fila_canon:
            self._seleccionar_fila_tabla(fila_canon)

        # 8. Resaltado visual del control clave
        ctrl_txt = self._resaltar_control(acciones.get("resaltar"))

        # 9. Comandos especiales / tour / sync / export
        cmd = acciones.get("comando")
        if cmd == "tour_start":
            self._ai_tour_iniciar()
            return dest_parts and " · ".join(dest_parts) or self.tr_ai("ai_tour"), ctrl_txt
        elif cmd == "tour_next":
            self._ai_tour_mover(1)
        elif cmd == "refresh_companies":
            self.refresh_new_companies()
        elif cmd == "sync_sheets":
            self.sync_from_sheets()
        elif cmd == "sync_prices":
            self.sync_prices_investing(force=False)
        elif cmd == "sync_bench":
            self.sync_benchmarks_investing(silent=False)
        elif cmd == "sync_damodaran":
            self.sync_damodaran_live()
        elif cmd == "export_xlsx":
            self.export_xlsx()
        elif cmd == "export_prices":
            self.export_prices_xlsx()
        elif cmd == "export_eda":
            self.export_eda_xlsx()

        return " · ".join(dest_parts), ctrl_txt

    def _seleccionar_fila_tabla(self, canon_label):
        target_loc = self.tr_term(canon_label)
        targets = {str(canon_label).strip().lower(), str(target_loc).strip().lower()}
        for iid in self.tree.get_children():
            vals = self.tree.item(iid, "values")
            if not vals:
                continue
            cell0 = str(vals[0]).strip().lower()
            if cell0 in targets or cell0.startswith(str(target_loc).strip().lower()):
                try:
                    self.tree.selection_set(iid)
                    self.tree.focus(iid)
                    self.tree.see(iid)
                except tk.TclError:
                    pass
                return iid
        return None

    def _resaltar_control(self, clave):
        if not clave:
            return ""
        mapping = {
            "group": (self.group_box, self.tr("lbl_group")),
            "company": (self.company_box, self.tr("lbl_company")),
            "period": (self.period_box, self.tr("lbl_period")),
            "views": (list(self._view_buttons.values()), " / ".join(self.tr("views_main"))),
            "refresh": (self.refresh_btn, self.tr("btn_refresh_co")),
            "sync": (self.connect_btn, self.tr("btn_sync_all")),
            "export": (self.btn_export_main, self.tr("btn_export_xlsx")),
            "series_chips": (self.series_card, self.tr("series_co_lbl")),
            "px_sync": (self.btn_prices_miss, self.tr("btn_px_miss")),
            "px_exp": (self.btn_prices_exp, self.tr("btn_px_exp")),
            "eda_views": (list(self.eda_view_buttons.values()), self.tr("eda_viz")),
            "eda_bench": (self.btn_eda_bench, self.tr("btn_sync_bench")),
            "eda_damo": (self.damo_bar, self.tr("damo_lbl")),
            "eda_exp": (self.btn_eda_exp, self.tr("btn_exp_eda")),
            "lang": (self.combo_ui_lang, self.tr("lbl_lang")),
            "notebook": (self.notebook, self.tr("tabs")[0]),
        }
        entry = mapping.get(clave)
        if not entry:
            return ""
        target, label_desc = entry
        widgets = target if isinstance(target, list) else [target]

        for jid in self._ai_flash_jobs:
            try:
                self.root.after_cancel(jid)
            except Exception:
                pass
        self._ai_flash_jobs.clear()

        originals = []
        for w in widgets:
            try:
                if isinstance(w, tk.Button):
                    originals.append((w, "btn", w.cget("bg"), w.cget("fg")))
                elif isinstance(w, tk.Frame):
                    originals.append((w, "frm", w.cget("highlightbackground"), w.cget("highlightthickness")))
            except tk.TclError:
                pass

        def _pulse(step):
            high = (step % 2 == 0) and (step < 6)
            for w, kind, orig1, orig2 in originals:
                try:
                    if not w.winfo_exists():
                        continue
                    if kind == "btn":
                        w.configure(bg="#F59E0B" if high else orig1, fg="#111827" if high else orig2)
                    elif kind == "frm":
                        w.configure(highlightbackground="#F59E0B" if high else orig1, highlightthickness=2 if high else orig2)
                except tk.TclError:
                    pass
            if step < 6:
                self._ai_flash_jobs.append(self.root.after(260, lambda s=step + 1: _pulse(s)))

        if originals:
            _pulse(0)
        return label_desc

    def _ai_tour_iniciar(self):
        self._ai_tour_idx = 0
        self._ai_tour_mostrar(0)

    def _ai_tour_mover(self, delta):
        steps = self.tr_ai("ai_tour_steps")
        if not steps:
            return
        if self._ai_tour_idx < 0:
            nxt = 0
        else:
            nxt = (self._ai_tour_idx + delta) % len(steps)
        self._ai_tour_idx = nxt
        self._ai_tour_mostrar(nxt)

    def _ai_tour_mostrar(self, idx):
        steps = self.tr_ai("ai_tour_steps")
        if not (0 <= idx < len(steps)):
            return
        tab_key, hl_key, tit, desc = steps[idx]
        tab_map = {"biblioteca": 0, "outputs": 1, "sectorial": 2, "series": 3, "precios": 4, "eda": 5}
        if tab_key in tab_map:
            try:
                self.notebook.select(self.notebook.tabs()[tab_map[tab_key]])
            except Exception:
                pass
        ctrl_txt = self._resaltar_control(hl_key)
        self.ai_tour_lbl.configure(text=f"{idx + 1}/{len(steps)}")
        self.ai_spotlight_var.set(f"{tit}\n{desc}" + (f"\n{self.tr_ai('ai_hint_lbl', ctrl=ctrl_txt)}" if ctrl_txt else ""))
        self._agregar_chat_ai("agent", f"{tit}\n{desc}")
        self.status.set(tit)


def main():
    os.environ.setdefault("PYTHONUTF8", "1")
    root = tk.Tk()
    FinancialLibraryApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
