import streamlit as st
import pandas as pd
import subprocess
import sys
import os
import re
import html
import hashlib
import json
import shutil
from pathlib import Path
from io import BytesIO
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from urllib.parse import quote_plus

# ============================================================
# CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="A4Lens — AI Resume Checker & Intelligence",
    page_icon="✨",
    layout="wide",
    initial_sidebar_state="collapsed"
)

BASE_DIR = Path(__file__).resolve().parent
RESUME_FOLDER = BASE_DIR / "resumes"
JOB_FOLDER = BASE_DIR / "job_description"
OUTPUT_FOLDER = BASE_DIR / "output"
TEMP_FOLDER = BASE_DIR / "word_conversion_temp"
STAGING_FOLDER = BASE_DIR / "_already_screened_temp"

CSV_FILE = OUTPUT_FOLDER / "screening_results.csv"
SUMMARY_FILE = OUTPUT_FOLDER / "screening_summary.txt"
MANIFEST_FILE = OUTPUT_FOLDER / "screened_manifest.json"
BATCH_FILE = BASE_DIR / "run_screening.bat"
ENGINE_JOB_FILE = JOB_FOLDER / "python_developer.txt"
LOG_FILE = OUTPUT_FOLDER / "screening_background.log"

STRONG_THRESHOLD = 70
MODERATE_THRESHOLD = 40

for folder in [RESUME_FOLDER, JOB_FOLDER, OUTPUT_FOLDER]:
    folder.mkdir(parents=True, exist_ok=True)


# ============================================================
# DESIGN SYSTEM (WHITE + VIOLET INTERACTION THEME)
# ============================================================

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

:root {
    color-scheme: light !important;
    --bg-white: #FFFFFF;
    --bg-soft: #FAF9FF;
    --violet: #6D28D9;
    --violet-mid: #7C3AED;
    --violet-light: #8B5CF6;
    --violet-dark: #4C1D95;
    --violet-soft: #F3EEFF;
    --violet-border: #DDD6FE;
    --ink: #181424;
    --ink-secondary: #4A455E;
    --ink-muted: #76708C;
    --border: #E8E4F3;
    --green-bg: #ECFDF5;
    --green-text: #065F46;
    --amber-bg: #FEF3C7;
    --amber-text: #92400E;
    --rose-bg: #FEE2E2;
    --rose-text: #991B1B;
}

html, body, .stApp, [class*="css"] {
    font-family: "Plus Jakarta Sans", "Inter", "Segoe UI", system-ui, sans-serif !important;
}

/* Global White + Subtle Violet Ambient Background */
.stApp,
[data-testid="stAppViewContainer"],
[data-testid="stMain"] {
    background:
        radial-gradient(950px 540px at 90% 4%, rgba(139, 92, 246, 0.16) 0%, transparent 60%),
        radial-gradient(760px 480px at 8% 10%, rgba(196, 181, 253, 0.18) 0%, transparent 62%),
        radial-gradient(800px 500px at 50% 60%, rgba(243, 238, 255, 0.55) 0%, transparent 70%),
        #FFFFFF !important;
    color: var(--ink) !important;
}

header[data-testid="stHeader"] {
    background: rgba(255, 255, 255, 0.92) !important;
    backdrop-filter: blur(10px);
    border-bottom: 1px solid var(--border);
}
header[data-testid="stHeader"] * {
    color: var(--ink) !important;
}

/* Hide sidebar for clean SaaS top navigation */
section[data-testid="stSidebar"] {
    display: none !important;
}

/* Full-width balanced container */
.block-container {
    max-width: 100% !important;
    padding-top: 4.5rem !important;
    padding-bottom: 2.5rem !important;
    padding-left: 2.5rem !important;
    padding-right: 2.5rem !important;
}

/* ---------------- Typography (Guaranteed High Contrast) ---------------- */
h1, h2, h3, h4 {
    color: var(--ink) !important;
    letter-spacing: -0.4px;
}
.stMarkdown p, .stMarkdown li, label[data-testid="stWidgetLabel"] p {
    color: var(--ink-secondary) !important;
}
div[data-testid="stCaptionContainer"] p {
    color: var(--ink-muted) !important;
}

/* ---------------- Sticky Top Navigation Bar ---------------- */
div[data-testid="stVerticalBlock"]:has(span.sticky-nav-anchor) {
    position: sticky !important;
    top: 3.5rem !important;
    z-index: 999 !important;
    background: rgba(255, 255, 255, 0.96) !important;
    backdrop-filter: blur(14px) !important;
    -webkit-backdrop-filter: blur(14px) !important;
    border: 1px solid var(--violet-border) !important;
    padding: 10px 16px !important;
    margin: 0 0 22px 0 !important;
    border-radius: 16px !important;
    box-shadow: 0 10px 26px rgba(109, 40, 217, 0.10) !important;
}

/* Prevent top navbar buttons from truncating with "..." */
div[data-testid="stVerticalBlock"]:has(span.sticky-nav-anchor) .stButton > button {
    white-space: nowrap !important;
    padding-left: 14px !important;
    padding-right: 14px !important;
}

/* ---------------- Top Navbar Brand ---------------- */
.nav-brand {
    display: flex;
    align-items: center;
    gap: 10px;
    padding-top: 4px;
}
.nav-logo {
    width: 34px;
    height: 34px;
    border-radius: 10px;
    background: linear-gradient(135deg, #6D28D9, #8B5CF6);
    color: #FFFFFF;
    font-weight: 800;
    font-size: 16px;
    display: flex;
    align-items: center;
    justify-content: center;
    box-shadow: 0 6px 16px rgba(109, 40, 217, 0.30);
}
.nav-name {
    font-size: 20px;
    font-weight: 800;
    color: var(--ink);
    letter-spacing: -0.4px;
}

/* ---------------- WHITE & VIOLET BUTTONS ---------------- */
.stButton > button[kind="secondary"] {
    background: #FFFFFF !important;
    border: 1.5px solid var(--violet-border) !important;
    color: var(--violet) !important;
    font-weight: 700 !important;
    font-size: 14px !important;
    border-radius: 10px !important;
    min-height: 40px !important;
    padding: 0 14px !important;
    box-shadow: none !important;
    transition: all 0.16s ease !important;
}
.stButton > button[kind="secondary"] p,
.stButton > button[kind="secondary"] span {
    color: var(--violet) !important;
    font-weight: 700 !important;
}
.stButton > button[kind="secondary"]:hover {
    background: var(--violet-soft) !important;
    border-color: var(--violet-mid) !important;
    color: var(--violet-dark) !important;
}

.stButton > button[kind="primary"] {
    background: linear-gradient(135deg, #6D28D9, #7C3AED) !important;
    color: #FFFFFF !important;
    border: 1.5px solid #6D28D9 !important;
    border-radius: 10px !important;
    font-weight: 700 !important;
    font-size: 14px !important;
    min-height: 42px !important;
    padding: 0 20px !important;
    box-shadow: 0 6px 18px rgba(109, 40, 217, 0.28) !important;
    transition: all 0.16s ease !important;
}
.stButton > button[kind="primary"] p,
.stButton > button[kind="primary"] span {
    color: #FFFFFF !important;
    font-weight: 700 !important;
}
.stButton > button[kind="primary"]:hover {
    background: linear-gradient(135deg, #5B21B6, #6D28D9) !important;
    border-color: #5B21B6 !important;
    transform: translateY(-1px);
    box-shadow: 0 10px 24px rgba(109, 40, 217, 0.36) !important;
}

.stDownloadButton > button {
    background: linear-gradient(135deg, #6D28D9, #7C3AED) !important;
    color: #FFFFFF !important;
    border: 1px solid #6D28D9 !important;
    border-radius: 10px !important;
    font-weight: 700 !important;
    min-height: 46px !important;
    box-shadow: 0 6px 18px rgba(109, 40, 217, 0.26) !important;
}
.stDownloadButton > button p,
.stDownloadButton > button span {
    color: #FFFFFF !important;
    font-weight: 700 !important;
}
.stDownloadButton > button:hover {
    background: #5B21B6 !important;
}

.stLinkButton > a {
    background: #FFFFFF !important;
    color: var(--violet) !important;
    border: 1.5px solid var(--violet-border) !important;
    border-radius: 9px !important;
    font-weight: 700 !important;
    font-size: 13px !important;
    min-height: 38px !important;
    text-decoration: none !important;
    transition: all 0.15s ease !important;
}
.stLinkButton > a p,
.stLinkButton > a span {
    color: var(--violet) !important;
}
.stLinkButton > a:hover {
    background: var(--violet) !important;
    border-color: var(--violet) !important;
    color: #FFFFFF !important;
}
.stLinkButton > a:hover p,
.stLinkButton > a:hover span {
    color: #FFFFFF !important;
}

/* Danger / Delete Buttons */
.btn-danger-zone div[data-testid="stButton"] > button {
    background: #FEE2E2 !important;
    color: #991B1B !important;
    border: 1.5px solid #DC2626 !important;
    border-radius: 10px !important;
    font-weight: 700 !important;
    min-height: 42px !important;
    box-shadow: none !important;
}
.btn-danger-zone div[data-testid="stButton"] > button p,
.btn-danger-zone div[data-testid="stButton"] > button span {
    color: #991B1B !important;
}
.btn-danger-zone div[data-testid="stButton"] > button:hover {
    background: #DC2626 !important;
    color: #FFFFFF !important;
}
.btn-danger-zone div[data-testid="stButton"] > button:hover p,
.btn-danger-zone div[data-testid="stButton"] > button:hover span {
    color: #FFFFFF !important;
}
.btn-danger-zone div[data-testid="stButton"] > button:disabled {
    background: #F3F4F6 !important;
    color: #9CA3AF !important;
    border-color: #D1D5DB !important;
}

/* Compact row delete button inside Leaderboard */
.lb-row-del div[data-testid="stButton"] > button {
    background: #FEE2E2 !important;
    color: #991B1B !important;
    border: 1px solid #FECACA !important;
    border-radius: 8px !important;
    min-height: 34px !important;
    padding: 0 10px !important;
    font-size: 14px !important;
    box-shadow: none !important;
}
.lb-row-del div[data-testid="stButton"] > button:hover {
    background: #DC2626 !important;
    color: #FFFFFF !important;
    border-color: #DC2626 !important;
}

/* ---------------- Full Hero Background Container ---------------- */
div[data-testid="stVerticalBlock"]:has(span.hero-bg-anchor) {
    background-image:
        linear-gradient(125deg, rgba(255, 255, 255, 0.86) 0%, rgba(245, 243, 255, 0.78) 50%, rgba(221, 214, 254, 0.62) 100%),
        url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='1440' height='720' viewBox='0 0 1440 720'%3E%3Cdefs%3E%3CradialGradient id='orb1' cx='84%25' cy='18%25' r='44%25'%3E%3Cstop offset='0%25' stop-color='%237C3AED' stop-opacity='0.48'/%3E%3Cstop offset='100%25' stop-color='%237C3AED' stop-opacity='0'/%3E%3C/radialGradient%3E%3CradialGradient id='orb2' cx='16%25' cy='82%25' r='40%25'%3E%3Cstop offset='0%25' stop-color='%238B5CF6' stop-opacity='0.34'/%3E%3Cstop offset='100%25' stop-color='%238B5CF6' stop-opacity='0'/%3E%3C/radialGradient%3E%3ClinearGradient id='wave1' x1='0' y1='0' x2='1' y2='1'%3E%3Cstop offset='0%25' stop-color='%236D28D9' stop-opacity='0.18'/%3E%3Cstop offset='100%25' stop-color='%23A78BFA' stop-opacity='0.06'/%3E%3C/linearGradient%3E%3C/defs%3E%3Crect width='1440' height='720' fill='%23FAF9FF'/%3E%3Crect width='1440' height='720' fill='url(%23orb1)'/%3E%3Crect width='1440' height='720' fill='url(%23orb2)'/%3E%3Cg stroke='%23C4B5FD' stroke-opacity='0.40' stroke-width='1'%3E%3Cpath d='M0 90H1440M0 180H1440M0 270H1440M0 360H1440M0 450H1440M0 540H1440M0 630H1440'/%3E%3Cpath d='M120 0V720M240 0V720M360 0V720M480 0V720M600 0V720M720 0V720M840 0V720M960 0V720M1080 0V720M1200 0V720M1320 0V720'/%3E%3C/g%3E%3Cpath d='M0 520 Q360 390 720 495 T1440 420 L1440 720 L0 720 Z' fill='url(%23wave1)'/%3E%3Cpath d='M0 590 Q420 490 840 575 T1440 510 L1440 720 L0 720 Z' fill='%23DDD6FE' fill-opacity='0.34'/%3E%3Ccircle cx='1180' cy='150' r='170' fill='none' stroke='%236D28D9' stroke-opacity='0.22' stroke-width='2'/%3E%3Ccircle cx='1180' cy='150' r='240' fill='none' stroke='%238B5CF6' stroke-opacity='0.14' stroke-width='1.5' stroke-dasharray='10 8'/%3E%3C/svg%3E") !important;
    background-size: cover !important;
    background-position: center !important;
    border: 1px solid var(--violet-border) !important;
    border-radius: 26px !important;
    padding: 36px 42px 34px 42px !important;
    margin-bottom: 36px !important;
    box-shadow: 0 20px 54px rgba(109, 40, 217, 0.12) !important;
}
.hero-kicker {
    display: inline-block;
    background: var(--violet-soft);
    color: var(--violet);
    border: 1px solid var(--violet-border);
    padding: 5px 12px;
    border-radius: 999px;
    font-size: 11.5px;
    font-weight: 800;
    letter-spacing: 1.2px;
    text-transform: uppercase;
    margin-bottom: 14px;
}
.hero-title {
    font-size: 48px;
    font-weight: 800;
    color: var(--ink);
    line-height: 1.1;
    letter-spacing: -1.4px;
    margin-bottom: 16px;
}
.hero-sub {
    font-size: 16.5px;
    color: var(--ink-secondary);
    line-height: 1.6;
    max-width: 580px;
    margin-bottom: 20px;
}
.privacy-note {
    font-size: 12.5px;
    color: var(--ink-muted);
    margin-top: 10px;
}

/* Floating Preview Card (Balanced proportion on wide screens) */
.preview-card {
    background: #FFFFFF;
    border: 1px solid var(--violet-border);
    border-radius: 22px;
    padding: 26px 28px;
    max-width: 560px;
    margin-left: auto;
    box-shadow: 0 24px 60px rgba(109, 40, 217, 0.14), 0 4px 16px rgba(24, 20, 36, 0.04);
}
.score-ring {
    width: 112px;
    height: 112px;
    border-radius: 50%;
    background: conic-gradient(#6D28D9 var(--pct, 92%), #EDE9FE 0);
    display: flex;
    align-items: center;
    justify-content: center;
    margin: 0 auto 12px auto;
}
.score-ring-inner {
    width: 88px;
    height: 88px;
    border-radius: 50%;
    background: #FFFFFF;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
}
.score-num {
    font-size: 22px;
    font-weight: 800;
    color: var(--ink);
    line-height: 1;
}
.score-sub {
    font-size: 10.5px;
    color: var(--violet);
    margin-top: 3px;
    font-weight: 700;
}
.check-row {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 9px 12px;
    border-radius: 10px;
    background: var(--bg-soft);
    border: 1px solid var(--border);
    margin-bottom: 8px;
    font-size: 13px;
    font-weight: 600;
    color: var(--ink);
}
.check-ok {
    color: var(--violet);
    font-weight: 800;
    font-size: 12px;
}

/* ---------------- Long Scroll Sections ---------------- */
.section-spacer { height: 22px; }
.scroll-section { padding: 30px 0; }
.tier-num {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 30px;
    height: 30px;
    border-radius: 50%;
    background: var(--violet-soft);
    color: var(--violet);
    border: 1.5px solid var(--violet-border);
    font-weight: 800;
    font-size: 13px;
    margin-bottom: 8px;
}
.tier-title {
    font-size: 19px;
    font-weight: 800;
    color: var(--ink);
    margin-bottom: 6px;
}
.tier-text {
    font-size: 14.5px;
    color: var(--ink-secondary);
    line-height: 1.65;
    margin-bottom: 18px;
}

/* Dark Violet Feature Band */
.feature-band {
    background: linear-gradient(135deg, #1E1145 0%, #3B0764 48%, #5B21B6 100%);
    border-radius: 26px;
    padding: 44px 36px;
    margin: 34px 0;
    color: #FFFFFF;
    box-shadow: 0 22px 54px rgba(59, 7, 100, 0.22);
}
.feature-band-title {
    text-align: center;
    font-size: 30px;
    font-weight: 800;
    color: #FFFFFF;
    margin-bottom: 10px;
    letter-spacing: -0.6px;
}
.feature-band-sub {
    text-align: center;
    font-size: 15px;
    color: #DDD6FE;
    max-width: 680px;
    margin: 0 auto 30px auto;
}
.feature-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(240px, 1fr));
    gap: 18px;
}
.feature-card {
    background: #FFFFFF;
    border-radius: 18px;
    padding: 24px;
    color: var(--ink);
    transition: transform 0.2s ease, box-shadow 0.2s ease;
}
.feature-card:hover {
    transform: translateY(-4px);
    box-shadow: 0 14px 30px rgba(0, 0, 0, 0.16);
}
.feature-icon {
    width: 40px;
    height: 40px;
    border-radius: 11px;
    background: var(--violet-soft);
    color: var(--violet);
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 19px;
    margin-bottom: 12px;
}
.feature-card-title {
    font-size: 16.5px;
    font-weight: 800;
    color: var(--ink);
    margin-bottom: 8px;
}
.feature-list {
    font-size: 13.5px;
    color: var(--ink-secondary);
    line-height: 1.75;
}

/* ATS Floating Stack Mockup */
.ats-stack {
    position: relative;
    background: linear-gradient(145deg, #FAF9FF 0%, #EDE9FE 100%);
    border: 1px solid var(--violet-border);
    border-radius: 22px;
    padding: 26px;
    min-height: 290px;
    overflow: hidden;
}
.ats-sheet {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 14px;
    padding: 18px 20px;
    box-shadow: 0 12px 30px rgba(109, 40, 217, 0.10);
    margin-bottom: 12px;
}
.ats-chip {
    display: inline-block;
    padding: 5px 12px;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 700;
    margin: 4px 6px 4px 0;
    background: #FFFFFF;
    color: var(--violet);
    border: 1.5px solid var(--violet-border);
    box-shadow: 0 4px 10px rgba(109, 40, 217, 0.08);
    animation: float-chip 3.5s ease-in-out infinite;
}
.ats-chip:nth-child(2) { animation-delay: 0.4s; }
.ats-chip:nth-child(3) { animation-delay: 0.8s; }
.ats-chip:nth-child(4) { animation-delay: 1.2s; }
@keyframes float-chip {
    0%, 100% { transform: translateY(0px); }
    50%      { transform: translateY(-4px); }
}

/* Insights / Architecture 3-Card Row */
.insight-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(250px, 1fr));
    gap: 18px;
    margin-top: 18px;
}
.insight-card {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 18px;
    padding: 22px;
    box-shadow: 0 4px 16px rgba(109, 40, 217, 0.04);
    transition: transform 0.18s ease, border-color 0.18s ease;
}
.insight-card:hover {
    transform: translateY(-3px);
    border-color: var(--violet-light);
}
.insight-tag {
    font-size: 11px;
    font-weight: 800;
    letter-spacing: 1px;
    text-transform: uppercase;
    color: var(--violet);
    margin-bottom: 8px;
}
.insight-title {
    font-size: 17px;
    font-weight: 800;
    color: var(--ink);
    margin-bottom: 8px;
    line-height: 1.35;
}
.insight-text {
    font-size: 13.5px;
    color: var(--ink-secondary);
    line-height: 1.6;
}

/* Testimonials / Social Proof Band */
.review-band {
    background: linear-gradient(145deg, #F5F3FF 0%, #EDE9FE 55%, #FFFFFF 100%);
    border: 1px solid var(--violet-border);
    border-radius: 26px;
    padding: 36px 30px;
    margin: 34px 0;
}
.review-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(240px, 1fr));
    gap: 16px;
    margin-top: 20px;
}
.review-card {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 16px;
    padding: 18px 20px;
    box-shadow: 0 6px 20px rgba(109, 40, 217, 0.06);
}
.review-stars { color: #7C3AED; font-size: 14px; letter-spacing: 2px; margin-bottom: 8px; }
.review-text { font-size: 13.5px; color: var(--ink-secondary); line-height: 1.55; margin-bottom: 10px; }
.review-author { font-size: 12.5px; font-weight: 800; color: var(--ink); }

/* FAQ Accordion */
details.faq-item {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 14px;
    padding: 15px 20px;
    margin-bottom: 10px;
    transition: border-color 0.15s ease;
}
details.faq-item[open] {
    border-color: var(--violet-mid);
    box-shadow: 0 6px 18px rgba(109, 40, 217, 0.07);
}
details.faq-item summary {
    font-size: 15px;
    font-weight: 700;
    color: var(--ink);
    cursor: pointer;
    list-style: none;
}
details.faq-item summary::-webkit-details-marker { display: none; }
details.faq-item summary::after { content: "+"; float: right; color: var(--violet); font-weight: 800; font-size: 18px; }
details.faq-item[open] summary::after { content: "−"; }
details.faq-item p { font-size: 14px; color: var(--ink-secondary); line-height: 1.65; margin: 10px 0 2px 0; }

/* Footer */
.rq-footer {
    border-top: 1px solid var(--border);
    margin-top: 40px;
    padding-top: 26px;
    display: flex;
    justify-content: space-between;
    flex-wrap: wrap;
    gap: 16px;
    color: var(--ink-muted);
    font-size: 13px;
}

/* ---------------- KPI Row & Cards ---------------- */
.rq-header {
    background: #FFFFFF;
    border: 1px solid var(--violet-border);
    border-radius: 20px;
    padding: 24px 28px;
    margin-bottom: 22px;
    box-shadow: 0 6px 20px rgba(109, 40, 217, 0.04);
}
.rq-kicker { color: var(--violet); font-size: 11px; font-weight: 800; letter-spacing: 1.4px; text-transform: uppercase; margin-bottom: 6px; }
.rq-title { font-size: 28px; font-weight: 800; color: var(--ink); letter-spacing: -0.6px; }
.rq-sub { color: var(--ink-secondary); font-size: 14px; margin-top: 6px; }
.rq-kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 16px; margin-bottom: 22px; }
.rq-kpi {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 18px;
    padding: 20px 22px;
    box-shadow: 0 4px 14px rgba(109, 40, 217, 0.04);
}
.rq-kpi-label { font-size: 13px; font-weight: 700; color: var(--ink-secondary); }
.rq-kpi-value { font-size: 32px; font-weight: 800; color: var(--ink); margin: 8px 0; }
.rq-kpi-pill { display: inline-block; padding: 4px 10px; border-radius: 999px; font-size: 11px; font-weight: 700; background: var(--violet-soft); color: var(--violet); }
.rq-kpi.featured { background: linear-gradient(135deg, #5B21B6, #7C3AED); border-color: transparent; }
.rq-kpi.featured .rq-kpi-label, .rq-kpi.featured .rq-kpi-value { color: #FFFFFF; }
.rq-kpi.featured .rq-kpi-pill { background: rgba(255, 255, 255, 0.22); color: #FFFFFF; }

.rq-card {
    background: #FFFFFF;
    border: 1px solid var(--border);
    border-radius: 18px;
    padding: 20px 22px;
    margin-bottom: 16px;
    box-shadow: 0 4px 14px rgba(109, 40, 217, 0.04);
}
.rq-section-title { font-size: 18px; font-weight: 800; color: var(--ink); margin: 8px 0 12px 0; }

/* ---------------- Callouts, Badges & Pills ---------------- */
.rq-callout { border-radius: 12px; padding: 13px 16px; font-size: 14px; font-weight: 600; margin: 8px 0 14px 0; border: 1px solid; }
.rq-callout-success { background: var(--green-bg); border-color: #6EE7B7; color: var(--green-text); }
.rq-callout-info    { background: var(--violet-soft); border-color: var(--violet-border); color: var(--violet-dark); }
.rq-callout-warning { background: var(--amber-bg); border-color: #FCD34D; color: var(--amber-text); }

.badge { display: inline-flex; align-items: center; gap: 5px; padding: 4px 12px; border-radius: 999px; font-size: 12px; font-weight: 700; white-space: nowrap; }
.badge-strong   { background: var(--violet-soft); color: var(--violet); }
.badge-moderate { background: var(--amber-bg); color: var(--amber-text); }
.badge-low      { background: var(--rose-bg); color: var(--rose-text); }

.skill-pill { display: inline-block; background: #F5F3FF; border: 1px solid #DDD6FE; color: #4C1D95; padding: 4px 11px; border-radius: 999px; font-size: 12px; font-weight: 600; margin: 2px 4px 2px 0; }
.missing-pill { display: inline-block; background: var(--rose-bg); border: 1px solid #FECACA; color: var(--rose-text); padding: 4px 11px; border-radius: 999px; font-size: 12px; font-weight: 600; margin: 2px 4px 2px 0; }

/* ---------------- Leaderboard Table ---------------- */
.rq-table-wrap { background: #FFFFFF; border: 1px solid var(--border); border-radius: 18px; overflow-x: auto; margin-top: 10px; box-shadow: 0 4px 16px rgba(109, 40, 217, 0.04); }
.rq-table { width: 100%; border-collapse: collapse; text-align: left; font-size: 13.5px; }
.rq-table thead tr { background: var(--bg-soft); border-bottom: 1px solid var(--border); }
.rq-table th { padding: 13px 16px; font-size: 11.5px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.6px; color: var(--ink-secondary); }
.rq-table td { padding: 13px 16px; border-bottom: 1px solid var(--border); color: var(--ink); vertical-align: middle; }
.rq-table tbody tr:last-child td { border-bottom: none; }
.rq-table tbody tr:hover { background: #FAF9FF; }
.rank-badge { display: inline-flex; align-items: center; justify-content: center; width: 28px; height: 28px; border-radius: 8px; background: var(--violet-soft); color: var(--violet); font-weight: 800; font-size: 12px; }
.rank-top { background: var(--violet); color: #FFFFFF; }
.score-bar-wrap { display: flex; align-items: center; gap: 10px; min-width: 140px; }
.score-bar-bg { flex: 1; height: 8px; background: #EDE9FE; border-radius: 999px; overflow: hidden; }
.score-bar-fill { height: 100%; border-radius: 999px; }

/* ---------------- Empty State ---------------- */
.rq-empty { background: #FFFFFF; border: 1.5px dashed var(--violet-border); border-radius: 18px; padding: 36px; text-align: center; margin: 12px 0 20px 0; }
.rq-empty-title { font-size: 17px; font-weight: 800; color: var(--ink); }
.rq-empty-text  { font-size: 14px; color: var(--ink-secondary); margin-top: 6px; }

/* ---------------- High-Contrast Inputs, Selectboxes, Metrics & Uploader ---------------- */
[data-testid="stTextInputRootElement"],
[data-testid="stTextAreaRootElement"],
div[data-baseweb="base-input"],
div[data-baseweb="input"],
div[data-baseweb="input"] > div,
div[data-baseweb="textarea"],
div[data-baseweb="textarea"] > div,
div[data-baseweb="select"],
div[data-baseweb="select"] > div,
div[data-baseweb="select"] > div > div {
    background-color: #FFFFFF !important;
    color: var(--ink) !important;
    border-color: #D4CCF0 !important;
    border-radius: 10px !important;
}
[data-testid="stTextInputRootElement"] input,
[data-testid="stTextAreaRootElement"] textarea,
div[data-baseweb="base-input"] input,
div[data-baseweb="input"] input,
div[data-baseweb="textarea"] textarea {
    background-color: #FFFFFF !important;
    color: var(--ink) !important;
    -webkit-text-fill-color: var(--ink) !important;
}
div[data-baseweb="select"] span,
div[data-baseweb="select"] div,
div[data-baseweb="select"] input {
    color: var(--ink) !important;
    -webkit-text-fill-color: var(--ink) !important;
}
div[data-baseweb="select"] svg { fill: var(--violet) !important; }
div[data-baseweb="popover"], ul[data-baseweb="menu"] { background-color: #FFFFFF !important; border: 1px solid var(--violet-border) !important; border-radius: 10px !important; }
ul[data-baseweb="menu"] li { background-color: #FFFFFF !important; color: var(--ink) !important; }
ul[data-baseweb="menu"] li:hover { background-color: var(--violet-soft) !important; color: var(--violet-dark) !important; }

div[data-testid="stMetric"] { background: var(--bg-soft) !important; border: 1px solid var(--violet-border) !important; border-radius: 14px !important; padding: 12px 16px !important; }
div[data-testid="stMetric"] label, div[data-testid="stMetric"] label p, div[data-testid="stMetricLabel"] p { color: var(--ink-secondary) !important; font-weight: 700 !important; }
div[data-testid="stMetric"] div[data-testid="stMetricValue"], div[data-testid="stMetricValue"] > div { color: var(--violet-dark) !important; font-weight: 800 !important; }

div[data-testid="stFileUploader"] { background-color: #FFFFFF !important; border: 1.5px dashed #C4B5FD !important; border-radius: 16px !important; padding: 14px !important; box-shadow: 0 8px 24px rgba(109, 40, 217, 0.08); }
section[data-testid="stFileUploaderDropzone"], div[data-testid="stFileUploaderDropzone"] { background-color: #FAF9FF !important; border: 1px dashed #A78BFA !important; border-radius: 12px !important; color: var(--ink) !important; }
section[data-testid="stFileUploaderDropzone"] *, div[data-testid="stFileUploaderDropzone"] * { color: var(--ink) !important; }
section[data-testid="stFileUploaderDropzone"] button, div[data-testid="stFileUploaderDropzone"] button { background: linear-gradient(135deg, #6D28D9, #7C3AED) !important; color: #FFFFFF !important; border: none !important; border-radius: 9px !important; font-weight: 700 !important; padding: 6px 16px !important; }
section[data-testid="stFileUploaderDropzone"] button *, div[data-testid="stFileUploaderDropzone"] button * { color: #FFFFFF !important; }

div[data-testid="stVerticalBlockBorderWrapper"] { background-color: #FFFFFF !important; border: 1px solid var(--border) !important; border-radius: 16px !important; }
div[data-testid="stExpander"] { background-color: #FFFFFF !important; border: 1px solid var(--border) !important; border-radius: 14px !important; }
div[data-testid="stExpander"] * { color: var(--ink) !important; }
pre { background-color: var(--bg-soft) !important; color: var(--ink) !important; border: 1px solid var(--border) !important; border-radius: 12px !important; }
hr { border-color: var(--border) !important; }

/* ---------------- Resume Grader & Scanner Animation ---------------- */
.grader-stage {
    display: flex;
    align-items: center;
    justify-content: center;
    gap: 28px;
    flex-wrap: wrap;
    background: linear-gradient(135deg, #FAF9FF 0%, #EDE9FE 60%, #FFFFFF 100%);
    border: 1px solid var(--violet-border);
    border-radius: 22px;
    padding: 32px 24px;
    margin: 12px 0 20px 0;
    box-shadow: 0 12px 32px rgba(109, 40, 217, 0.08);
}
.grader-console {
    width: 170px;
    background: linear-gradient(180deg, #1E1145 0%, #3B0764 60%, #6D28D9 100%);
    border-radius: 18px;
    padding: 16px 14px 18px 14px;
    color: #FFFFFF;
    text-align: center;
    box-shadow: 0 18px 36px rgba(59, 7, 100, 0.28);
}
.grader-title { font-size: 11px; font-weight: 800; letter-spacing: 1.4px; text-transform: uppercase; color: #EDE9FE; margin-bottom: 10px; }
.grader-gauge-wrap { background: #140D2A; border-radius: 12px; padding: 10px 8px 6px 8px; margin-bottom: 10px; }
.gauge-needle { transform-origin: 50px 44px; animation: needle-swing 2.6s ease-in-out infinite alternate; }
@keyframes needle-swing {
    0%   { transform: rotate(-68deg); }
    45%  { transform: rotate(12deg); }
    100% { transform: rotate(62deg); }
}
.grader-wave { background: #140D2A; border-radius: 10px; padding: 6px; margin-bottom: 12px; overflow: hidden; }
.wave-line { stroke-dasharray: 120; stroke-dashoffset: 120; animation: wave-draw 1.8s linear infinite; }
@keyframes wave-draw { 0% { stroke-dashoffset: 120; } 100% { stroke-dashoffset: 0; } }
.grader-dots { display: flex; justify-content: center; gap: 8px; margin-top: 6px; }
.g-dot { width: 9px; height: 9px; border-radius: 50%; background: #C4B5FD; animation: dot-pulse 1.2s ease-in-out infinite; }
.g-dot:nth-child(2) { background: #A78BFA; animation-delay: 0.2s; }
.g-dot:nth-child(3) { background: #F472B6; animation-delay: 0.4s; }
.g-dot:nth-child(4) { background: #FFFFFF; animation-delay: 0.6s; }
@keyframes dot-pulse { 0%, 100% { transform: scale(0.8); opacity: 0.45; } 50% { transform: scale(1.25); opacity: 1; } }
.scanner-box { width: 300px; background: #1E1145; border-radius: 20px; padding: 18px 20px 22px 20px; box-shadow: 0 18px 36px rgba(59, 7, 100, 0.24); }
.scanner-doc-slot { background: #FFFFFF; border-radius: 12px; padding: 16px 18px; height: 175px; position: relative; overflow: hidden; box-shadow: inset 0 0 0 1px #E2E8F0; }
.doc-line { height: 7px; border-radius: 999px; background: #E5E7EB; margin-bottom: 10px; }
.doc-line.title { width: 55%; height: 11px; background: #181424; margin-bottom: 6px; }
.doc-line.sub   { width: 38%; height: 6px; background: #7C3AED; margin-bottom: 14px; }
.doc-line.med   { width: 82%; }
.doc-line.short { width: 64%; }
.doc-line.hi    { background: #DDD6FE; }
.doc-laser {
    position: absolute; left: 0; right: 0; height: 4px;
    background: linear-gradient(90deg, transparent, #A78BFA, #FFFFFF, #7C3AED, transparent);
    box-shadow: 0 0 18px 4px rgba(139, 92, 246, 0.78);
    animation: laser-scan 2.2s ease-in-out infinite;
}
@keyframes laser-scan { 0% { top: 4px; } 50% { top: calc(100% - 8px); } 100% { top: 4px; } }
.scanner-screen { margin-top: 14px; background: #140D2A; border-radius: 12px; padding: 12px 14px; text-align: center; }
.scanner-status { font-size: 13px; font-weight: 700; color: #FFFFFF; }
.scanner-sub { font-size: 11.5px; color: #C4B5FD; margin-top: 4px; }

/* ---------------- Mobile Responsive Fix ---------------- */
@media (max-width: 768px) {
    .block-container {
        padding-top: 4rem !important;
        padding-left: 0.75rem !important;
        padding-right: 0.75rem !important;
        padding-bottom: 1.5rem !important;
    }

    div[data-testid="stVerticalBlock"]:has(span.hero-bg-anchor) {
        padding: 20px 16px !important;
        border-radius: 18px !important;
        margin-bottom: 20px !important;
    }

    .hero-title {
        font-size: 30px !important;
        line-height: 1.18 !important;
        letter-spacing: -0.6px !important;
        word-break: normal !important;
        overflow-wrap: break-word !important;
    }

    .hero-sub {
        font-size: 14.5px !important;
        line-height: 1.5 !important;
    }

    .hero-kicker {
        font-size: 10px !important;
        letter-spacing: 0.8px !important;
        padding: 4px 10px !important;
    }

    div[data-testid="stVerticalBlock"]:has(span.sticky-nav-anchor) {
        top: 3.2rem !important;
        padding: 8px 10px !important;
        border-radius: 12px !important;
    }

    .feature-band {
        padding: 26px 16px !important;
        border-radius: 18px !important;
    }
    .feature-band-title {
        font-size: 22px !important;
    }
    .review-band {
        padding: 24px 16px !important;
    }
    .rq-header {
        padding: 16px 16px !important;
    }
    .rq-title {
        font-size: 22px !important;
    }
    .preview-card {
        margin-left: 0 !important;
        padding: 18px 16px !important;
    }
    .scanner-box {
        width: 100% !important;
        max-width: 300px !important;
    }
}
</style>
""", unsafe_allow_html=True)


# ============================================================
# UI HELPERS
# ============================================================

def page_header(kicker, title, subtitle=""):
    sub_html = f'<div class="rq-sub">{html.escape(subtitle)}</div>' if subtitle else ""
    st.markdown(
        f'<div class="rq-header"><div class="rq-kicker">{html.escape(kicker)}</div>'
        f'<div class="rq-title">{html.escape(title)}</div>{sub_html}</div>',
        unsafe_allow_html=True
    )


def kpi_row(items):
    cards = []
    for idx, (label, value, hint, _) in enumerate(items):
        featured = "featured" if idx == 0 else ""
        cards.append(
            f'<div class="rq-kpi {featured}">'
            f'<div class="rq-kpi-label">{html.escape(str(label))}</div>'
            f'<div class="rq-kpi-value">{html.escape(str(value))}</div>'
            f'<div><span class="rq-kpi-pill">{html.escape(str(hint))}</span></div>'
            f'</div>'
        )
    st.markdown(f'<div class="rq-kpi-grid">{"".join(cards)}</div>', unsafe_allow_html=True)


def section_title(text):
    st.markdown(f'<div class="rq-section-title">{html.escape(text)}</div>', unsafe_allow_html=True)


def empty_state(title, text):
    st.markdown(
        f'<div class="rq-empty"><div class="rq-empty-title">{html.escape(title)}</div>'
        f'<div class="rq-empty-text">{html.escape(text)}</div></div>',
        unsafe_allow_html=True
    )


def callout_box(text, kind="info"):
    css = {
        "success": "rq-callout-success",
        "info": "rq-callout-info",
        "warning": "rq-callout-warning",
    }.get(kind, "rq-callout-info")
    st.markdown(f'<div class="rq-callout {css}">{html.escape(text)}</div>', unsafe_allow_html=True)


def category_badge(category):
    css = {
        "Strong Match": "badge-strong",
        "Moderate Match": "badge-moderate",
        "Low Match": "badge-low"
    }.get(category, "badge-low")
    return f'<span class="badge {css}">{html.escape(category)}</span>'


def skill_pills(skills, missing=False):
    css = "missing-pill" if missing else "skill-pill"
    return "".join(f'<span class="{css}">{html.escape(s)}</span>' for s in skills)


def render_screening_animation(status_text="Scanning & Grading Resumes..."):
    anim_html = (
        '<div class="grader-stage">'
        '<div class="grader-console">'
        '<div class="grader-title">Resume Grader</div>'
        '<div class="grader-gauge-wrap">'
        '<svg viewBox="0 0 100 52" width="120" height="60">'
        '<path d="M12 44 A38 38 0 0 1 88 44" fill="none" stroke="#312E81" stroke-width="8" stroke-linecap="round"/>'
        '<path d="M12 44 A38 38 0 0 1 36 14" fill="none" stroke="#EF4444" stroke-width="8" stroke-linecap="round"/>'
        '<path d="M36 14 A38 38 0 0 1 64 14" fill="none" stroke="#F59E0B" stroke-width="8" stroke-linecap="round"/>'
        '<path d="M64 14 A38 38 0 0 1 88 44" fill="none" stroke="#8B5CF6" stroke-width="8" stroke-linecap="round"/>'
        '<g class="gauge-needle">'
        '<line x1="50" y1="44" x2="50" y2="14" stroke="#FFFFFF" stroke-width="3" stroke-linecap="round"/>'
        '</g>'
        '<circle cx="50" cy="44" r="5" fill="#FFFFFF"/>'
        '</svg></div>'
        '<div class="grader-wave">'
        '<svg viewBox="0 0 120 26" width="100%" height="26">'
        '<polyline class="wave-line" points="0,14 20,14 28,4 38,22 48,8 58,18 68,14 90,14 98,5 108,21 120,14" '
        'fill="none" stroke="#A78BFA" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>'
        '</svg></div>'
        '<div class="grader-dots">'
        '<span class="g-dot"></span><span class="g-dot"></span>'
        '<span class="g-dot"></span><span class="g-dot"></span>'
        '</div></div>'
        '<div class="scanner-box">'
        '<div class="scanner-doc-slot">'
        '<div class="doc-laser"></div>'
        '<div class="doc-line title"></div>'
        '<div class="doc-line sub"></div>'
        '<div class="doc-line med"></div>'
        '<div class="doc-line short hi"></div>'
        '<div class="doc-line med"></div>'
        '<div class="doc-line short"></div>'
        '<div class="doc-line med hi"></div>'
        '<div class="doc-line short"></div>'
        '</div>'
        '<div class="scanner-screen">'
        f'<div class="scanner-status">⏳ {html.escape(status_text)}</div>'
        '<div class="scanner-sub">Parsing PDF/DOCX • Matching Skills • Calculating Fit Scores</div>'
        '</div></div></div>'
    )
    st.markdown(anim_html, unsafe_allow_html=True)


def render_leaderboard_table(df):
    # Table Header
    h = st.columns([0.55, 1.55, 1.15, 1.15, 1.35, 1.8, 1.6, 0.55])
    headers = ["Rank", "Candidate", "Phone", "Match Tier", "Fit Score", "Matched Skills", "Missing Skills", "Del"]
    for col, label in zip(h, headers):
        col.markdown(
            f'<div style="font-size:11.5px; font-weight:800; text-transform:uppercase; '
            f'letter-spacing:0.6px; color:#4A455E; padding:8px 4px;">{label}</div>',
            unsafe_allow_html=True
        )
    st.markdown('<hr style="margin:2px 0 8px 0;">', unsafe_allow_html=True)

    # Candidate Rows with Delete Icon
    for idx, r in df.iterrows():
        rank = int(r["Rank"])
        cand_name = str(r["Name"])
        cand_phone = str(r["Phone"])
        rank_cls = "rank-badge rank-top" if rank <= 3 else "rank-badge"
        score = float(r["Skill Match Score"])
        bar_color = "#6D28D9" if score >= STRONG_THRESHOLD else ("#F59E0B" if score >= MODERATE_THRESHOLD else "#EF4444")

        matched_list = split_skill_values(r["Matched Skills"])
        missing_list = split_skill_values(r["Missing Skills"])

        matched_html = (
            skill_pills(matched_list[:3])
            + (f'<span class="skill-pill">+{len(matched_list)-3}</span>' if len(matched_list) > 3 else "")
            if matched_list else '<span style="color:#94A3B8;">None</span>'
        )
        missing_html = (
            skill_pills(missing_list[:2], missing=True)
            + (f'<span class="missing-pill">+{len(missing_list)-2}</span>' if len(missing_list) > 2 else "")
            if missing_list else '<span style="color:#065F46; font-weight:700;">All Matched</span>'
        )

        c = st.columns([0.55, 1.55, 1.15, 1.15, 1.35, 1.8, 1.6, 0.55], vertical_alignment="center")
        c[0].markdown(f'<span class="{rank_cls}">{rank}</span>', unsafe_allow_html=True)
        c[1].markdown(f'<span style="font-weight:700; color:#181424;">{html.escape(cand_name)}</span>', unsafe_allow_html=True)
        c[2].markdown(f'<span style="color:#4A455E; font-size:13px;">{html.escape(cand_phone)}</span>', unsafe_allow_html=True)
        c[3].markdown(category_badge(str(r["Category"])), unsafe_allow_html=True)
        c[4].markdown(
            f'<div class="score-bar-wrap" style="min-width:100px;">'
            f'<div class="score-bar-bg"><div class="score-bar-fill" style="width:{score}%; background:{bar_color};"></div></div>'
            f'<span style="font-weight:800; color:#181424; font-size:13px;">{score:.1f}%</span></div>',
            unsafe_allow_html=True
        )
        c[5].markdown(matched_html, unsafe_allow_html=True)
        c[6].markdown(missing_html, unsafe_allow_html=True)
        with c[7]:
            st.markdown('<div class="lb-row-del">', unsafe_allow_html=True)
            if st.button("🗑️", key=f"del_cand_{rank}_{idx}_{cand_name}", help=f"Remove {cand_name}"):
                removed_files = delete_candidate_from_leaderboard(cand_name, cand_phone)
                st.session_state["lb_toast_msg"] = f"Removed {cand_name}" + (
                    f" ({', '.join(removed_files)})" if removed_files else ""
                )
                st.rerun()
            st.markdown('</div>', unsafe_allow_html=True)

        st.markdown('<hr style="margin:6px 0; border-color:#F1EEF9;">', unsafe_allow_html=True)


# ============================================================
# INCREMENTAL SCREENING & DATA HELPERS
# ============================================================

def compute_jd_hash(jd_text: str) -> str:
    return hashlib.sha256(jd_text.strip().encode("utf-8")).hexdigest()


def load_manifest():
    if MANIFEST_FILE.exists():
        try:
            return json.loads(MANIFEST_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {"jd_hash": "", "files": []}


def save_manifest(jd_hash: str, files: list):
    MANIFEST_FILE.write_text(
        json.dumps({"jd_hash": jd_hash, "files": sorted(set(files))}, indent=2),
        encoding="utf-8"
    )


def prepare_incremental_screening(jd_text: str):
    """
    Moves already-screened resumes to STAGING_FOLDER temporarily so the backend
    engine processes ONLY newly uploaded resumes.
    """
    all_resumes = sorted([f.name for f in RESUME_FOLDER.glob("*") if f.is_file()])
    if not all_resumes:
        return "empty", [], None

    current_jd_hash = compute_jd_hash(jd_text)
    manifest = load_manifest()

    if manifest.get("jd_hash") != current_jd_hash or not CSV_FILE.exists():
        return "full", all_resumes, None

    already_screened = set(manifest.get("files", []))
    new_files = [f for f in all_resumes if f not in already_screened]

    if not new_files:
        return "nothing_new", [], None

    prev_df = pd.read_csv(CSV_FILE)
    prev_df.columns = prev_df.columns.astype(str).str.strip()

    if STAGING_FOLDER.exists():
        shutil.rmtree(STAGING_FOLDER)
    STAGING_FOLDER.mkdir(parents=True, exist_ok=True)

    for fname in all_resumes:
        if fname in already_screened:
            shutil.move(str(RESUME_FOLDER / fname), str(STAGING_FOLDER / fname))

    return "incremental", new_files, prev_df


def finalize_incremental_screening(jd_text: str):
    """
    Restores staged resumes back into RESUME_FOLDER, merges old + new CSV rows,
    re-ranks everyone by Skill Match Score, and updates screened_manifest.json.
    """
    if STAGING_FOLDER.exists():
        for fp in list(STAGING_FOLDER.glob("*")):
            if fp.is_file():
                dest = RESUME_FOLDER / fp.name
                if not dest.exists():
                    shutil.move(str(fp), str(dest))
                else:
                    fp.unlink()
        shutil.rmtree(STAGING_FOLDER, ignore_errors=True)

    prev_csv_backup = st.session_state.pop("prev_csv_backup", None)
    if prev_csv_backup is not None and CSV_FILE.exists():
        try:
            new_df = pd.read_csv(CSV_FILE)
            new_df.columns = new_df.columns.astype(str).str.strip()
            merged = pd.concat([prev_csv_backup, new_df], ignore_index=True)

            if "Name" in merged.columns and "Phone" in merged.columns:
                merged = merged.drop_duplicates(subset=["Name", "Phone"], keep="last")
            elif "Name" in merged.columns:
                merged = merged.drop_duplicates(subset=["Name"], keep="last")

            merged["Skill Match Score"] = pd.to_numeric(
                merged["Skill Match Score"], errors="coerce"
            ).fillna(0).clip(0, 100)
            merged = merged.sort_values("Skill Match Score", ascending=False).reset_index(drop=True)
            merged.to_csv(CSV_FILE, index=False)
        except Exception:
            pass

    all_resumes = sorted([f.name for f in RESUME_FOLDER.glob("*") if f.is_file()])
    save_manifest(compute_jd_hash(jd_text), all_resumes)


def categorize_score(score):
    if score >= STRONG_THRESHOLD:
        return "Strong Match"
    if score >= MODERATE_THRESHOLD:
        return "Moderate Match"
    return "Low Match"


def load_results():
    if not CSV_FILE.exists():
        return None, "No screening report found."
    try:
        data = pd.read_csv(CSV_FILE)
        data.columns = data.columns.astype(str).str.strip()
        required = ["Name", "Phone", "Matched Skills", "Missing Skills", "Skill Match Score"]
        missing = [c for c in required if c not in data.columns]
        if missing:
            return None, "Missing CSV columns: " + ", ".join(missing)
        data = data.drop(columns=["Email"], errors="ignore")
        data["Skill Match Score"] = pd.to_numeric(data["Skill Match Score"], errors="coerce").fillna(0).clip(0, 100)
        data["Category"] = data["Skill Match Score"].apply(categorize_score)
        data = data.sort_values("Skill Match Score", ascending=False).reset_index(drop=True)
        data.insert(0, "Rank", range(1, len(data) + 1))
        return data, None
    except Exception as e:
        return None, str(e)


def delete_candidate_from_leaderboard(cand_name: str, cand_phone: str = ""):
    """Deletes a candidate row from screening_results.csv, removes matching resume file(s), and updates manifest."""
    removed_files = []

    # 1. Remove row from CSV
    if CSV_FILE.exists():
        cur_df = pd.read_csv(CSV_FILE)
        cur_df.columns = cur_df.columns.astype(str).str.strip()

        if "Phone" in cur_df.columns and str(cand_phone).strip() not in {"", "nan", "None"}:
            mask = ~(
                (cur_df["Name"].astype(str).str.strip() == str(cand_name).strip())
                & (cur_df["Phone"].astype(str).str.strip() == str(cand_phone).strip())
            )
        else:
            mask = cur_df["Name"].astype(str).str.strip() != str(cand_name).strip()

        cur_df = cur_df[mask].reset_index(drop=True)
        cur_df.to_csv(CSV_FILE, index=False)

    # 2. Remove matching resume file from resumes/
    stop_words = {"resume", "cv", "sample", "final", "updated", "new", "pdf", "docx", "doc", "txt"}

    def clean_tokens(text):
        parts = re.split(r"[^a-z0-9]+", str(text).lower())
        return {p for p in parts if p and p not in stop_words and len(p) > 1}

    name_tokens = clean_tokens(cand_name)
    for fp in list(RESUME_FOLDER.glob("*")):
        if not fp.is_file():
            continue
        f_tokens = clean_tokens(fp.stem)
        if name_tokens and f_tokens and (
            name_tokens.issubset(f_tokens)
            or f_tokens.issubset(name_tokens)
            or len(name_tokens.intersection(f_tokens)) >= 2
        ):
            fp.unlink()
            removed_files.append(fp.name)

    # 3. Update screened_manifest.json
    if removed_files:
        manifest = load_manifest()
        remaining = [f for f in manifest.get("files", []) if f not in set(removed_files)]
        save_manifest(manifest.get("jd_hash", ""), remaining)

    return removed_files


def split_skill_values(value):
    if pd.isna(value):
        return []
    raw = str(value).strip()
    if not raw or raw.lower() in {"none", "nan", "n/a", "[]"}:
        return []
    raw = raw.strip("[](){}")
    skills = re.split(r"[,;\n|]+", raw)
    return list(dict.fromkeys(
        skill.strip().strip("'\" ")
        for skill in skills
        if skill.strip().lower() not in {"", "none", "nan", "n/a"}
    ))


def resource_links_for_skill(skill):
    catalog = {
        "python": {"course_title": "Python for Everybody / CS50P", "provider": "Harvard / Coursera", "level": "Beginner to Intermediate", "docs": "https://docs.python.org/3/tutorial/", "course": "https://www.coursera.org/specializations/python", "video": "https://www.youtube.com/watch?v=_uQrJ0TkZlc", "practice": "https://www.hackerrank.com/domains/python"},
        "sql": {"course_title": "Databases and SQL for Data Science", "provider": "IBM (Coursera)", "level": "Beginner to Intermediate", "docs": "https://www.w3schools.com/sql/", "course": "https://www.coursera.org/learn/sql-data-science", "video": "https://www.youtube.com/watch?v=HXV3zeQKqGY", "practice": "https://sqlbolt.com/"},
        "flask": {"course_title": "REST APIs & Web Development with Flask", "provider": "Pallets / Coursera", "level": "Intermediate", "docs": "https://flask.palletsprojects.com/en/stable/tutorial/", "course": "https://www.coursera.org/search?query=python+flask", "video": "https://www.youtube.com/watch?v=Z1RJmh_OqeA", "practice": "https://blog.miguelgrinberg.com/post/the-flask-mega-tutorial-part-i-hello-world"},
        "fastapi": {"course_title": "Modern Python APIs with FastAPI", "provider": "Tiangolo Docs", "level": "Intermediate", "docs": "https://fastapi.tiangolo.com/tutorial/", "course": "https://www.coursera.org/search?query=fastapi", "video": "https://www.youtube.com/watch?v=0sOvCWFmrtA", "practice": "https://fastapi.tiangolo.com/tutorial/first-steps/"},
        "git": {"course_title": "Version Control with Git", "provider": "Atlassian / Coursera", "level": "Beginner", "docs": "https://git-scm.com/doc", "course": "https://www.coursera.org/learn/version-control-with-git", "video": "https://www.youtube.com/watch?v=RGOj5yH7evk", "practice": "https://learngitbranching.js.org/"},
        "database management": {"course_title": "Database Management Essentials", "provider": "University of Colorado", "level": "Beginner to Intermediate", "docs": "https://www.postgresql.org/docs/current/tutorial.html", "course": "https://www.coursera.org/learn/database-management", "video": "https://www.youtube.com/watch?v=HXV3zeQKqGY", "practice": "https://sqlbolt.com/"},
        "rest apis": {"course_title": "APIs and Microservices Architecture", "provider": "Postman Academy", "level": "Intermediate", "docs": "https://restfulapi.net/", "course": "https://academy.postman.com/", "video": "https://www.youtube.com/watch?v=-MTSQjw5DrM", "practice": "https://httpbin.org/"},
        "docker": {"course_title": "Docker & Containers for Developers", "provider": "Docker / IBM", "level": "Intermediate", "docs": "https://docs.docker.com/get-started/", "course": "https://www.coursera.org/learn/ibm-containers-docker-kubernetes-openshift", "video": "https://www.youtube.com/watch?v=fqMOX6JJhGo", "practice": "https://labs.play-with-docker.com/"},
        "machine learning": {"course_title": "Machine Learning Specialization", "provider": "DeepLearning.AI", "level": "Intermediate", "docs": "https://developers.google.com/machine-learning/crash-course", "course": "https://www.coursera.org/specializations/machine-learning-introduction", "video": "https://www.youtube.com/watch?v=Gv9_4yMHFhI", "practice": "https://www.kaggle.com/learn/intro-to-machine-learning"},
    }
    key = skill.strip().lower()
    if key in catalog:
        return catalog[key]
    return {
        "course_title": f"Complete {skill.title()} Bootcamp & Certification Track",
        "provider": "Coursera / freeCodeCamp",
        "level": "All Levels",
        "docs": "https://www.google.com/search?q=" + quote_plus(f"{skill} official documentation tutorial"),
        "course": "https://www.coursera.org/search?query=" + quote_plus(skill),
        "video": "https://www.youtube.com/results?search_query=" + quote_plus(f"{skill} full course tutorial"),
        "practice": "https://www.freecodecamp.org/news/search/?query=" + quote_plus(skill)
    }


def recommend_jobs_for_skills(matched_skills, location="India", experience_level="Entry Level / Fresher"):
    role_catalog = [
        {"title": "Python Backend Developer", "domain": "Software Engineering", "core_skills": {"python", "django", "flask", "fastapi", "sql", "postgresql", "mysql", "rest api", "rest apis", "git", "docker", "database management"}, "summary": "Build scalable server-side APIs, microservices, and database integrations."},
        {"title": "AI / Machine Learning Engineer", "domain": "Artificial Intelligence", "core_skills": {"python", "machine learning", "deep learning", "nlp", "pandas", "numpy", "scikit-learn", "tensorflow", "pytorch", "sql"}, "summary": "Develop predictive models, NLP pipelines, and intelligent web apps."},
        {"title": "Data Analyst / BI Analyst", "domain": "Data & Analytics", "core_skills": {"sql", "python", "pandas", "numpy", "excel", "power bi", "tableau", "data analysis", "statistics", "mysql", "database management"}, "summary": "Transform raw datasets into actionable business dashboards and insights."},
        {"title": "Full-Stack Web Developer", "domain": "Web Development", "core_skills": {"javascript", "typescript", "react", "node.js", "html", "css", "python", "sql", "mongodb", "git", "rest api", "rest apis"}, "summary": "Design and ship end-to-end applications across frontend and backend."},
        {"title": "Cloud & DevOps Engineer", "domain": "Cloud Infrastructure", "core_skills": {"linux", "docker", "kubernetes", "aws", "git", "github", "python", "ci/cd", "bash"}, "summary": "Automate deployments and maintain resilient cloud infrastructure."},
    ]
    candidate_set = {s.strip().lower() for s in matched_skills}
    recs = []
    for role in role_catalog:
        overlap = sorted(candidate_set.intersection(role["core_skills"]))
        missing = sorted(role["core_skills"] - candidate_set)
        fit_score = round((len(overlap) / len(role["core_skills"])) * 100, 1) if role["core_skills"] else 0.0
        q_enc = quote_plus(f"{role['title']} {experience_level}".strip())
        loc_enc = quote_plus(location)
        recs.append({
            "title": role["title"], "domain": role["domain"], "summary": role["summary"],
            "fit_score": fit_score, "matched": [s.title() for s in overlap], "missing": [s.title() for s in missing[:5]],
            "linkedin": f"https://www.linkedin.com/jobs/search/?keywords={q_enc}&location={loc_enc}",
            "naukri": f"https://www.naukri.com/{role['title'].lower().replace(' ', '-').replace('/', '-')}-jobs",
            "indeed": f"https://in.indeed.com/jobs?q={q_enc}&l={loc_enc}"
        })
    recs.sort(key=lambda r: r["fit_score"], reverse=True)
    return recs


def export_to_excel(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Screening Results")
        ws = writer.sheets["Screening Results"]
        header_fill = PatternFill(start_color="6D28D9", end_color="6D28D9", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=11)
        for col_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            max_len = max(len(str(col_name)), *(len(str(val)) for val in df[col_name].fillna("")))
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 5, 48)
    output.seek(0)
    return output


def start_screening_background():
    """
    Cross-platform background launcher:
    - On Windows (local VS Code): executes run_screening.bat
    - On Linux / Streamlit Community Cloud: runs python/batch_screening.py directly
    """
    log_handle = open(LOG_FILE, "w", encoding="utf-8")
    if os.name == "nt" and BATCH_FILE.exists():
        proc = subprocess.Popen(
            [str(BATCH_FILE)],
            cwd=str(BASE_DIR),
            stdout=log_handle,
            stderr=subprocess.STDOUT,
            shell=True
        )
        return proc, log_handle, None

    batch_script = BASE_DIR / "python" / "batch_screening.py"
    if batch_script.exists():
        proc = subprocess.Popen(
            [sys.executable, str(batch_script)],
            cwd=str(BASE_DIR),
            stdout=log_handle,
            stderr=subprocess.STDOUT
        )
        return proc, log_handle, None

    log_handle.close()
    return None, None, "Could not find python/batch_screening.py."


def get_screening_status():
    proc = st.session_state.get("screening_proc")
    if proc is None:
        return "idle"
    code = proc.poll()
    if code is None:
        return "running"

    log_handle = st.session_state.pop("screening_log_handle", None)
    if log_handle and not log_handle.closed:
        log_handle.close()

    pending_jd = st.session_state.pop("pending_jd_text", "")
    if pending_jd:
        finalize_incremental_screening(pending_jd)

    st.session_state["screening_proc"] = None
    st.session_state["screening_done_popup"] = True
    st.session_state["screening_exit_code"] = code
    return "done" if code == 0 else "error"


# ============================================================
# STICKY TOP NAVIGATION BAR (WHITE & VIOLET)
# ============================================================

if "active_page" not in st.session_state:
    st.session_state.active_page = "Home"

screening_state = get_screening_status()
df, load_error = load_results()

with st.container():
    st.markdown('<span class="sticky-nav-anchor"></span>', unsafe_allow_html=True)
    nav_cols = st.columns([2.1, 0.85, 1.2, 1.35, 1.05, 0.8, 0.95, 1.25])
    with nav_cols[0]:
        st.markdown(
            '<div class="nav-brand"><div class="nav-logo">✨</div><div class="nav-name">A4Lens</div></div>',
            unsafe_allow_html=True
        )

    nav_buttons = [
        (1, "Home", "Home"),
        (2, "Overview", "Leaderboard"),
        (3, "Screening", "Run Screening"),
        (4, "Candidates", "Skill Gaps"),
        (5, "Jobs", "Jobs"),
        (6, "Reports", "Exports"),
    ]
    for col_i, page_key, label in nav_buttons:
        with nav_cols[col_i]:
            b_type = "primary" if st.session_state.active_page == page_key else "secondary"
            if st.button(label, key=f"topnav_{page_key}", type=b_type, use_container_width=True):
                st.session_state.active_page = page_key
                st.rerun()

    with nav_cols[7]:
        if st.button("Get Started", key="topnav_cta", type="primary", use_container_width=True):
            st.session_state.active_page = "Screening"
            st.rerun()


# ============================================================
# GLOBAL BACKGROUND SCREENING WATCHER & POP-UP NOTIFICATION
# ============================================================

@st.dialog("🎉 Screening Complete!")
def show_screening_complete_dialog(exit_code: int):
    if exit_code == 0:
        st.success("Your resume screening process has finished and the Leaderboard has been updated.")
        col_a, col_b = st.columns(2)
        with col_a:
            if st.button("View Leaderboard", key="dlg_view_lb", type="primary", use_container_width=True):
                st.session_state.active_page = "Overview"
                st.rerun()
        with col_b:
            if st.button("Close", key="dlg_close", type="secondary", use_container_width=True):
                st.rerun()
    else:
        st.warning("Background screening ended with an error. Check the execution logs on the Run Screening page.")
        if st.button("Go to Run Screening", key="dlg_go_screen", type="primary", use_container_width=True):
            st.session_state.active_page = "Screening"
            st.rerun()


@st.fragment(run_every=3)
def watch_background_screening():
    if st.session_state.get("screening_proc") is not None:
        status = get_screening_status()
        if status in ("done", "error"):
            st.rerun()


watch_background_screening()

if st.session_state.pop("screening_done_popup", False):
    exit_code = st.session_state.pop("screening_exit_code", 0)
    if exit_code == 0:
        st.toast("Run screening process completed! Leaderboard updated.", icon="✅")
    else:
        st.toast("Screening ended with an error. Check logs.", icon="⚠️")
    show_screening_complete_dialog(exit_code)


# ============================================================
# PAGE 0: LONG SCROLL-DOWN LANDING HOME PAGE
# ============================================================

if st.session_state.active_page == "Home":
    preview_score = int(round(df["Skill Match Score"].max())) if (df is not None and not df.empty) else 92
    preview_count = len(df) if (df is not None and not df.empty) else len([f for f in RESUME_FOLDER.glob("*") if f.is_file()])
    strong_count = int((df["Category"] == "Strong Match").sum()) if (df is not None and not df.empty) else 0
    avg_score = round(df["Skill Match Score"].mean(), 1) if (df is not None and not df.empty) else 0.0
    top_name = str(df.iloc[0]["Name"]) if (df is not None and not df.empty) else "Ready to Screen"

    # ---- SECTION 1: HERO WITH VIOLET MESH/WAVE BACKGROUND IMAGE ----
    with st.container():
        st.markdown('<span class="hero-bg-anchor"></span>', unsafe_allow_html=True)
        left_hero, right_hero = st.columns([1.15, 1], gap="large")

        with left_hero:
            st.markdown(
                '<div style="padding-top:6px;">'
                '<div class="hero-kicker">AI Resume Checker &amp; Intelligence</div>'
                '<div class="hero-title">Is your resume good enough?</div>'
                '<div class="hero-sub">'
                'A fast, AI-powered resume screening platform that parses PDF/DOCX/TXT files, scores candidates against your '
                'job description, detects missing skill gaps, and recommends curated courses and real-time job roles.'
                '</div></div>',
                unsafe_allow_html=True
            )

            home_uploads = st.file_uploader(
                "Drop resumes here or choose files (PDF, DOCX, TXT)",
                type=["pdf", "docx", "doc", "txt"],
                accept_multiple_files=True,
                key="home_uploader"
            )
            if home_uploads:
                saved_names = []
                for f in home_uploads:
                    (RESUME_FOLDER / f.name).write_bytes(f.getbuffer())
                    saved_names.append(f.name)
                st.session_state["resume_flash_msg"] = (
                    f"Uploaded {len(saved_names)} resume(s): {', '.join(saved_names)}. "
                    "Click 'Run Screening Now' below to analyze!"
                )
                st.session_state["resume_toast_msg"] = f"Saved {len(saved_names)} resume(s)! Ready to screen."
                st.session_state.active_page = "Screening"
                st.rerun()

            if st.button("View Leaderboard", key="home_lb_btn", type="primary", use_container_width=True):
                st.session_state.active_page = "Overview"
                st.rerun()

            st.markdown(
                '<div class="privacy-note">🔒 Your resumes stay local on your machine and are never shared with third parties.</div>',
                unsafe_allow_html=True
            )

        with right_hero:
            st.markdown(
                f'<div class="preview-card">'
                f'<div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:14px;">'
                f'<span style="font-weight:800; font-size:15px; color:#181424;">Live Resume Score Preview</span>'
                f'<span class="badge badge-strong">ATS Ready</span></div>'
                f'<div class="score-ring" style="--pct:{preview_score}%;">'
                f'<div class="score-ring-inner"><div class="score-num">{preview_score}/100</div>'
                f'<div class="score-sub">Top Match</div></div></div>'
                f'<div style="text-align:center; font-size:13px; color:#4A455E; margin-bottom:16px;">'
                f'Top Candidate: <strong style="color:#181424;">{html.escape(top_name)}</strong></div>'
                f'<div class="check-row"><span>Resumes Indexed</span><span class="check-ok">{preview_count} total</span></div>'
                f'<div class="check-row"><span>Strong Matches (≥ {STRONG_THRESHOLD}%)</span><span class="check-ok">{strong_count} found</span></div>'
                f'<div class="check-row"><span>Average Fit Score</span><span class="check-ok">{avg_score}%</span></div>'
                f'<div class="check-row"><span>Skill Gap &amp; Course Engine</span><span class="check-ok">✓ Active</span></div>'
                f'</div>',
                unsafe_allow_html=True
            )

    # ---- SECTION 2: TWO-TIER SYSTEM WITH ANIMATED RESUME GRADER ----
    st.markdown('<div class="scroll-section">', unsafe_allow_html=True)
    anim_col, tier_col = st.columns([1.05, 1], gap="large")
    with anim_col:
        render_screening_animation("Two-Tier AI Resume Grader")
    with tier_col:
        st.markdown(
            '<div style="padding-top:8px;">'
            '<h2 style="font-size:32px; font-weight:800; margin-bottom:14px; color:#181424;">'
            'A4Lens forms its ATS score with a two-tier system</h2>'
            '<div class="tier-num">1</div>'
            '<div class="tier-title">Automated Skill &amp; Keyword Parsing</div>'
            '<div class="tier-text">Extracts candidate names, phone numbers, and technical skills from PDF, DOCX, and TXT resumes—comparing every item directly against your target job description.</div>'
            '<div class="tier-num">2</div>'
            '<div class="tier-title">Incremental Screening &amp; Match Tiering</div>'
            f'<div class="tier-text">Scans only newly uploaded resumes (when the JD is unchanged), classifies candidates into Strong (≥ {STRONG_THRESHOLD}%), Moderate ({MODERATE_THRESHOLD}–{STRONG_THRESHOLD-1}%), and Low tiers, and notifies you automatically when done.</div>'
            '</div>',
            unsafe_allow_html=True
        )
    st.markdown('</div>', unsafe_allow_html=True)

    # ---- SECTION 3: DEEP VIOLET FEATURE SHOWCASE BAND ----
    st.markdown(
        '<div class="feature-band">'
        '<div class="feature-band-title">The AI-powered Resume Checker goes beyond typos and punctuation</div>'
        '<div class="feature-band-sub">Built to help students, recruiters, and hiring teams move from raw resumes to ranked shortlists and upskilling roadmaps in seconds.</div>'
        '<div class="feature-grid">'
        '<div class="feature-card"><div class="feature-icon">📄</div>'
        '<div class="feature-card-title">ATS Essentials</div>'
        '<div class="feature-list">✓ PDF, DOCX &amp; TXT parsing<br>✓ Automatic contact extraction<br>✓ Background non-blocking engine</div></div>'
        '<div class="feature-card"><div class="feature-icon">🎯</div>'
        '<div class="feature-card-title">Job Description Match</div>'
        '<div class="feature-list">✓ Incremental new-resume scanning<br>✓ Missing skill gap detection<br>✓ Strong / Moderate / Low tiers</div></div>'
        '<div class="feature-card"><div class="feature-icon">🚀</div>'
        '<div class="feature-card-title">Career Acceleration</div>'
        '<div class="feature-list">✓ Curated course, doc &amp; lab links<br>✓ Live LinkedIn / Naukri / Indeed jobs<br>✓ Styled Excel &amp; CSV exports</div></div>'
        '</div></div>',
        unsafe_allow_html=True
    )

    # ---- SECTION 4: ATS UNDERSTANDING CHECK ----
    st.markdown('<div class="scroll-section">', unsafe_allow_html=True)
    ats_left, ats_right = st.columns([1.05, 1], gap="large")
    with ats_left:
        st.markdown(
            '<div class="ats-stack">'
            '<div class="ats-sheet">'
            '<div style="font-weight:800; color:#181424; font-size:15px;">Structured Candidate Extraction</div>'
            '<div style="font-size:12.5px; color:#76708C; margin:4px 0 10px 0;">Automatically parsed from uploaded files</div>'
            '<div class="doc-line title"></div><div class="doc-line sub"></div>'
            '<div class="doc-line med"></div><div class="doc-line short hi"></div>'
            '</div>'
            '<div>'
            '<span class="ats-chip">✓ Contact Information</span>'
            '<span class="ats-chip">✓ Python &amp; SQL</span>'
            '<span class="ats-chip">✓ REST APIs &amp; Flask</span>'
            '<span class="ats-chip">✓ Skill Gap Detection</span>'
            '</div></div>',
            unsafe_allow_html=True
        )
    with ats_right:
        st.markdown(
            '<div style="padding-top:14px;">'
            '<h2 style="font-size:32px; font-weight:800; margin-bottom:12px; color:#181424;">Get an ATS understanding check</h2>'
            '<div class="tier-text">'
            'Modern applicant tracking systems filter resumes by readable structure and exact skill relevance. '
            'A4Lens mirrors that workflow locally so you can inspect every matched keyword, missing requirement, '
            'and fit score before applying or shortlisting.'
            '</div>'
            '<div class="check-row"><span>Format Support</span><span class="check-ok">PDF • DOCX • DOC • TXT</span></div>'
            '<div class="check-row"><span>Bulk Resume Management</span><span class="check-ok">Upload, Select &amp; Delete</span></div>'
            '<div class="check-row"><span>Report Exports</span><span class="check-ok">Styled .xlsx &amp; .csv</span></div>'
            '</div>',
            unsafe_allow_html=True
        )
    st.markdown('</div>', unsafe_allow_html=True)

    # ---- SECTION 5: TAILOR TO JOB DESCRIPTION ----
    st.markdown('<div class="scroll-section">', unsafe_allow_html=True)
    hm_left, hm_right = st.columns([1, 1.05], gap="large")
    with hm_left:
        st.markdown(
            '<div style="padding-top:14px;">'
            '<h2 style="font-size:32px; font-weight:800; margin-bottom:12px; color:#181424;">Tailor every resume to the job description</h2>'
            '<div class="tier-text">'
            'Edit your target role requirements right inside the Screening Engine, run screening in the background while '
            'browsing other tabs, and get a live pop-up alert the moment your Leaderboard is ready.'
            '</div></div>',
            unsafe_allow_html=True
        )
        b_hm1, b_hm2 = st.columns(2)
        with b_hm1:
            if st.button("Explore Skill Gaps", key="home_sg_btn", type="primary", use_container_width=True):
                st.session_state.active_page = "Candidates"
                st.rerun()
        with b_hm2:
            if st.button("Browse Job Matches", key="home_jobs_btn", type="secondary", use_container_width=True):
                st.session_state.active_page = "Jobs"
                st.rerun()

    with hm_right:
        st.markdown(
            '<div class="rq-card" style="padding:24px;">'
            '<div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px;">'
            '<span style="font-weight:800; color:#181424;">Sample Role Fit Breakdown</span>'
            '<span class="badge badge-strong">Target: Python Dev</span></div>'
            '<div style="font-size:12.5px; color:#4A455E; margin-bottom:6px; font-weight:700;">Matched Core Skills</div>'
            f'<div style="margin-bottom:14px;">{skill_pills(["Python", "SQL", "Flask", "REST APIs", "Git"])}</div>'
            '<div style="font-size:12.5px; color:#4A455E; margin-bottom:6px; font-weight:700;">Recommended Next Skills</div>'
            f'<div style="margin-bottom:14px;">{skill_pills(["Docker", "FastAPI", "PostgreSQL"], missing=True)}</div>'
            '<div style="font-size:12.5px; font-weight:700; color:#4A455E; margin-bottom:6px;">Criteria Completeness</div>'
            '<div class="score-bar-bg" style="height:10px;"><div class="score-bar-fill" style="width:78%; background:linear-gradient(90deg,#6D28D9,#8B5CF6);"></div></div>'
            '</div>',
            unsafe_allow_html=True
        )
    st.markdown('</div>', unsafe_allow_html=True)

    # ---- SECTION 6: HOW THE PROJECT WORKS ----
    st.markdown('<div class="scroll-section">', unsafe_allow_html=True)
    st.markdown(
        '<h2 style="text-align:center; font-size:32px; font-weight:800; color:#181424; margin-bottom:6px;">'
        'Inside the A4Lens Intelligence Pipeline</h2>'
        '<p style="text-align:center; color:#4A455E; font-size:15px; margin-bottom:14px;">'
        'Three streamlined stages turn unstructured resumes into hire-ready rankings and career paths.</p>',
        unsafe_allow_html=True
    )
    st.markdown(
        '<div class="insight-grid">'
        '<div class="insight-card"><div class="insight-tag">Stage 01 • Ingestion</div>'
        '<div class="insight-title">Multi-Format Resume Parsing</div>'
        '<div class="insight-text">Upload individual or batch PDF, DOCX, DOC, and TXT resumes. Remove selected files or wipe the folder anytime with one click.</div></div>'
        '<div class="insight-card"><div class="insight-tag">Stage 02 • Analysis</div>'
        '<div class="insight-title">Incremental Background Engine</div>'
        '<div class="insight-text">Automatically skips already-screened resumes unless the JD changes, runs in the background, and alerts you with a pop-up once complete.</div></div>'
        '<div class="insight-card"><div class="insight-tag">Stage 03 • Action</div>'
        '<div class="insight-title">Courses, Jobs &amp; Excel Reports</div>'
        '<div class="insight-text">Maps missing skills to curated courses, docs, videos, and practice labs—plus LinkedIn, Naukri, and Indeed links and styled Excel exports.</div></div>'
        '</div>',
        unsafe_allow_html=True
    )
    st.markdown('</div>', unsafe_allow_html=True)

    # ---- SECTION 7: HIGHLIGHTS / TESTIMONIALS BAND ----
    st.markdown(
        '<div class="review-band">'
        '<h2 style="text-align:center; font-size:28px; font-weight:800; color:#181424; margin-bottom:6px;">'
        'Designed for students, developers &amp; hiring teams</h2>'
        '<div style="text-align:center; color:#6D28D9; font-weight:700; font-size:14px;">Fast • Local-First • Actionable</div>'
        '<div class="review-grid">'
        '<div class="review-card"><div class="review-stars">★★★★★</div>'
        '<div class="review-text">“Instantly spotted the exact skills missing from my resume and linked me directly to free SQL and Docker tutorials.”</div>'
        '<div class="review-author">Computer Science Student</div></div>'
        '<div class="review-card"><div class="review-stars">★★★★★</div>'
        '<div class="review-text">“Screening only new resumes in the background while browsing the leaderboard saved us a huge amount of review time.”</div>'
        '<div class="review-author">Project Team Lead</div></div>'
        '<div class="review-card"><div class="review-stars">★★★★★</div>'
        '<div class="review-text">“The styled Excel report and real-time LinkedIn/Naukri role links make it feel like a complete career assistant.”</div>'
        '<div class="review-author">Placement Coordinator</div></div>'
        '</div></div>',
        unsafe_allow_html=True
    )

    # ---- SECTION 8: FAQ ACCORDION ----
    st.markdown('<h2 style="font-size:28px; font-weight:800; color:#181424; margin:26px 0 14px 0;">Frequently Asked Questions</h2>', unsafe_allow_html=True)
    st.markdown(
        '<details class="faq-item"><summary>What file formats does A4Lens support?</summary>'
        '<p>You can upload single or multiple resumes in <strong>PDF, DOCX, DOC, and TXT</strong> formats directly from the Home page or the Run Screening page.</p></details>'
        '<details class="faq-item"><summary>Will it re-screen old resumes when I upload a new one?</summary>'
        '<p>No. As long as the Job Description hasn’t changed, A4Lens skips previously screened files using <code>output/screened_manifest.json</code>, scans only the new upload(s), merges the results, and automatically re-ranks the Leaderboard.</p></details>'
        '<details class="faq-item"><summary>Will screening stop if I switch to Leaderboard or another page?</summary>'
        '<p>No. Screening runs in a non-blocking background process via <code>subprocess.Popen</code>, and a global auto-watcher triggers a pop-up alert the moment it finishes—no matter which page you are browsing.</p></details>'
        '<details class="faq-item"><summary>How do I remove old resumes or reset the leaderboard?</summary>'
        '<p>Click the <strong>🗑️</strong> delete icon directly beside any candidate row on the <strong>Leaderboard</strong>, or open <strong>Run Screening</strong> → <strong>Manage / Remove Stored Resumes</strong> to delete multiple files at once.</p></details>',
        unsafe_allow_html=True
    )

    # ---- FOOTER ----
    st.markdown(
        '<div class="rq-footer">'
        '<div><strong style="color:#181424;">✨ A4Lens</strong> — AI Resume Intelligence Dashboard</div>'
        '<div>Built with Python &amp; Streamlit • Team A4 (Amod, Ankush, Akash, Amey)</div>'
        '</div>',
        unsafe_allow_html=True
    )


# ============================================================
# PAGE 1: LEADERBOARD / OVERVIEW
# ============================================================

elif st.session_state.active_page == "Overview":
    page_header(
        "Talent Pool Analytics",
        "Candidate Leaderboard",
        "Track candidate match scores, filter by match tier, and explore matched vs. missing technical skills."
    )

    lb_toast = st.session_state.pop("lb_toast_msg", None)
    if lb_toast:
        st.toast(lb_toast, icon="🗑️")

    if screening_state == "running":
        render_screening_animation("Background Screening Active...")
        mode_msg = st.session_state.get("screening_mode_msg")
        if mode_msg:
            callout_box(f"⏳ {mode_msg} You will get a pop-up automatically when done.", kind="info")

    if df is None or df.empty:
        empty_state("No screening results yet", "Go to 'Run Screening' in the top bar to upload resumes and start.")
    else:
        total = len(df)
        strong = int((df["Category"] == "Strong Match").sum())
        moderate = int((df["Category"] == "Moderate Match").sum())
        low = int((df["Category"] == "Low Match").sum())
        avg = round(df["Skill Match Score"].mean(), 1)
        peak = round(df["Skill Match Score"].max(), 1)

        kpi_row([
            ("Total Screened", f"{total}", "Active Talent Pool", ""),
            ("Strong Matches", f"{strong}", f"≥ {STRONG_THRESHOLD}% Match", ""),
            ("Average Fit Score", f"{avg}%", f"Peak: {peak}%", ""),
            ("Moderate Matches", f"{moderate}", f"{MODERATE_THRESHOLD}–{STRONG_THRESHOLD - 1}% Match", ""),
        ])

        s_pct = round((strong / total) * 100, 1)
        m_pct = round((moderate / total) * 100, 1)
        l_pct = round((low / total) * 100, 1)

        st.markdown(
            f'<div class="rq-card" style="padding:16px 22px; margin-bottom:20px;">'
            f'<div style="display:flex; justify-content:space-between; flex-wrap:wrap; gap:8px; margin-bottom:8px;">'
            f'<span style="font-weight:800; font-size:14.5px; color:#181424;">Match Distribution</span>'
            f'<span style="font-size:12.5px; color:#4A455E; font-weight:600;">'
            f'Strong: {strong} ({s_pct}%) &nbsp;•&nbsp; Moderate: {moderate} ({m_pct}%) &nbsp;•&nbsp; Low: {low} ({l_pct}%)</span></div>'
            f'<div style="display:flex; height:11px; border-radius:999px; overflow:hidden; background:#EDE9FE;">'
            f'<div style="width:{s_pct}%; background:#6D28D9;"></div>'
            f'<div style="width:{m_pct}%; background:#F59E0B;"></div>'
            f'<div style="width:{l_pct}%; background:#EF4444;"></div>'
            f'</div></div>',
            unsafe_allow_html=True
        )

        f1, f2 = st.columns([2, 1])
        with f1:
            q = st.text_input("Search candidate by name or skill", placeholder="e.g., Python, SQL, Ayush...")
        with f2:
            tier = st.selectbox("Filter by Match Tier", ["All", "Strong Match", "Moderate Match", "Low Match"])

        filtered = df.copy()
        if tier != "All":
            filtered = filtered[filtered["Category"] == tier]
        if q.strip():
            ql = q.strip().lower()
            filtered = filtered[
                filtered["Name"].astype(str).str.lower().str.contains(ql)
                | filtered["Matched Skills"].astype(str).str.lower().str.contains(ql)
            ]

        if filtered.empty:
            empty_state("No matching candidates", "Try clearing your search or changing the tier filter.")
        else:
            render_leaderboard_table(filtered)


# ============================================================
# PAGE 2: RUN SCREENING & MANAGE RESUMES
# ============================================================

elif st.session_state.active_page == "Screening":
    page_header(
        "Screening Engine",
        "Upload Resumes & Job Description",
        "Edit target role requirements, manage stored resumes, and run incremental background screening."
    )

    col_left, col_right = st.columns([1.15, 1], gap="large")

    with col_left:
        section_title("1. Target Job Description")
        existing_jd = ENGINE_JOB_FILE.read_text(encoding="utf-8") if ENGINE_JOB_FILE.exists() else (
            "JOB TITLE: Python Developer\n\n"
            "REQUIRED SKILLS:\n"
            "Python, SQL, Flask, REST APIs, Git, Database Management.\n\n"
            "EDUCATION:\n"
            "Bachelor's degree in Computer Science or a related field."
        )
        jd_text = st.text_area("Edit Job Description Requirements", value=existing_jd, height=230)
        if st.button("💾  Save Job Description", type="secondary"):
            ENGINE_JOB_FILE.write_text(jd_text, encoding="utf-8")
            callout_box(f"Saved job description to {ENGINE_JOB_FILE.name}", kind="success")

    with col_right:
        section_title("2. Upload Candidate Resumes")
        uploaded_files = st.file_uploader(
            "Drop PDF, DOCX, or TXT resumes here",
            type=["pdf", "docx", "doc", "txt"],
            accept_multiple_files=True
        )
        if uploaded_files:
            for file in uploaded_files:
                (RESUME_FOLDER / file.name).write_bytes(file.getbuffer())
            callout_box(f"Uploaded {len(uploaded_files)} resume(s) into {RESUME_FOLDER.name}/", kind="success")

        current_files = sorted([f.name for f in RESUME_FOLDER.glob("*") if f.is_file()])
        st.caption(
            f"Currently stored resumes ({len(current_files)}): "
            + (", ".join(current_files[:8]) if current_files else "None")
            + ("..." if len(current_files) > 8 else "")
        )

        if current_files:
            with st.expander("🗑️  Manage / Remove Stored Resumes"):
                to_remove = st.multiselect(
                    "Select specific resume(s) to delete",
                    options=current_files,
                    placeholder="Choose one or more resumes...",
                    key="resumes_to_remove"
                )
                clear_old_results = st.checkbox(
                    "Also clear previous screening report CSV & manifest when deleting all",
                    value=False,
                    key="clear_csv_on_delete_all"
                )
                rm_c1, rm_c2 = st.columns(2)
                with rm_c1:
                    st.markdown('<div class="btn-danger-zone">', unsafe_allow_html=True)
                    if st.button(f"Remove Selected ({len(to_remove)})", key="btn_rm_sel", use_container_width=True, disabled=not to_remove):
                        deleted_names = []
                        for fname in to_remove:
                            fp = RESUME_FOLDER / fname
                            if fp.exists():
                                fp.unlink()
                                deleted_names.append(fname)

                        # Remove deleted filenames from screened_manifest.json
                        manifest = load_manifest()
                        remaining_files = [f for f in manifest.get("files", []) if f not in set(deleted_names)]
                        save_manifest(manifest.get("jd_hash", ""), remaining_files)

                        # Remove matching candidate rows from screening_results.csv
                        csv_removed_count = 0
                        if CSV_FILE.exists() and deleted_names:
                            try:
                                cur_df = pd.read_csv(CSV_FILE)
                                cur_df.columns = cur_df.columns.astype(str).str.strip()
                                before_len = len(cur_df)

                                if "Filename" in cur_df.columns:
                                    del_set = {f.lower() for f in deleted_names}
                                    cur_df = cur_df[~cur_df["Filename"].astype(str).str.lower().isin(del_set)]
                                else:
                                    stop_words = {"resume", "cv", "sample", "final", "updated", "new", "pdf", "docx", "doc", "txt"}

                                    def clean_tokens(text):
                                        parts = re.split(r"[^a-z0-9]+", str(text).lower())
                                        return {p for p in parts if p and p not in stop_words and len(p) > 1}

                                    deleted_token_sets = [clean_tokens(Path(f).stem) for f in deleted_names]

                                    def matches_deleted(cand_name):
                                        name_tokens = clean_tokens(cand_name)
                                        if not name_tokens:
                                            return False
                                        for f_tokens in deleted_token_sets:
                                            if not f_tokens:
                                                continue
                                            if name_tokens.issubset(f_tokens) or f_tokens.issubset(name_tokens):
                                                return True
                                            if len(name_tokens.intersection(f_tokens)) >= 2:
                                                return True
                                        return False

                                    cur_df = cur_df[~cur_df["Name"].apply(matches_deleted)]

                                csv_removed_count = before_len - len(cur_df)
                                cur_df.to_csv(CSV_FILE, index=False)
                            except Exception as e:
                                st.session_state["resume_error_msg"] = f"Deleted file(s), but could not update Leaderboard CSV: {e}"

                        names_str = ", ".join(deleted_names)
                        msg = f"Deleted resume(s): {names_str} (Removed {csv_removed_count} row(s) from Leaderboard)"
                        st.session_state["resume_flash_msg"] = msg
                        st.session_state["resume_toast_msg"] = msg
                        st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)

                with rm_c2:
                    st.markdown('<div class="btn-danger-zone">', unsafe_allow_html=True)
                    if st.button(f"Remove All ({len(current_files)})", key="btn_rm_all", use_container_width=True):
                        deleted_names = []
                        for fp in list(RESUME_FOLDER.glob("*")):
                            if fp.is_file():
                                deleted_names.append(fp.name)
                                fp.unlink()

                        if clear_old_results:
                            if CSV_FILE.exists():
                                CSV_FILE.unlink()
                            if MANIFEST_FILE.exists():
                                MANIFEST_FILE.unlink()

                        preview = ", ".join(deleted_names[:5]) + ("..." if len(deleted_names) > 5 else "")
                        msg = f"Deleted all {len(deleted_names)} resume(s): {preview}"
                        st.session_state["resume_flash_msg"] = msg
                        st.session_state["resume_toast_msg"] = msg
                        st.rerun()
                    st.markdown('</div>', unsafe_allow_html=True)

        # Show toast popup, confirmation banner, and any CSV write error right after rerun
        toast_msg = st.session_state.pop("resume_toast_msg", None)
        if toast_msg:
            st.toast(toast_msg, icon="🗑️")

        flash = st.session_state.pop("resume_flash_msg", None)
        if flash:
            callout_box(flash, kind="success")

        err_flash = st.session_state.pop("resume_error_msg", None)
        if err_flash:
            callout_box(err_flash, kind="warning")

    st.divider()
    section_title("3. Execute AI Screening Pipeline (Incremental Background Mode)")
    b1, b2 = st.columns([1, 2])
    with b1:
        if st.button("🚀  Run Screening Now", type="primary", disabled=(screening_state == "running"), use_container_width=True):
            ENGINE_JOB_FILE.write_text(jd_text, encoding="utf-8")
            mode, target_files, prev_df = prepare_incremental_screening(jd_text)

            if mode == "empty":
                callout_box("No resumes found in resumes/ folder. Upload at least one resume first.", kind="warning")
            elif mode == "nothing_new":
                callout_box("✅ All resumes are already screened for this Job Description! Upload a new resume or edit the JD to re-screen.", kind="info")
            else:
                if mode == "incremental":
                    st.session_state["prev_csv_backup"] = prev_df
                    st.session_state["screening_mode_msg"] = f"Scanning {len(target_files)} new resume(s): {', '.join(target_files[:5])}"
                else:
                    st.session_state["prev_csv_backup"] = None
                    st.session_state["screening_mode_msg"] = f"Job Description changed (or first run) — full scan of {len(target_files)} resume(s)."

                st.session_state["pending_jd_text"] = jd_text
                proc, log_handle, err = start_screening_background()
                if err:
                    finalize_incremental_screening(jd_text)
                    callout_box(err, kind="warning")
                else:
                    st.session_state["screening_proc"] = proc
                    st.session_state["screening_log_handle"] = log_handle
                    st.rerun()
    with b2:
        if st.button("🔄  Check / Refresh Status", type="secondary"):
            st.rerun()

    if screening_state == "running":
        render_screening_animation("Scanning & Grading Resumes...")
        mode_msg = st.session_state.get("screening_mode_msg", "Screening is running in the background.")
        callout_box(f"{mode_msg} Switch tabs freely — a pop-up will alert you when finished.", kind="info")
    elif screening_state == "done":
        callout_box("✅ Screening completed! Open Leaderboard to view updated results.", kind="success")
    elif screening_state == "error":
        callout_box("⚠️ Screening ended with an error. Check logs below.", kind="warning")

    if LOG_FILE.exists():
        log_text = LOG_FILE.read_text(encoding="utf-8", errors="ignore").strip()
        if log_text:
            with st.expander("View Background Execution Logs"):
                st.code(log_text)


# ============================================================
# PAGE 3: CANDIDATE SKILL GAPS & COURSES
# ============================================================

elif st.session_state.active_page == "Candidates":
    page_header(
        "Skill Gap Intelligence",
        "Candidate Profile & Course Recommendations",
        "Inspect individual matched vs. missing skills and access curated learning tracks."
    )

    if df is None or df.empty:
        empty_state("No candidate data found", "Run a screening batch first to inspect skill breakdowns.")
    else:
        selected = st.selectbox("Select Candidate", df["Name"].tolist())
        row = df[df["Name"] == selected].iloc[0]
        matched = split_skill_values(row["Matched Skills"])
        missing = split_skill_values(row["Missing Skills"])

        st.markdown(
            f'<div class="rq-card">'
            f'<div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px;">'
            f'<div><div style="font-size:22px; font-weight:800; color:#181424;">{html.escape(str(row["Name"]))}</div>'
            f'<div style="font-size:13.5px; color:#4A455E;">Rank #{int(row["Rank"])} • Phone: {html.escape(str(row["Phone"]))}</div></div>'
            f'<div style="display:flex; align-items:center; gap:14px;">{category_badge(row["Category"])}'
            f'<span style="font-size:26px; font-weight:800; color:#6D28D9;">{row["Skill Match Score"]:.1f}%</span></div></div></div>',
            unsafe_allow_html=True
        )

        c1, c2 = st.columns(2)
        with c1:
            section_title(f"Matched Skills ({len(matched)})")
            if matched:
                st.markdown(f'<div class="rq-card">{skill_pills(matched)}</div>', unsafe_allow_html=True)
            else:
                callout_box("No matched skills recorded.", kind="info")
        with c2:
            section_title(f"Missing Skills / Gaps ({len(missing)})")
            if missing:
                st.markdown(f'<div class="rq-card">{skill_pills(missing, missing=True)}</div>', unsafe_allow_html=True)
            else:
                callout_box("Zero skill gaps detected for this job description!", kind="success")

        if missing:
            st.divider()
            section_title("Recommended Courses & Tutorials")
            for skill in missing:
                res = resource_links_for_skill(skill)
                with st.container(border=True):
                    ci, cl = st.columns([2, 1.5])
                    with ci:
                        st.markdown(f"**{skill.title()}** — {res['course_title']}")
                        st.caption(f"Provider: {res['provider']} • Level: {res['level']}")
                    with cl:
                        l1, l2, l3, l4 = st.columns(4)
                        l1.link_button("Course", res["course"], use_container_width=True)
                        l2.link_button("Docs", res["docs"], use_container_width=True)
                        l3.link_button("Video", res["video"], use_container_width=True)
                        l4.link_button("Practice", res["practice"], use_container_width=True)


# ============================================================
# PAGE 4: JOB RECOMMENDATIONS
# ============================================================

elif st.session_state.active_page == "Jobs":
    page_header(
        "Career Matching Engine",
        "Real-Time Job Recommendations",
        "Discover best-fit roles based on extracted skills with direct links to LinkedIn, Naukri, and Indeed."
    )

    if df is None or df.empty:
        empty_state("No candidate profiles available", "Screen at least one resume to unlock role matching.")
    else:
        j1, j2, j3 = st.columns([1.4, 1, 1])
        with j1:
            cand_name = st.selectbox("Candidate Profile", df["Name"].tolist(), key="job_cand")
        with j2:
            location = st.text_input("Preferred Location", value="Bengaluru, India")
        with j3:
            exp_level = st.selectbox("Experience Level", ["Entry Level / Fresher", "Internship", "1-3 Years Experience"])

        cand_row = df[df["Name"] == cand_name].iloc[0]
        roles = recommend_jobs_for_skills(split_skill_values(cand_row["Matched Skills"]), location=location, experience_level=exp_level)

        for role in roles:
            with st.container(border=True):
                tl, tr = st.columns([2.5, 1])
                with tl:
                    st.markdown(f"### {role['title']}")
                    st.caption(f"{role['domain']} • {role['summary']}")
                with tr:
                    st.metric("Role Fit", f"{role['fit_score']}%")
                if role["matched"]:
                    st.markdown("**Matching:** " + skill_pills(role["matched"]), unsafe_allow_html=True)
                if role["missing"]:
                    st.markdown("**To Add:** " + skill_pills(role["missing"], missing=True), unsafe_allow_html=True)
                a1, a2, a3, _ = st.columns([1, 1, 1, 1.8])
                a1.link_button("LinkedIn", role["linkedin"], use_container_width=True)
                a2.link_button("Naukri", role["naukri"], use_container_width=True)
                a3.link_button("Indeed", role["indeed"], use_container_width=True)


# ============================================================
# PAGE 5: EXPORT & REPORTS
# ============================================================

elif st.session_state.active_page == "Reports":
    page_header(
        "Data Export",
        "Download Screening Reports",
        "Export styled Excel workbooks, raw CSV files, or text summaries."
    )

    if df is None or df.empty:
        empty_state("Nothing to export yet", "Run a screening batch to generate downloadable reports.")
    else:
        c1, c2 = st.columns(2)
        with c1:
            st.download_button(
                label="📊  Download Styled Excel Report (.xlsx)",
                data=export_to_excel(df),
                file_name="A4Lens_Resume_Screening_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        with c2:
            st.download_button(
                label="📄  Download Raw CSV (.csv)",
                data=df.to_csv(index=False).encode("utf-8"),
                file_name="screening_results.csv",
                mime="text/csv",
                use_container_width=True
            )

        if SUMMARY_FILE.exists():
            st.divider()
            section_title("Text Summary Report")
            st.code(SUMMARY_FILE.read_text(encoding="utf-8"))
