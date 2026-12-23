import base64
from datetime import datetime, timedelta
import hmac
import io
import json
import time
import urllib.request

from google import genai
from google.genai import types
import openpyxl
import pandas as pd
import requests
import streamlit as st
from github import Github, GithubException
from streamlit_cookies_controller import CookieController
from streamlit_pdf_viewer import pdf_viewer
from st_aggrid import AgGrid, GridOptionsBuilder, GridUpdateMode, DataReturnMode, JsCode
from zoneinfo import ZoneInfo  # Import pro české časové pásmo

# --- TOTO DEJTE ÚPLNĚ NA ZAČÁTEK SOUBORU (před vytváření tabů) ---
try:
    github_token = st.secrets["GITHUB_TOKEN"]
    repo_name = st.secrets["GITHUB_REPO"]
    g = Github(github_token)
    repo = g.get_repo(repo_name)
except Exception as e:
    st.error("⚠️ Nepodařilo se načíst GITHUB_TOKEN nebo GITHUB_REPO ze Secrets.")
    st.stop()

st.set_page_config(
    page_title="Evidence závad lokomotiv", layout="wide", page_icon="🚆"
)

st.markdown(
    """
    <style>
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    </style>
    """,
    unsafe_allow_html=True,
)

FILE_PATH = "PREDAVKA_ELEKTRONICI_PRO_APPSHEET.xlsx"

CHAT_FILE_PATH = "chat_messages.json"

def nacti_chat_z_githubu():
