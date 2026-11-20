import os
import sys
import json
import streamlit as st
from typing import Optional
import base64

# Page setup (only for login screen)
st.set_page_config(
    page_title="Tableau Metadata Extractor Pro",
    page_icon="📈",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------- Session bootstrap & early redirect (after page config) ----------
if "auth" in st.session_state and st.session_state.auth.get("is_authenticated"):
    # Load enhanced UI
    import sys, importlib.util
    enhanced_path = os.path.join(os.path.dirname(__file__), "tableau_ui_enhanced.py")
    try:
        spec = importlib.util.spec_from_file_location("tableau_ui_enhanced_app", enhanced_path)
        module = importlib.util.module_from_spec(spec)
        sys.modules["tableau_ui_enhanced_app"] = module
        spec.loader.exec_module(module)
        st.stop()
    except Exception as e:
        import traceback
        st.error("Enhanced UI failed to load. See details below and launcher.log.")
        st.exception(e)
        st.code("\n".join(traceback.format_exc().splitlines()[-20:]))
        # Stop here to avoid rendering the login UI in the same run (which would cause duplicate widgets)
        st.stop()

# ---------- Styling ----------
CUSTOM_CSS = """
<style>
/* Global */
.stApp { background: linear-gradient(135deg, #e0f2fe 0%, #bae6fd 40%, #7dd3fc 100%); }

/* Match Streamlit top header to site background so no white bar is visible */
div[data-testid="stHeader"] {
  background: linear-gradient(135deg, #e0f2fe 0%, #bae6fd 40%, #7dd3fc 100%) !important;
  box-shadow: none !important;
}
div[data-testid="stHeader"] > * { background: transparent !important; }
.block-container { padding-top: 5.5rem; padding-bottom: 2rem; }

/* Explicit header bar to guarantee visibility across Streamlit versions */
#login-top-bar { position: fixed; top: 0; left: 0; right: 0; height: 56px; z-index: 100000; background:#ffffff; border-bottom:1px solid rgb(241,242,247); display:flex; align-items:center; box-shadow:0 2px 6px rgba(0,0,0,0.04); }
#login-top-title { margin-left:60px; color:#0b1220; font-size:1.08rem; font-weight:800; letter-spacing:.2px; }

/* Brand logo at top-left */
#brand-logo { position: fixed; top: 10px; left: 12px; height: 36px; display:flex; align-items:center; z-index:2147483647; pointer-events:none }
#brand-logo img { max-height: 36px; height: 36px; width: auto; display:block; }

/***** Card *****/
.card {
  background: transparent;
  border: none;
  border-radius: 0;
  padding: 0;
  box-shadow: none;
  position: static;
}

/* Simple centered page title */
.page-title {
  width: 75%; min-width: 520px; max-width: 860px;
  margin: 6px auto 6px auto; text-align: center;
  color: #0b1220; font-weight: 900; font-size: 1.5rem; letter-spacing: .2px;
}

/* Thin floating divider line under the title */
.divider-line {
  width: 75%; min-width: 520px; max-width: 860px;
  height: 2px; margin: 8px auto 14px auto;
  border-radius: 2px;
  background: linear-gradient(90deg, rgba(255,255,255,0.0), rgba(255,255,255,0.9), rgba(255,255,255,0.0));
  box-shadow: 0 4px 10px rgba(2,6,23,0.12);
}

.card h2 { color: #e5e7eb; margin-bottom: 6px; }
.subtitle { color: #94a3b8; font-size: 0.95rem; margin-bottom: 8px; }

/***** Tabs *****/
.stTabs [data-baseweb="tab-list"] { gap: 8px; }
.stTabs [data-baseweb="tab"] {
  background: linear-gradient(135deg, #93c5fd, #60a5fa);
  border: 0;
  border-radius: 12px;
  color: #0b1220;
  padding: 10px 18px; /* increase size */
  font-weight: 700;
  min-width: 240px; text-align: center;
  box-shadow: 0 6px 16px rgba(30,64,175,0.25);
}
.stTabs [data-baseweb="tab"][aria-selected="true"] {
  background: linear-gradient(135deg, #2563eb, #9333ea);
  color: #ffffff;
}
.stTabs [data-baseweb="tab"]:hover { filter: brightness(1.04); }

/* Prevent tab label truncation at 125% zoom */
.stTabs [data-baseweb="tab-list"],
.stTabs [role="tablist"] {
  gap: 8px !important;
  flex-wrap: wrap !important; /* allow wrapping when space is tight */
}
.stTabs [data-baseweb="tab"],
.stTabs [role="tab"] {
  flex: 0 0 auto !important;           /* do not force equal widths */
  min-width: max-content !important;   /* size to label text */
  padding: 10px 18px !important;       /* keep comfortable padding */
}
.stTabs [data-baseweb="tab"] p,
.stTabs [role="tab"] p {
  white-space: nowrap !important;
  overflow: visible !important;
  text-overflow: clip !important;
  margin: 0 !important;
}

/***** Inputs (high contrast on sky blue) *****/
.stTextInput>div>div>input, .stPassword>div>div>input {
  background: #ffffff !important;
  color: #0b1220 !important;
  border: 1px solid #d1d5db !important;
}
.stTextInput>div>div>input::placeholder, .stPassword>div>div>input::placeholder { color: #6b7280 !important; }

/***** Uploader styling (match site color) *****/
.stFileUploader > div {
  background: linear-gradient(135deg, #e0f2fe 0%, #cfeafe 40%, #bae6fd 100%) !important;
  border: 1px solid rgba(59,130,246,0.25) !important;
  border-radius: 12px !important;
  box-shadow: 0 8px 20px rgba(2,6,23,0.12) !important;
}
.stFileUploader label { color: #0b1220 !important; opacity: 0.85; }

/***** Buttons *****/
.stButton>button {
  background: linear-gradient(135deg, #2563eb, #9333ea);
  border: 0;
  color: white;
  border-radius: 12px;
  padding: 0.8rem 1.2rem; /* larger */
  font-weight: 600;
  box-shadow: 0 6px 16px rgba(30,64,175,0.25);
}
.stButton>button:hover { filter: brightness(1.07); }
.stButton>button:focus { outline: none; box-shadow: 0 0 0 3px rgba(14,165,233,0.35), 0 6px 16px rgba(30,64,175,0.25); }

/* Secondary buttons (if any) */
.stButton>button[kind="secondary"] {
  background: #f8fafc; color: #0b1220; border: 1px solid #cbd5e1;
}

/***** Alerts *****/
.stAlert { border-radius: 12px; }
/* Do not override Streamlit's native alert colors so error=red, success=green */

.drag-note { color: #94a3b8; font-size: 0.85rem; }
.brand { font-size: 1.9rem; font-weight: 700; color: #0b1220; letter-spacing: 0.3px; }
.brand .accent { color: #1e40af; }

.small { font-size: 0.8rem; color: #a1a1aa; }

/* Make uploader label plain text (no pill) and keep tooltip icon visible */
div[data-testid="stFileUploader"] { background: transparent !important; box-shadow: none !important; border: none !important; }
div[data-testid="stFileUploader"] > label { background: transparent !important; box-shadow: none !important; padding: 0 !important; margin: 0 0 6px 0 !important; border: none !important; }
/* Hide any empty sibling above uploader that might render as a floating box */
.card > div:empty { display: none !important; }
.card > div:first-child:not([data-testid="stFileUploader"]) { margin-top: 0 !important; }
/* Ensure tooltip icon shows for help text */
div[data-testid="stFileUploader"] [data-testid="stTooltipIcon"] { display: inline-flex !important; opacity: 1 !important; }
</style>
"""

st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# ---------- Brand Logo (Capgemini) ----------
def _find_asset_path(name_stem: str) -> Optional[str]:
    """Find an asset by stem in 'assets/' or 'assests/' with common extensions.
    If the exact stem isn't found, try common Capgemini logo stems by scanning directory.
    Works in both dev and PyInstaller-frozen mode.
    """
    exts = [".png", ".jpg", ".jpeg", ".svg", ".webp", ".ico"]
    bases = []
    # Prefer MEIPASS in frozen
    try:
        import sys as _sys
        if getattr(_sys, 'frozen', False) and hasattr(_sys, '_MEIPASS'):
            bases.append(_sys._MEIPASS)
    except Exception:
        pass
    bases.append(os.path.dirname(__file__))

    # 1) Try exact stem first (prioritize 'assests' because user folder may be misspelled)
    for base in bases:
        for folder in ("assests", "assets"):
            folder_path = os.path.join(base, folder)
            for ext in exts:
                p = os.path.join(folder_path, name_stem + ext)
                if os.path.exists(p):
                    return p
            # Also support extensionless files
            p_noext = os.path.join(folder_path, name_stem)
            if os.path.exists(p_noext):
                return p_noext

    # 2) Fallback: explicit common filename CAP.PA_BIG.png under both bases
    for base in bases:
        for folder in ("assets", "assests"):
            p = os.path.join(base, folder, "CAP.PA_BIG.png")
            if os.path.exists(p):
                return p

    # 3) Fallback: try common stems or any file that looks like a Capgemini logo
    fallback_keywords = ["capgemini", "cap", "logo", "brand", "CAP.PA_BIG"]
    for base in bases:
        for folder in ("assests", "assets"):
            folder_path = os.path.join(base, folder)
            if not os.path.isdir(folder_path):
                continue
            try:
                for fn in os.listdir(folder_path):
                    low = fn.lower()
                    if any(k in low for k in fallback_keywords):
                        return os.path.join(folder_path, fn)
            except Exception:
                pass
    return None

def _image_tag_from_file(path: str) -> str:
    try:
        ext = os.path.splitext(path)[1].lower()
        # If extension is missing, sniff content to decide
        if not ext:
            try:
                with open(path, "rb") as f:
                    head = f.read(512)
                # SVG check
                try:
                    txt = head.decode("utf-8", errors="ignore").lower()
                except Exception:
                    txt = ""
                if "<svg" in txt:
                    ext = ".svg"
                elif head.startswith(b"\x89PNG\r\n\x1a\n"):
                    ext = ".png"
                elif head.startswith(b"\xff\xd8\xff"):
                    ext = ".jpg"
                elif head[:4] == b"RIFF" and b"WEBP" in head[:16]:
                    ext = ".webp"
            except Exception:
                pass

        if ext == ".svg":
            # Inline SVG content and force height for visibility
            with open(path, "r", encoding="utf-8") as f:
                svg = f.read()
            return "<div id='brand-logo' style='height:36px;display:flex;align-items:center'>" \
                   + svg.replace("<svg", "<svg height='36px' ") + "</div>"
        else:
            with open(path, "rb") as f:
                b = f.read()
            mime = "image/png"
            if ext in (".jpg", ".jpeg"): mime = "image/jpeg"
            elif ext == ".webp": mime = "image/webp"
            elif ext == ".ico": mime = "image/x-icon"
            data = base64.b64encode(b).decode("ascii")
            return f"<div id='brand-logo'><img src='data:{mime};base64,{data}' alt='Capgemini' /></div>"
    except Exception:
        return ""

_logo_path = _find_asset_path("CAP.PA_BIG") or _find_asset_path("capgemini") or _find_asset_path("logo")
if _logo_path:
    st.markdown(_image_tag_from_file(_logo_path), unsafe_allow_html=True)
else:
    # Minimal text fallback so brand is still visible if asset missing
    st.markdown("<div id='brand-logo'><span class='brand'>Capgemini</span></div>", unsafe_allow_html=True)

# ---------- Helpers ----------
def _set_api_globals(server_url: str, site_id: str, pat_name: Optional[str] = None, pat_secret: Optional[str] = None,
                     username: Optional[str] = None, password: Optional[str] = None):
    """Inject credentials into Modules.tableau_api so existing functions use the current login."""
    try:
        import Modules.tableau_api as api
        api.server_url = server_url
        api.site_id = site_id
        # Store both; the API functions currently default to PAT. We keep both in module for potential future use.
        api.pat_name = pat_name or ""
        api.pat_secret = pat_secret or ""
        # Expose username/password in module for future extension (if functions are updated to use them)
        api.username = username or ""
        api.password = password or ""
        return True
    except Exception as e:
        st.error(f"Failed to bind credentials to API module: {e}")
        return False


def _test_login_with_tsc(auth_mode: str, server_url: str, site_id: str,
                         pat_name: Optional[str] = None, pat_secret: Optional[str] = None,
                         username: Optional[str] = None, password: Optional[str] = None) -> tuple[bool, str]:
    """Try a lightweight sign-in using tableauserverclient to validate credentials.

    Returns (ok, err). If ok is False, err contains a concise message for display.
    """
    try:
        import tableauserverclient as TSC
        server = TSC.Server(server_url, use_server_version=True)
        if auth_mode == "PAT":
            tableau_auth = TSC.PersonalAccessTokenAuth(pat_name, pat_secret, site_id)
        else:
            tableau_auth = TSC.TableauAuth(username, password, site_id)
        with server.auth.sign_in(tableau_auth):
            pass
        return True, ""
    except Exception as e:
        err = str(e)
        # Normalize common Tableau Online auth errors (MFA/SAML/401)
        if "401" in err or "Signin Error" in err or "SAML" in err or "MFA" in err or "Two-Factor" in err:
            err = (
                "Authentication blocked by server policies (e.g., MFA/SAML). "
                "Username/Password sign-in is not supported in this environment. "
                "Use a Personal Access Token (PAT)."
            )
        return False, err


def _prefill_from_json(upload):
    try:
        data = json.loads(upload.getvalue().decode("utf-8"))
        return {
            "server_url": data.get("server_url", ""),
            "site_id": data.get("site_id", ""),
            "pat_name": data.get("pat_name", ""),
            "pat_secret": data.get("pat_secret", ""),
            "username": data.get("username", ""),
            "password": data.get("password", ""),
        }
    except Exception as e:
        st.warning(f"Could not parse JSON: {e}")
        return {}


# ---------- Session ----------
if "auth" not in st.session_state:
    st.session_state.auth = {"is_authenticated": False}
if "entry_mode" not in st.session_state:
    # None until user chooses; 'online' or 'offline' afterward
    st.session_state.entry_mode = None


# ---------- Shared paths for offline processing ----------
def _app_root_dir() -> str:
    """Directory where the app/executable resides when frozen; else CWD."""
    try:
        if getattr(sys, 'frozen', False) and hasattr(sys, 'executable'):
            return os.path.dirname(sys.executable)
    except Exception:
        pass
    return os.getcwd()


def _ensure_offline_dirs():
    base_download_dir = os.path.join(_app_root_dir(), "Extracted")
    workbooks_dir = os.path.join(base_download_dir, "workbooks")
    datasources_dir = os.path.join(base_download_dir, "data source")
    combined_metadata_dir = os.path.join(base_download_dir, "combined")
    for d in (base_download_dir, workbooks_dir, datasources_dir, combined_metadata_dir):
        os.makedirs(d, exist_ok=True)
    return base_download_dir, workbooks_dir, datasources_dir, combined_metadata_dir


# ---------- Layout ----------
colA, colB, colC = st.columns([1, 1.2, 1])
with colB:
    # Explicit header bar with title
    st.markdown("<h2 class='page-title'>📈 Tableau Metadata Extractor Pro</h2>", unsafe_allow_html=True)
    st.markdown("<div class='divider-line'></div>", unsafe_allow_html=True)
    st.markdown("<div class='card'>", unsafe_allow_html=True)

    # Mode chooser row
    m1, m2 = st.columns(2)
    with m1:
        if st.button("🌐 Online Extraction", use_container_width=True, key="btn_mode_online"):
            st.session_state.entry_mode = "online"
    with m2:
        if st.button("💼 Offline Extraction", use_container_width=True, key="btn_mode_offline"):
            st.session_state.entry_mode = "offline"

    # Panels will render immediately below buttons. Informational sections moved to bottom.

    # Render panels based on chosen mode
    if st.session_state.entry_mode == "offline":
        st.subheader("💼 Offline Extraction (No login required)")
        st.caption("Drag & drop Tableau files. Supported: .twb, .twbx, .tds, .tdsx")

        uploaded = st.file_uploader(
            "Drop files here",
            type=["twb", "twbx", "tds", "tdsx"],
            accept_multiple_files=True,
            label_visibility="collapsed",
            key="offline_uploader",
        )

        # List files selected
        if uploaded:
            st.write("**Files selected:**")
            for f in uploaded:
                st.write(f"• {f.name}")
        else:
            st.info("No files selected yet.")

        c1, c2, c3 = st.columns([1, 1, 1])
        with c1:
            do_extract = st.button("🛠️ Extract metadata", key="btn_offline_extract")
        with c2:
            do_combine = st.button("🔗 Combine results", key="btn_offline_combine")
        with c3:
            if st.button("↩️ Back", key="btn_offline_back"):
                st.session_state.entry_mode = None
                st.rerun()

        # Ensure folders
        base_download_dir, workbooks_dir, datasources_dir, combined_metadata_dir = _ensure_offline_dirs()

        # Keep a short-lived summary in session for combine context
        if "offline_processed" not in st.session_state:
            st.session_state.offline_processed = []  # list of {File, Type, Saved To, Report}

        if do_extract:
            if not uploaded:
                st.error("Please add files to extract.")
            else:
                try:
                    # Import only when needed
                    import importlib
                    extractor_mod = importlib.import_module("Modules.tableau_metadata_extractor")
                    TableauMetadataExtractor = getattr(extractor_mod, "TableauMetadataExtractor")
                except Exception as e:
                    st.error(f"Could not load extractor: {e}")
                    TableauMetadataExtractor = None

                st.session_state.offline_processed = []
                for idx, up in enumerate(uploaded, start=1):
                    with st.spinner(f"Processing {idx}/{len(uploaded)}: {up.name}..."):
                        ext = os.path.splitext(up.name)[1].lower()
                        if ext in [".twb", ".twbx"]:
                            target_dir = workbooks_dir
                            item_type = "Workbook"
                        elif ext in [".tds", ".tdsx"]:
                            target_dir = datasources_dir
                            item_type = "Data Source"
                        else:
                            st.warning(f"Unsupported file: {up.name}")
                            continue

                        os.makedirs(target_dir, exist_ok=True)
                        file_path = os.path.join(target_dir, up.name)
                        try:
                            with open(file_path, "wb") as f:
                                f.write(up.getbuffer())
                        except Exception as e:
                            st.error(f"Failed to save {up.name}: {e}")
                            continue

                        report_path = "-"
                        try:
                            if TableauMetadataExtractor is not None:
                                extractor = TableauMetadataExtractor(output_dir=target_dir)
                                out = extractor.process_file(file_path)
                                if out and os.path.exists(out):
                                    report_path = out
                                    st.success(f"Extracted: {os.path.basename(out)}")
                                else:
                                    st.warning(f"No metadata produced for {up.name}")
                        except Exception as e:
                            st.error(f"Error extracting {up.name}: {e}")

                        st.session_state.offline_processed.append({
                            "File": up.name,
                            "Type": item_type,
                            "Saved To": file_path,
                            "Report": report_path,
                        })

                if st.session_state.offline_processed:
                    try:
                        st.dataframe(st.session_state.offline_processed, use_container_width=True, hide_index=True)
                    except Exception:
                        st.write(st.session_state.offline_processed)

        if do_combine:
            try:
                kinds = {row.get("Type") for row in st.session_state.get("offline_processed", []) if row}
                # Fallback if none processed yet: infer from upload names
                if not kinds and uploaded:
                    for up in uploaded:
                        ext = os.path.splitext(up.name)[1].lower()
                        if ext in [".twb", ".twbx"]:
                            kinds.add("Workbook")
                        elif ext in [".tds", ".tdsx"]:
                            kinds.add("Data Source")

                import importlib
                comb_mod = importlib.import_module("Modules.combine_metadata")
                combine_enhanced_metadata = getattr(comb_mod, "combine_enhanced_metadata")
                combine_all_metadata = getattr(comb_mod, "combine_all_metadata", None)

                os.makedirs(combined_metadata_dir, exist_ok=True)
                combined_file_path = None
                if kinds == {"Workbook"}:
                    outname = os.path.abspath(os.path.join(combined_metadata_dir, "combined_workbooks.xlsx"))
                    combined_file_path = combine_enhanced_metadata(workbooks_dir, outname, status_container=None)
                elif kinds == {"Data Source"}:
                    outname = os.path.abspath(os.path.join(combined_metadata_dir, "combined_datasources.xlsx"))
                    combined_file_path = combine_enhanced_metadata(datasources_dir, outname, status_container=None)
                else:
                    # Mixed or unknown
                    if combine_all_metadata is not None:
                        outname = os.path.abspath(os.path.join(combined_metadata_dir, "combined_all.xlsx"))
                        combined_file_path = combine_all_metadata(
                            workbooks_dir=workbooks_dir,
                            datasources_dir=datasources_dir,
                            output_path=outname,
                            status_container=None,
                        )
                    else:
                        outname = os.path.abspath(os.path.join(combined_metadata_dir, "combined_all.xlsx"))
                        # Basic fallback: stitch two combines if available
                        _ = combine_enhanced_metadata(workbooks_dir, outname, status_container=None)
                        combined_file_path = outname if os.path.exists(outname) else None

                if combined_file_path and os.path.exists(combined_file_path):
                    st.success(f"Combined file ready: {os.path.basename(combined_file_path)}")
                    # Show the exact save location to help users find the file on disk
                    st.caption(f"Saved to: {combined_file_path}")
                    try:
                        with open(combined_file_path, "rb") as cf:
                            st.download_button(
                                label=f"⬇️ Download {os.path.basename(combined_file_path)}",
                                data=cf,
                                file_name=os.path.basename(combined_file_path),
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="btn_download_combined_offline",
                            )
                    except Exception as e:
                        st.warning(f"Could not provide download: {e}")
                else:
                    st.error("Combine did not produce a file. Make sure you extracted metadata first.")
            except Exception as e:
                st.error(f"Combine failed: {e}")

    elif st.session_state.entry_mode == "online":
        st.subheader("🌐 Online Extraction – Sign in")
        # Drag & drop JSON uploader appears below the spacer
        json_upload = st.file_uploader(
            "Share PAT details in JSON file (optional)",
            type=["json"],
            label_visibility="visible",
            help=(
                "Upload a JSON with keys: server_url, site_id, pat_name, pat_secret.\n"
                "Example: {\n  'server_url': 'https://<your>.online.tableau.com/',\n"
                "  'site_id': '<site-id>',\n  'pat_name': '<token-name>',\n  'pat_secret': '<token-secret>'\n}"
            ),
        )
        if json_upload is not None:
            defaults = _prefill_from_json(json_upload)
        else:
            defaults = {}

        tabs = st.tabs(["Personal Access Token"])

        with tabs[0]:
            server_url = st.text_input(
                "Server URL",
                value=defaults.get("server_url", ""),
                placeholder="https://tableau.company.com",
                help="Base URL of Tableau Server/Online. Example: https://us-east-1.online.tableau.com/",
            )
            site_id = st.text_input(
                "Site ID",
                value=defaults.get("site_id", ""),
                placeholder="site-id or empty for default",
                help="The Tableau site identifier (not display name). For default site, leave blank.",
            )
            pat_name = st.text_input(
                "PAT Name",
                value=defaults.get("pat_name", ""),
                help="Personal Access Token name from your Tableau account settings (User menu → Settings → Personal Access Tokens).",
            )
            pat_secret = st.text_input(
                "PAT Secret",
                value=defaults.get("pat_secret", ""),
                type="password",
                help="Copy the token secret shown once when you create the PAT. Store it securely.",
            )
            login_pat = st.button(
                "Sign in with PAT",
                key="btn_login_pat",
            )

            if login_pat:
                if not (server_url and pat_name and pat_secret):
                    st.error("Please fill Server URL, PAT Name and PAT Secret.")
                else:
                    ok, err = _test_login_with_tsc("PAT", server_url, site_id or "", pat_name=pat_name, pat_secret=pat_secret)
                    if ok:
                        bound = _set_api_globals(server_url, site_id or "", pat_name=pat_name, pat_secret=pat_secret)
                        if bound:
                            st.session_state.auth = {
                                "is_authenticated": True,
                                "mode": "PAT",
                                "server_url": server_url,
                                "site_id": site_id or "",
                                "pat_name": pat_name,
                                "pat_secret": pat_secret,
                            }
                            st.success("Signed in successfully.")
                            st.rerun()
                    else:
                        st.error(err)
        # Back button for convenience
        if st.button("↩️ Back", key="btn_online_back"):
            st.session_state.entry_mode = None
            st.rerun()
    else:
        # Initial state: prompt to choose mode
        st.caption("Choose an extraction mode to begin.")

    # Close the card container so informational sections are outside and naturally below
    st.markdown("</div>", unsafe_allow_html=True)
    # --- Informational sections at the very bottom (always collapsed) ---
    st.markdown("---")
    # Add responsive spacer so dropdowns render near the bottom when no mode is selected
    try:
        if st.session_state.entry_mode is None:
            st.markdown("<div style='height:35vh'></div>", unsafe_allow_html=True)
        else:
            st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)
    except Exception:
        pass
    with st.expander("About Tableau Metadata Extractor Pro", expanded=False):
        st.markdown(
            """
            ### Overview
            Tableau Metadata Extractor Pro analyzes Tableau content and exports structured metadata to Excel.

            ### Modes
            - **Online Extraction**: Connect to Tableau Server/Online (via `tableauserverclient`) using PAT or Username/Password.
            - **Offline Extraction**: Process local Tableau files without signing in.

            ### Supported Inputs
            - Workbooks: `.twb`, `.twbx`
            - Published Data Sources: `.tds`, `.tdsx`

            ### Extracted Metadata (examples)
            - Projects, Workbooks, and Published Data Sources
            - Worksheets, Dashboards, and their components
            - Connections, Tables, Columns, Joins/Relationships
            - Calculations, Parameters, Filters, Sets/Groups
            - Lineage details where available

            ### Output Structure
            Results are saved under `Extracted/` next to the executable (or current working directory during development):
            - `Extracted/workbooks/` — per-workbook Excel files
            - `Extracted/data source/` — per-data-source Excel files
            - `Extracted/combined/` — consolidated Excel outputs

            ### Architecture
            - UI: Streamlit with a desktop wrapper
            - Core: modular pipeline under `Modules/`
            - Packaging: PyInstaller (EXE)
            """
        )

    with st.expander("How to Use", expanded=False):
        st.markdown(
            """
            ### Quick Start
            1) Click a mode above (Online or Offline).
            2) Follow the on-screen form directly below the buttons.

            ### Online (Server) Steps
            - Choose PAT tab (recommended) or Username/Password tab.
            - Fill Server URL and optionally Site ID (empty = Default site).
            - Sign in. On success, the enhanced UI opens to browse and extract.

            ### Offline Steps
            - Drag & drop `.twb/.twbx/.tds/.tdsx` files.
            - Click "Extract metadata" for per-file reports.
            - Optionally click "Combine results" to create a consolidated Excel in `Extracted/combined/`.

            ### Tips & Troubleshooting
            - Large `.twbx` files may take time; wait for the spinner to complete.
            - Verify permissions when using Online mode.
            - Check the `Extracted/` folders for outputs.
            - If running the EXE, ensure WebView2 Runtime is installed on Windows.
            """
        )

    # End of login page content

# Post-login load is handled by the early redirect at the top of this file.
# Avoid loading the enhanced UI a second time in the same run to prevent duplicate widget keys.
