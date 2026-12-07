# Design — Site Media Capture

## Overview

This feature adds a **Site Media Capture** subsystem to the Haystack Workbook Validator and
restructures the UI into a tabbed workspace. It consists of three capability areas:

- **SummitView capture** via a persistent, reused Playwright browser session (no public API exists).
- **Google Maps imagery** via the Maps Static API and Street View Static API (direct signed HTTP).
- **Workbook embedding** of captured media into a new `SiteMedia` sheet.

The design follows the existing project conventions: a `services/` layer for I/O and orchestration,
`models/` dataclasses as DTOs, `utils/` helpers, `ui/` widgets, and `QThread` workers to keep the UI
responsive. Logging goes through the existing `AppLogger`.

```
┌───────────────────────────── UI (PySide6, tabbed) ─────────────────────────────┐
│  Validate tab        Site Media tab              Settings tab                   │
│  (existing)          ├ Location input            ├ Google key source           │
│                      ├ SummitView targets        ├ SummitView base URL         │
│                      ├ Capture button            ├ 1Password toggle            │
│                      └ Thumbnail gallery         └ Reset session / output      │
└───────────────┬───────────────────────────────────────────────┬───────────────┘
                │ SiteMediaConfig (DTO)                           │
                ▼                                                 ▼
       ┌──────────────────────┐                        ┌──────────────────────┐
       │ SiteCaptureWorker     │  (QThread)             │  SettingsService      │
       │  orchestrates capture │                        │  secure key access    │
       └──────┬────────┬───────┘                        └──────────────────────┘
              │        │
      ┌───────▼──┐  ┌──▼────────────────┐
      │ Summit   │  │ GoogleMapsService │
      │ Service  │  │ (Static + Street) │
      └────┬─────┘  └───────────────────┘
           │ BrowserBackend (abstraction)
   ┌───────▼─────────┐   ┌──────────────────────┐
   │ PlaywrightDirect│   │ PlaywrightMcpBackend  │ (optional, falls back)
   └─────────────────┘   └──────────────────────┘
                │
      ┌─────────▼──────────┐
      │ SiteMediaEmbedder   │ → adds SiteMedia sheet to output workbook
      └────────────────────┘
```

## Architecture

### New / changed components

| Layer | File | Responsibility |
|---|---|---|
| config | `config.py` (extend) | `SiteMedia` constants: profile dir, Google endpoints, SummitView default base URL, image sizes, sheet name. |
| models | `models/site_media_config.py` (new) | `SiteMediaConfig` DTO: location, targets, toggles, output folder. |
| models | `models/site_media_result.py` (new) | `CapturedImage` + `SiteMediaResult` (list of captures, errors). |
| services | `services/browser_backend.py` (new) | `BrowserBackend` ABC + `PlaywrightDirectBackend`; MCP backend stub with fallback. |
| services | `services/summitview_service.py` (new) | Session lifecycle (persistent profile), login detection, target capture. |
| services | `services/google_maps_service.py` (new) | Static Map + Street View fetch, metadata pre-check, URL signing. |
| services | `services/settings_service.py` (new) | Secure read of Google key (env var → Windows Credential Manager), QSettings for non-secret prefs. |
| services | `services/site_capture_worker.py` (new) | `QThread` orchestrator emitting `progress`/`log_message`/`finished`. |
| utils | `utils/site_media_embedder.py` (new) | Build/refresh the `SiteMedia` sheet via openpyxl image anchoring. |
| utils | `utils/credential_store.py` (new) | Windows Credential Manager + env var access; optional `op` CLI wrapper. |
| ui | `ui/main_window.py` (modify) | Host a `QTabWidget`; move existing flow into a Validate tab. |
| ui | `ui/site_media_widget.py` (new) | Site Media tab UI. |
| ui | `ui/settings_widget.py` (new) | Settings tab UI. |

### Data models

```python
# models/site_media_config.py
@dataclass
class SummitTarget:
    label: str
    url: str
    element_selector: Optional[str] = None   # None → full-page capture
    full_page: bool = True

@dataclass
class SiteMediaConfig:
    output_folder: Optional[Path] = None
    # location
    address: Optional[str] = None
    latitude: Optional[float] = None
    longitude: Optional[float] = None
    # summitview
    summitview_base_url: str = "https://summitview3.brainboxai.net"
    summit_targets: List[SummitTarget] = field(default_factory=list)
    capture_summitview: bool = True
    # google
    capture_static_map: bool = True
    capture_street_view: bool = True
    static_map_zoom: int = 19
    static_map_maptype: str = "satellite"
    image_size: str = "640x640"
    # backend
    browser_backend: str = "direct"          # "direct" | "mcp"
    use_1password: bool = False
```

```python
# models/site_media_result.py
@dataclass
class CapturedImage:
    source: str          # "summitview" | "static_map" | "street_view"
    label: str
    file_path: Path
    captured_at: datetime
    caption: str

@dataclass
class SiteMediaResult:
    images: List[CapturedImage] = field(default_factory=list)
    errors: List[str] = field(default_factory=list)
    def ok(self) -> bool: ...
```

## Components and Interfaces

### BrowserBackend (abstraction)

```python
class BrowserBackend(ABC):
    def launch(self, profile_dir: Path, headless: bool) -> None: ...
    def goto(self, url: str, wait: str = "networkidle") -> None: ...
    def is_logged_in(self, login_signals: list[str]) -> bool: ...
    def screenshot_page(self, out_path: Path) -> None: ...
    def screenshot_element(self, selector: str, out_path: Path) -> None: ...
    def current_url(self) -> str: ...
    def close(self) -> None: ...
```

- **PlaywrightDirectBackend** uses `sync_playwright().chromium.launch_persistent_context(user_data_dir=profile_dir, headless=...)`. The persistent context is what carries cookies/session between runs.
- **PlaywrightMcpBackend** (optional) talks to a Playwright MCP server. On missing Node/npx or connection failure it raises a specific error that `SummitViewService` catches to fall back to the direct backend (Req 7.2).

### SummitViewService

- `profile_dir = APP_DATA_DIR / "browser_profile"` (outside the repo; added to `.gitignore`).
- **Login detection:** after `goto(base_url)`, inspect `current_url()` / DOM for login signals (redirect to OAuth host, presence of a login form). If logged in → proceed; else, if headless → relaunch headful so the user can log in, poll until `is_logged_in()` becomes true or timeout.
- **Capture:** for each `SummitTarget`, `goto(target.url)`, wait, then full-page or element screenshot to a timestamped PNG. Per-target try/except so one failure doesn't abort the batch (Req 2.4).
- **Reset:** delete `profile_dir`.
- Never handles OAuth code/state directly — the browser does (Req 1.5).

### GoogleMapsService

- Endpoints:
  - Static Maps: `https://maps.googleapis.com/maps/api/staticmap`
  - Street View image: `https://maps.googleapis.com/maps/api/streetview`
  - Street View metadata: `https://maps.googleapis.com/maps/api/streetview/metadata` (free pre-check for `status == "OK"` before fetching the image, satisfying Req 3.4).
- Location param: prefer explicit `lat,lng`; else URL-encoded address.
- Key read via `SettingsService.google_api_key()`; if `None`, service reports "disabled" and the UI greys out controls (Req 3.3).
- Uses `requests`; validates HTTP status and content-type `image/*` before writing the PNG.
- Never logs the key; redacts it from any error/URL output (Req 3.5, 5.1).

### SettingsService / credential_store

- `google_api_key()` resolution order: `GOOGLE_MAPS_API_KEY` env var → Windows Credential Manager entry `HaystackValidator/GoogleMaps`. (Credential Manager via `keyring` if available, else env var only.)
- Non-secret prefs (base URL, zoom, backend choice, toggles) persisted with `QSettings` (already used by the app for output folder/theme).
- Optional `op` wrapper: if `shutil.which("op")` is None, 1Password features are reported unavailable (Req 5.3).

### SiteCaptureWorker (QThread)

- Signals: `progress(int)`, `log_message(str)`, `finished(SiteMediaResult)`.
- Steps: Google static map → Google street view → SummitView targets. Each wrapped so a failure records an error and continues (Req 2.4, 8.1).
- `finally:` closes the browser backend (Req 8.2).

### SiteMediaEmbedder

- `embed(workbook_path, result)`: open with openpyxl, create `SiteMedia` sheet only if `result.images` non-empty (Req 4.3), anchor each `openpyxl.drawing.image.Image` with a caption cell + timestamp, scaling to a max width. Leaves existing sheets untouched (Req 4.4).

### UI restructure

- `MainWindow` builds a `QTabWidget`. The current central widget's contents move into a `ValidateTab` wrapper unchanged (Req 6.2). New `SiteMediaWidget` and `SettingsWidget` added as tabs.
- Site Media tab: address field + lat/long fields; a targets list with "Pin current view" (opens headful browser, captures current URL/optional selector into a `SummitTarget`); Capture button starts `SiteCaptureWorker`; gallery shows thumbnails from `SiteMediaResult`.
- Capture runs on the worker thread; logs stream through `AppLogger` → existing console widget (Req 6.5).

## Error Handling

| Failure | Handling |
|---|---|
| No saved session / expired | Relaunch headful, prompt one-time login, poll for success, timeout with clear message (Req 1.1, 1.4). |
| SummitView target navigation/selector fails | Log, record error, continue remaining targets (Req 2.4). |
| No Google key | Disable controls, show setup guidance; other features unaffected (Req 3.3). |
| Street View unavailable | Metadata pre-check `status != OK` → record error, skip image (Req 3.4). |
| MCP backend prerequisites missing | Fall back to direct backend, log fallback (Req 7.2). |
| Any capture error | Validation flow unaffected; browser resources cleaned in `finally` (Req 8.1, 8.2). |

## Testing Strategy

- **Unit (no network/browser):**
  - `GoogleMapsService` URL building for lat/long vs address; key redaction; disabled-when-no-key behavior (mock `requests`).
  - `SettingsService` key resolution order (env → credential store) with mocks.
  - `SiteMediaEmbedder` skips empty results and preserves existing sheets (openpyxl in-memory).
  - `BrowserBackend` selection + MCP→direct fallback (mock backends).
- **Integration (manual / opt-in, require real browser or key):**
  - First-run headful login persists session; second run reuses it headlessly.
  - Street View metadata pre-check against a known-good and known-missing coordinate.
- Tests use `pytest`; network/browser tests marked and skipped by default so the default suite stays offline and deterministic.

## Security Notes

- Secrets (passwords, OAuth code/state, tokens, API keys) are never written to source, repo, or logs (Req 5.1).
- Browser profile with session cookies lives under `%USERPROFILE%\.haystack_validator\browser_profile` and is git-ignored (Req 5.4).
- Google key sourced from env var or Windows Credential Manager and redacted in logs (Req 3.5).
- API key creation remains the user's responsibility (requires their Google Cloud login + billing); the app degrades gracefully until a key is present.

## Dependencies to add

- `playwright` (already installed; `playwright install chromium` needed once).
- `requests` (Google HTTP calls).
- `keyring` (optional, Windows Credential Manager access; feature-detected).
- openpyxl image embedding already available via existing `openpyxl` dependency.
