# Requirements — Site Media Capture

## Introduction

The Haystack Workbook Validator currently automates workbook validation and correction.
Users still perform three manual, time-consuming steps outside the app for every project:

1. Logging in to BrainBox AI **SummitView** (`summitview3.brainboxai.net`) repeatedly, including OAuth/SSO and MFA.
2. Manually capturing screenshots of SummitView views (dashboards, building pages).
3. Manually capturing site imagery from the Google Maps UI (aerial + street-level).

This feature adds a **Site Media Capture** module that removes the repeated-login pain and
automates image capture, then embeds the captured media into the generated workbook and
saves copies to the output folder.

### Key constraints discovered during analysis

- BrainBox AI / SummitView publishes **no public developer API**. SummitView is a browser-based
  OAuth web app. Therefore SummitView capture must use **browser automation** (Playwright) with a
  **persistent, reused authenticated session** — not an API.
- Google Maps **Static Maps API** and **Street View Static API** are real HTTP APIs and will be
  used directly. They require a Google Maps API key, which the user does not yet have.
- 1Password CLI (`op`) is **not installed** on the target machine, so 1Password integration is
  **optional** and used only to pre-fill the one-time login form.
- Playwright is already installed; Python is 3.13.6.

---

## Requirements

### Requirement 1 — Persistent SummitView session (eliminate repeated logins)

**User Story:** As a commissioning engineer, I want to log in to SummitView only once and have
the app reuse that session, so that I do not re-authenticate for every project.

#### Acceptance Criteria

1. WHEN the user triggers a SummitView capture AND no valid saved session exists THEN the system SHALL open a visible browser window for the user to complete login (including OAuth/SSO and MFA) manually.
2. WHEN the user completes the one-time login THEN the system SHALL persist the authenticated browser session to an on-disk profile under the application data directory.
3. WHEN the user triggers a subsequent capture AND a valid saved session exists THEN the system SHALL reuse the saved session without prompting for login.
4. WHEN a saved session has expired or is rejected by SummitView THEN the system SHALL detect this, inform the user, and prompt for a one-time re-login.
5. The system SHALL NOT require the user to paste OAuth `code` or `state` values, passwords, or tokens into the app UI or into any source file.
6. WHEN the user clicks a "Reset SummitView session" control THEN the system SHALL delete the saved browser profile and require a fresh login on next capture.

### Requirement 2 — SummitView screenshot capture

**User Story:** As an engineer, I want the app to capture the SummitView views I care about,
so that I do not take screenshots by hand.

#### Acceptance Criteria

1. WHEN the user has defined one or more SummitView target views (by URL or pinned navigation) THEN the system SHALL navigate to each and capture a screenshot.
2. WHERE a target is a full page, the system SHALL capture a full-page screenshot; WHERE a target is a specific element selector, the system SHALL capture that element only.
3. WHEN the user has not yet defined targets THEN the system SHALL allow the user to navigate interactively in a browser window and "pin" the current view (URL + optional element) as a reusable target.
4. WHEN a capture fails (navigation timeout, missing element) THEN the system SHALL log the error, continue with remaining targets, and report which targets failed without aborting the whole run.
5. The system SHALL save each SummitView screenshot as a PNG file in the output folder with a descriptive, timestamped filename.

### Requirement 3 — Google Maps imagery via API

**User Story:** As an engineer, I want aerial and street-level images of the site fetched
automatically, so that I do not capture them from the Google Maps UI by hand.

#### Acceptance Criteria

1. WHEN the user provides a site location (street address OR latitude/longitude) AND a Google Maps API key is configured THEN the system SHALL fetch a satellite/roadmap image via the Maps Static API.
2. WHEN the same location is provided THEN the system SHALL fetch a street-level image via the Street View Static API.
3. IF no Google Maps API key is configured THEN the system SHALL disable the Google Maps capture controls and display guidance on how to add a key, WITHOUT crashing or blocking other features.
4. WHEN a Street View image is unavailable for the location THEN the system SHALL report this clearly rather than embedding a blank/placeholder-only image as if it were valid.
5. The system SHALL read the API key from a secure source (environment variable or Windows Credential Manager) and SHALL NOT store it in plaintext source files or logs.
6. The system SHALL save each Google image as a PNG in the output folder with a descriptive, timestamped filename.

### Requirement 4 — Workbook embedding

**User Story:** As an engineer, I want the captured images placed into the generated workbook,
so that site media travels with the validation output.

#### Acceptance Criteria

1. WHEN a processing run completes AND site media was captured THEN the system SHALL add a `SiteMedia` sheet to the output workbook containing the captured images.
2. WHERE images are embedded, each SHALL include a caption (source, label) and a capture timestamp.
3. IF no media was captured THEN the system SHALL NOT create an empty `SiteMedia` sheet.
4. The embedding SHALL NOT alter or remove any existing sheet produced by the validation pipeline.

### Requirement 5 — Secure credential handling

**User Story:** As a security-conscious user, I want credentials handled safely, so that no secrets
leak into source, logs, or the repository.

#### Acceptance Criteria

1. The system SHALL NOT write passwords, OAuth codes, tokens, or API keys to source files, the repository, or log files.
2. WHERE 1Password CLI (`op`) is available AND the user enables it THEN the system MAY use it to pre-fill the username/password on the one-time SummitView login form.
3. WHERE 1Password CLI is not available THEN the system SHALL function normally with 1Password features disabled.
4. The on-disk browser profile (which contains session cookies) SHALL be stored under the user profile directory, not inside the repository, and SHALL be excluded from version control.

### Requirement 6 — UI restructure into a tabbed workspace

**User Story:** As a user, I want a clear, modern layout, so that validation and site media are
organized and easy to use.

#### Acceptance Criteria

1. The system SHALL present a tabbed workspace with at least: a **Validate** tab (existing validation flow), a **Site Media** tab, and a **Settings** tab.
2. The **Validate** tab SHALL preserve all existing validation functionality with no regression.
3. The **Site Media** tab SHALL provide location input (address and/or lat/long), SummitView target management, a Capture control, and a thumbnail gallery of captured images.
4. The **Settings** tab SHALL provide controls for the Google Maps API key source, SummitView base URL, the 1Password toggle, the browser-session reset, and output options.
5. The UI SHALL remain responsive during capture (capture runs off the UI thread) and SHALL stream progress/log messages to the existing console log mechanism.

### Requirement 7 — MCP-backed browser automation (optional backend)

**User Story:** As a maintainer, I want the browser automation to use a standard, inspectable
interface where it adds value, so that the automation layer is reusable and maintainable.

#### Acceptance Criteria

1. The system SHALL implement browser automation through an abstraction with two interchangeable backends: a direct Python Playwright backend (default, no extra system dependency) and a Playwright MCP backend (optional, requires Node.js/npx).
2. WHEN the MCP backend is selected AND its prerequisites are unavailable THEN the system SHALL fall back to the direct Playwright backend and log the fallback.
3. The Google Maps integration SHALL use direct signed HTTP requests and SHALL NOT depend on MCP.

### Requirement 8 — Reliability and non-regression

#### Acceptance Criteria

1. WHEN any Site Media feature errors THEN the existing workbook validation flow SHALL still complete successfully.
2. The system SHALL clean up browser resources (contexts, pages, processes) after each capture run, including on error.
3. The system SHALL log capture activity to the existing logging system at INFO level and above.
