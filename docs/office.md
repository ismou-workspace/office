# Office

Office opens and previews files with an [ONLYOFFICE Docs](https://api.onlyoffice.com/docs/docs-api/get-started/basic-concepts/) Document Server. It provides nothing and keeps no file: it handles actions on `drive.item` (see [Actions and handlers](https://github.com/ismou-workspace/sdk/blob/main/docs/architecture/entities/actions-and-handlers.md)), reaching each file through the core like any consumer, whichever app provides it. It knows no other app, the drive included. Like the [Google bridge](https://github.com/ismou-workspace/google/blob/main/docs/google.md), it bridges an outside service: what that service needs (a secret, its addresses) stays in Office.

## What it handles

Its manifest (`listed: false`: other apps send people to it, it has no page of its own in the app switcher) asks for `account:read`, `drive.item:read` and `drive.item:write`. It supports (`kinds`) seven kinds of `drive.item`, each with its icon and, for four of them, the template new files start from:

| Kind         | Icon                      | Template                       |
| ------------ | ------------------------- | ------------------------------ |
| document     | `/icons/document.svg`     | `/templates/document.docx`     |
| spreadsheet  | `/icons/spreadsheet.svg`  | `/templates/spreadsheet.xlsx`  |
| presentation | `/icons/presentation.svg` | `/templates/presentation.pptx` |
| form         | `/icons/form.svg`         | `/templates/form.pdf`          |
| pdf          | `/icons/pdf.svg`          |                                |
| markdown     | `/icons/markdown.svg`     |                                |
| diagram      | `/icons/diagram.svg`      |                                |

and handles (`handles`):

| Action    | Kinds                                                       | Runs on        |
| --------- | ----------------------------------------------------------- | -------------- |
| `open`    | document, spreadsheet, presentation, pdf, markdown, diagram | its web client |
| `preview` | document, spreadsheet, presentation, pdf, markdown, diagram | its server     |

The icons are served at `/icons/<kind>.svg` (public, cross-origin, revalidated on each use: `createSvgImageRoutes`, so a release's redrawn icons show at once): a rounded tile of the kind's colour with a white glyph (`kindIconSvg`, `@ismou-workspace/ui/brand/kind-icons`).

## Opening a file

1. Another app sends the browser to `/handle/drive.item/open?<query>` (`formatHandleQuery`). The web client signs the account in if needed and posts the file to `POST /api/documents` (`OFFICE_API_PATHS.documents`), which answers a `DocumentOpeningResult`: the editor, or why there is none (below).
2. The server reads the file through the core with the session's token, and works out how the Document Server takes it (`documentFormat`: its `fileType` from the name's extension or the content type, its `documentType` `word`, `cell`, `slide`, `pdf` or `diagram`). It **edits** when the account holds `write` on it, its provider implements `replace-content`, the app was granted `drive.item:write`, and the Document Server writes the format back (`docx`, `xlsx`, `pptx`, `pdf`, OpenDocument, `rtf`, `txt`, `csv`...); otherwise it **views**. Diagrams (the Document Server views Visio, never edits it) and Markdown (it would be saved as a document) always view.
3. It exchanges an [entity grant](https://github.com/ismou-workspace/sdk/blob/main/docs/architecture/entities/entity-grants.md) on the file (`drive.item:read`, plus `drive.item:write` to edit) and stores an **editing session** (`office_sessions`): the file, the account, the mode, the grant and its expiry, and the document's **key**. Everyone opening the same version gets the same key, hence edits it together: the key of a document still open at the Document Server, else a hash of the file's provider, owner, id and `updatedAt`.
4. It answers the editor's configuration, signed with the shared secret (`token`): the file's address and the callback are the session's paths on Office (its callback address, below), the user is the account, the language its own, the editor's look (below). The result also names the way back (`document.backUrl`): where the file's provider shows it (the entity's `url`), else the page the person came from (`referrer` of the request, a web address only), else `null`.
5. The web client loads `api.js` from the Document Server (its address) and mounts `DocsAPI.DocEditor` under its own header, asking for `type: "mobile"` on a narrow screen.

## The web client

No bar but on the home page. The opening and failure states have a head: back (the previous page when it is of the same site, else `backUrl`, else the core), the file's name and how it stands ("Opening…"), and its kind's icon. An open document is the editor alone, at the full height of the window: its way back is the editor's own (`goback`, see below). Only when a change can't be saved ("Not saved: the connection was lost", after `onError` or a refused renewal) a line at its top says so. Artemis, or Ctrl J, opens the core's bar with the file attached: she reads it as last saved, and can't write in an open document. Escape belongs to the editor. The browser tab takes the document's name and its kind's icon (`/icons/<kind>.svg`).

Every reason a file didn't open has its own words and button: try again, download, go to where files are (the first consented provider of `drive.item` the core names: Office knows none), or the settings in the core (`/settings/admin/services/office` for an administrator, `/settings/apps/office` when the account refused access). The home page (`/`) says what Office does, leads there, and lists `SUPPORTED_FILES`.

### When it doesn't open

A failure the page explains is a `200` with `status: "failed"`, its `reason`, and the file's name and kind when it could be read (`OPENING_FAILURES`):

| Reason           | When                                                                                       |
| ---------------- | ------------------------------------------------------------------------------------------ |
| `missing`        | the core answers 404 or 410 for the file                                                   |
| `forbidden`      | the core answers 403                                                                       |
| `unsupported`    | a folder, or a format it doesn't read                                                      |
| `not-set-up`     | no Document Server, or a secret Office's key can't open                                    |
| `not-responding` | its `/healthcheck` doesn't answer `true` within 5 seconds (asked at most every 10 seconds) |

`SUPPORTED_FILES`, in the contract, lists what opens (to edit, or to view only) for the home page; a test holds it to `documentFormat`.

### The editor's look

`editorConfig.customization` ([customization](https://api.onlyoffice.com/docs/docs-api/usage-api/config/editor/customization/customization-standard-branding/)) sets the editor's default light theme (`uiTheme: "default-light"`; a theme the person picked in the editor still wins), a compact header (`compactHeader`), and no About nor Feedback entries. It sets no logo. Its way back (`goback`, the editor's own button, in the same window) is the document's `backUrl`, else the core's address (`CORE_URL`).

## The Document Server's calls

Only the Document Server calls `/api/document-server/*` (exempt from CSRF): each request carries a JWT signed with the shared secret (HS256), in its `Authorization` header (claims under `payload`) or in its body (`token`). Office reads what it says from the signed claims only.

- `GET …/sessions/:session/content`: the file, streamed from the core with the session's grant. A token naming another address, or none (the editor's configuration), is refused.
- `POST …/sessions/:session/callback` (`api.onlyoffice.com/docs/docs-api/usage-api/callback-handler`): on `2` (everyone left, the document changed) and `6` (force save), Office downloads the edited file from the Document Server and saves it as a new version (`replace-content`, multipart) through the core with the grant of the session, or of the document's latest editing session when a viewer's callback reports it; a file the Document Server saved in another format is refused. `2` and `4` (closed unchanged) end the document: the next opening starts another one. It answers `{ "error": 0 }`.

Sessions last as long as their grant (12 hours) and outlive the account's sign-out: the Document Server saves a document seconds after its last editor left. An open editor renews its session every hour (`OFFICE_API_PATHS.sessionRenewal`, the account's session: a fresh grant with the same permissions), so a document open for days still saves.

## Templates

Office creates no file: the drive does, asking a name and copying the template of the kind, which the core fetches from Office (`GET /api/entity-types/drive.item/kinds/office/<kind>/template?locale=…` fetches `<Office's URL><template path>?locale=…`). Office serves its templates at `/templates/<kind>.<extension>` (public, cacheable a day), with their content type, in the language `?locale=` asks (`fr`, `fr-FR`), English otherwise: ONLYOFFICE's own blank files (`api/templates/<locale>/`, Apache-2.0: see its `NOTICE`). The drive names the new file from the template's file name (`document.docx`: its extension at least); Office then opens it like any other.

## Previews

`preview` is a server action: the core calls Office with a grant on the file (`HandledActionCall`). Office reads the file's envelope with the grant, opens a short session for the Document Server to read it, and asks the Conversion API (`POST <its address for Office's server>/converter`, signed) for a PNG of the first page (512 pixels at most); it answers that picture. A Document Server that can't be reached, takes over a minute, or fails is a `502` saying so.

## Live updates

Office provides no entity: a version it saves goes through the core to the file's provider (`replace-content`, a write), whose routes report it; its sessions and previews are shown nowhere. It reports no change of its own.

The open page's query is the file's (`['entities', 'drive.item', 'open', …]`) and never runs again by itself (`staleTime: 'static'`): the Document Server keeps the editor up to date, and another session would remount it.

## Settings

The Document Server is set by administrators of the platform's apps in Ismou's settings, under Office: Office describes the page (`createOfficeSettings`, scope `administration`) and the core draws it. It is kept in `document_server_settings`. The secret is sealed in the database ([Credentials](https://github.com/ismou-workspace/sdk/blob/main/docs/conventions/credentials.md)), under Office's key: a file beside the database (`<DATABASE_PATH>.key`), unless `SECRET_KEY` gives it. Saved, it never comes back: administrators see its last 4 characters, and saving without one keeps it.

| Setting                               | What                                                                                                                                                    |
| ------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Address                               | the Document Server as browsers reach it (`api.js`, the editor)                                                                                         |
| Secret                                | the Document Server's `JWT_SECRET`, 32 characters at least: it never leaves the two servers                                                             |
| Document server address for Ismou     | the Document Server as Office's server reaches it (conversions, edited files); the address by default                                                   |
| Ismou address for the document server | Office as the Document Server reaches it (files, callbacks); Office's `PUBLIC_URL` by default. A path in it is a proxy's prefix, which the proxy strips |

Saving and testing first ask the server for its health, then its version (`/command`, signed with the secret), so that a wrong address and a wrong secret are told apart; nothing is saved unless both pass.

When `ONLYOFFICE_URL` and `ONLYOFFICE_JWT_SECRET` (with `ONLYOFFICE_INTERNAL_URL` and `ONLYOFFICE_CALLBACK_URL`) are set and no Document Server is yet, Office starts with that one (`seed`): a deployment configured once, which administrators change afterwards. Besides, Office takes `PUBLIC_URL` and `CORE_URL` as every app, and `TEMPLATES_FOLDER` (the templates, by locale, `api/templates` by default).

In development, this repository's `docker-compose.yml` runs the Document Server on http://localhost:8080 (`docker compose up -d documentserver`), with the secret of `api/.env.development` and `ALLOW_PRIVATE_IP_ADDRESS` (it reaches Office on the host, at `http://host.docker.internal:4500`). Office's web client runs on http://localhost:5178, its API on 4500.
