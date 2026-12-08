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

1. Another app sends the browser to `/handle/drive.item/open?<query>` (`formatHandleQuery`). The web client signs the account in if needed and posts the file to `POST /api/documents` (`OFFICE_API_PATHS.documents`).
2. The server reads the file through the core with the session's token, and works out how the Document Server takes it (`documentFormat`: its `fileType` from the name's extension or the content type, its `documentType` `word`, `cell`, `slide`, `pdf` or `diagram`). It **edits** when the account holds `write` on it, its provider implements `replace-content`, the app was granted `drive.item:write`, and the Document Server writes the format back (`docx`, `xlsx`, `pptx`, `pdf`, OpenDocument, `rtf`, `txt`, `csv`...); otherwise it **views**. Diagrams (the Document Server views Visio, never edits it) and Markdown (it would be saved as a document) always view.
3. It exchanges an [entity grant](https://github.com/ismou-workspace/sdk/blob/main/docs/architecture/entities/entity-grants.md) on the file (`drive.item:read`, plus `drive.item:write` to edit) and stores an **editing session** (`office_sessions`): the file, the account, the mode, the grant and its expiry, and the document's **key**. Everyone opening the same version gets the same key, hence edits it together: the key of a document still open at the Document Server, else a hash of the file's provider, owner, id and `updatedAt`.
4. It answers the editor's configuration, signed with the shared secret (`token`): the file's address and the callback are the session's paths on Office (its callback address, below), the user is the account, the language its own, and the editor's look (below).
5. The web client loads `api.js` from the Document Server (its address) and mounts `DocsAPI.DocEditor` on the whole page, under a spinner until the editor is ready (`onAppReady`). Office adds no bar of its own: the editor's header names the document. The browser tab takes the document's name (`Report.docx | Office · Ismou`) and its kind's icon (`/icons/<kind>.svg`), Office's own coming back when the page goes.

### The editor's look

`editorConfig.customization` ([customization](https://api.onlyoffice.com/docs/docs-api/usage-api/config/editor/customization/customization-standard-branding/)) sets:

- `uiTheme: "default-light"`: the editor's default light theme (Modern Light in ONLYOFFICE Docs 10). A theme the person picked in the editor still wins.
- `goback`: the editor's own way back (its header button and "Open file location" in its File menu), labelled "Back" in the account's language, opening in the same tab (`blank: false`). It leads where the file's provider shows it (the entity's `url`), else to the page the person came from: the web client sends its referrer when another app's page (`referrer` in `POST /api/documents`, a web address only). Neither known: no way back.
- `logo`: the file's kind icon, absolute on Office (`PUBLIC_URL/icons/<kind>.svg`, the same image on light and dark headers), leading to Ismou (`CORE_URL`). ONLYOFFICE applies `logo` (and `customer`, the About box) with ONLYOFFICE Docs **Developer** only: the open-source Document Server (Community) ignores it and keeps its own logo. Office sets nothing else naming Ismou: the standard options have no brand name of their own, and the header's title is the document's name.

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

Pages refresh by themselves when what they show changes elsewhere (see the platform's [Live updates](https://github.com/ismou-workspace/sdk/blob/main/docs/architecture/live-updates.md)). Office provides no entity: a version it saves goes through the core to the file's provider (`replace-content`, a write), whose routes report it; its sessions and previews are shown nowhere. It reports:

- the topic `document-server` (`OFFICE_TOPICS`, the root of the settings page's query), for every account, when the Document Server is set, removed, or set by the environment at the start.

The open page's query is the file's (`['entities', 'drive.item', 'open', …]`) and never runs again by itself (`staleTime: 'static'`): the Document Server keeps the editor up to date, and another session would remount it.

## Settings

The Document Server is set by administrators of the platform's apps (`ismou_app_administrator`, `requireAdministrator`) in Office › Settings (`OFFICE_API_PATHS.documentServerSettings`, kept in `document_server_settings`). Until one is set, opening a file answers `503`, saying so. The secret is sealed in the database ([Credentials](https://github.com/ismou-workspace/sdk/blob/main/docs/conventions/credentials.md)), under Office's key: a file beside the database (`<DATABASE_PATH>.key`), unless `SECRET_KEY` gives it; what earlier versions kept in the clear is sealed at the start. Saved, the secret never comes back: administrators see its last 4 characters, and saving without one keeps it.

| Setting                                   | What                                                                                                                                                    |
| ----------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Address                                   | the Document Server as browsers reach it (`api.js`, the editor)                                                                                         |
| Secret                                    | the Document Server's `JWT_SECRET`, 32 characters at least: it never leaves the two servers                                                             |
| Address for Office's server               | the Document Server as Office's server reaches it (conversions, edited files); the address by default                                                   |
| Address of Office for the document server | Office as the Document Server reaches it (files, callbacks); Office's `PUBLIC_URL` by default. A path in it is a proxy's prefix, which the proxy strips |

When `ONLYOFFICE_URL` and `ONLYOFFICE_JWT_SECRET` (with `ONLYOFFICE_INTERNAL_URL` and `ONLYOFFICE_CALLBACK_URL`) are set and no Document Server is yet, Office starts with that one (`seed`): a deployment configured once, which administrators change afterwards. Besides, Office takes `PUBLIC_URL` and `CORE_URL` as every app, and `TEMPLATES_FOLDER` (the templates, by locale, `api/templates` by default).

In development, this repository's `docker-compose.yml` runs the Document Server on http://localhost:8080 (`docker compose up -d documentserver`), with the secret of `api/.env.development` and `ALLOW_PRIVATE_IP_ADDRESS` (it reaches Office on the host, at `http://host.docker.internal:4500`). Office's web client runs on http://localhost:5178, its API on 4500.
