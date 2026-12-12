# Template Studio: Word template editor PoC

Edit Word templates in the browser, test them with JSON data, and see the PDF that Nutrient Document Engine generates from them. Nothing is stored until you save a new version.

![Template Studio](docs/screenshots/template-studio.png)

## Nutrient products

- Nutrient Document Authoring 2.2 (`@nutrient-sdk/document-authoring`): the Word template editor in the browser.
- Nutrient Document Engine 1.21: template population (`process_office_template`) and DOCX to PDF conversion.
- Nutrient Web SDK 1.27 (`@nutrient-sdk/viewer`): the PDF viewer. If no Document Engine is configured, it also generates the PDF in the browser.

## What it does

The page has three panels:

1. Template: the Word template (`.docx`) in the Nutrient Document Authoring editor. You edit text, tables, headers, footers and merge fields in place.
2. Test data, Fields and Syntax:
   - Test data: the JSON payload that your application sends with the template.
   - Fields: every merge field in the template, with the value it gets from the test data. It also lists template errors that Document Engine does not report, such as a section that is never closed.
   - Syntax: the template tags that Document Engine supports, tested on version 1.21.0.
3. Generated PDF: the result from Document Engine, in the Nutrient Web SDK viewer. It updates about half a second after each change in the template or in the data.

![Fields tab with two template errors](docs/screenshots/fields-check.png)

Other features:

- Template library with a version history. Save creates a new version with a note and an author. You can open, download or restore any older version.
- Conflict check. If another user saves the same template first, the app keeps your edits and tells you.
- Role switch: a template admin can edit, a viewer can only read. This switch is a simulation. In your application, enforce the permission on the server.
- Insert a field from the test data at the cursor.
- Replace a template with a `.docx` file, download the template, the merged document or the PDF.

The three sample templates are synthetic: a private loan approval disclosure, an adverse action notice and a repayment schedule. The credit union in them is fictional.

## How it works

```
Browser                                      Server (Node)                   Document Engine
-------                                      -------------                   ---------------
Document Authoring editor
  | export DOCX in memory (no save)
  +-- POST /api/render (DOCX + JSON) ------->  adds the API token  -------->  POST /api/process_office_template
                                                                             POST /api/build (DOCX to PDF)
Web SDK viewer  <---------------- PDF ------  <------------------------------+
```

- The editor exports the current document as DOCX for each preview. The template on the server does not change until you save.
- The server keeps the Document Engine API token. The browser never sees it.
- The template store (`server/template-store.ts`) writes each version to disk as `data/<template>/v<n>.docx`. It stands for the storage in your own infrastructure. To use your storage, replace this one file. On Vercel, the disk is not kept, so the app uses a private Vercel Blob store instead (`server/blob-store.ts`).
- If no Document Engine is configured, the browser generates the PDF with the Nutrient Web SDK (`populateDocumentTemplate` and `convertToPDF`). It uses the same template syntax.

`docs/template-syntax.md` lists the template tags and the pitfalls that Document Engine 1.21.0 does not report.

## Prerequisites

- Node.js 22 or later
- Docker, to run Document Engine on your computer
- Python 3 with `python-docx` and `Pillow`, only to generate the sample templates again

## Environment variables

Put these variables in `.env.local` for development, or in the environment of the server. `.env.example` has the full list.

| Variable | Description |
| --- | --- |
| `DOCUMENT_ENGINE_URL` | URL of Document Engine, for example `http://localhost:5050`. If it is empty, the browser generates the PDF. |
| `DOCUMENT_ENGINE_API_TOKEN` | API token of Document Engine (`API_AUTH_TOKEN` on the Document Engine side). |
| `DOCUMENT_AUTHORING_LICENSE_KEY` | License key for Document Authoring. If it is empty, the editor runs in evaluation mode. |
| `WEB_SDK_LICENSE_KEY` | License key for the Web SDK viewer. If it is empty, the viewer runs in evaluation mode. |
| `DOCUMENT_ENGINE_LICENSE_KEY` | License key for the local Document Engine in `docker-compose.yml`. Put it in `.env`, not `.env.local`, because `docker compose` reads only `.env`. If it is empty, Document Engine runs in evaluation mode. |
| `DATA_DIR` | Folder for the saved template versions. The default is `./data`. |
| `DOCUMENT_ENGINE_VERSION` | Version of Document Engine that the page shows. If the host removes the `Server` header of Document Engine, the page uses this value. Vercel removes this header. |
| `TEMPLATE_STORAGE` | `disk` or `blob`. If it is empty, the app uses Vercel Blob when `BLOB_READ_WRITE_TOKEN` or `BLOB_STORE_ID` is set, and the disk otherwise. |
| `DOCX_REMOVE_KERNING` | If it is `true` (the default), the server removes font kerning from each template before Document Engine reads it. See "Known limitations". |
| `PORT` | Port of the production server. The default is `3000`. |

In evaluation mode, the SDKs add a watermark to the documents.

A license key for Document Authoring or the Web SDK works only on one domain. For example, the domain is `localhost` or the domain of your deployment. Use a separate key for each domain. The Document Engine key does not depend on the domain. If you change `DOCUMENT_ENGINE_LICENSE_KEY`, run `docker compose up -d` again to recreate the container.

## Build and run

1. Install the dependencies:

   ```bash
   npm install
   ```

2. Start Document Engine on port 5050. It runs without a database because this app only uses template population and PDF conversion.

   ```bash
   docker compose up -d
   ```

3. Create the development configuration:

   ```bash
   cp .env.example .env.local
   ```

   In `.env.local`, set `DOCUMENT_ENGINE_API_TOKEN` to `secret`. This is the default token of the local Document Engine in `docker-compose.yml`.

4. Start the development server, then open http://localhost:5173.

   ```bash
   npm run dev
   ```

To run the unit tests:

```bash
npm test
```

To run the production build:

```bash
npm run build
npm start
```

To run the production image with Docker:

```bash
docker build -t template-studio .
docker run -p 3000:3000 -e DOCUMENT_ENGINE_URL=http://host.docker.internal:5050 -e DOCUMENT_ENGINE_API_TOKEN=secret template-studio
```

To generate the sample templates again after a change in `tools/make_templates.py`:

```bash
npm run templates
```

## Deploy on Vercel

The deployment has two Vercel projects. The first project hosts the page and the API (`api/index.ts`, a Vercel Function). It keeps the template versions in a private Vercel Blob store. The second project runs Document Engine as a container (`deploy/vercel-engine/Dockerfile`). Document Engine runs without a database and listens on the `PORT` variable that Vercel sets.

1. Create the Document Engine project and deploy it from `deploy/vercel-engine`:

   ```bash
   cd deploy/vercel-engine
   ```

   ```bash
   vercel link --yes --project <engine project>
   ```

   ```bash
   vercel project update --framework container --yes
   ```

   Add `API_AUTH_TOKEN`, `SECRET_KEY_BASE`, `DASHBOARD_USERNAME` and `DASHBOARD_PASSWORD` with `vercel env add <name> production`, then deploy:

   ```bash
   vercel deploy --prod
   ```

2. In the project root, link the app project and create the Blob store. The command connects the store to the project.

   ```bash
   vercel link --yes --project <app project>
   ```

   ```bash
   vercel blob create-store <store name> --access private --yes
   ```

3. Add `DOCUMENT_ENGINE_URL` (the URL of the engine project), `DOCUMENT_ENGINE_API_TOKEN` (the same value as `API_AUTH_TOKEN`) and `DOCUMENT_ENGINE_VERSION` with `vercel env add <name> production`. Then deploy:

   ```bash
   vercel deploy --prod
   ```

If you do not deploy Document Engine, leave out step 1 and the variables of step 3. The browser then generates the PDF with the Web SDK.

The first request after a period without traffic starts Document Engine again, so the first preview takes longer. A Vercel Function accepts a request body of 4.5 MB at most. On Vercel, you cannot preview or save a template larger than 4.5 MB.

`.env.local` is for development only. `vercel link` and `vercel env pull` add Vercel credentials to it. `TEMPLATE_STORAGE=disk` keeps the development server on the disk store.

## Deploy on Fly.io

The deployment has two Fly apps. Template Studio is public. Document Engine is private: it has no public IP address, and Template Studio reaches it through the private Fly network (`.flycast`).

1. Change the app names in `fly.toml` and `deploy/document-engine.fly.toml`. In `fly.toml`, set `DOCUMENT_ENGINE_URL` to `http://<engine app>.flycast`.

2. Create and deploy Document Engine:

   ```bash
   fly apps create template-studio-engine
   ```

   ```bash
   fly secrets set -a template-studio-engine API_AUTH_TOKEN=<token> SECRET_KEY_BASE=$(openssl rand -hex 64) DASHBOARD_PASSWORD=<password>
   ```

   ```bash
   fly ips allocate-v6 --private -a template-studio-engine
   ```

   ```bash
   fly deploy -c deploy/document-engine.fly.toml
   ```

3. Create and deploy Template Studio, with a volume for the template versions:

   ```bash
   fly apps create template-studio-poc
   ```

   ```bash
   fly volumes create template_data -a template-studio-poc --size 1 --region iad
   ```

   ```bash
   fly secrets set -a template-studio-poc DOCUMENT_ENGINE_API_TOKEN=<token>
   ```

   ```bash
   fly deploy
   ```

Use the same token in step 2 and step 3. To add license keys, set `LICENSE_KEY` on the engine app, and `DOCUMENT_AUTHORING_LICENSE_KEY` and `WEB_SDK_LICENSE_KEY` on the web app.

## Known limitations

These results come from tests with Document Engine 1.20.0 and 1.21.0, and Document Authoring 2.2.0.

### Missing spaces in the Document Engine PDF

If font kerning is on in a Word file, Document Engine removes the space where the formatting changes in a line. For example, "30 days from" with "30 days" in bold becomes "30 daysfrom" in the PDF. Recent versions of Word turn on kerning by default (`<w:kern w:val="2"/>`). Document Authoring also adds kerning to each file that it exports. Spaces inside one formatting run are correct. The browser renderer (Web SDK) does not have this problem.

The server removes `<w:kern>` from the template before each call to Document Engine (`server/docx-fix.ts`). It also removes it from each saved version. The PDF is then correct. Without kerning, the space between letters changes very little. To turn this off, set `DOCX_REMOVE_KERNING=false`.

### The first save from the editor changes the layout a little

Document Authoring writes the Word file again at each export. All the merge fields and all the text stay the same. But the first save from the editor changes some formatting of a template made in Word:

- Paragraph styles such as List Bullet become Normal paragraphs with direct formatting.
- Bullets use the font Noto Sans Symbols 2 instead of Symbol. In the PDF, the lines of a bullet list are a little farther apart.
- The page number fields in the footer lose their font size. The page number can show in a larger font.
- The default font size and paragraph spacing of the document change. Text with its own formatting does not change.

After that first save, the next saves give the same PDF, pixel for pixel. Before you put a template from Word into production, save it once from the editor. Then compare its PDF with the PDF of the original file.

## HTTP API

The browser uses this API. Your application can use the same calls.

| Method and path | Description |
| --- | --- |
| `GET /api/config` | Renderer in use, Document Engine version, and the license keys for the browser SDKs. |
| `POST /api/render?output=pdf` | Multipart form with `template` (DOCX file) and `model` (JSON text). Returns the PDF, or the merged DOCX with `output=docx`. |
| `GET /api/templates` | List of templates with their latest version. |
| `GET /api/templates/:id` | Template details and version history. |
| `GET /api/templates/:id/versions/:version` | DOCX of one version. Use `latest` for the latest version. |
| `POST /api/templates/:id/versions` | Saves the request body (DOCX) as a new version. Headers: `X-Saved-By`, `X-Note`, `X-Base-Version`. When a newer version exists, returns `409`. |
| `GET /api/templates/:id/sample-data` | Test data of the template. |
| `PUT /api/templates/:id/sample-data` | Saves new test data. |

## Project layout

| Path | Contents |
| --- | --- |
| `src/main.ts` | Page logic: editor, preview, fields, versions. |
| `src/fields.ts` | Template field parser and checker. |
| `src/render.ts` | PDF generation with Document Engine or in the browser. |
| `server/api.ts` | HTTP API. |
| `server/document-engine.ts` | Document Engine client. |
| `server/docx-fix.ts` | Removes font kerning from a template (see "Known limitations"). |
| `server/template-store.ts` | Versioned template storage on disk. |
| `server/blob-store.ts` | Versioned template storage in Vercel Blob. |
| `api/index.ts` | Vercel Function that serves the API. |
| `vercel.json` | Vercel configuration of the app project. |
| `deploy/vercel-engine/Dockerfile` | Document Engine as a Vercel container. |
| `server/index.ts` | Production server. |
| `templates/` | Sample templates and their test data. |
| `tools/make_templates.py` | Generator of the sample templates. |
| `test/` | Unit tests for the field checker, the kerning fix and the template store. |
| `docs/template-syntax.md` | Template syntax reference. |
