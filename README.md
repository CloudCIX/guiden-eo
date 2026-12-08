# CloudCIX Guiden® for Euro-Office

CloudCIX Guiden® is an editor-aware Euro-Office/ONLYOFFICE assistant that calls
the CloudCIX OpenAI-compatible Guiden® API directly.

```text
Browser / Euro-Office plugin
  -> https://inference.cloudcix.com/v1/guiden/chat/completions
```

## Layout

```text
plugin/cloudcix-guiden/   ONLYOFFICE-style plugin folder
runtime/v1/               the ONLYOFFICE plugin runtime, pinned (runtime/README.md)
Dockerfile                the editor image: Euro-Office with Guiden built in
scripts/                  install into a running container, for testing
CHANGELOG.md              what each version changed
```

## How It Ships

CloudCIX runs Guiden built into the Euro-Office editor image, `ghcr.io/cloudcix/guiden-eo`. The `Dockerfile` adds the
plugin and the ONLYOFFICE plugin runtime (`runtime/`, see [runtime/README.md](runtime/README.md)) to the Euro-Office
version named in the `Dockerfile`, pinned by tag and digest. The CloudCIX Euro-Office cluster runs this image from
[euro-office-deploy](https://gitlab.cloudcix.com/CloudCIX/euro-office-deploy) (`k8s/20-euro-office.yaml`), pinned
as `ghcr.io/cloudcix/guiden-eo:<version>@sha256:<digest>`. The cluster pulls it without credentials, so the
package must stay public.

GitHub Actions (`.github/workflows/image.yml`) validates, tests and builds every pull request, and publishes from
`main` (tags `main` and `sha-<commit>`).

### Releasing

1. In the pull request, raise `version` in `plugin/cloudcix-guiden/config.json` and the `?v=` on the script and
   style links in `background.html` and `index.html`, and add a section for the version to
   [CHANGELOG.md](CHANGELOG.md). `make validate` checks all three agree; CI also refuses a pull request that changes
   `plugin/`, `runtime/` or the `Dockerfile` without raising the version.
2. CI starts the image it has built and checks, in a real Euro-Office, that Guiden loads in a new document,
   spreadsheet and presentation, adds its toolbar tab and opens its panel (`tests/editor.js`). For a change to
   Guiden's actions, also try them in Writer, Cells and Slides, because host API support varies between Euro-Office
   builds.
3. Merge. CI publishes the image as `<version>`, tags the commit `v<version>`, and makes a GitHub release with the
   changelog section and the image to deploy.
4. On its next Monday run, euro-office-deploy's Renovate opens a merge request moving the cluster to the new version;
   that repository's CONTRIBUTING.md covers the dry run and merge.

Dependabot (`.github/dependabot.yml`) opens pull requests for a newer Euro-Office base image, the Actions and the
test tools. A new Euro-Office version is a release like any other: raise the version in its pull request, and CI's
editor test checks Guiden still loads in it.

Every Monday the `image-scan` workflow (`.github/workflows/image-scan.yml`) checks the newest release's image with
Trivy for known HIGH and CRITICAL vulnerabilities that already have a fix. It fails, and GitHub emails about it, if one
is CRITICAL. Each pull request's build lists the same for the image it built, in the run's summary, without failing.
The fix is nearly always a newer Euro-Office base image, released like any other version. euro-office-deploy's weekly
scan checks every image the cluster runs, this one included, with the same bar.

To build by hand:

```sh
docker build -t guiden-eo .
```

Euro-Office lists the plugins it finds when it starts, so new pods show Guiden with no editor config change.

The editor tells browsers to keep plugin files for a year, under a path that changes only with the Euro-Office
version. The `?v=` links make browsers fetch the new scripts, but someone who used an older Guiden on the same
Euro-Office version may still get the old panel page until they reload the editor with Ctrl+Shift+R (⌘+Shift+R on a
Mac) or clear the site's cached files.

## Install Into A Running Container (Testing)

For a single test editor run with Docker. Anywhere pods are replaced rather than patched, such as Kubernetes, use the
image instead: a copy made this way is lost when the container is recreated.

Run these commands on the host that runs the Euro-Office/ONLYOFFICE Document Server container. The host needs Docker access; use `sudo` when your account is not in the Docker group. Copy or clone this repository onto that host first.

`euro-office` is the default container name. Replace it with the actual container name when it differs.

```sh
cd /path/to/guiden-eo
sudo ./scripts/preflight-runtime.sh euro-office
sudo ./scripts/install-plugin.sh euro-office
```

The install script checks for the local plugin runtime files first:

```text
sdkjs-plugins/v1/plugins.js
sdkjs-plugins/v1/plugins-ui.js
sdkjs-plugins/v1/plugins.css
```

If those files are missing, the script stops because current Euro-Office builds may otherwise show a blank/inert plugin panel.

If the runtime files are missing, install the plugin runtime once. It copies the pinned files in `runtime/v1`:

```sh
sudo ./scripts/install-runtime.sh euro-office
sudo ./scripts/preflight-runtime.sh euro-office
sudo ./scripts/install-plugin.sh euro-office
```

## Use

Guiden starts with the editor. It adds:

- a **Guiden** toolbar tab with one-click actions for the editor in use (Improve, Fix, Summarise, Translate, Ask and
  Company Knowledge in documents; Analyse, Clean up, Formula, Format and Table in spreadsheets; Improve, Shorten,
  Notes, New slide and Design in presentations);
- a **Guiden** submenu on the right-click menu, with actions for what is under the cursor: the selected text, the
  cursor position in a document, the selected cells, or the current slide;
- the Guiden panel, with a button in the right sidebar. Any action opens it. Its top row has one-click actions for
  what is selected right now: Improve, Fix, Shorter, Translate, Tone and Ask for selected text; Draft, Review
  document, Ask and Company knowledge with nothing selected; Analyse, Explain formulas, Clean up and Formula in
  spreadsheets; Shorten slide, Speaker notes, New slide, Design deck and Ask on a slide.
- **Change tone** (more formal, friendlier, more concise, simpler, more confident) for selected text in documents and
  presentations, **Review with comments** for a selection or a whole document, and **Explain formulas** for cells.

Actions such as Improve, Fix and Translate start straight away. Actions that need an instruction (Rewrite, Ask, Draft
here, Formula and so on) open the panel ready for it; press Ctrl+Enter (⌘+Enter on a Mac) to run and Esc to stop.
Every change still stops at a preview, and nothing in the file changes until the Apply button is clicked. The button
says what it will do: **Replace selection**, **Insert at cursor**, **Suggest changes**, **Add 3 comments**, **Update 4
cells** and so on.

Working with a result:

- **Changes** shows the words an edit deletes and adds; **Result** shows the clean text. Light edits such as Fix open
  on Changes.
- **Refine** in one click (Shorter, Longer, More formal, Friendlier, Simpler) or type a follow-up. Guiden continues
  the same conversation, so it changes its last answer instead of starting again. When Guiden asks a question, the
  answer goes in the same box.
- **Suggest as tracked changes** (documents) makes the edit with Track changes on, word by word, so anyone can accept
  or reject each change under Collaboration. Guiden turns tracking back off afterwards unless it was already on;
  when the document already tracks changes, Guiden's edits are always tracked.
- **Review with comments** adds Guiden's comments to the exact phrases they are about, in the editor's own Comments
  pane. Comments that do not quote the text exactly are left out.
- Up and Down in the instruction box step through earlier instructions.
- Details Guiden was not given, such as a dateline city or a spokesperson quote, come back as placeholders like
  `[City]`. The preview marks them, and in documents they stay highlighted in yellow until they are filled in.
- When Guiden cannot be reached, is busy or fails, the panel says so in plain words and offers **Try again**.

The first time, the panel asks for a CloudCIX API key, checks it, remembers it in that browser (untick **Remember
on this browser** to keep it for the session only), and then carries on with the action that was clicked. If CloudCIX
later turns the key down, the panel asks for a new one the same way. The host can also provide the key (see below),
and then nobody is asked.

Documents keep their own look: edits replace each paragraph's text in place where they can, so headings, fonts and
spacing stay; new text takes the document's font and real heading styles, and lists become real bullet and numbered
lists. A draft at the cursor becomes its own paragraphs after the paragraph holding the cursor, and the cursor ends
after it. Only tables go through the editor's HTML importer.

The panel follows the editor's light or dark theme, including when it is switched while the editor is open.

## Provide The Key From The Host

The application that opens the editor can hand Guiden each person's key, so nobody types one in. Add it to the
editor config, under `editorConfig.plugins.options`, keyed by the plugin's GUID, before the config is signed:

```json
"editorConfig": {
  "plugins": {
    "options": {
      "asc.{7D4A7F73-2BB0-4C0F-82F9-0D0CDA18C621}": {
        "guidenApiKey": "the person's CloudCIX API key",
        "guidenUrl": "https://inference.cloudcix.com/v1/guiden/chat/completions",
        "guidenModel": "Mistral-Medium-3.5"
      }
    }
  }
}
```

Only `guidenApiKey` is needed; `guidenUrl` (https only) and `guidenModel` override the defaults. When a key is
provided, Settings hides the key field and the key is never saved in the browser. The key is visible to the person
it belongs to, as it is when they type it, so give each person their own key and never a shared one.

## How It Works

- Guiden® is a background plugin (`config.json` variation `type: "background"`) for Writer, Spreadsheet and
  Presentation. `background.html` adds the toolbar tab and right-click menu (both defined in `scripts/menus.js`) and
  opens the panel, `index.html`, as a right-sidebar window. Editor events reach only the background frame, so it passes
  clicks, selection changes, theme changes and host options to the panel.
- The background frame also keeps the editor's toolbar open (`scripts/toolbar.js`): the editor collapses it when a
  tab is double-clicked, which people do by accident, and the collapsed toolbar then floats over the page and the
  panel. The frame is on the editor's own address, so it can stop that double-click reaching the editor.
- Editor calls from the panel are made one at a time and time out after 60 seconds, so an answer can never reach the
  wrong caller and a call the editor never answers cannot block the ones after it.
- Writer provides explicit read, rewrite, correction, summary, drafting, translation, and document-conversion actions. Mutations show a before/after preview and revalidate the selected text before applying.
- Writer opens with **Draft New Content** selected by default; users can switch to Ask or another operation from the compact action picker.
- Cells uses sparse value updates, protected formulas, validated formatting rules, exact destinations, and empty-range checks for new tables and columns. Analysis remains read-only.
- Slides reads indexed text areas and updates only returned shape indexes. It can also create new slides, preview an outline, or add speaker notes without replacing unrelated objects.
- **New slide** adds up to eight slides after the current one. Guiden picks a layout for each (title, section, title
  and bullets, or two columns) and fills the deck's own layout of that kind, so new slides take the deck's fonts,
  colours, bullets and positions. A deck with no such layout gets text boxes in the theme's text colour.
- **Design deck** applies one of six ready-made designs (Harbour, Midnight, Paper, Forest, Mono, Sunrise) to every
  slide master: theme colours, theme fonts, background and accent bars at the slide edges. Guiden suggests one for the
  deck and the preview can switch to any other without a new request. The designs are fixed, so text always contrasts
  with its background and every font ships with Euro-Office. Undo in the editor puts the old design back.
- The instruction and follow-up boxes are editable blocks (`contenteditable="plaintext-only"`) rather than a
  `<textarea>` and an `<input>`. iCloud Passwords offers saved logins on any text field, and a page cannot opt out, but
  password managers leave editable blocks alone. The API key boxes are text inputs masked with
  `-webkit-text-security` rather than password fields, so the panel never looks like a login form.
- The toolbar button, right-click menu and editor sidebar use the CloudCIX mark, traced from the CloudCIX favicon, with
  lighter tints of the same blues on the dark theme.
- The plugin uses the local Document Server plugin runtime path `../v1/plugins.js`; it does not depend on `onlyoffice.github.io` at runtime.
- The plugin calls `https://inference.cloudcix.com/v1/guiden/chat/completions` with `model: Mistral-Medium-3.5`, `stream: true`, `response_format: {"type":"json_object"}`, and `max_tokens: 15000`. Responses stream from the service and are validated against the selected action before a preview is shown.
- While a response is streaming, the result panel shows readable text as it arrives. Mutation controls remain hidden until the complete response passes schema and target validation.
- Writer and read-only responses use a prose-first preview: streamed HTML retains paragraph and list spacing, new drafts are not boxed as diffs, and original replacement text is available through a compact disclosure.
- Writer mutation responses distinguish validated content from `needs_input`. Refusals and missing-information messages never expose Apply, and cursor drafts do not show a misleading empty Before panel.
- Writer mutations require a complete structured response and the streaming `[DONE]` marker. Raw HTML, truncated JSON, empty sanitized output, and partial streams are never applicable.
- If a complete response fails its action schema, Guiden automatically regenerates it once with stricter formatting instructions while preserving the exact original user query for retrieval. A second invalid response fails closed and never exposes Apply.
- Writer converts verified links—and exact legacy links accepted through the compatibility warning—into native Euro-Office `Api.CreateHyperlink` objects. The generated native command uses parser-safe line splitting so multiline content cannot break Apply; If the native hyperlink command is unavailable or rejected, Guiden falls back to the proven raw HTML importer so the answer is still inserted with its anchor tags instead of failing the entire action.
- Returned content is sanitized in the browser to a small HTML allowlist for preview and whole-document apply.
- The editor action list is collapsed behind a compact current-action control so the prompt remains the primary interface; choosing Change opens the full list temporarily.
- Free-form use defaults to read-only Ask. Any document mutation requires an explicit action, preview, target revalidation, and Apply.
- Company-knowledge questions are sent to retrieval without unrelated editor text. Answers fail closed when no relevant chunk is retrieved, and citations are copied only from exact HTTP(S) URLs returned by the retrieval service; model-authored links are discarded.
- Company Knowledge uses verified server metadata when available. On legacy servers it enters a labelled compatibility mode, returns the Guiden answer, preserves only exact HTTP(S) URLs reported in the response without repairing them, and allows insertion after user review.
- All editor actions keep document, sheet, and slide context in the system message while the final user message contains only the user instruction. This preserves the clean query used by Guiden retrieval.
- A request is cancelled if Guiden sends nothing for 60 seconds, so a stalled service never leaves the panel waiting.
- Very long documents (over 120,000 characters) or selections (over 5,000 cells) are cut for read-only questions, with a notice in the preview, and refused for changes, which would otherwise lose the part that was not sent.
- Multi-cell results such as a calculated column or a new table are written in one editor command, so one Undo removes all of it.
- No Nextcloud config change is required.

## Tests

The plugin has no dependencies. The unit and mocked-editor suite runs on Node alone:

```sh
node plugin/cloudcix-guiden/tests/run.js
```

The browser suite opens the real panel in Chromium against a fake Writer editor and a fake Guiden API, and checks what
a person sees: the connect card, toolbar and right-click commands arriving from the editor, previews, Apply, Copy,
Company Knowledge, a provided key and the dark theme. It and the formatting check
need the development tools in `package.json`:

```sh
npm ci && npx playwright install chromium
npm test && npm run test:browser
npm run format:check   # npm run format rewrites the files
```

The editor test (`tests/editor.js`, see its header) checks that Guiden loads in a real Euro-Office container.
GitHub Actions runs all four on every pull request. Manual release QA is still required in Writer, Cells, and Slides
because host API support varies between Euro-Office builds.

## Licence

Apache License 2.0 ([LICENSE](LICENSE)), except the ONLYOFFICE plugin runtime in `runtime/v1`, which keeps its own
GNU AGPL v3 licence. [NOTICE](NOTICE) has the details, including that the licence gives no rights to the Guiden® or
CloudCIX names and marks.
