# Use one DOCX workflow in Word and your application

Use Office.js where work belongs inside Word. Use the SuperDoc browser editor
inside your application and the Node.js SDK for document work without an open
Word window. This reference shares application policy and a versioned DOCX
checkpoint between those surfaces. It does not emulate Office.js or provide
production real-time coauthoring.

## Run without a model key

Use Node 22 or later and pnpm 11.28.12. Run `pnpm install --frozen-lockfile`,
`pnpm certs`, then `pnpm dev`. The normal certificate installer may request
permission to trust its localhost development certificate. The server listens
on loopback HTTPS port 3000. Do not expose it to a network or change its host
and origin guards to turn it into a hosted service.

Open <https://localhost:3000/reference.html>. Start the synthetic agreement.
Its payment clause says 60 days. The account policy in `src/server/sample.ts`
requires a 30-day proposal. Preparing a proposal runs deterministic SDK code,
not an LLM. Declining it leaves the source and shared checkpoint unchanged.
Approving it publishes tracked edits. It does not accept those revisions.

To try a model, set `OPENAI_API_KEY` only in the backend environment and restart.
Choose the optional model mode deliberately. The reference currently selects
`gpt-5.4`, disables response storage and automatic SDK retries, and supplies the
same `full` preset and tracked-edit policy to tools, prompt and dispatch.
Your model chooses proposed edits. SuperDoc provides document context,
operations and results. A correct operation does not establish that the model
chose the right wording or completed the user's task.

## Continue in Word

1. Download the shared DOCX and record its checkpoint code.
2. Open that DOCX in desktop Word and sideload the included `manifest.xml`
   using the [normal Office development process](https://learn.microsoft.com/office/dev/add-ins/testing/sideload-office-add-ins-for-testing).
3. Open the SuperDoc task pane. Load the same checkpoint code.
4. Prepare a scripted or optional model proposal. Review it before applying.
5. Approve once. The adapter checks affected Word ranges again, then inserts
   only supported body fragments. Accept or reject tracked changes separately
   with Word's review tools. Save your DOCX.
6. Save a shared checkpoint and load its new code in the browser. Loading is
   an explicit handoff. There is no automatic cross-surface polling.

The fragment bridge requires desktop Word with WordApi 1.5 and
CompressedFile 1.1. Some task-map recipes need higher requirement sets, including
WordApi 1.6 for revision management. Word on the web does not provide the same
compressed DOCX export used by this adapter. Check the actual host before using
an Office API. The recipes do not turn every SDK operation into a supported
Word fragment.

## What is shared

- A stable nonsecret document identity in a custom XML part. It contains no
  model key, policy, customer context or authentication token.
- An application-owned revision number and immutable synthetic policy object
  on the local server.
- A proposal bound to the source capture and revision. SDK targets are resolved
  from that document, not constructed from Word paragraph indices.
- A separate apply reservation and completion receipt. Duplicate completion
  does not apply the proposal again.

Source hashes bind a DOCX response to its request. Word range preconditions use
Word's own OOXML baseline, not a ZIP-byte comparison against that range. The
shared completion additionally checks normalized body structure. The recorded
Word Save As control renamed the custom XML part, renumbered revision IDs,
rounded revision timestamps and removed optional SDK revision extensions.
Identity lookup follows the part's namespace. Handoff comparison allows those
metadata rewrites while retaining text, revision placement, author, formatting
and structure. Word range preconditions are unchanged. Unexpected
serialization differences hold for inspection; they are not silently accepted.

## Limits and recovery

This is a single-operator local reference: eight in-memory sessions, 3 MB per
DOCX, and an hour-long cleanup window for inactive sessions. Restarting loses
session state. Download files before restarting. A session code is an identifier,
not production authentication. There is no telemetry in the local example.
SDK temporary files are removed after each operation. Optional model mode sends
the DOCX content and prompt to the configured model provider.

Stale checkpoint saves refuse. If a range changed during proposal review,
regenerate from the current file. Do not retry after a partial or unknown Word
write. Save the current Word file, download the proposed DOCX and shared
checkpoint, and compare them before starting a new session. The held session
is not automatically reopened. Preserve the original file as recovery input.

The body adapter handles supported paragraphs and tables. Native revision IDs
must resolve to body blocks. Unresolved revision ownership, comments, bookmarks,
protected fragments, headers, footers, sections, styles and unsupported package
changes refuse. A table is a complete table-fragment unit. No automatic
whole-document replacement fallback runs in Word.

Failed tool receipts and incomplete batches abort the proposal session rather
than letting a model summarize partial work as success. Direct-only operations,
including revision acceptance, remain outside the tracked-only agent policy.
Use a separately authorized application action for human review decisions.

## Verification

The [dated native Word evaluation](NATIVE-WORD-QUALIFICATION.md) passed the
shared proposal, separate revision decision, checkpoint save and eight native
Office.js recipes, with five independently reopened outputs. Its source and
host limits are separate from the SDK/browser checks below.

`pnpm typecheck`, `pnpm test`, `pnpm test:native`, `pnpm build`, then
`pnpm exec playwright install chromium webkit` and `pnpm test:browser`.

The native-named SDK suite executes the embedded document runtime, not Microsoft
Word UI. It checks the eight task recipes, saved-output reopen, fragment journal,
tracked-only policy and shared-proposal guards. Browser checks use production
bundles, real SDK operations, tracked DOCX downloads, Chromium desktop/phone and
WebKit phone profiles. They do not establish physical-phone behavior, native
Word compatibility, production authentication, live sync or a performance claim.

Record real Word version, setup, input/output hashes, screenshots and saved
files separately when qualifying Word. Do not promote SDK tests or browser
emulation into a Word claim. The live showcase is a later, separately measured
body-text experiment, not a property of this checkpoint reference.
