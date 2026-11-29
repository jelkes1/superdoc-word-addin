# Office.js to SuperDoc: eight document tasks

Choose by task and host. This is a task map, not an Office.js compatibility layer. Word proxies, SDK targets and review IDs are different. Your application owns identity, authorization, model calls, persistence and human approval.

Pinned source: @superdoc/sdk 2.33.0; browser editor superdoc 2.36.0. SDK recipes execute in test/recipes.native.ts. Office.js snippets are type-checked; native Word execution must be qualified separately.

Read the [shared workflow and limits](SHARED-WORKFLOW.md), [complete SDK recipe source](../src/recipes/sdk.ts) and [Office.js source](../src/recipes/office.ts). Helpers and error handling live in those files. A fragment adapter hold does not mean the native Office.js or SDK capability is absent.

## Find one passage in the current document

Task ID: `find-passage`. Office host: WordApi 1.1.

Word adapter: Read-only; Word proxy and SDK targets are different.

Agent route: superdoc_inspect or superdoc_api_call doc.query.match.

### Office.js

```ts
export async function findPassage(context: Word.RequestContext, text: string) {
  const matches = context.document.body.search(text, { matchCase: true, matchWholeWord: false });
  matches.load("items/text"); await context.sync();
  if (matches.items.length !== 1) throw new Error("Expected one passage. Resolve missing or ambiguous text before editing.");
  return matches.items[0]!;
}
```

### SuperDoc Node.js SDK

```ts
export async function findPassage(document: SuperDocDocument, text: string) {
  const result = await document.query.match({ select: { type: "text", pattern: text }, require: "all" });
  const item = result.items[0];
  if (result.items.length !== 1 || !item || item.matchKind !== "text") throw new Error("Expected one passage. Resolve missing or ambiguous text before editing.");
  return item.target;
}
```

## Propose a replacement as tracked edits

Task ID: `tracked-replacement`. Office host: WordApi 1.4.

Word adapter: Body paragraphs and tables with resolved revision ownership; protected fragments refuse.

Agent route: superdoc_perform_action or superdoc_api_call, enforced tracked.

### Office.js

```ts
export async function replaceTracked(context: Word.RequestContext, text: string, replacement: string) {
  const range = await findPassage(context, text);
  context.document.load("changeTrackingMode"); await context.sync();
  const previous = context.document.changeTrackingMode;
  try {
    context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
    range.insertText(replacement, Word.InsertLocation.replace); await context.sync();
  } finally { context.document.changeTrackingMode = previous; await context.sync(); }
}
```

### SuperDoc Node.js SDK

```ts
export async function replaceTracked(document: SuperDocDocument, text: string, replacement: string): Promise<Awaited<ReturnType<SuperDocDocument["replace"]>>> {
  const target = await findPassage(document, text);
  const result = await document.replace({ target, text: replacement, changeMode: "tracked" });
  assertToolSucceeded(result); return result;
}
```

## Insert a clause with real numbering

Task ID: `numbered-clause`. Office host: WordApi 1.3.

Word adapter: Numbering changes may require unsupported package-wide definitions; do not assume fragment support.

Agent route: superdoc_api_call doc.insert; inspect conversion diagnostics.

### Office.js

```ts
export async function insertNumberedClause(context: Word.RequestContext, clause: string) {
  const paragraph = context.document.body.insertParagraph(clause, Word.InsertLocation.end);
  const list = paragraph.startNewList(); list.setLevelNumbering(0, Word.ListNumbering.arabic); await context.sync();
}
```

### SuperDoc Node.js SDK

```ts
export async function insertNumberedClause(document: SuperDocDocument, clause: string): Promise<Awaited<ReturnType<SuperDocDocument["insert"]>>> {
  const result = await document.insert({ type: "markdown", value: `1. ${clause}`, changeMode: "tracked" });
  assertToolSucceeded(result); return result;
}
```

## Read comments and tracked revisions for the customer's model

Task ID: `review-context`. Office host: WordApi 1.6.

Word adapter: Read-only context is separate from comment mutation, which this adapter refuses.

Agent route: superdoc_api_call doc.comments.list and doc.trackChanges.list.

### Office.js

```ts
export async function readReviewContext(context: Word.RequestContext) {
  const comments = context.document.body.getComments();
  const revisions = context.document.body.getTrackedChanges();
  comments.load("items/id,items/content,items/authorName"); revisions.load("items/author,items/text,items/type"); await context.sync();
  return { comments: comments.toJSON(), revisions: revisions.toJSON() };
}
```

### SuperDoc Node.js SDK

```ts
export async function readReviewContext(document: SuperDocDocument) {
  const comments = [], revisions = [];
  for (let offset = 0; ; offset += 100) {
    const page = await document.comments.list({ offset, limit: 100 });
    if (page.total > 1000) throw new Error("Comment context exceeds this example's budget.");
    comments.push(...page.items);
    if (comments.length >= page.total) break;
    if (!page.items.length || comments.length > 1000) throw new Error("Comment context is incomplete or exceeds this example's budget.");
  }
  for (let offset = 0; ; offset += 100) {
    const page = await document.trackChanges.list({ offset, limit: 100 });
    if (page.total > 1000) throw new Error("Revision context exceeds this example's budget.");
    revisions.push(...page.items);
    if (revisions.length >= page.total) break;
    if (!page.items.length || revisions.length > 1000) throw new Error("Revision context is incomplete or exceeds this example's budget.");
  }
  return { comments, revisions };
}
```

## Update one table cell

Task ID: `table-cell`. Office host: WordApi 1.3.

Word adapter: The containing body table is the fragment unit, not a cell-level Word patch.

Agent route: Only expose direct-only actions through separately authorized application policy.

### Office.js

```ts
export async function changeTableCell(context: Word.RequestContext, row: number, column: number, text: string) {
  const table = context.document.body.tables.getFirst();
  table.getCell(row, column).body.insertText(text, Word.InsertLocation.replace); await context.sync();
}
```

### SuperDoc Node.js SDK

```ts
export async function changeTableCell(document: SuperDocDocument, tableId: string, row: number, column: number, text: string): Promise<Awaited<ReturnType<SuperDocDocument["tables"]["setCellText"]>>> {
  const result = await document.tables.setCellText({ nodeId: tableId, rowIndex: row, columnIndex: column, text });
  assertToolSucceeded(result); return result;
}
```

## Fill one content control by its tag

Task ID: `named-control`. Office host: WordApi 1.1.

Word adapter: Not qualified for content-control fragments; native Office.js remains available in Word.

Agent route: Only expose direct-only actions through separately authorized application policy.

### Office.js

```ts
export async function fillNamedControl(context: Word.RequestContext, tag: string, value: string) {
  const controls = context.document.contentControls.getByTag(tag); controls.load("items/id"); await context.sync();
  if (controls.items.length !== 1) throw new Error("Expected one content control with that tag.");
  controls.items[0]!.insertText(value, Word.InsertLocation.replace); await context.sync();
}
```

### SuperDoc Node.js SDK

```ts
export async function fillNamedControl(document: SuperDocDocument, tag: string, value: string): Promise<Awaited<ReturnType<SuperDocDocument["contentControls"]["text"]["setValue"]>>> {
  const controls = await document.contentControls.list({ tag, limit: 2 });
  const control = controls.items[0];
  if (controls.total !== 1 || !control) throw new Error("Expected one content control with that tag.");
  const result = await document.contentControls.text.setValue({ target: control.target, value });
  assertToolSucceeded(result); return result;
}
```

## Accept or reject a specific revision after human review

Task ID: `decide-revision`. Office host: WordApi 1.6.

Word adapter: Separate human action, never proposal approval; SDK IDs and Word proxies are not interchangeable.

Agent route: Refused by this reference's tracked-only agent policy.

### Office.js

```ts
export async function decideRevision(context: Word.RequestContext, change: Word.TrackedChange, decision: "accept" | "reject") {
  if (decision === "accept") change.accept(); else change.reject(); await context.sync();
}
```

### SuperDoc Node.js SDK

```ts
export async function decideRevision(document: SuperDocDocument, revisionId: string, decision: "accept" | "reject"): Promise<Awaited<ReturnType<SuperDocDocument["trackChanges"]["decide"]>>> {
  const result = await document.trackChanges.decide({ target: { kind: "id", id: revisionId }, decision });
  assertToolSucceeded(result); return result;
}
```

## Save a DOCX and continue at a guarded checkpoint

Task ID: `save-handoff`. Office host: WordApi 1.1 plus CompressedFile 1.1 for desktop export.

Word adapter: Manual snapshot handoff with document identity and revision guard, not live coauthoring.

Agent route: Application owns persistence and file paths; not model-selected.

### Office.js

```ts
export async function saveForHandoff(context: Word.RequestContext) {
  context.document.save(); await context.sync();
  // Export the DOCX with Office.context.document.getFileAsync(Compressed), close
  // its file handle, then save a guarded shared checkpoint. See office/files.ts.
}
```

### SuperDoc Node.js SDK

```ts
export async function saveForHandoff(document: SuperDocDocument, applicationOutputPath: string): Promise<Awaited<ReturnType<SuperDocDocument["save"]>>> {
  return document.save({ out: applicationOutputPath });
}
```

## Official references

- [SuperDoc Node.js SDK](https://docs.superdoc.dev/agents/automation/node-sdk/)
- [Word API programming overview](https://learn.microsoft.com/office/dev/add-ins/word/word-add-ins-programming-overview)
- [WordApi 1.6 requirement set](https://learn.microsoft.com/javascript/api/requirement-sets/word/word-api-1-6-requirement-set)
- [Word content controls](https://learn.microsoft.com/javascript/api/word/word.contentcontrol)

Generate this file with `pnpm task-map`. The same task manifest is intended for maintained HTML/Markdown publication and coverage checks; do not maintain a divergent support table.
