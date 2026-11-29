import assert from "node:assert/strict";
import { test } from "node:test";
import { createHash } from "node:crypto";
import { zipSync, strToU8 } from "fflate";
import { WorkflowStore } from "../src/server/workflow.js";
import { assertToolSucceeded, assertBoundResourceArguments } from "../src/server/agent-loop.js";
import { createApp } from "../src/server/app.js";
import { unpack } from "../src/ooxml.js";
import { ADDIN_ORIGIN, type RunRequest, type RunResponse } from "../src/contract.js";
import { changedIds } from "../src/server/changes/journal.js";

function result(request: RunRequest): RunResponse { return { requestId: request.requestId, sourceDigest: createHash("sha256").update(Buffer.from(request.documentBase64, "base64")).digest("hex"), documentBase64: request.documentBase64, message: "Read-only proposal", toolsUsed: [], patches: [] }; }
test("revision metadata needs native body ownership; comments and unresolved IDs remain refused", () => {
  const event = { kind: "sidecar" as const, affects: "trackedChange" as const, ids: ["1", "2", "group"] };
  const owners = new Map([ ["1", new Set(["body-a"])], ["2", new Set(["body-a"])], ["group", new Set(["body-a"])] ]);
  assert.deepEqual([...changedIds([event], new Map(), owners)], ["body-a"]);
  assert.throws(() => changedIds([event]), /could not be mapped/);
  assert.throws(() => changedIds([{ kind: "sidecar", affects: "comment", ids: ["1"] }], owners, owners), /not supported/);
});
async function prepare(store: WorkflowStore) { const session = store.create(); await store.propose({ sessionId: session.id, revision: 1, documentBase64: session.documentBase64, mode: "scripted", prompt: "Review" }, async (request) => result(request), new AbortController().signal); return session; }

test("two surfaces cannot overwrite a newer shared checkpoint", () => {
  const store = new WorkflowStore(), session = store.create();
  store.checkpoint(session.id, 1, session.documentBase64);
  assert.throws(() => store.checkpoint(session.id, 1, session.documentBase64), /Revision conflict/);
  assert.equal(session.revision, 2);
});
test("a different DOCX cannot adopt another document's context by supplying its session code", () => {
  const store = new WorkflowStore(), one = store.create(), two = store.create();
  assert.throws(() => store.checkpoint(one.id, 1, two.documentBase64), /does not belong/);
  assert.equal(one.revision, 1);
});
test("declining a proposal never advances or changes the document", async () => {
  const store = new WorkflowStore(), session = await prepare(store), before = session.documentBase64;
  store.stop(session.id, 1, session.proposal!.id, false);
  assert.equal(session.revision, 1); assert.equal(session.documentBase64, before); assert.equal(session.proposal, undefined);
});
test("edits made during review refuse application before taking a lease", async () => {
  const store = new WorkflowStore(), session = await prepare(store);
  const parts = unpack(Buffer.from(session.documentBase64, "base64"));
  parts["word/document.xml"] = strToU8(new TextDecoder().decode(parts["word/document.xml"]).replace("60 days", "90 days"));
  const changed = Buffer.from(zipSync(parts)).toString("base64");
  assert.throws(() => store.reserve(session.id, 1, session.proposal!.id, changed), /changed during review/);
  assert.equal(session.proposal!.state, "review");
});
test("reserve blocks concurrent saves, commit is idempotent, and stale commits are refused", async () => {
  const store = new WorkflowStore(), session = await prepare(store), proposalId = session.proposal!.id;
  const lease = store.reserve(session.id, 1, proposalId, session.documentBase64);
  assert.throws(() => store.checkpoint(session.id, 1, session.documentBase64), /applying/);
  assert.throws(() => store.stop(session.id, 1, proposalId, false), /already started/);
  store.finish(session.id, 1, proposalId, lease);
  store.finish(session.id, 1, proposalId, lease);
  assert.equal(session.revision, 2);
  assert.throws(() => store.finish(session.id, 1, proposalId, crypto.randomUUID()), /does not match/);
});
test("a partial or unknown Word write holds all subsequent writes without automatic retry", async () => {
  const store = new WorkflowStore(), session = await prepare(store), id = session.proposal!.id;
  store.reserve(session.id, 1, id, session.documentBase64);
  store.stop(session.id, 1, id, true);
  assert.throws(() => store.checkpoint(session.id, 1, session.documentBase64), /manual recovery/);
  assert.equal(session.revision, 1);
});
test("failed tool receipts and incomplete batches cannot become successful proposals", () => {
  for (const result of [{ success: false }, { receipt: { success: false } }, { completed: 1, total: 2, receipts: [{ ok: true }] }, { completed: 2, total: 2, receipts: [{ ok: true }, { ok: false }] }, { result: { success: false } }]) assert.throws(() => assertToolSucceeded(result), /failed|incomplete/);
  assert.doesNotThrow(() => assertToolSucceeded({ completed: 2, total: 2, receipts: [{ ok: true }, { ok: true }] }));
  assert.doesNotThrow(() => assertToolSucceeded({ text: '{"success":false}' }));
});
test("model-selected files and network resource parameters refuse, while document text can contain links", () => {
  for (const value of [{src:"https://example.test/image.png"},{calls:[{args:{out:"local.docx"}}]},{args:{source:{kind:"url",url:"https://example.test"}}}]) assert.throws(() => assertBoundResourceArguments(value), /bound document/);
  assert.doesNotThrow(() => assertBoundResourceArguments({texts:["See https://example.test for the terms."]}));
});
test("shared endpoints retain same-origin and host boundaries with no model key", async () => {
  const app = createApp(undefined);
  const request = (origin: string, host: string) => new Request(`${ADDIN_ORIGIN}/api/workflow/create`, { method: "POST", headers: { origin, host, "Content-Type": "application/json" }, body: "{}" });
  assert.equal((await app.fetch(request("https://evil.example", "localhost:3000"))).status, 403);
  assert.equal((await app.fetch(request(ADDIN_ORIGIN, "evil.example"))).status, 403);
  const response = await app.fetch(request(ADDIN_ORIGIN, "localhost:3000"));
  assert.equal(response.status, 200);
  const value = await response.json() as { liveSync: boolean; revision: number; policy: { maxPaymentDays: number } };
  assert.equal(value.liveSync, false); assert.equal(value.revision, 1); assert.equal(value.policy.maxPaymentDays, 30);
});
