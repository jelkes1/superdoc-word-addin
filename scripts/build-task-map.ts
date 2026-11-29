import { readFile, writeFile } from "node:fs/promises";
import ts from "typescript";

const manifest = JSON.parse(await readFile("recipes/tasks.json", "utf8")) as { sdkVersion: string; browserVersion: string; tasks: Array<{id:string;function:string;goal:string;officeRequirement:string;adapter:string;agent:string}> };
function functions(source: string) {
  const file = ts.createSourceFile("recipes.ts", source, ts.ScriptTarget.Latest, true);
  return new Map(file.statements.filter(ts.isFunctionDeclaration).filter((node) => node.name).map((node) => [node.name!.text, source.slice(node.getStart(file), node.end)]));
}
const sdk = functions(await readFile("src/recipes/sdk.ts", "utf8"));
const office = functions(await readFile("src/recipes/office.ts", "utf8"));
const text = ["# Office.js to SuperDoc: eight document tasks", "", "Choose by task and host. This is a task map, not an Office.js compatibility layer. Word proxies, SDK targets and review IDs are different. Your application owns identity, authorization, model calls, persistence and human approval.", "", `Pinned source: @superdoc/sdk ${manifest.sdkVersion}; browser editor superdoc ${manifest.browserVersion}. SDK recipes execute in test/recipes.native.ts. Office.js snippets are type-checked; native Word execution must be qualified separately.`, "", "Read the [shared workflow and limits](SHARED-WORKFLOW.md), [complete SDK recipe source](../src/recipes/sdk.ts) and [Office.js source](../src/recipes/office.ts). Helpers and error handling live in those files. A fragment adapter hold does not mean the native Office.js or SDK capability is absent.", ""];
for (const task of manifest.tasks) {
  const a = sdk.get(task.function), b = office.get(task.function);
  if (!a || !b) throw new Error(`Missing task source: ${task.id}`);
  text.push(`## ${task.goal}`, "", `Task ID: \`${task.id}\`. Office host: ${task.officeRequirement}.`, "", `Word adapter: ${task.adapter}.`, "", `Agent route: ${task.agent}.`, "", "### Office.js", "", "```ts", b, "```", "", "### SuperDoc Node.js SDK", "", "```ts", a, "```", "");
}
text.push("## Official references", "", "- [SuperDoc Node.js SDK](https://docs.superdoc.dev/agents/automation/node-sdk/)", "- [Word API programming overview](https://learn.microsoft.com/office/dev/add-ins/word/word-add-ins-programming-overview)", "- [WordApi 1.6 requirement set](https://learn.microsoft.com/javascript/api/requirement-sets/word/word-api-1-6-requirement-set)", "- [Word content controls](https://learn.microsoft.com/javascript/api/word/word.contentcontrol)", "", "Generate this file with `pnpm task-map`. The same task manifest is intended for maintained HTML/Markdown publication and coverage checks; do not maintain a divergent support table.", "");
await writeFile("docs/OFFICEJS-TASK-MAP.md", text.join("\n"));
