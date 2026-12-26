// The real runtime gate, compiled with a test's own process stub, so that tests never fake its answer.
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

const compiled = ts.transpileModule(fs.readFileSync(new URL("../app/api/m365/runtime.ts", import.meta.url), "utf8"),
  { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;

export function runtimeModule(process) {
  const context = { exports: {}, process, URL };
  vm.runInNewContext(compiled, context);
  return context.exports;
}
