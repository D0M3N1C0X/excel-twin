// Reads and analyses a workbook away from the page, which stays responsive while a large one is open.
import { check, coverage, lint } from "./engine.js";
import { readBook } from "./book.js";
import { explain } from "./explain.js";

let book = null;                                 // the last workbook opened with "open", which "check" and "explain" go back to
export const tasks = {
  async read({ buffer }) { return readBook(buffer); },
  async open({ buffer }) {
    book = null;
    const data = await readBook(buffer);
    book = data;
    return { data, lint: lint(data.formulas, data.values, data) };
  },
  explain({ name }) { return explain(book, name); },
  check({ layout, reach }) {
    return { r: check(book.values, layout), c: reach ? coverage(book.formulas, layout, null, book) : null };
  },
};

if (typeof WorkerGlobalScope !== "undefined" && self instanceof WorkerGlobalScope) {
  self.addEventListener("message", async ({ data: { id, task, input } }) => {
    try { self.postMessage({ id, result: await tasks[task](input) }); }
    catch (err) { self.postMessage({ id, error: err.message }); }
  });
}
