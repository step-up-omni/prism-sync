// Runs the Prism Sync engine off the UI thread. No network access is used here.
import { prepare, execute, publicView } from "./engine/migrate.js";
import { reportHtml } from "./engine/report.js";
let ctx = null;
self.onmessage = async ({ data }) => {
  const stage = (s) => self.postMessage({ type: "stage", stage: s });
  try {
    if (data.cmd === "prepare") {
      ctx = { tpl: data.template, name: data.name };
      const res = await prepare(data.bytes, data.template, data.profiles, { onStage: stage }); ctx.res = res;
      const view = publicView(res); view.ok = false;
      self.postMessage({ type: "prepared", result: view });
    } else if (data.cmd === "execute") {
      const { result, bytes } = await execute(ctx.res, ctx.tpl, { acknowledged: !!data.ack, boost: data.boost, keyChoice: data.keyChoice, legacy: data.legacy, onStage: stage });
      const outName = data.outName; const report = reportHtml(result, { fileName: ctx.name, outName, when: new Date() });
      self.postMessage({ type: "done", result, bytes, report }, bytes ? [bytes.buffer] : []);
    }
  } catch (e) { self.postMessage({ type: "error", message: String(e && e.message || e), stack: String(e && e.stack || "") }); }
};
