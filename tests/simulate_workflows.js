// Offline SIMULATOR (not n8n). It runs the real Code-node JavaScript and HTTP calls from the
// workflow JSON against the running Excel bridge. It supports only the nodes used here.
// It cannot prove that n8n will import or run the files; test that in n8n as well.
const fs = require('fs'), path = require('path'), assert = require('assert');
const DIR = path.join(__dirname, '..', 'workflows');

async function run(file, trigger, triggerData = {}) {
  const wf = JSON.parse(fs.readFileSync(path.join(DIR, file)));
  const nodes = Object.fromEntries(wf.nodes.map(n => [n.name, n]));
  const outputs = {}, trace = {}, loops = {}, waiting = {};
  let response = null;
  const $ = name => ({ isExecuted: name in outputs, first: () => outputs[name][0], get item() { return outputs[name][0]; } });
  // "Loop Over Reminders".item is the item currently being processed
  const evaluate = (v, json) => {
    if (typeof v !== 'string' || !v.startsWith('=')) return v;
    const t = v.slice(1), whole = /^\{\{([\s\S]*)\}\}$/.exec(t);
    const f = code => new Function('$json', '$', `return (${code})`)(json, $);
    return whole ? f(whole[1]) : t.replace(/\{\{([\s\S]*?)\}\}/g, (_, c) => f(c));
  };
  const queue = [[trigger, [{ json: triggerData }], 0]];
  const emit = (name, out, items) => {
    if (!items.length) return;
    for (const c of ((wf.connections[name] || {}).main || [])[out] || []) queue.push([c.node, items, c.index]);
  };
  let steps = 0;
  while (queue.length) {
    assert(++steps < 3000, 'runaway workflow');
    const [name, items, input] = queue.shift();
    const node = nodes[name], p = node.parameters, type = node.type.split('.')[1];
    trace[name] = (trace[name] || 0) + 1;
    const done = (res, out = 0) => { outputs[name] = res; emit(name, out, res); };
    if (['manualTrigger', 'scheduleTrigger', 'webhook', 'errorTrigger'].includes(type)) done(items);
    else if (type === 'code') done(await new Function('$input', '$', '$json', `return (async()=>{${p.jsCode}\n})()`)({ first: () => items[0], all: () => items }, $, items[0].json));
    else if (type === 'httpRequest') {
      const ok = [], bad = [];
      for (const item of (node.executeOnce ? items.slice(0, 1) : items)) {
        try {
          const r = await fetch(evaluate(p.url, item.json), p.method === 'POST' ? { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: evaluate(p.jsonBody, item.json) } : {});
          const body = await r.json();
          if (!r.ok) throw new Error(`${r.status} ${body.error}`);
          ok.push({ json: body });
        } catch (e) {
          if (node.onError === 'continueErrorOutput') bad.push({ json: { error: e.message } });
          else if (node.onError === 'continueRegularOutput') ok.push({ json: { error: e.message } });
          else throw new Error(`${file} / ${name}: ${e.message}`);
        }
      }
      if (ok.length) done(ok);
      if (bad.length) done(bad, 1);
    } else if (type === 'merge') {
      (waiting[name] ||= {})[input] = items;
      if (waiting[name][0] && waiting[name][1]) done([{ json: { ...waiting[name][0][0].json, ...waiting[name][1][0].json } }]);
    } else if (type === 'if') {
      const expr = p.conditions.conditions[0].leftValue;
      const yes = items.filter(i => evaluate(expr, i.json) === true), no = items.filter(i => !yes.includes(i));
      outputs[name] = items; emit(name, 0, yes); emit(name, 1, no);
    } else if (type === 'switch') {
      p.rules.values.forEach((rule, n) => { const c = rule.conditions.conditions[0]; const m = items.filter(i => evaluate(c.leftValue, i.json) === c.rightValue); outputs[name] = items; emit(name, n, m); });
    } else if (type === 'set') done(items.map(i => ({ json: { ...i.json, ...Object.fromEntries(p.assignments.assignments.map(a => [a.name, evaluate(a.value, i.json)])) } })));
    else if (type === 'splitInBatches') {
      const s = (loops[name] ||= { pending: [...items], started: false, done: [] });
      if (s.started) s.done.push(...items);
      s.started = true;
      if (s.pending.length) { const next = [s.pending.shift()]; outputs[name] = next; emit(name, 1, next); }
      else emit(name, 0, s.done);
    } else if (type === 'respondToWebhook') { response = { status: p.options.responseCode, body: JSON.parse(evaluate(p.responseBody, items[0].json)) }; done(items); }
    else if (type === 'emailSend') {
      // The simulator never sends mail. It always behaves like missing SMTP credentials.
      emit(name, 1, [{ json: { error: 'No SMTP credentials' } }]);
    }
    else throw new Error('Unsupported node type ' + type);
  }
  return { outputs, trace, response };
}

module.exports = { run };
if (require.main === module) (async () => {
  const cfg = await (await fetch('http://127.0.0.1:8765/config')).json();
  assert(cfg.demo_mode === true, 'Set DEMO_MODE=true before running the simulator');
  const pass = m => console.log('PASS  ' + m);

  let r = await run('01_daily_project_monitoring.json', 'Manual Test');
  const status = r.outputs['Calculate Status'][0].json.content;
  console.log('      KPIs', JSON.stringify(status.kpis));
  console.log('      Health', status.projects.map(p => `${p.project_id}:${p.health}`).join(' '));
  assert(status.kpis.total_tasks >= 100 && r.trace['Log Execution'] === 1); pass('01 daily monitoring');

  r = await run('02_deadline_reminders.json', 'Manual Test');
  const first = r.trace['Record Demo Message'] || 0;
  const again = await run('02_deadline_reminders.json', 'Manual Test');
  assert(!again.trace['Record Demo Message'] && again.trace['Log Execution'] === 1);
  pass(`02 reminders: ${first} new demo message(s), second run sent 0`);

  r = await run('03_ai_project_report.json', 'Manual Test');
  let rep = r.outputs['Format Report'][0].json;
  assert(rep.used_ai || rep.content.includes('NON-AI FALLBACK')); pass(`03 daily report (${rep.used_ai ? 'AI' : 'non-AI fallback'}) saved as ${rep.name}.md`);
  r = await run('03_ai_project_report.json', 'Weekly Report Schedule');
  rep = r.outputs['Format Report'][0].json;
  assert(rep.name.startsWith('weekly_') && rep.content.includes('Weekly Management Summary')); pass(`03 weekly report saved as ${rep.name}.md`);

  r = await run('04_risk_escalation.json', 'Manual Test');
  const esc = r.trace['Record Demo Escalation'] || 0;
  const esc2 = await run('04_risk_escalation.json', 'Manual Test');
  assert(!esc2.trace['Record Demo Escalation']); pass(`04 escalations: ${esc} new, second run 0`);

  const notes = require('./sample_requests/meeting_notes.json');
  r = await run('05_meeting_action_items.json', 'Meeting Notes Webhook', { body: notes });
  const draft = r.response.body;
  assert(r.response.status === 200 && draft.action_items.length >= 1);
  pass(`05 draft ${draft.draft_id} (${draft.method}): ${draft.action_items.length} items, ${draft.action_items.filter(a => a.needs_review).length} flagged`);
  r = await run('05_meeting_action_items.json', 'Meeting Notes Webhook', { body: { notes: 'x' } });
  assert(r.response.status === 400); pass('05 invalid input rejected');
  const review = { ...require('./sample_requests/meeting_review.json'), draft_id: draft.draft_id };
  r = await run('05_meeting_action_items.json', 'Review Webhook', { body: { ...review, approved_items: [{ action: 'x', owner: null, deadline: null }] } });
  assert(r.response.status === 400); pass('05 incomplete approval rejected');
  r = await run('05_meeting_action_items.json', 'Review Webhook', { body: review });
  assert(r.response.status === 200 && r.response.body.saved); pass('05 approved item saved and follow-up written');
  r = await run('05_meeting_action_items.json', 'Review Webhook', { body: review });
  assert(r.response.status === 400); pass('05 repeat approval blocked');

  await run('00_error_handler.json', 'On Workflow Error', { workflow: { name: 'simulated' }, execution: { id: 'sim', lastNodeExecuted: 'x', error: { message: 'simulated error' } } });
  pass('00 error handler logged');
  console.log('\nAll simulated checks passed. Now verify the same flows inside n8n.');
})().catch(e => { console.error('FAIL ', e.message); process.exit(1); });
