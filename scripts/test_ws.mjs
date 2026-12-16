// WebSocket 协议自测（Node 22+ 内置 WebSocket）
const url = process.argv[2] || "ws://127.0.0.1:8765/ws";
const ms = Number(process.argv[3] || 5000);
const ws = new WebSocket(url);
const counts = {};
let evTotal = 0;
let sample = [];
ws.onopen = () => ws.send(JSON.stringify({ type: "load", sinceTs: 0 }));
ws.onmessage = (e) => {
  const m = JSON.parse(e.data);
  counts[m.type] = (counts[m.type] || 0) + 1;
  if (m.type === "config") console.log("config: stations=" + m.config.stations.length);
  if (m.type === "history" || m.type === "events") {
    evTotal += m.events.length;
    if (sample.length < 5) sample.push(...m.events.slice(0, 5 - sample.length));
  }
  if (m.type === "historyDone") console.log("historyDone: baseline=" + Object.keys(m.baseline || {}).length);
};
setTimeout(() => {
  console.log("counts=" + JSON.stringify(counts) + " events=" + evTotal);
  console.log("sample=" + JSON.stringify(sample));
  ws.close();
  process.exit(0);
}, ms);
ws.onerror = (e) => { console.log("ws error " + (e.message || e)); process.exit(1); };
