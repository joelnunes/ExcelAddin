/* global Office, Excel */
const API_BASE = "https://joelnunes.github.io/ExcelAddin/taskpane.html"; // e.g. https://your-worker.yourname.workers.dev

let selectionText = "";
const messages = [];

function el(id){ return document.getElementById(id); }

function setError(msg){
  el("error").textContent = msg || "";
}

function setSelectionPreview(text){
  el("selectionPreview").textContent = text ? `Selected cells:\n${text}` : "";
}

function addMessage(role, content){
  messages.push({ role, content });
  const chat = el("chat");
  const div = document.createElement("div");
  div.className = `msg ${role === "user" ? "user" : "assistant"}`;
  div.textContent = content;
  chat.appendChild(div);
  chat.scrollTop = chat.scrollHeight;
}

async function getSelectionAsText(){
  return Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load(["address", "values"]);
    await context.sync();

    // Convert 2D values array to tab-separated lines
    const lines = range.values.map(row => row.map(v => (v === null || v === undefined) ? "" : String(v)).join("\t"));
    const text = `Range ${range.address}\n` + lines.join("\n");
    return text;
  });
}

async function callApi(userText){
  const payload = {
    message: userText,
    selection: selectionText,
    conversation: messages.slice(-20) // keep short
  };

  const resp = await fetch(`${API_BASE}/api/chat`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload)
  });

  if(!resp.ok){
    const t = await resp.text().catch(() => "");
    throw new Error(`API error ${resp.status}: ${t || resp.statusText}`);
  }

  const data = await resp.json();
  return data.reply || "(no reply)";
}

Office.onReady(async () => {
  setError("");
  el("btnSelection").addEventListener("click", async () => {
    try{
      setError("");
      selectionText = await getSelectionAsText();
      setSelectionPreview(selectionText);
    }catch(e){
      setError("Couldn't read selection. Try selecting a range of cells first.");
    }
  });

  el("btnClear").addEventListener("click", () => {
    selectionText = "";
    setSelectionPreview("");
    setError("");
    el("chat").innerHTML = "";
    messages.length = 0;
  });

  el("composer").addEventListener("submit", async (evt) => {
    evt.preventDefault();
    const box = el("prompt");
    const text = (box.value || "").trim();
    if(!text) return;

    box.value = "";
    setError("");

    addMessage("user", text);

    // Show a placeholder
    const chat = el("chat");
    const thinking = document.createElement("div");
    thinking.className = "msg assistant";
    thinking.textContent = "…";
    chat.appendChild(thinking);
    chat.scrollTop = chat.scrollHeight;

    try{
      const reply = await callApi(text);
      chat.removeChild(thinking);
      addMessage("assistant", reply);
    }catch(e){
      chat.removeChild(thinking);
      setError(e.message || String(e));
    }
  });
});
