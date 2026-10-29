const { invoke } = window.__TAURI__.core;

const $ = (id) => document.getElementById(id);
const list = $("list");
const preview = $("preview");
const status = $("status");
const exportButtons = [$("combined"), $("individual")];

// 同梱フォントを読み込んでから画面を出す（PDF と同じ字形で表示するため）
async function loadFont() {
  try {
    const bytes = await invoke("font");
    const face = new FontFace("MeihyoFont", bytes);
    document.fonts.add(await face.load());
  } finally {
    document.body.classList.remove("loading");
  }
}

function showStatus(kind, text) {
  status.hidden = false;
  status.className = `status ${kind}`;
  status.textContent = text;
}

function tag(cls, text) {
  const span = document.createElement("span");
  span.className = `tag ${cls}`;
  span.textContent = text;
  return span;
}

function renderList(entries) {
  list.replaceChildren();
  entries.forEach((e, i) => {
    const li = document.createElement("li");
    const cell = (cls, text) => {
      const span = document.createElement("span");
      span.className = cls;
      span.textContent = text;
      li.append(span);
    };
    cell("no", i + 1);
    cell("name", e.name || "（名前なし）");
    cell("work", e.work_info);
    const tags = document.createElement("span");
    tags.className = "tags";
    tags.append(e.rinsho ? tag("rinsho", "臨書") : tag("sousaku", "創作"));
    if (e.resubmission) tags.append(tag("resub", e.resubmission === "再提出" ? "再提出" : `再提出 ${e.resubmission}`));
    li.append(tags);
    li.addEventListener("click", () => select(i, e.name));
    list.append(li);
  });
}

async function select(index, name) {
  [...list.children].forEach((li, i) => li.classList.toggle("selected", i === index));
  $("preview-title").textContent = `プレビュー：${name}`;
  preview.classList.remove("empty");
  preview.innerHTML = await invoke("preview", { index });
}

$("csv").addEventListener("change", async (ev) => {
  const file = ev.target.files[0];
  ev.target.value = ""; // 同じファイルを選び直せるように
  if (!file) return;
  try {
    const data = Array.from(new Uint8Array(await file.arrayBuffer()));
    const entries = await invoke("load_csv", { data });
    $("file-info").textContent = `${file.name}　—　${entries.length} 名分を読み込みました`;
    renderList(entries);
    exportButtons.forEach((b) => (b.disabled = false));
    status.hidden = true;
    await select(0, entries[0].name);
  } catch (err) {
    showStatus("ng", `読み込めませんでした：${err}`);
  }
});

async function runExport(command, done) {
  exportButtons.forEach((b) => (b.disabled = true));
  showStatus("busy", "PDF を作成しています…");
  try {
    const path = await invoke(command);
    if (path) showStatus("ok", `${done}\n${path}`);
    else status.hidden = true; // キャンセル
  } catch (err) {
    showStatus("ng", `失敗しました：${err}`);
  } finally {
    exportButtons.forEach((b) => (b.disabled = false));
  }
}

$("combined").addEventListener("click", () => runExport("export_combined", "保存しました："));
$("individual").addEventListener("click", () => runExport("export_individual", "人数分の PDF を保存しました："));

loadFont();
