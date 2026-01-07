// Mati • Estudio (MVP sin servidor) — v5
// ✅ Solo Excel (.xls/.xlsx) • ✅ Lecturas embebidas • ✅ Explicación por pregunta
// ✅ Modo evaluación (sin “correcto/incorrecto” durante el quiz)
// ✅ Gamificación: Ahorcado / Carrera / Batalla (héroe tipo “Saiyajin” + monstruo) + sonidos opcionales
//
// Importante (anti “ensayo y error”):
// - Por defecto, cuando Mati avanza, la respuesta queda BLOQUEADA (no se puede cambiar).

const DEFAULTS = {
  kidName: "Mati",
  sessionSize: 15,
  medalsMode: "per_correct",
  gameMode: "battle",
  maxMistakes: 5,
  lockMode: "on",
  soundMode: "on"
};

// ---------- Helpers ----------
function $(id){ return document.getElementById(id); }

function showToast(msg, kind="good"){
  const t = $("toast");
  t.textContent = msg;
  t.classList.remove("hidden","good","bad");
  t.classList.add(kind === "good" ? "good" : "bad");
  clearTimeout(showToast._timer);
  showToast._timer = setTimeout(()=> t.classList.add("hidden"), 1800);
}

function normalizeText(s){
  return (s ?? "")
    .toString()
    .trim()
    .toLowerCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g,"")
    .replace(/[\s\-]+/g," ");
}

function splitOptions(raw){
  const s = (raw ?? "").toString().trim();
  if(!s) return [];
  return s.split("|").map(x=>x.trim()).filter(Boolean);
}

function parseAnswerList(raw){
  const s = (raw ?? "").toString().trim();
  if(!s) return [];
  if(s.includes("|")) return s.split("|").map(x=>x.trim()).filter(Boolean);
  if(s.includes(",")) return s.split(",").map(x=>x.trim()).filter(Boolean);
  return [s];
}

function uniq(arr){ return Array.from(new Set(arr)); }

function shuffle(arr){
  const a = arr.slice();
  for(let i=a.length-1;i>0;i--){
    const j = Math.floor(Math.random()*(i+1));
    [a[i],a[j]]=[a[j],a[i]];
  }
  return a;
}

function safeInt(v, fallback=1){
  const n = parseInt(v, 10);
  return Number.isFinite(n) ? n : fallback;
}

function clamp(n, a, b){ return Math.max(a, Math.min(b, n)); }

function compressToUrl(obj){
  return LZString.compressToEncodedURIComponent(JSON.stringify(obj));
}
function decompressFromUrl(encoded){
  const json = LZString.decompressFromEncodedURIComponent(encoded);
  if(!json) return null;
  return JSON.parse(json);
}

function escapeHtml(str){
  return (str ?? "").toString()
    .replaceAll("&","&amp;")
    .replaceAll("<","&lt;")
    .replaceAll(">","&gt;")
    .replaceAll('"',"&quot;")
    .replaceAll("'","&#039;");
}

function getHashRoute(){
  const h = location.hash || "#/";
  const [pathPart, queryPart] = h.replace(/^#/, "").split("?");
  const path = pathPart || "/";
  const params = new URLSearchParams(queryPart || "");
  return { path, params };
}

function setActiveNav(route){
  const map = { "/crear":"navCrear", "/hacer":"navHacer", "/reporte":"navReporte" };
  ["navCrear","navHacer","navReporte"].forEach(id => $(id)?.classList.remove("active"));
  const id = map[route] || null;
  if(id && $(id)) $(id).classList.add("active");
}

function showView(which){
  ["viewCrear","viewHacer","viewReporte","viewEmpty"].forEach(v => $(v)?.classList.add("hidden"));
  $(which)?.classList.remove("hidden");
}

async function shareText(text){
  try{
    if(navigator.share){
      await navigator.share({ text });
      showToast("Compartido ✅", "good");
      return;
    }
  }catch(e){}
  try{
    await navigator.clipboard.writeText(text);
    showToast("Mensaje copiado ✅", "good");
  }catch(e){
    showToast("No se pudo copiar. Intenta manual.", "bad");
  }
}

// ---------- Simple sound (WebAudio) ----------
let audioCtx = null;
let soundEnabled = true;

function ensureAudio(){
  if(audioCtx) return audioCtx;
  audioCtx = new (window.AudioContext || window.webkitAudioContext)();
  return audioCtx;
}

function beep(type){
  if(!soundEnabled) return;
  try{
    const ctx = ensureAudio();
    const t0 = ctx.currentTime;
    const o = ctx.createOscillator();
    const g = ctx.createGain();
    o.connect(g); g.connect(ctx.destination);

    if(type === "ok"){
      o.frequency.setValueAtTime(660, t0);
      o.frequency.exponentialRampToValueAtTime(880, t0 + 0.08);
    }else if(type === "bad"){
      o.frequency.setValueAtTime(220, t0);
      o.frequency.exponentialRampToValueAtTime(160, t0 + 0.10);
    }else if(type === "win"){
      o.frequency.setValueAtTime(523, t0);
      o.frequency.setValueAtTime(659, t0 + 0.08);
      o.frequency.setValueAtTime(784, t0 + 0.16);
    }else{
      o.frequency.setValueAtTime(440, t0);
    }

    g.gain.setValueAtTime(0.0001, t0);
    g.gain.exponentialRampToValueAtTime(0.12, t0 + 0.02);
    g.gain.exponentialRampToValueAtTime(0.0001, t0 + 0.18);

    o.start(t0);
    o.stop(t0 + 0.19);
  }catch(e){}
}


// ---------- Sprites (PNG) ----------
const SPRITES = {
  hero: new Image(),
  monster: new Image(),
  car: new Image(),
  ready: false
};
SPRITES.hero.src = "./assets/hero.png";
SPRITES.monster.src = "./assets/monster.png";
SPRITES.car.src = "./assets/car.png";
Promise.all([
  new Promise(res=> SPRITES.hero.onload = res),
  new Promise(res=> SPRITES.monster.onload = res),
  new Promise(res=> SPRITES.car.onload = res),
]).then(()=>{ SPRITES.ready = true; try{ renderGame(true); }catch(e){} });

// ---------- Excel parsing ----------
async function parseExcelFile(file){
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type:"array" });

  const sheetNames = wb.SheetNames.map(s=>s.toString());
  const sEj = sheetNames.find(n => normalizeText(n) === "ejercicios");
  const sLe = sheetNames.find(n => normalizeText(n) === "lecturas");

  if(!sEj || !sLe){
    throw new Error("El Excel debe tener 2 hojas: EJERCICIOS y LECTURAS.");
  }

  const ejerciciosRaw = XLSX.utils.sheet_to_json(wb.Sheets[sEj], { defval:"" });
  const lecturasRaw  = XLSX.utils.sheet_to_json(wb.Sheets[sLe], { defval:"" });
  return { ejerciciosRaw, lecturasRaw };
}

function normalizeRowKeys(row){
  const out = {};
  for(const k of Object.keys(row || {})){
    out[normalizeText(k)] = row[k];
  }
  if(out["id lectura"] !== undefined && out["id_lectura"] === undefined) out["id_lectura"] = out["id lectura"];
  if(out["idlectura"] !== undefined && out["id_lectura"] === undefined) out["id_lectura"] = out["idlectura"];
  if(out["id lectura"] !== undefined) delete out["id lectura"];
  return out;
}

function getVal(row, key){ return (row[key] ?? "").toString().trim(); }

function coerceEjercicio(r){
  return {
    id: getVal(r, "id"),
    tema: getVal(r, "tema"),
    tipo: getVal(r, "tipo"),
    enunciado: getVal(r, "enunciado"),
    opciones: getVal(r, "opciones"),
    respuesta: getVal(r, "respuesta"),
    explicacion: getVal(r, "explicacion"),
    puntos: safeInt(r["puntos"], 1),
    dificultad: safeInt(r["dificultad"], 1),
    id_lectura: getVal(r, "id_lectura")
  };
}
function coerceLectura(r){
  return { id_lectura: getVal(r,"id_lectura"), titulo:getVal(r,"titulo"), texto:getVal(r,"texto") };
}
function requiredCols(rowsNorm, colsNorm){
  const keys = rowsNorm.length ? Object.keys(rowsNorm[0]) : [];
  return colsNorm.filter(c => !keys.includes(c));
}

// ---------- Creator ----------
let creator = { ejercicios: [], lecturas: [], loaded:false };

function buildDynamicFilters(){
  const temas = uniq(creator.ejercicios.map(q=>q.tema).filter(Boolean)).sort((a,b)=>a.localeCompare(b));
  const diffs = uniq(creator.ejercicios.map(q=>q.dificultad).filter(Boolean)).sort((a,b)=>a-b);

  const temasBox = $("temasBox");
  const diffsBox = $("diffsBox");
  temasBox.innerHTML = "";
  diffsBox.innerHTML = "";

  if(!temas.length){
    temasBox.innerHTML = `<span class="muted">No se detectaron temas.</span>`;
  }else{
    temas.forEach(t=>{
      const lab = document.createElement("label");
      lab.className = "chip";
      lab.innerHTML = `<input type="checkbox" class="tema" value="${escapeHtml(t)}" checked /> ${escapeHtml(t)}`;
      temasBox.appendChild(lab);
    });
  }

  if(!diffs.length){
    diffsBox.innerHTML = `<span class="muted">No se detectó dificultad.</span>`;
  }else{
    diffs.forEach(d=>{
      const lab = document.createElement("label");
      lab.className = "chip";
      lab.innerHTML = `<input type="checkbox" class="diff" value="${d}" checked /> ${d}`;
      diffsBox.appendChild(lab);
    });
  }
}

function updateCreatorButtons(){
  const ok = creator.loaded && creator.ejercicios.length > 0;
  $("btnPreview").disabled = !ok;
  $("btnGenerate").disabled = !ok;
}

function getSelectedTemas(){
  return Array.from(document.querySelectorAll("input.tema:checked")).map(x=>x.value);
}
function getSelectedDiffs(){
  return Array.from(document.querySelectorAll("input.diff:checked")).map(x=>parseInt(x.value,10));
}

function buildSessionPayload(){
  const kidName = ($("kidName").value || DEFAULTS.kidName).trim() || DEFAULTS.kidName;
  const sessionSize = safeInt($("sessionSize").value, DEFAULTS.sessionSize);
  const doShuffle = $("shuffleMode").value === "on";

  const gameMode = ($("gameMode")?.value || DEFAULTS.gameMode);
  const maxMistakes = safeInt($("maxMistakes")?.value, DEFAULTS.maxMistakes);
  const lockMode = ($("lockMode")?.value || DEFAULTS.lockMode);
  const soundMode = ($("soundMode")?.value || DEFAULTS.soundMode);

  const temas = getSelectedTemas();
  const diffs = getSelectedDiffs();

  const pool = creator.ejercicios
    .filter(q => temas.length ? temas.includes(q.tema) : true)
    .filter(q => diffs.length ? diffs.includes(q.dificultad) : true)
    .filter(q => q.id && q.enunciado && q.tipo);

  const ordered = doShuffle ? shuffle(pool) : pool.slice();
  const chosen = ordered.slice(0, sessionSize);

  const needed = uniq(chosen.map(q=>q.id_lectura).filter(Boolean));
  const readings = {};
  creator.lecturas.forEach(r=>{
    if(needed.includes(r.id_lectura)){
      readings[r.id_lectura] = { titulo:r.titulo, texto:r.texto };
    }
  });

  return {
    v: 5,
    createdAt: new Date().toISOString(),
    kidName,
    sessionSize: chosen.length,
    medalsMode: DEFAULTS.medalsMode,
    game: { mode: gameMode, maxMistakes, lockMode, soundMode },
    readings,
    questions: chosen
  };
}

function renderPreview(payload){
  $("previewBox").classList.remove("hidden");
  const temas = uniq(payload.questions.map(q=>q.tema));
  const gm = payload.game?.mode || "none";
  $("previewMeta").textContent = `Preguntas: ${payload.questions.length} • Temas: ${temas.join(", ")} • Juego: ${gm}`;

  const list = $("previewList");
  list.innerHTML = "";

  payload.questions.forEach((q,i)=>{
    const div = document.createElement("div");
    div.className = "previewItem";

    const meta = document.createElement("div");
    meta.className = "previewMeta";
    meta.innerHTML = `
      <span class="badge">${escapeHtml(q.tema)}</span>
      <span class="badge">Tipo: ${escapeHtml(q.tipo)}</span>
      <span class="badge">Dificultad: ${q.dificultad}</span>
      <span class="badge">Puntos: ${q.puntos}</span>
      ${q.id_lectura ? `<span class="badge">Lectura: ${escapeHtml(q.id_lectura)}</span>` : ""}
      ${q.explicacion ? `<span class="badge">Con explicación</span>` : ""}
    `;

    let reading = "";
    if(q.id_lectura && payload.readings?.[q.id_lectura]){
      const r = payload.readings[q.id_lectura];
      const excerpt = (r.texto || "").slice(0, 160) + ((r.texto||"").length>160 ? "..." : "");
      reading = `
        <div class="readingBox" style="margin-top:10px">
          <div class="readingTitle">📖 ${escapeHtml(r.titulo || "Lectura")}</div>
          <div class="readingText">${escapeHtml(excerpt)}</div>
        </div>
      `;
    }

    let exp = "";
    if(q.explicacion){
      exp = `
        <details class="explainBox">
          <summary>Ver explicación</summary>
          <div class="explainText">${escapeHtml(q.explicacion)}</div>
        </details>
      `;
    }

    div.innerHTML = `<div class="qTitle">${i+1}. ${escapeHtml(q.enunciado)}</div>`;
    div.appendChild(meta);
    if(reading) div.insertAdjacentHTML("beforeend", reading);
    if(exp) div.insertAdjacentHTML("beforeend", exp);
    list.appendChild(div);
  });
}

async function loadFromExcel(file){
  const { ejerciciosRaw, lecturasRaw } = await parseExcelFile(file);
  const eNorm = ejerciciosRaw.map(normalizeRowKeys);
  const lNorm = lecturasRaw.map(normalizeRowKeys);

  const missingE = requiredCols(eNorm, ["id","tema","tipo","enunciado","opciones","respuesta","explicacion","puntos","dificultad","id_lectura"]);
  const missingL = requiredCols(lNorm, ["id_lectura","titulo","texto"]);
  if(missingE.length) throw new Error(`En EJERCICIOS faltan columnas: ${missingE.join(", ")}`);
  if(missingL.length) throw new Error(`En LECTURAS faltan columnas: ${missingL.join(", ")}`);

  creator.ejercicios = eNorm.map(coerceEjercicio).filter(r=>r.id);
  creator.lecturas = lNorm.map(coerceLectura).filter(r=>r.id_lectura);
  creator.loaded = true;

  buildDynamicFilters();
  updateCreatorButtons();
  showToast(`Excel cargado: ${creator.ejercicios.length} preguntas • ${creator.lecturas.length} lecturas`, "good");
}

async function initCreator(){
  $("kidName").value = DEFAULTS.kidName;
  $("sessionSize").value = DEFAULTS.sessionSize;
  if($("gameMode")) $("gameMode").value = DEFAULTS.gameMode;
  if($("maxMistakes")) $("maxMistakes").value = DEFAULTS.maxMistakes;
  if($("lockMode")) $("lockMode").value = DEFAULTS.lockMode;
  if($("soundMode")) $("soundMode").value = DEFAULTS.soundMode;

  $("fileExcel").addEventListener("change", async (e)=>{
    const file = e.target.files?.[0];
    if(!file) return;
    try{
      await loadFromExcel(file);
    }catch(err){
      console.error(err);
      creator.loaded = false;
      creator.ejercicios = [];
      creator.lecturas = [];
      updateCreatorButtons();
      showToast(err.message || "Error cargando Excel.", "bad");
    }
  });

  $("btnPreview").addEventListener("click", ()=>{
    try{
      const payload = buildSessionPayload();
      if(payload.questions.length === 0){
        showToast("No hay preguntas para esos filtros.", "bad");
        return;
      }
      renderPreview(payload);
    }catch(err){
      console.error(err);
      showToast("Error creando la previsualización.", "bad");
    }
  });

  $("btnGenerate").addEventListener("click", ()=>{
    try{
      const payload = buildSessionPayload();
      if(payload.questions.length === 0){
        showToast("No hay preguntas para esos filtros.", "bad");
        return;
      }
      const encoded = compressToUrl(payload);
      const url = `${location.origin}${location.pathname}#/hacer?d=${encoded}`;
      $("shareUrl").value = url;
      $("btnOpenLink").href = url;
      $("shareBox").classList.remove("hidden");
      showToast("Link generado ✅", "good");
    }catch(err){
      console.error(err);
      showToast("Error generando link.", "bad");
    }
  });

  $("btnShareTask").addEventListener("click", async ()=>{
    const kidName = ($("kidName").value || DEFAULTS.kidName).trim() || DEFAULTS.kidName;
    const url = $("shareUrl").value;
    if(!url){
      showToast("Genera el link primero.", "bad");
      return;
    }
    const msg = `Hola ${kidName} 👋\nAquí está tu sesión de estudio 🏅\n\n${url}\n\nCuando termines, envíame el reporte 😊`;
    await shareText(msg);
  });
}

// ---------- Task Mode ----------
let task = null;
let state = null;
let lastReportUrl = "";

// Game runtime
let gameRuntime = null;
let rafId = null;

function initTaskFromPayload(payload){
  task = payload;
  const total = payload.questions.length;

  const gm = payload.game?.mode || "none";
  const maxMistakes = safeInt(payload.game?.maxMistakes, DEFAULTS.maxMistakes);
  const lockMode = (payload.game?.lockMode || "on");
  const sMode = (payload.game?.soundMode || "on");

  soundEnabled = (sMode === "on");

  state = {
    idx: 0,
    startedAt: new Date().toISOString(),
    answers: payload.questions.map(q => ({ id:q.id, value:null, locked:false, isCorrect:null })),
    lockMode
  };

  gameRuntime = {
    mode: gm,
    maxMistakes: clamp(maxMistakes, 1, 10),
    mistakes: 0,
    correct: 0,
    answered: 0,
    total,
    // battle specific
    heroEnergy: 100,
    monsterEnergy: 100,
    lastEvent: null,      // "ok" | "bad"
    lastEventAt: 0
  };

  $("taskTitle").textContent = `Hola, ${payload.kidName} 👋`;
  $("taskSubtitle").textContent = `Sesión de ${total} ejercicios. ¡Tú puedes!`;
  $("medalsCount").textContent = "🏅 ?";

  $("finishBox").classList.add("hidden");
  $("reportBox").classList.add("hidden");

  initGameUI();
  renderQuestion();
  renderGame(true);
  startGameLoopIfNeeded();
}

function currentQ(){ return task.questions[state.idx]; }

function setNavButtons(){
  $("btnPrev").disabled = state.idx === 0;

  const a = state.answers[state.idx];
  const v = a?.value;
  const has = v !== null && normalizeText(v).length > 0;
  $("btnNext").disabled = !has;

  $("progressText").textContent = `${state.idx+1}/${task.questions.length}`;
}

function renderReadingIfAny(q){
  if(!q.id_lectura) return "";
  const r = task.readings?.[q.id_lectura];
  if(!r) return "";
  return `
    <div class="readingBox">
      <div class="readingTitle">📖 ${escapeHtml(r.titulo || "Lectura")}</div>
      <div class="readingText">${escapeHtml(r.texto || "")}</div>
    </div>
  `;
}

function renderExplanationIfAny(q){
  if(!q.explicacion) return "";
  return `
    <details class="explainBox">
      <summary>Ver explicación</summary>
      <div class="explainText">${escapeHtml(q.explicacion)}</div>
    </details>
  `;
}

function renderQuestion(){
  const q = currentQ();
  const a = state.answers[state.idx];

  const meta = `
    <div class="qMeta">
      <span class="badge">${escapeHtml(q.tema)}</span>
      <span class="badge">Dificultad: ${q.dificultad}</span>
      <span class="badge">Puntos: ${q.puntos}</span>
    </div>
  `;
  const reading = renderReadingIfAny(q);
  const explanation = renderExplanationIfAny(q);

  const opts = splitOptions(q.opciones);
  const prevVal = a?.value;

  const disabledAttr = (state.lockMode === "on" && a?.locked) ? "disabled" : "";

  let body = "";
  if(q.tipo === "unica"){
    body = `
      <div class="qOptions">
        ${opts.map(o=>`
          <label class="opt">
            <input type="radio" name="ans" value="${escapeHtml(o)}" ${(prevVal === o) ? "checked" : ""} ${disabledAttr} />
            <div>${escapeHtml(o)}</div>
          </label>
        `).join("")}
      </div>
    `;
  }else if(q.tipo === "multiopcion"){
    const selected = new Set((prevVal || "").split(",").map(x=>x.trim()).filter(Boolean));
    body = `
      <div class="qOptions">
        ${opts.map(o=>`
          <label class="opt">
            <input type="checkbox" name="ansMulti" value="${escapeHtml(o)}" ${selected.has(o) ? "checked" : ""} ${disabledAttr} />
            <div>${escapeHtml(o)}</div>
          </label>
        `).join("")}
      </div>
    `;
  }else if(q.tipo === "completar" || q.tipo === "respuesta_corta"){
    body = `
      <div class="field">
        <label>Tu respuesta</label>
        <input type="text" id="txtAnswer" placeholder="Escribe aquí..." value="${escapeHtml(prevVal || "")}" ${disabledAttr} />
      </div>
    `;
  }else{
    body = `<div class="muted">Tipo no soportado: ${escapeHtml(q.tipo)}. (Ajusta el Excel)</div>`;
  }

  const lockNote = (state.lockMode === "on")
    ? `<div class="hint">✅ Solo una oportunidad: al avanzar, tu respuesta queda bloqueada.</div>`
    : "";

  $("taskArea").innerHTML = `
    <div class="qTitle">${state.idx+1}. ${escapeHtml(q.enunciado)}</div>
    ${meta}
    ${reading}
    ${body}
    ${explanation}
    ${lockNote}
  `;

  attachAnswerListeners(q);
  setNavButtons();
}

function setAnswer(value){
  const a = state.answers[state.idx];
  if(state.lockMode === "on" && a.locked) return;
  a.value = value;
  setNavButtons();
}

function attachAnswerListeners(q){
  const a = state.answers[state.idx];
  if(state.lockMode === "on" && a.locked) return;

  if(q.tipo === "unica"){
    document.querySelectorAll('input[name="ans"]').forEach(r=>{
      r.addEventListener("change", ()=> setAnswer(r.value));
    });
  }else if(q.tipo === "multiopcion"){
    const update = ()=>{
      const vals = Array.from(document.querySelectorAll('input[name="ansMulti"]:checked')).map(x=>x.value);
      setAnswer(vals.join(", "));
    };
    document.querySelectorAll('input[name="ansMulti"]').forEach(ch=> ch.addEventListener("change", update));
  }else if(q.tipo === "completar" || q.tipo === "respuesta_corta"){
    $("txtAnswer").addEventListener("input", (e)=> setAnswer(e.target.value));
  }else{
    setAnswer("OK");
  }
}

function checkCorrect(q, userValue){
  const expectedRaw = (q.respuesta ?? "").toString().trim();
  const expectedList = parseAnswerList(expectedRaw).map(normalizeText).filter(Boolean);

  if(q.tipo === "multiopcion"){
    const userList = (userValue || "").toString().split(",").map(x=>normalizeText(x)).filter(Boolean);
    const a = uniq(userList).sort();
    const b = uniq(expectedList).sort();
    if(a.length !== b.length) return false;
    for(let i=0;i<a.length;i++) if(a[i] !== b[i]) return false;
    return true;
  }

  const user = normalizeText(userValue ?? "");
  if(!user) return false;
  if(expectedList.length) return expectedList.includes(user);
  return normalizeText(expectedRaw) === user;
}

function updateBattleEnergies(){
  // Monster loses energy with correct answers, hero loses with mistakes
  gameRuntime.monsterEnergy = clamp(100 - (gameRuntime.correct / Math.max(1,gameRuntime.total)) * 100, 0, 100);
  gameRuntime.heroEnergy = clamp(100 - (gameRuntime.mistakes / Math.max(1,gameRuntime.maxMistakes)) * 100, 0, 100);
}

function triggerGameEvent(kind){
  gameRuntime.lastEvent = kind; // "ok" | "bad"
  gameRuntime.lastEventAt = performance.now();
  if(kind === "ok") beep("ok");
  else beep("bad");
}

function lockAndScoreCurrent(){
  const q = currentQ();
  const a = state.answers[state.idx];
  if(!a) return;

  if(state.lockMode === "on"){
    if(a.locked) return;
    a.locked = true;
  }else{
    if(a.isCorrect !== null) return;
  }

  const ok = checkCorrect(q, a.value);
  a.isCorrect = ok;

  gameRuntime.answered += 1;
  if(ok) gameRuntime.correct += 1;
  else gameRuntime.mistakes += 1;

  updateBattleEnergies();
  triggerGameEvent(ok ? "ok" : "bad");
  renderGame(false);
}

function next(){
  lockAndScoreCurrent();

  if(state.idx < task.questions.length - 1){
    state.idx += 1;
    renderQuestion();
  }else{
    finish();
  }
}

function prev(){
  if(state.idx > 0){
    state.idx -= 1;
    renderQuestion();
    renderGame(true);
  }
}

// ---------- Game UI ----------
function initGameUI(){
  const mode = gameRuntime.mode;
  const wrap = $("gameWrap");
  if(!wrap) return;

  if(mode === "none"){
    wrap.classList.add("hidden");
    return;
  }
  wrap.classList.remove("hidden");

  const titleMap = { hangman:"Ahorcado", race:"Carrera", battle:"Batalla" };
  $("gameTitle").textContent = `Juego: ${titleMap[mode] || "Juego"}`;

  $("gameHint").textContent =
    (mode === "battle") ? "Acierto = baja energía del monstruo. Error = baja tu energía." :
    (mode === "race") ? "Responde para que el carro avance hacia la meta." :
    "Cada error consume una vida.";

  const btn = $("btnSoundToggle");
  if(btn){
    btn.textContent = soundEnabled ? "🔊 Sonido" : "🔇 Silencio";
    btn.onclick = ()=>{
      soundEnabled = !soundEnabled;
      btn.textContent = soundEnabled ? "🔊 Sonido" : "🔇 Silencio";
      // unlock audio on first interaction
      try{ ensureAudio().resume?.(); }catch(e){}
    };
  }
}

function startGameLoopIfNeeded(){
  if(rafId) cancelAnimationFrame(rafId);
  rafId = null;

  if(gameRuntime.mode === "battle"){
    const loop = ()=>{
      renderGame(false);
      rafId = requestAnimationFrame(loop);
    };
    rafId = requestAnimationFrame(loop);
  }
}

function stopGameLoop(){
  if(rafId) cancelAnimationFrame(rafId);
  rafId = null;
}

function renderGame(force){
  const wrap = $("gameWrap");
  if(!wrap || gameRuntime.mode === "none") return;

  const c = $("gameCanvas");
  const ctx = c.getContext("2d");

  // HiDPI + responsive
  const dpr = window.devicePixelRatio || 1;
  const cssW = c.clientWidth || 920;
  const cssH = Math.max(200, Math.round(cssW * (220/920)));
  c.width = Math.round(cssW * dpr);
  c.height = Math.round(cssH * dpr);
  ctx.setTransform(dpr,0,0,dpr,0,0);

  ctx.clearRect(0,0,cssW,cssH);

  const livesLeft = clamp(gameRuntime.maxMistakes - gameRuntime.mistakes, 0, gameRuntime.maxMistakes);
  $("gameStats").textContent = `Respondidas: ${gameRuntime.answered}/${gameRuntime.total} • Vidas: ${livesLeft}/${gameRuntime.maxMistakes}`;

  if(gameRuntime.mode === "battle"){
    drawBattleSaiyan(ctx, cssW, cssH);
  }else if(gameRuntime.mode === "race"){
    drawRaceCar(ctx, cssW, cssH);
  }else if(gameRuntime.mode === "hangman"){
    drawHangmanFull(ctx, cssW, cssH);
  }
}

// ---- Drawing helpers ----
function bar(ctx, x, y, w, h, pct, label){
  pct = clamp(pct, 0, 1);
  ctx.save();
  ctx.fillStyle = "rgba(255,255,255,.18)";
  roundRect(ctx, x, y, w, h, 10, true, false);
  ctx.fillStyle = "rgba(255,255,255,.78)";
  roundRect(ctx, x, y, w*pct, h, 10, true, false);
  ctx.fillStyle = "rgba(255,255,255,.85)";
  ctx.font = "700 12px ui-sans-serif, system-ui";
  ctx.fillText(label, x, y-6);
  ctx.restore();
}

function roundRect(ctx, x, y, w, h, r, fill, stroke){
  if(typeof r==="number") r={tl:r,tr:r,br:r,bl:r};
  ctx.beginPath();
  ctx.moveTo(x+r.tl, y);
  ctx.lineTo(x+w-r.tr, y);
  ctx.quadraticCurveTo(x+w, y, x+w, y+r.tr);
  ctx.lineTo(x+w, y+h-r.br);
  ctx.quadraticCurveTo(x+w, y+h, x+w-r.br, y+h);
  ctx.lineTo(x+r.bl, y+h);
  ctx.quadraticCurveTo(x, y+h, x, y+h-r.bl);
  ctx.lineTo(x, y+r.tl);
  ctx.quadraticCurveTo(x, y, x+r.tl, y);
  ctx.closePath();
  if(fill) ctx.fill();
  if(stroke) ctx.stroke();
}

// --- Retro sprites (v6) ---
function drawPixelSprite(ctx, x, y, scale, sprite, palette){
  // sprite: array of strings; palette: {char: rgbaString}
  for(let row=0; row<sprite.length; row++){
    const line = sprite[row];
    for(let col=0; col<line.length; col++){
      const ch = line[col];
      const color = palette[ch];
      if(!color) continue;
      ctx.fillStyle = color;
      ctx.fillRect(Math.round(x + col*scale), Math.round(y + row*scale), Math.ceil(scale), Math.ceil(scale));
    }
  }
}

const SPRITE_HERO = [
  "   AAAA   ",
  "  AAAAAA  ",
  " AAAABAAA ",
  "  AAABAA  ",
  "   BBBB   ",
  "  BCCCCB  ",
  "  BCCCCB  ",
  "   CCCC   ",
  "   CDDC   ",
  "  CDDDDC  ",
  "  CDDDDC  ",
  "   DDDD   ",
  "   D  D   ",
  "  D    D  ",
];

const SPRITE_MONSTER = [
  "   EEEE   ",
  "  EFFFFE  ",
  " EFFGGFFE ",
  " EFGGGGFE ",
  " EFGHHGFE ",
  " EFGGGGFE ",
  " EFFGGFFE ",
  "  EFFFFE  ",
  "   EEEE   ",
];

const PAL_HERO = {
  "A":"rgba(255,255,255,.92)",   // hair highlight
  "B":"rgba(255,255,255,.70)",   // head/skin
  "C":"rgba(255,255,255,.58)",   // gi
  "D":"rgba(0,0,0,.35)",         // belt/outline
};

const PAL_MON = {
  "E":"rgba(255,255,255,.82)",
  "F":"rgba(255,255,255,.58)",
  "G":"rgba(0,0,0,.35)",
  "H":"rgba(255,255,255,.70)",
};



// ---------- Battle (Saiyajin-style + monster) ----------

function drawBattleSaiyan(ctx, w, h){
  ctx.fillStyle = "rgba(255,255,255,.05)";
  roundRect(ctx, 10, 10, w-20, h-20, 16, true, false);

  const heroPct = gameRuntime.heroEnergy/100;
  const monPct = gameRuntime.monsterEnergy/100;
  bar(ctx, 16, 22, w*0.46, 14, heroPct, "HÉROE");
  bar(ctx, w - (w*0.46) - 16, 22, w*0.46, 14, monPct, "MONSTRUO");

  const groundY = h - 34;
  ctx.strokeStyle = "rgba(255,255,255,.16)";
  ctx.lineWidth = 3;
  ctx.beginPath(); ctx.moveTo(16, groundY); ctx.lineTo(w-16, groundY); ctx.stroke();

  const now = performance.now();
  const dt = now - (gameRuntime.lastEventAt || 0);
  const anim = clamp(1 - dt/420, 0, 1);
  const isPunch = gameRuntime.lastEvent === "ok" && anim>0;
  const isHit   = gameRuntime.lastEvent === "bad" && anim>0;

  const hx = w*0.24 + (isHit ? -8*anim : 0) + (isPunch ? 6*anim : 0);
  const mx = w*0.76 + (isPunch ? 10*anim : 0) + (isHit ? -6*anim : 0);

  const heroW = Math.round(64 + 8*anim);
  const heroH = Math.round(64 + 8*anim);
  const monW  = Math.round(72 + 10*anim);
  const monH  = Math.round(72 + 10*anim);

  if(SPRITES.ready){
    ctx.imageSmoothingEnabled = false;
    ctx.drawImage(SPRITES.hero, hx-heroW/2, groundY-heroH, heroW, heroH);
    ctx.drawImage(SPRITES.monster, mx-monW/2, groundY-monH, monW, monH);
  }else{
    ctx.font = "72px ui-sans-serif, system-ui";
    ctx.fillStyle = "rgba(255,255,255,.9)";
    ctx.fillText("🧑‍🚀", hx-36, groundY-20);
    ctx.fillText("👾", mx-36, groundY-20);
  }

  if(isPunch){
    ctx.font = `${Math.round(36 + 18*anim)}px ui-sans-serif, system-ui`;
    ctx.fillStyle = "rgba(255,255,255,.92)";
    ctx.fillText("💥", w*0.49, groundY-70);
  }
  if(isHit){
    ctx.font = `${Math.round(36 + 18*anim)}px ui-sans-serif, system-ui`;
    ctx.fillStyle = "rgba(255,255,255,.92)";
    ctx.fillText("⚡", w*0.42, groundY-70);
  }

  ctx.fillStyle = "rgba(255,255,255,.85)";
  ctx.font = "900 12px ui-sans-serif, system-ui";
  ctx.fillText("HÉROE", 18, groundY-8);
  ctx.textAlign = "right";
  ctx.fillText("MONSTRUO", w-18, groundY-8);
  ctx.textAlign = "left";
}


function drawSaiyanHero(ctx, x, groundY, s){
  // Pixel-art hero (retro videogame style)
  // shadow
  ctx.fillStyle = "rgba(0,0,0,.25)";
  ctx.beginPath(); ctx.ellipse(x, groundY+6, 44*s, 10*s, 0, 0, Math.PI*2); ctx.fill();

  const scale = 6*s;
  const w = SPRITE_HERO[0].length * scale;
  const h = SPRITE_HERO.length * scale;

  // aura
  ctx.strokeStyle = "rgba(255,255,255,.18)";
  ctx.lineWidth = 3;
  ctx.beginPath(); ctx.ellipse(x, groundY - 70*s, 56*s, 78*s, 0, 0, Math.PI*2); ctx.stroke();

  drawPixelSprite(ctx, x - w/2, groundY - h - 10*s, scale, SPRITE_HERO, PAL_HERO);
}

function drawMonster(ctx, x, groundY, s){
  // Pixel-art monster (retro videogame style)
  ctx.fillStyle = "rgba(0,0,0,.25)";
  ctx.beginPath(); ctx.ellipse(x, groundY+6, 56*s, 12*s, 0, 0, Math.PI*2); ctx.fill();

  const scale = 7*s;
  const w = SPRITE_MONSTER[0].length * scale;
  const h = SPRITE_MONSTER.length * scale;

  drawPixelSprite(ctx, x - w/2, groundY - h - 18*s, scale, SPRITE_MONSTER, PAL_MON);
}

// ---------- Race ----------


function drawRaceCar(ctx, w, h){
  ctx.fillStyle = "rgba(255,255,255,.05)";
  roundRect(ctx, 10, 10, w-20, h-20, 16, true, false);

  const pad = 16;
  const trackY = Math.round(h*0.66);
  const trackW = w - pad*2;
  const p = gameRuntime.total ? (gameRuntime.answered / gameRuntime.total) : 0;

  ctx.strokeStyle = "rgba(255,255,255,.22)";
  ctx.lineWidth = 4;
  roundRect(ctx, pad, trackY-36, trackW, 72, 16, false, true);

  ctx.setLineDash([10,10]);
  ctx.beginPath();
  ctx.moveTo(pad+14, trackY);
  ctx.lineTo(pad+trackW-14, trackY);
  ctx.stroke();
  ctx.setLineDash([]);

  ctx.font = "38px ui-sans-serif, system-ui";
  ctx.fillStyle = "rgba(255,255,255,.92)";
  ctx.fillText("🏁", pad + trackW - 46, trackY-40);

  const x = pad + clamp(p,0,1) * (trackW - 78);
  const y = trackY - 54;

  if(SPRITES.ready){
    ctx.imageSmoothingEnabled = false;
    ctx.drawImage(SPRITES.car, x, y+10, 76, 38);
  }else{
    ctx.fillStyle = "rgba(255,255,255,.90)";
    roundRect(ctx, x, y+28, 70, 20, 8, true, false);
    ctx.fillStyle = "rgba(0,0,0,.55)";
    ctx.beginPath(); ctx.arc(x+18, y+50, 6, 0, Math.PI*2); ctx.fill();
    ctx.beginPath(); ctx.arc(x+54, y+50, 6, 0, Math.PI*2); ctx.fill();
  }

  ctx.fillStyle = "rgba(255,255,255,.88)";
  ctx.font = "900 14px ui-sans-serif, system-ui";
  ctx.fillText("Carrera", pad, 34);

  ctx.fillStyle = "rgba(255,255,255,.70)";
  ctx.font = "700 12px ui-sans-serif, system-ui";
  ctx.fillText(`Progreso: ${Math.round(p*100)}%`, pad, 54);
}



function drawCar(ctx, x, y, s){
  // Opaque, right-facing car (no emoji => no “traslucido” ni orientación variable)
  const w = 92*s, h = 34*s;

  // body
  ctx.fillStyle = "rgba(255,255,255,.92)";
  roundRect(ctx, x, y, w, h, 10*s, true, false);

  // hood / front (right)
  ctx.fillStyle = "rgba(255,255,255,.78)";
  roundRect(ctx, x+w-22*s, y+6*s, 18*s, 12*s, 6*s, true, false);

  // window
  ctx.fillStyle = "rgba(11,18,32,.75)";
  roundRect(ctx, x+22*s, y+7*s, 34*s, 12*s, 6*s, true, false);

  // wheels
  ctx.fillStyle = "rgba(0,0,0,.55)";
  ctx.beginPath(); ctx.arc(x+22*s, y+h+2*s, 8*s, 0, Math.PI*2); ctx.fill();
  ctx.beginPath(); ctx.arc(x+70*s, y+h+2*s, 8*s, 0, Math.PI*2); ctx.fill();

  ctx.fillStyle = "rgba(255,255,255,.65)";
  ctx.beginPath(); ctx.arc(x+22*s, y+h+2*s, 3*s, 0, Math.PI*2); ctx.fill();
  ctx.beginPath(); ctx.arc(x+70*s, y+h+2*s, 3*s, 0, Math.PI*2); ctx.fill();

  // direction hint
  ctx.fillStyle = "rgba(255,255,255,.55)";
  ctx.beginPath();
  ctx.moveTo(x+w+8*s, y+17*s);
  ctx.lineTo(x+w+0*s, y+11*s);
  ctx.lineTo(x+w+0*s, y+23*s);
  ctx.closePath();
  ctx.fill();
}

// ---------- Hangman ----------


function drawHangmanFull(ctx, w, h){
  ctx.fillStyle = "rgba(255,255,255,.05)";
  roundRect(ctx, 10, 10, w-20, h-20, 16, true, false);

  const livesLeft = clamp(gameRuntime.maxMistakes - gameRuntime.mistakes, 0, gameRuntime.maxMistakes);
  const hearts = "❤️".repeat(livesLeft) + "🖤".repeat(gameRuntime.maxMistakes - livesLeft);

  ctx.fillStyle = "rgba(255,255,255,.85)";
  ctx.font = "900 13px ui-sans-serif, system-ui";
  ctx.fillText("Vidas:", 14, 30);
  ctx.font = "16px ui-sans-serif, system-ui";
  ctx.fillText(hearts, 64, 32);

  const s = clamp(w/920, 0.60, 0.90);

  ctx.strokeStyle = "rgba(255,255,255,.35)";
  ctx.lineWidth = 4;

  const gx = 110*s;
  const gy = h-26;
  ctx.beginPath();
  ctx.moveTo(gx-64*s, gy); ctx.lineTo(gx+64*s, gy);
  ctx.moveTo(gx-26*s, gy); ctx.lineTo(gx-26*s, 46);
  ctx.lineTo(gx+36*s, 46);
  ctx.lineTo(gx+36*s, 72);
  ctx.stroke();

  ctx.beginPath(); ctx.moveTo(gx+36*s, 72); ctx.lineTo(gx+36*s, 86); ctx.stroke();

  const headR = 12*s;
  const headCX = gx+36*s;
  const headCY = 102;

  const m = gameRuntime.mistakes;
  const parts = [];

  parts.push(()=>{ ctx.beginPath(); ctx.arc(headCX, headCY, headR, 0, Math.PI*2); ctx.stroke(); });
  parts.push(()=>{ ctx.beginPath(); ctx.moveTo(headCX, headCY+headR); ctx.lineTo(headCX, headCY+headR+34*s); ctx.stroke(); });
  parts.push(()=>{ ctx.beginPath(); ctx.moveTo(headCX, headCY+headR+10*s); ctx.lineTo(headCX-16*s, headCY+headR+22*s); ctx.stroke(); });
  parts.push(()=>{ ctx.beginPath(); ctx.moveTo(headCX, headCY+headR+10*s); ctx.lineTo(headCX+16*s, headCY+headR+22*s); ctx.stroke(); });
  parts.push(()=>{ ctx.beginPath(); ctx.moveTo(headCX, headCY+headR+34*s); ctx.lineTo(headCX-14*s, headCY+headR+54*s); ctx.stroke(); });
  parts.push(()=>{ ctx.beginPath(); ctx.moveTo(headCX, headCY+headR+34*s); ctx.lineTo(headCX+14*s, headCY+headR+54*s); ctx.stroke(); });

  const visible = clamp(m, 0, parts.length);
  for(let i=0;i<visible;i++) parts[i]();

  if(livesLeft === 0){
    ctx.fillStyle = "rgba(255,255,255,.88)";
    ctx.font = "18px ui-sans-serif, system-ui";
    ctx.fillText("😵", headCX-8*s, headCY+6*s);
  }

  ctx.fillStyle = "rgba(255,255,255,.78)";
  ctx.font = "800 12px ui-sans-serif, system-ui";
  ctx.fillText("Ahorcado", w*0.42, 46);
}



// ---------- Finish + Report ----------
function finish(){
  stopGameLoop();

  $("finishBox").classList.remove("hidden");
  $("btnPrev").disabled = true;
  $("btnNext").disabled = true;

  const total = task.questions.length;
  let correct = 0;
  let points = 0;

  task.questions.forEach((q,i)=>{
    const a = state.answers[i];
    const ok = (a?.isCorrect !== null) ? a.isCorrect : checkCorrect(q, a?.value);
    if(ok){
      correct += 1;
      points += (q.puntos || 0);
    }
  });

  const medals = correct;
  $("medalsCount").textContent = `🏅 ${medals}`;
  $("scoreText").textContent = `Aciertos: ${correct}/${total} • Medallas: ${medals} • Puntos: ${points}`;

  if(correct === total) beep("win");

  setTimeout(()=> $("finishBox").scrollIntoView({behavior:"smooth", block:"start"}), 150);
}

function buildReportPayload(){
  const finishedAt = new Date().toISOString();
  const total = task.questions.length;

  let correct = 0;
  let points = 0;

  const questions = task.questions.map((q,i)=>{
    const a = state.answers[i];
    const ans = a?.value ?? "";
    const ok = (a?.isCorrect !== null) ? a.isCorrect : checkCorrect(q, ans);
    if(ok){ correct += 1; points += (q.puntos || 0); }
    return {
      id: q.id,
      tema: q.tema,
      tipo: q.tipo,
      enunciado: q.enunciado,
      correcta: q.respuesta ?? "",
      explicacion: q.explicacion ?? "",
      respuesta_nino: ans,
      es_correcta: ok
    };
  });

  return {
    v: 5,
    kind: "report",
    kidName: task.kidName,
    createdAt: task.createdAt,
    startedAt: state.startedAt,
    finishedAt,
    game: task.game || {mode:"none"},
    medals: correct,
    correct,
    total,
    points,
    questions
  };
}

function makeReport(){
  const payload = buildReportPayload();
  const encoded = compressToUrl(payload);
  const url = `${location.origin}${location.pathname}#/reporte?r=${encoded}`;
  lastReportUrl = url;

  $("btnOpenReport").href = url;
  $("reportBox").classList.remove("hidden");
  showToast("Reporte listo ✅", "good");
}

async function shareReport(){
  if(!lastReportUrl){
    showToast("Genera el reporte primero.", "bad");
    return;
  }
  const msg = `Reporte de ${task.kidName} 🏅\n\n${lastReportUrl}\n\nRevisemos juntos lo que faltó 😊`;
  await shareText(msg);
}

function initTaskButtons(){
  $("btnPrev").addEventListener("click", prev);
  $("btnNext").addEventListener("click", next);
  $("btnMakeReport").addEventListener("click", makeReport);
  $("btnShareReport").addEventListener("click", shareReport);
}

// ---------- Report View ----------
function renderReport(payload){
  const area = $("reportArea");
  area.innerHTML = "";

  const head = document.createElement("div");
  head.innerHTML = `
    <div class="previewMeta">
      <span class="badge">Niño: ${escapeHtml(payload.kidName)}</span>
      <span class="badge">Aciertos: ${payload.correct}/${payload.total}</span>
      <span class="badge">Medallas: ${payload.medals}</span>
      <span class="badge">Puntos: ${payload.points}</span>
      <span class="badge">Juego: ${escapeHtml(payload.game?.mode || "none")}</span>
    </div>
  `;
  area.appendChild(head);

  payload.questions.forEach((q,i)=>{
    const box = document.createElement("div");
    box.className = "previewItem";
    box.innerHTML = `
      <div class="qTitle">${i+1}. ${escapeHtml(q.enunciado)}</div>
      <div class="previewMeta">
        <span class="badge">${escapeHtml(q.tema)}</span>
        <span class="badge">${q.es_correcta ? "✅ Correcta" : "❌ Incorrecta"}</span>
      </div>
      <div class="muted" style="margin-top:8px">Respuesta de Mati: <b>${escapeHtml(q.respuesta_nino || "")}</b></div>
      <div class="muted">Correcta: <b>${escapeHtml(q.correcta || "")}</b></div>
      ${q.explicacion ? `
        <details class="explainBox">
          <summary>Ver explicación</summary>
          <div class="explainText">${escapeHtml(q.explicacion)}</div>
        </details>
      ` : ""}
    `;
    area.appendChild(box);
  });
}

// ---------- Router ----------
function setBodyMode(path){
  document.body.classList.toggle("mode-task", path === "/hacer");
  document.body.classList.toggle("mode-create", path === "/crear");
  document.body.classList.toggle("mode-report", path === "/reporte");
}

function route(){
  const {path, params} = getHashRoute();
  setBodyMode(path);
  setActiveNav(path);

  if(path === "/crear"){
    stopGameLoop();
    showView("viewCrear");
  }else if(path === "/hacer"){
    const d = params.get("d");
    if(!d){ stopGameLoop(); showView("viewEmpty"); return; }
    const payload = decompressFromUrl(d);
    if(!payload || !payload.questions){
      showToast("Link inválido o dañado.", "bad");
      stopGameLoop();
      showView("viewEmpty");
      return;
    }
    showView("viewHacer");
    initTaskFromPayload(payload);
  }else if(path === "/reporte"){
    stopGameLoop();
    showView("viewReporte");
    const r = params.get("r");
    if(!r){
      $("reportArea").innerHTML = `<div class="muted">No hay reporte en el link.</div>`;
      return;
    }
    const payload = decompressFromUrl(r);
    if(!payload || payload.kind !== "report"){
      $("reportArea").innerHTML = `<div class="muted">Reporte inválido o dañado.</div>`;
      return;
    }
    renderReport(payload);
  }else{
    stopGameLoop();
    showView("viewEmpty");
  }
}

window.addEventListener("hashchange", route);
window.addEventListener("resize", ()=> { if(gameRuntime && gameRuntime.mode !== "none") renderGame(true); });

(async function main(){
  await initCreator();
  initTaskButtons();
  route();
})();
