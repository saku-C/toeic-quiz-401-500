// End-to-end simulation of index.html: 100q (50% wrong) -> retryWrongOnly() (50q) -> retryWrongOnly() (25q -> clear)
const fs = require("fs");
const vm = require("vm");

const html = fs.readFileSync("index.html", "utf8");
const script = html.match(/<script>([\s\S]*?)<\/script>/)[1];

function makeEl(id = "") {
  const classes = new Set();
  const children = [];
  let _innerHTML = "";
  const el = {
    id,
    tagName: "DIV",
    style: {},
    dataset: {},
    disabled: false,
    textContent: "",
    get innerHTML() { return _innerHTML; },
    set innerHTML(v) { _innerHTML = v; if (v === "") children.length = 0; },
    get className() { return [...classes].join(" "); },
    set className(v) { classes.clear(); String(v).split(/\s+/).filter(Boolean).forEach(x => classes.add(x)); },
    attrs: {},
    setAttribute(k, v) { this.attrs[k] = v; },
    getAttribute(k) { return this.attrs[k] ?? null; },
    removeAttribute(k) { delete this.attrs[k]; },
    value: "",
    children,
    onclick: null,
    listeners: {},
    classList: {
      add: (...c) => c.forEach(x => classes.add(x)),
      remove: (...c) => c.forEach(x => classes.delete(x)),
      toggle: (c, f) => (f === undefined ? (classes.has(c) ? classes.delete(c) : classes.add(c)) : (f ? classes.add(c) : classes.delete(c))),
      contains: (c) => classes.has(c),
    },
    appendChild(child) { children.push(child); return child; },
    querySelector(sel) {
      if (sel === ".choice-text") return children.find(c => c.classList && c.classList.contains("choice-text")) || makeEl();
      return children[0] || makeEl();
    },
    querySelectorAll(sel) {
      if (sel === ".choice-btn") return children.filter(c => c.classList && c.classList.contains("choice-btn"));
      return [];
    },
    addEventListener(ev, fn) { (this.listeners[ev] ||= []).push(fn); },
    click() { (this.listeners.click || []).forEach(fn => fn()); },
    removeEventListener() {},
    getBoundingClientRect() { return { width: 400, height: 60, left: 0, top: 0 }; },
    getContext() {
      return {
        clearRect(){}, save(){}, restore(){}, beginPath(){}, arc(){}, fill(){}, stroke(){},
        moveTo(){}, lineTo(){}, translate(){}, rotate(){}, fillRect(){},
        createRadialGradient(){ return { addColorStop(){} }; },
        createLinearGradient(){ return { addColorStop(){} }; },
      };
    },
    focus(){}, blur(){}, scrollIntoView(){},
  };
  return el;
}

const elements = new Map();
function getEl(id) {
  if (!elements.has(id)) elements.set(id, makeEl(id));
  return elements.get(id);
}

const storage = new Map();
const sandbox = {
  console, Math, JSON, Date, Array, Object, Set, Map, String, Number, Boolean, RegExp, Error, Promise, URLSearchParams,
  crypto: globalThis.crypto,
  setTimeout: () => 0,
  clearTimeout: () => {},
  requestAnimationFrame: () => 0,
  cancelAnimationFrame: () => {},
  fetch: () => Promise.resolve({ ok: true }),
  navigator: { userAgent: "NodeTest", sendBeacon: () => true },
  speechSynthesis: { cancel(){}, speak(){}, getVoices(){ return []; } },
  SpeechSynthesisUtterance: function(t){ this.text = t; },
  localStorage: {
    getItem: (k) => (storage.has(k) ? storage.get(k) : null),
    setItem: (k, v) => storage.set(k, String(v)),
    removeItem: (k) => storage.delete(k),
  },
  document: {
    body: makeEl("body"),
    documentElement: makeEl("html"),
    getElementById: getEl,
    createElement: (tag) => { const e = makeEl(); e.tagName = tag.toUpperCase(); return e; },
    querySelector: () => makeEl(),
    querySelectorAll: (sel) => (sel === ".choice-btn" ? getEl("choicesGrid").children : []),
    addEventListener() {},
  },
  window: { innerWidth: 1280, innerHeight: 800, devicePixelRatio: 1, addEventListener() {}, removeEventListener() {} },
  location: { href: "http://localhost/", pathname: "/", search: "" },
};
sandbox.globalThis = sandbox;
sandbox.window.document = sandbox.document;
sandbox.window.location = sandbox.location;
sandbox.window.localStorage = sandbox.localStorage;
sandbox.window.speechSynthesis = sandbox.speechSynthesis;

const ctx = vm.createContext(sandbox);
vm.runInContext(script, ctx);

const CHOICE_KEYS = ["1","2","3","4","5","6","7","8","9","0"];

function runOnePlaythrough() {
  vm.runInContext("init();", ctx);

  function playRound(wrongPredicate) {
    const askedNos = [];
    const wrongNos = [];
    const keyCounts = Object.fromEntries(CHOICE_KEYS.map(k => [k, 0]));
    let dupErrors = 0;
    const total = vm.runInContext("questionsList.length", ctx);
    for (let i = 0; i < total; i++) {
      const q = vm.runInContext("questionsList[currentIndex]", ctx);
      const btns = getEl("choicesGrid").children;
      const texts = btns.map(b => b.children.find(c => c.classList.contains("choice-text")).textContent);
      if (texts.length !== 10 || new Set(texts).size !== 10) dupErrors++;

      const correctKey = vm.runInContext("currentChoicesData.correctLetter", ctx);
      keyCounts[correctKey]++;
      askedNos.push(q.no);

      const makeWrong = wrongPredicate(i, q);
      const chosenKey = makeWrong ? CHOICE_KEYS.find(k => k !== correctKey) : correctKey;
      const chosenBtn = btns[CHOICE_KEYS.indexOf(chosenKey)];
      if (makeWrong) wrongNos.push(q.no);
      chosenBtn.click();
      vm.runInContext("nextQuestion();", ctx);
    }
    return {
      total, askedNos, wrongNos, dupErrors, keyCounts,
      correctUI: getEl("correctCount").textContent,
      wrongUI: getEl("wrongCount").textContent,
      accuracyUI: getEl("accuracyText").textContent,
      retryBtnText: getEl("btnRetryWrong").textContent,
      retryBtnDisplay: getEl("btnRetryWrong").style.display,
    };
  }

  const r1 = playRound((i) => i % 2 === 1);
  vm.runInContext("retryWrongOnly();", ctx);
  const resetAfterR1 = {
    correctCount: getEl("correctCount").textContent,
    wrongCount: getEl("wrongCount").textContent,
    accuracy: getEl("accuracyText").textContent,
    queueLen: vm.runInContext("questionsList.length", ctx),
  };
  const r2 = playRound((i) => i % 2 === 1);
  vm.runInContext("retryWrongOnly();", ctx);
  const r3 = playRound(() => false);

  return {
    r1_summary: { total: r1.total, correctUI: r1.correctUI, wrongUI: r1.wrongUI, accuracyUI: r1.accuracyUI, retryBtn: r1.retryBtnText, dupErrors: r1.dupErrors },
    resetAfterR1,
    r2_matches_r1_wrong_exact: JSON.stringify(r2.askedNos) === JSON.stringify(r1.wrongNos),
    r2_summary: { total: r2.total, correctUI: r2.correctUI, wrongUI: r2.wrongUI, accuracyUI: r2.accuracyUI, retryBtn: r2.retryBtnText, dupErrors: r2.dupErrors },
    r3_matches_r2_wrong_exact: JSON.stringify(r3.askedNos) === JSON.stringify(r2.wrongNos),
    r3_summary: { total: r3.total, correctUI: r3.correctUI, wrongUI: r3.wrongUI, accuracyUI: r3.accuracyUI, retryBtnDisplay: r3.retryBtnDisplay, dupErrors: r3.dupErrors },
    r1_keys: r1.keyCounts,
    r2_keys: r2.keyCounts,
    r3_keys: r3.keyCounts,
  };
}

const single = runOnePlaythrough();
const aggR1 = Object.fromEntries(CHOICE_KEYS.map(k => [k, 0]));
const aggR2 = Object.fromEntries(CHOICE_KEYS.map(k => [k, 0]));
const aggR3 = Object.fromEntries(CHOICE_KEYS.map(k => [k, 0]));
let allExact = true;
let totalDups = 0;

for (let s = 0; s < 100; s++) {
  const res = runOnePlaythrough();
  if (!res.r2_matches_r1_wrong_exact || !res.r3_matches_r2_wrong_exact) allExact = false;
  totalDups += res.r1_summary.dupErrors + res.r2_summary.dupErrors + res.r3_summary.dupErrors;
  for (const k of CHOICE_KEYS) {
    aggR1[k] += res.r1_keys[k];
    aggR2[k] += res.r2_keys[k];
    aggR3[k] += res.r3_keys[k];
  }
}

function toPct(obj, denom) {
  const pct = Object.fromEntries(CHOICE_KEYS.map(k => [k, +(obj[k] * 100 / denom).toFixed(2)]));
  const top4 = +(["1","2","3","4"].reduce((a, k) => a + pct[k], 0)).toFixed(2);
  return { top4, pct };
}

console.log(JSON.stringify({
  single_playthrough: {
    r1: single.r1_summary,
    resetAfterR1: single.resetAfterR1,
    r2_matches_r1_wrong_exact: single.r2_matches_r1_wrong_exact,
    r2: single.r2_summary,
    r3_matches_r2_wrong_exact: single.r3_matches_r2_wrong_exact,
    r3: single.r3_summary,
  },
  sets_100: {
    allExact,
    totalDups,
    r1_10000q: toPct(aggR1, 10000),
    r2_retry_5000q: toPct(aggR2, 5000),
    r3_retry_2500q: toPct(aggR3, 2500),
  },
}, null, 2));
