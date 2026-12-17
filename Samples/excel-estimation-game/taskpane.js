"use strict";

/* Magnitudle Daily Question for Excel.
   One estimation question a day, playable in the task pane, with buttons to
   insert the question (or the full practice set) into the sheet.
   Everything runs locally: no network calls, no tracking, no account.
   Streak and score live in localStorage on the user's device only. */

const QUESTIONS = [
  { q: "How tall is the Eiffel Tower (to the tip)?", options: ["230 m", "330 m", "430 m", "530 m"], answer: 1, fact: "The Eiffel Tower is 330 metres tall including its antenna, about the height of an 81-storey building." },
  { q: "How much does an adult blue whale weigh?", options: ["50 tonnes", "100 tonnes", "150 tonnes", "250 tonnes"], answer: 2, fact: "A blue whale can weigh around 150 tonnes, heavier than 25 elephants put together." },
  { q: "How long is a giraffe's tongue?", options: ["15 cm", "25 cm", "35 cm", "45 cm"], answer: 3, fact: "A giraffe's tongue is about 45 cm long, handy for stripping leaves from thorny branches." },
  { q: "How long is the Great Wall of China (all branches)?", options: ["8,850 km", "12,400 km", "21,196 km", "30,000 km"], answer: 2, fact: "All branches of the Great Wall together measure about 21,196 km, roughly half the circumference of Earth." },
  { q: "How much does an adult African elephant weigh?", options: ["2 tonnes", "4 tonnes", "6 tonnes", "10 tonnes"], answer: 2, fact: "A large African elephant weighs about 6 tonnes, roughly the weight of four family cars." },
  { q: "How tall is the Burj Khalifa?", options: ["600 m", "700 m", "828 m", "950 m"], answer: 2, fact: "The Burj Khalifa rises 828 metres, the tallest human-made structure in the world." },
  { q: "How much does the heaviest standard bowling ball weigh?", options: ["10 lb", "12 lb", "14 lb", "16 lb"], answer: 3, fact: "Regulation bowling balls top out at 16 pounds, about 7.3 kg." },
  { q: "How long is an adult blue whale?", options: ["15 m", "20 m", "25 m", "30 m"], answer: 3, fact: "A blue whale can reach 30 metres long, longer than three buses parked end to end." },
  { q: "How tall is an adult giraffe?", options: ["3.5 m", "4.5 m", "5.5 m", "6.5 m"], answer: 2, fact: "An adult giraffe stands about 5.5 metres tall, with a neck alone around 2 metres long." },
  { q: "How much does a large male polar bear weigh?", options: ["250 kg", "350 kg", "450 kg", "650 kg"], answer: 2, fact: "A large male polar bear can weigh about 450 kg, making it the biggest land carnivore." },
  { q: "How deep is the Mariana Trench at its deepest point?", options: ["5,000 m", "8,000 m", "11,000 m", "14,000 m"], answer: 2, fact: "The Challenger Deep in the Mariana Trench is about 11,000 metres down; Everest would fit inside with room to spare." },
  { q: "How long is the Nile River?", options: ["4,650 km", "5,650 km", "6,650 km", "7,650 km"], answer: 2, fact: "The Nile runs about 6,650 km, generally counted as the longest river on Earth." },
  { q: "How much does an adult hippopotamus weigh?", options: ["800 kg", "1,100 kg", "1,500 kg", "2,200 kg"], answer: 2, fact: "An adult hippo weighs around 1,500 kg, yet can outrun a human on land." },
  { q: "How tall is Mount Everest above sea level?", options: ["7,849 m", "8,249 m", "8,849 m", "9,449 m"], answer: 2, fact: "Everest's summit is 8,849 metres above sea level, and it is still growing a few millimetres a year." },
  { q: "How much does a golf ball weigh?", options: ["26 g", "36 g", "46 g", "56 g"], answer: 2, fact: "A golf ball weighs about 46 grams, close to the weight of a small egg." },
  { q: "How long is a Boeing 747?", options: ["50 m", "60 m", "70 m", "80 m"], answer: 2, fact: "A Boeing 747 is about 70 metres long, roughly the wingspan of two tennis courts." }
];

const STATE_KEY = "mdq_excel_state_v1";

let currentIndex = 0;
let answered = false;
let practiceMode = false;
let renderedDayKey = "";

function todayKey() {
  const now = new Date();
  return now.getUTCFullYear() + "-" + String(now.getUTCMonth() + 1).padStart(2, "0") + "-" + String(now.getUTCDate()).padStart(2, "0");
}

function dailyIndex() {
  const now = new Date();
  const dayNumber = Math.floor(Date.UTC(now.getUTCFullYear(), now.getUTCMonth(), now.getUTCDate()) / 86400000);
  return ((dayNumber % QUESTIONS.length) + QUESTIONS.length) % QUESTIONS.length;
}

function loadState() {
  try {
    const raw = localStorage.getItem(STATE_KEY);
    if (raw) return JSON.parse(raw);
  } catch (e) { /* storage unavailable; play without persistence */ }
  return { streak: 0, score: 0, lastDay: "", lastCorrect: false };
}

function saveState(state) {
  try { localStorage.setItem(STATE_KEY, JSON.stringify(state)); } catch (e) { /* ignore */ }
}

function renderStats() {
  const state = loadState();
  document.getElementById("stats").textContent = "Streak: " + state.streak + " · Score: " + state.score;
}

function setStatus(text) {
  document.getElementById("status").textContent = text;
}

function renderQuestion() {
  const item = QUESTIONS[currentIndex];
  answered = false;
   renderedDayKey = practiceMode ? "" : todayKey();
  document.getElementById("modeLabel").textContent = practiceMode ? "Practice question" : "Today's question";
  document.getElementById("questionText").textContent = item.q;
  const feedback = document.getElementById("feedback");
  const fact = document.getElementById("fact");
  feedback.hidden = true;
  fact.hidden = true;

  const box = document.getElementById("options");
  box.innerHTML = "";
  item.options.forEach(function (text, i) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.textContent = text;
    btn.addEventListener("click", function () { choose(i); });
    box.appendChild(btn);
  });
  renderStats();
}

function refreshDailyIfExpired() {
   if (practiceMode || !renderedDayKey || renderedDayKey === todayKey()) return false;
   currentIndex = dailyIndex();
     renderQuestion();
   setStatus("A new daily question is ready.");
   return true;
}

function choose(i) {
   if (refreshDailyIfExpired()) return;
  if (answered) return;
  answered = true;
  const item = QUESTIONS[currentIndex];
  const correct = i === item.answer;
  const buttons = document.querySelectorAll("#options button");
  buttons.forEach(function (btn, j) {
    btn.disabled = true;
    if (j === item.answer) btn.classList.add("correct");
    if (j === i && !correct) btn.classList.add("wrong");
  });

  const feedback = document.getElementById("feedback");
  feedback.hidden = false;
  feedback.className = "feedback " + (correct ? "good" : "bad");
  feedback.textContent = correct ? "Correct. Nice estimating." : "Not quite. The answer is " + item.options[item.answer] + ".";
  const fact = document.getElementById("fact");
  fact.hidden = false;
  fact.textContent = item.fact;

  if (!practiceMode) {
    const state = loadState();
    const today = todayKey();
    if (state.lastDay !== today) {
      const yesterday = new Date(Date.now() - 86400000);
      const yKey = yesterday.getUTCFullYear() + "-" + String(yesterday.getUTCMonth() + 1).padStart(2, "0") + "-" + String(yesterday.getUTCDate()).padStart(2, "0");
      state.streak = correct ? (state.lastDay === yKey && state.lastCorrect ? state.streak + 1 : 1) : 0;
      state.score += correct ? 100 : 0;
      state.lastDay = today;
      state.lastCorrect = correct;
      saveState(state);
    }
  }
  renderStats();
}

async function insertQuestion() {
   refreshDailyIfExpired();
  const item = QUESTIONS[currentIndex];
  try {
    await Excel.run(async function (context) {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const cell = context.workbook.getSelectedRange();
      cell.load("rowIndex,columnIndex");
      await context.sync();
      const r = cell.rowIndex;
      const c = cell.columnIndex;
      const rows = [
        ["Magnitudle Daily Question", ""],
        ["Question", item.q],
        ["Option A", item.options[0]],
        ["Option B", item.options[1]],
        ["Option C", item.options[2]],
        ["Option D", item.options[3]],
        ["Answer", item.options[item.answer]],
        ["Fact", item.fact]
      ];
      const range = sheet.getRangeByIndexes(r, c, rows.length, 2);
      range.values = rows;
      sheet.getRangeByIndexes(r, c, 1, 2).format.font.bold = true;
      sheet.getRangeByIndexes(r, c, rows.length, 1).format.font.bold = true;
      sheet.getRangeByIndexes(r, c + 1, rows.length, 1).format.columnWidth = 340;
      await context.sync();
    });
    setStatus("Inserted today's question at the selected cell.");
  } catch (err) {
    setStatus("Insert failed: " + (err && err.message ? err.message : "please select a cell and try again."));
  }
}

async function insertPracticeSet() {
  try {
    await Excel.run(async function (context) {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const cell = context.workbook.getSelectedRange();
      cell.load("rowIndex,columnIndex");
      await context.sync();
      const r = cell.rowIndex;
      const c = cell.columnIndex;
      const rows = [["#", "Question", "Option A", "Option B", "Option C", "Option D", "Answer", "Fact"]];
      QUESTIONS.forEach(function (item, i) {
        rows.push([i + 1, item.q, item.options[0], item.options[1], item.options[2], item.options[3], item.options[item.answer], item.fact]);
      });
      const range = sheet.getRangeByIndexes(r, c, rows.length, 8);
      range.values = rows;
      const header = sheet.getRangeByIndexes(r, c, 1, 8);
      header.format.font.bold = true;
      header.format.fill.color = "#E9E2FB";
      sheet.getRangeByIndexes(r, c + 1, rows.length, 1).format.columnWidth = 320;
      sheet.getRangeByIndexes(r, c + 7, rows.length, 1).format.columnWidth = 420;
      await context.sync();
    });
    setStatus("Inserted the full 16-question practice set at the selected cell.");
  } catch (err) {
    setStatus("Insert failed: " + (err && err.message ? err.message : "please select a cell and try again."));
  }
}

function init() {
  currentIndex = dailyIndex();
  renderQuestion();
  document.getElementById("insertBtn").addEventListener("click", insertQuestion);
  document.getElementById("insertSetBtn").addEventListener("click", insertPracticeSet);
  document.getElementById("practiceBtn").addEventListener("click", function () {
    practiceMode = true;
    currentIndex = (currentIndex + 1) % QUESTIONS.length;
    renderQuestion();
    setStatus("");
  });
}

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(function () { init(); });
} else {
  document.addEventListener("DOMContentLoaded", init);
}
