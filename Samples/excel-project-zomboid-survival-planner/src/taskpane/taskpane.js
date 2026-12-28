/* Project Zomboid survival planner task pane.
   Sample datasets are embedded so the sample runs without a backend.
   Town coordinates verified 2026-12-24. Density bands, item weights and
   spawn contexts are labelled sample values. No game connection is made. */
"use strict";

var TOWNS = [
  { name: "Louisville", x: 13450, y: 1450, density: "High" },
  { name: "West Point", x: 11581, y: 6916, density: "Medium" },
  { name: "Muldraugh", x: 10754, y: 9926, density: "Medium" },
  { name: "Rosewood", x: 8446, y: 11556, density: "Low" },
  { name: "Riverside", x: 6300, y: 5668, density: "Low" },
  { name: "Brandenburg", x: 2114, y: 6000, density: "Medium" },
  { name: "Ekron", x: 546, y: 9891, density: "Low" },
  { name: "Irvington", x: 2498, y: 14253, density: "Medium" },
  { name: "Valley Station", x: 13515, y: 5082, density: "Low" },
  { name: "Echo Creek", x: 3600, y: 10925, density: "Low" },
  { name: "March Ridge", x: 10088, y: 12696, density: "High" },
  { name: "Fallas Lake", x: 7276, y: 8332, density: "Medium" }
];

var ITEMS = [
  ["Sledgehammer","Tool",6.0,"Warehouse, Garage"],["Generator","Tool",40.0,"Garage, Warehouse"],
  ["Baseball Bat","Weapon",2.0,"Sporting Goods, Bedroom"],["Axe","Weapon",3.0,"Garage, Fire Station"],
  ["Canned Beans","Food",0.4,"Kitchen, Grocery"],["Water Bottle","Food",1.0,"Kitchen, Grocery"],
  ["Bandage","Medical",0.1,"Clinic, Bathroom"],["Antibiotics","Medical",0.1,"Clinic, Pharmacy"],
  ["Nails","Material",0.1,"Garage, Warehouse"],["Plank","Material",3.0,"Warehouse, Construction"],
  ["Hammer","Tool",1.0,"Garage, Tool Store"],["Saw","Tool",1.2,"Garage, Warehouse"],
  ["Backpack","Bag",1.5,"School, Bedroom"],["Flashlight","Tool",0.5,"Garage, Bedroom"],
  ["Battery","Electronics",0.2,"Electronics, Garage"],["Gas Can","Fuel",2.0,"Gas Station, Garage"],
  ["Shotgun Shells","Ammo",0.3,"Gun Store, Police Station"],["Pistol","Weapon",1.2,"Police Station, Gun Store"],
  ["Crowbar","Tool",2.0,"Garage, Warehouse"],["Duct Tape","Material",0.2,"Garage, Hardware"],
  ["Screwdriver","Tool",0.4,"Garage, Electronics"],["Wrench","Tool",0.8,"Garage, Auto Shop"],
  ["Canned Soup","Food",0.4,"Kitchen, Grocery"],["Chocolate","Food",0.1,"Grocery, Gas Station"],
  ["Painkillers","Medical",0.1,"Clinic, Bathroom"],["Tent Kit","Survival",3.0,"Camping, Warehouse"],
  ["Fishing Rod","Survival",1.0,"Fishing Store, Garage"],["Seed Packet","Farming",0.1,"Garden Store, Shed"],
  ["Watering Can","Farming",1.0,"Garden Store, Shed"],["Car Battery","Vehicle",15.0,"Auto Shop, Garage"]
].map(function (r) { return { name: r[0], category: r[1], weight: r[2], spawns: r[3] }; });

var STRINGS = {
  en: { title:"Survival Planner", language:"Language", sampleNote:"Sample data only. This add-in does not connect to the game.", gps:"GPS track replay", insertTrack:"Insert track table", loot:"Loot finder", insertChecklist:"Insert loot checklist", compare:"Item compare", insertCompare:"Insert comparison", risk:"Zombie risk matrix", riskNote:"Density bands are labelled sample values for the conditional formatting demo.", insertRisk:"Insert risk matrix", floors:"Floor clearing plan", floorCount:"Floors above ground", insertFloors:"Insert clearing plan", markers:"Markers", addMarker:"Add marker", insertMarkers:"Insert markers", share:"Share link builder", buildLink:"Build hash", parseLink:"Parse hash", route:"Route matrix", insertRoute:"Insert route matrix" },
  es: { title:"Planificador de supervivencia", language:"Idioma", sampleNote:"Solo datos de ejemplo. Este complemento no se conecta al juego.", gps:"Repetición de ruta GPS", insertTrack:"Insertar tabla de ruta", loot:"Buscador de botín", insertChecklist:"Insertar lista de botín", compare:"Comparar objetos", insertCompare:"Insertar comparación", risk:"Matriz de riesgo zombi", riskNote:"Las bandas de densidad son valores de ejemplo.", insertRisk:"Insertar matriz de riesgo", floors:"Plan de limpieza por pisos", floorCount:"Pisos sobre el suelo", insertFloors:"Insertar plan", markers:"Marcadores", addMarker:"Añadir marcador", insertMarkers:"Insertar marcadores", share:"Creador de enlaces", buildLink:"Crear hash", parseLink:"Analizar hash", route:"Matriz de rutas", insertRoute:"Insertar matriz de rutas" },
  de: { title:"Überlebensplaner", language:"Sprache", sampleNote:"Nur Beispieldaten. Dieses Add-In verbindet sich nicht mit dem Spiel.", gps:"GPS-Track-Wiedergabe", insertTrack:"Track-Tabelle einfügen", loot:"Beute-Finder", insertChecklist:"Beute-Checkliste einfügen", compare:"Gegenstände vergleichen", insertCompare:"Vergleich einfügen", risk:"Zombie-Risikomatrix", riskNote:"Dichtebänder sind gekennzeichnete Beispielwerte.", insertRisk:"Risikomatrix einfügen", floors:"Etagen-Räumungsplan", floorCount:"Etagen über dem Boden", insertFloors:"Plan einfügen", markers:"Markierungen", addMarker:"Markierung hinzufügen", insertMarkers:"Markierungen einfügen", share:"Link-Builder", buildLink:"Hash erstellen", parseLink:"Hash auswerten", route:"Routenmatrix", insertRoute:"Routenmatrix einfügen" },
  ja: { title:"サバイバルプランナー", language:"言語", sampleNote:"サンプルデータのみ。ゲームには接続しません。", gps:"GPSトラック再生", insertTrack:"トラック表を挿入", loot:"ルート検索", insertChecklist:"チェックリストを挿入", compare:"アイテム比較", insertCompare:"比較を挿入", risk:"ゾンビリスク表", riskNote:"密度バンドはサンプル値です。", insertRisk:"リスク表を挿入", floors:"フロア制圧計画", floorCount:"地上階数", insertFloors:"計画を挿入", markers:"マーカー", addMarker:"マーカー追加", insertMarkers:"マーカーを挿入", share:"共有リンク作成", buildLink:"ハッシュ作成", parseLink:"ハッシュ解析", route:"ルート表", insertRoute:"ルート表を挿入" }
};

var gpsTrack = [];
var SPEED = { walk: 120, run: 200, drive: 800 };

function $(id) { return document.getElementById(id); }
function status(msg) { $("status").textContent = msg; }
function distance(a, b) { return Math.hypot(b.x - a.x, b.y - a.y); }
function nearestTown(x, y) {
  return TOWNS.reduce(function (best, t) {
    var d = Math.hypot(t.x - x, t.y - y);
    return d < best.d ? { town: t, d: d } : best;
  }, { town: TOWNS[0], d: Infinity });
}

/* Insert a values block as an Excel table on the active sheet. */
function insertTable(name, headers, rows, after) {
  return Excel.run(function (ctx) {
    var sheet = ctx.workbook.worksheets.getActiveWorksheet();
    var range = sheet.getRangeByIndexes(0, 0, rows.length + 1, headers.length);
    range.values = [headers].concat(rows);
    var table = sheet.tables.add(range, true);
    table.name = name;
    range.format.autofitColumns();
    if (after) { after(sheet, range); }
    return ctx.sync();
  }).then(function () { status(name + " inserted."); })
    .catch(function (e) { status("Error: " + e.message); });
}

/* GPS replay: parse a pasted or uploaded sample CSV log. */
function parseGps(text) {
  gpsTrack = text.trim().split(/\r?\n/).slice(1).map(function (line) {
    var p = line.split(",");
    return { t: p[0], x: +p[1], y: +p[2], z: +p[3] || 0, facing: +p[4] || 0 };
  }).filter(function (r) { return isFinite(r.x) && isFinite(r.y); });
  $("gpsScrub").max = Math.max(0, gpsTrack.length - 1);
  showGps(0);
}
function showGps(i) {
  if (!gpsTrack.length) { $("gpsOut").textContent = "Load data/sample-gps-log.csv to replay a sample track."; return; }
  var r = gpsTrack[i], near = nearestTown(r.x, r.y);
  var travelled = 0;
  for (var k = 1; k <= i; k++) { travelled += distance(gpsTrack[k - 1], gpsTrack[k]); }
  $("gpsOut").textContent = r.t + "  x " + r.x + ", y " + r.y + ", floor " + r.z +
    ", facing " + r.facing + " deg\nNearest town: " + near.town.name +
    " (" + Math.round(near.d) + " tiles)\nDistance travelled: " + Math.round(travelled) + " tiles";
}

function lootMatches() {
  var q = $("lootSearch").value.toLowerCase();
  return ITEMS.filter(function (i) {
    return !q || (i.name + " " + i.category + " " + i.spawns).toLowerCase().indexOf(q) >= 0;
  });
}

function markers() {
  try { return JSON.parse(localStorage.getItem("pz-markers") || "[]"); } catch (e) { return []; }
}
function showMarkers() {
  $("markerOut").textContent = markers().map(function (m) {
    return m.name + " (" + m.type + ") " + m.x + ", " + m.y;
  }).join("\n") || "No markers yet.";
}

function routeText() {
  var a = TOWNS[$("fromTown").selectedIndex], b = TOWNS[$("toTown").selectedIndex];
  var d = distance(a, b);
  $("routeOut").textContent = a.name + " to " + b.name + ": " + Math.round(d) + " tiles, walk " +
    Math.round(d / SPEED.walk) + " min, run " + Math.round(d / SPEED.run) +
    " min, drive " + Math.round(d / SPEED.drive) + " min (straight line estimate)";
}

function applyLanguage(code) {
  var dict = STRINGS[code] || STRINGS.en;
  document.querySelectorAll("[data-i18n]").forEach(function (el) {
    var key = el.getAttribute("data-i18n");
    if (dict[key]) { el.textContent = dict[key]; }
  });
  localStorage.setItem("pz-lang", code);
}

function fillSelect(id, labels) {
  $(id).innerHTML = labels.map(function (l) { return "<option>" + l + "</option>"; }).join("");
}

Office.onReady(function () {
  fillSelect("itemA", ITEMS.map(function (i) { return i.name; }));
  fillSelect("itemB", ITEMS.map(function (i) { return i.name; }));
  fillSelect("fromTown", TOWNS.map(function (t) { return t.name; }));
  fillSelect("toTown", TOWNS.map(function (t) { return t.name; }));
  $("toTown").selectedIndex = 8;
  $("lang").value = localStorage.getItem("pz-lang") || "en";
  applyLanguage($("lang").value);
  showGps(0); showMarkers(); routeText();
  $("lootOut").textContent = lootMatches().length + " sample items. Search to filter.";

  $("lang").onchange = function () { applyLanguage(this.value); };
  $("gpsFile").onchange = function () {
    var f = this.files[0]; if (!f) { return; }
    f.text().then(parseGps);
  };
  $("gpsScrub").oninput = function () { showGps(+this.value); };
  $("gpsInsert").onclick = function () {
    insertTable("GpsTrack", ["Timestamp", "X", "Y", "Floor", "Facing"],
      gpsTrack.map(function (r) { return [r.t, r.x, r.y, r.z, r.facing]; }));
  };
  $("lootSearch").oninput = function () {
    $("lootOut").textContent = lootMatches().map(function (i) {
      return i.name + " - " + i.spawns;
    }).slice(0, 8).join("\n");
  };
  $("lootInsert").onclick = function () {
    insertTable("LootChecklist", ["Item", "Category", "Weight (sample)", "Spawn contexts (sample)", "Found"],
      lootMatches().map(function (i) { return [i.name, i.category, i.weight, i.spawns, "No"]; }));
  };
  $("compareInsert").onclick = function () {
    var a = ITEMS[$("itemA").selectedIndex], b = ITEMS[$("itemB").selectedIndex];
    insertTable("ItemCompare", ["Field", a.name, b.name], [
      ["Category", a.category, b.category],
      ["Weight (sample)", a.weight, b.weight],
      ["Spawn contexts (sample)", a.spawns, b.spawns]
    ]);
  };
  $("riskInsert").onclick = function () {
    var score = { Low: 1, Medium: 2, High: 3 };
    insertTable("ZombieRisk", ["Town", "X", "Y", "Density band (sample)", "Risk score"],
      TOWNS.map(function (t) { return [t.name, t.x, t.y, t.density, score[t.density]]; }),
      function (sheet) {
        var range = sheet.getRange("E2:E" + (TOWNS.length + 1));
        var cf = range.conditionalFormats.add(Excel.ConditionalFormatType.colorScale);
        cf.colorScale.criteria = { minimum: { type: "Number", value: 1, color: "#63BE7B" },
          midpoint: { type: "Number", value: 2, color: "#FFEB84" },
          maximum: { type: "Number", value: 3, color: "#F8696B" } };
      });
  };
  $("floorInsert").onclick = function () {
    var rows = [], top = Math.min(10, Math.max(0, +$("floorCount").value || 0));
    for (var z = -1; z <= top; z++) {
      rows.push([$("building").value, z === -1 ? "Basement" : "Floor " + z, "Not started", ""]);
    }
    insertTable("FloorPlan", ["Building", "Level", "Status", "Notes"], rows, function (sheet) {
      sheet.getRange("C2:C" + (rows.length + 1)).dataValidation.rule = {
        list: { inCellDropDown: true, source: "Not started,Clearing,Cleared,Unsafe" } };
    });
  };
  $("markerAdd").onclick = function () {
    var list = markers();
    list.push({ name: $("markerName").value || "Marker", x: +$("markerX").value || 0,
      y: +$("markerY").value || 0, type: $("markerType").value });
    localStorage.setItem("pz-markers", JSON.stringify(list));
    showMarkers();
  };
  $("markerInsert").onclick = function () {
    insertTable("Markers", ["Name", "Type", "X", "Y"],
      markers().map(function (m) { return [m.name, m.type, m.x, m.y]; }));
  };
  $("shareBuild").onclick = function () {
    $("shareText").value = "#" + Math.round(+$("shareX").value) + "x" +
      Math.round(+$("shareY").value) + "x" + Math.round(+$("shareZoom").value || 4);
    $("shareOut").textContent = "Hash: " + $("shareText").value;
  };
  $("shareParse").onclick = function () {
    var m = $("shareText").value.match(/#?(\d+)x(\d+)x(\d+)/);
    $("shareOut").textContent = m
      ? "x " + m[1] + ", y " + m[2] + ", zoom " + m[3] + ", nearest town " + nearestTown(+m[1], +m[2]).town.name
      : "No coordinates found in that hash.";
  };
  $("fromTown").onchange = routeText;
  $("toTown").onchange = routeText;
  $("routeInsert").onclick = function () {
    var rows = TOWNS.map(function (a) {
      return [a.name].concat(TOWNS.map(function (b) { return Math.round(distance(a, b)); }));
    });
    insertTable("RouteMatrix", ["From \\ To"].concat(TOWNS.map(function (t) { return t.name; })), rows);
  };
});
