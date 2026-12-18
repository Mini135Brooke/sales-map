/* Sales map panel for the Annual Sales Report.
   Reads and writes only the open workbook:
     Dashboard!B8:K8  state labels   Dashboard!B9:K9  state ticks (TRUE/FALSE)
     Dashboard!M9     include wholesalers
     Customers!A5:M3004  A account, B name, D state, E species, F status,
                         H repeat YTD, I repeat LY YTD, M last purchase
     Postcodes sheet (optional, from the CustomerPostcodes query): A account, B postcode
     Customer card!C4 account, C5 name (the panel fills these in)
     Settings: optional name HomeStates (e.g. "QLD,NT") for the My states button
     Optional name BackToMap: selecting that cell brings the panel back to the map. */
(function () {
  "use strict";

  var AU = ["WA", "NT", "SA", "QLD", "NSW", "VIC", "TAS", "ACT"];
  var K = Math.cos(25 * Math.PI / 180) * 100;
  var BOX = { NSW: [2628, 1867, 3771, 2801], VIC: [2625, 2448, 3442, 2963], QLD: [2356, 121, 3764, 1968], SA: [1541, 1650, 2628, 2856], WA: [88, 424, 1541, 2563], TAS: [2886, 3008, 3306, 3414], NT: [1541, 162, 2357, 1650], ACT: [3332, 2562, 3390, 2640] };
  var LABEL = { WA: [121.5, -26], NT: [133.4, -19.5], SA: [135.4, -29.8], QLD: [144.6, -22.5], NSW: [146.4, -32.0], VIC: [144.2, -37.0], TAS: [146.6, -42.0], ACT: [153.6, -36.2] };
  var STATUS = [
    ["New", "#3D8BD9", "#DCEAF7", "#1F4E79"],
    ["Up", "#1E6B3A", "#DDF0E1", "#1E6B3A"],
    ["Steady", "#9AA5B1", "#ECEFF3", "#4A5560"],
    ["Down", "#E0A800", "#FFF2C4", "#7A5B00"],
    ["Stopped", "#B42323", "#F8D7D7", "#9B1C1C"],
    ["Not yet", "#E07B00", "#FDE4CC", "#9A4A00"],
    ["No sales", "#5B6670", "#ECEFF3", "#4A5560"]
  ];
  var ST = {};
  STATUS.forEach(function (s) { ST[s[0]] = { c: s[1], bg: s[2], fg: s[3] }; });
  // Used only when the workbook has no Postcodes sheet yet (test mode).
  var DEMO_PC = { QLD: ["4000", "4350", "4700", "4810", "4455", "4405", "4720", "4610", "4570", "4740", "4883"], NT: ["0800", "0850", "0870"], NSW: ["2000", "2340", "2350", "2830", "2650", "2800", "2570", "2400", "2640", "2460", "2580", "2337"], ACT: ["2600", "2602"], VIC: ["3000", "3550", "3630", "3280", "3350", "3300", "3850", "3564", "3953"], TAS: ["7250", "7310", "7000", "7330"], SA: ["5000", "5290", "5271", "5253", "5453"], WA: ["6000", "6230", "6330", "6401", "6312", "6530", "6280", "6317", "6743"] };

  var S = {
    labels: [], ticks: {}, ws: false, home: null,
    cust: [], noLoc: [], testMode: false,
    statusOn: {}, view: null, selId: null, listIds: null, tab: "map"
  };
  STATUS.forEach(function (s) { S.statusOn[s[0]] = true; });
  var PC = null;

  function $(id) { return document.getElementById(id); }
  function el(tag, attrs, kids) {
    var e = document.createElement(tag);
    if (attrs) Object.keys(attrs).forEach(function (k) {
      if (k === "text") e.textContent = attrs[k];
      else if (k === "style") e.style.cssText = attrs[k];
      else if (k.slice(0, 2) === "on") e.addEventListener(k.slice(2), attrs[k]);
      else e.setAttribute(k, attrs[k]);
    });
    (kids || []).forEach(function (c) { if (c) e.appendChild(c); });
    return e;
  }
  function msg(t) { var m = $("msg"); m.hidden = !t; m.textContent = t || ""; }
  function money(n) { return (n < 0 ? "-$" : "$") + Math.round(Math.abs(n)).toLocaleString("en-AU"); }
  function proj(lat, lng) { return [(lng - 112) * K, (-9.5 - lat) * 100]; }

  /* ---------------- workbook ---------------- */
  function readTicks() {
    return Excel.run(function (ctx) {
      var ws = ctx.workbook.worksheets.getItem("Dashboard");
      var lab = ws.getRange("B8:K8").load("values");
      var tk = ws.getRange("B9:K9").load("values");
      var w = ws.getRange("M9").load("values");
      var hn = ctx.workbook.names.getItemOrNullObject("HomeStates");
      hn.load("name");
      return ctx.sync().then(function () {
        S.labels = lab.values[0].map(function (v) { return String(v).trim(); });
        S.ticks = {};
        S.labels.forEach(function (l, i) { S.ticks[l] = tk.values[0][i] === true; });
        S.ws = w.values[0][0] === true;
        if (hn.isNullObject) return;
        var hr = hn.getRange().load("values");
        return ctx.sync().then(function () {
          S.home = String(hr.values[0][0] || "").split(/[ ,;]+/).filter(Boolean).map(function (x) { return x.toUpperCase(); });
        });
      });
    });
  }

  function writeTicks() {
    return Excel.run(function (ctx) {
      var ws = ctx.workbook.worksheets.getItem("Dashboard");
      ws.getRange("B9:K9").values = [S.labels.map(function (l) { return !!S.ticks[l]; })];
      ws.getRange("M9").values = [[S.ws]];
      return ctx.sync();
    }).catch(function (e) { msg("Couldn't update the Dashboard ticks: " + e.message); });
  }

  function readCustomers() {
    return Excel.run(function (ctx) {
      var c = ctx.workbook.worksheets.getItem("Customers").getRange("A5:M3004").load("values");
      var pcs = ctx.workbook.worksheets.getItemOrNullObject("Postcodes");
      return ctx.sync().then(function () {
        var pcMap = null;
        var go = function () {
          var out = [], noLoc = [];
          S.testMode = !pcMap;
          c.values.forEach(function (r) {
            if (r[0] === "" || r[0] === null) return;
            var acct = String(r[0]);
            var state = String(r[3] || "");
            var pc = pcMap ? pcMap[acct] : demoPostcode(acct, state);
            var cu = {
              id: out.length + noLoc.length, acct: acct, name: String(r[1]), state: state, species: String(r[4] || ""),
              status: ST[r[5]] ? r[5] : "No sales", ty: Number(r[7]) || 0, ly: Number(r[8]) || 0,
              last: r[12], pc: pc || ""
            };
            var ll = pc && PC[pc];
            if (ll) { var p = proj(ll[0], ll[1]); var j = jitter(acct); cu.x = p[0] + j[0]; cu.y = p[1] + j[1]; out.push(cu); }
            else noLoc.push(cu);
          });
          S.cust = out; S.noLoc = noLoc;
        };
        if (pcs.isNullObject) { go(); return; }
        var used = pcs.getUsedRange().load("values");
        return ctx.sync().then(function () {
          pcMap = {};
          used.values.forEach(function (r, i) {
            if (i === 0 && isNaN(Number(r[0]))) return;
            var p = String(r[1] || "").trim();
            if (/^\d{3}$/.test(p)) p = "0" + p;
            if (r[0] !== "" && p) pcMap[String(r[0])] = p;
          });
          // An empty Postcodes sheet (before the live Exo query is set up) means test mode.
          if (!Object.keys(pcMap).length) pcMap = null;
          go();
        });
      });
    });
  }

  function demoPostcode(acct, state) {
    var l = DEMO_PC[state]; if (!l) return "";
    var h = 0; for (var i = 0; i < acct.length; i++) h = (h * 31 + acct.charCodeAt(i)) % 9973;
    return l[h % l.length];
  }
  // Customers in the same postcode would sit exactly on top of each other: spread them a little.
  function jitter(acct) {
    var h = 7; for (var i = 0; i < acct.length; i++) h = (h * 131 + acct.charCodeAt(i)) % 1000003;
    var a = (h % 360) * Math.PI / 180, r = 2 + (h % 7);
    return [Math.cos(a) * r, Math.sin(a) * r];
  }

  function openCard(cu) {
    return Excel.run(function (ctx) {
      var ws = ctx.workbook.worksheets.getItem("Customer card");
      ws.getRange("C4").values = [[Number(cu.acct)]];
      ws.getRange("C5").values = [[cu.name]];
      ws.activate();
      ws.getRange("C4").select();
      return ctx.sync();
    }).catch(function (e) { msg("Couldn't open the customer card: " + e.message); });
  }

  function watchBackToMap() {
    Excel.run(function (ctx) {
      var n = ctx.workbook.names.getItemOrNullObject("BackToMap");
      n.load("name");
      return ctx.sync().then(function () {
        if (n.isNullObject) return;
        var r = n.getRange(); r.load("address");
        return ctx.sync().then(function () {
          var target = r.address.split("!")[1].replace(/\$/g, "");
          var sheet = r.address.split("!")[0].replace(/'/g, "");
          var ws = ctx.workbook.worksheets.getItem(sheet);
          ws.onSelectionChanged.add(function (ev) {
            if (ev.address.replace(/\$/g, "") !== target) return;
            return Excel.run(function (c2) {
              var d = c2.workbook.worksheets.getItem("Dashboard"); d.activate(); d.getRange("B2").select();
              return c2.sync();
            }).then(function () { showTab("map"); });
          });
          return ctx.sync();
        });
      });
    }).catch(function () { /* optional feature */ });
  }

  function watchDashboard() {
    Excel.run(function (ctx) {
      ctx.workbook.worksheets.getItem("Dashboard").onChanged.add(function (ev) {
        // Only user edits fire this (not recalcs), so re-reading the ticks is cheap.
        if (!/(^|:)\$?[A-Z]+\$?(8|9)(\D|$)/.test(ev.address)) return;
        return readTicks().then(function () { drawPicker(); redrawMap(true); });
      });
      return ctx.sync();
    }).catch(function () {});
  }

  /* ---------------- state picker ---------------- */
  function drawPicker() {
    var svg = $("pick-svg");
    if (!svg.firstChild) {
      AU.forEach(function (c) {
        var p = document.createElementNS("http://www.w3.org/2000/svg", "path");
        p.setAttribute("d", window.SM_STATES[c]); p.setAttribute("data-st", c);
        p.addEventListener("click", function () { toggle(c); });
        svg.appendChild(p);
      });
      var a = proj(-35.3, 149.13), b = proj(-36.05, 152.6);
      var ln = document.createElementNS("http://www.w3.org/2000/svg", "line");
      ln.setAttribute("x1", a[0]); ln.setAttribute("y1", a[1]); ln.setAttribute("x2", b[0]); ln.setAttribute("y2", b[1]);
      ln.setAttribute("stroke", "#7A8794"); ln.setAttribute("stroke-width", "10");
      svg.appendChild(ln);
      AU.forEach(function (c) {
        var p = proj(LABEL[c][1], LABEL[c][0]);
        var bt = el("button", { type: "button", "class": "lbl", "data-st": c, text: c, onclick: function () { toggle(c); },
          style: "left:" + ((p[0] - 60) / 3900 * 100) + "%;top:" + ((p[1] - 90) / 3360 * 100) + "%" });
        $("pick-labels").appendChild(bt);
      });
    }
    AU.forEach(function (c) {
      var on = !!S.ticks[c];
      svg.querySelector('[data-st="' + c + '"]').setAttribute("fill", on ? "#2E6DA4" : "#D5DDE5");
      var b = $("pick-labels").querySelector('[data-st="' + c + '"]');
      b.style.background = on ? "#1F4E79" : "#fff"; b.style.color = on ? "#fff" : "#4A5560";
      b.setAttribute("aria-pressed", on ? "true" : "false");
    });
    var all = AU.every(function (c) { return S.ticks[c]; });
    $("btn-all").classList.toggle("on", all);
    $("sw-nz").checked = !!S.ticks.NZ; $("sw-other").checked = !!S.ticks.Other; $("sw-ws").checked = S.ws;
    var hb = $("btn-home");
    if (S.home && S.home.length) { hb.hidden = false; hb.textContent = "My states (" + S.home.join(", ") + ")"; }
  }
  function toggle(c) { S.ticks[c] = !S.ticks[c]; changed(); }
  function changed() { drawPicker(); writeTicks(); S.view = null; redrawMap(true); }

  /* ---------------- customer map ---------------- */
  var W = 320, H = 320;
  function selStates() { return AU.filter(function (c) { return S.ticks[c]; }); }
  function bounds(sel) {
    var b = null;
    (sel.length ? sel : AU).forEach(function (c) { var s = BOX[c]; b = b ? [Math.min(b[0], s[0]), Math.min(b[1], s[1]), Math.max(b[2], s[2]), Math.max(b[3], s[3])] : s.slice(); });
    return b;
  }
  function fit(b, pad) {
    var bw = Math.max(b[2] - b[0], 40), bh = Math.max(b[3] - b[1], 40);
    var s = Math.min(6, Math.min(W / bw, H / bh) * (pad || 0.9));
    return { s: s, ox: W / 2 - (b[0] + b[2]) / 2 * s, oy: H / 2 - (b[1] + b[3]) / 2 * s };
  }
  function visible() {
    var sel = selStates();
    return S.cust.filter(function (c) { return sel.indexOf(c.state) >= 0 && S.statusOn[c.status] && (S.ws || c.species !== "WHOLESALE"); });
  }
  function clusters(vis) {
    var v = S.view, R = 30, cl = [];
    vis.forEach(function (c) {
      var sx = c.x * v.s + v.ox, sy = c.y * v.s + v.oy;
      if (sx < -40 || sy < -40 || sx > W + 40 || sy > H + 40) return;
      for (var i = 0; i < cl.length; i++) {
        var q = cl[i];
        if (Math.abs(q.sx - sx) < R && Math.abs(q.sy - sy) < R) { q.items.push(c); q.sx += (sx - q.sx) / q.items.length; q.sy += (sy - q.sy) / q.items.length; return; }
      }
      cl.push({ sx: sx, sy: sy, items: [c] });
    });
    return cl;
  }

  function drawChips() {
    var box = $("chips"); box.innerHTML = "";
    STATUS.forEach(function (s) {
      var on = S.statusOn[s[0]];
      box.appendChild(el("button", { type: "button", "class": "chip" + (on ? "" : " off"), "aria-pressed": on ? "true" : "false",
        onclick: function () { S.statusOn[s[0]] = !on; S.listIds = null; drawChips(); redrawMap(); } },
        [el("i", { style: "background:" + s[1] }), document.createTextNode(s[0])]));
    });
  }

  function redrawMap(refit) {
    var box = $("map-box");
    W = box.clientWidth || 320; H = box.clientHeight || 320;
    if (refit || !S.view || (!S.userMoved && Math.abs(W - (S.fitW || 0)) > 2)) { S.view = fit(bounds(selStates())); S.fitW = W; S.userMoved = false; }
    var v = S.view;
    $("map-svg").setAttribute("viewBox", "0 0 " + W + " " + H);
    var g = $("map-g");
    if (!g.firstChild) AU.forEach(function (c) {
      var p = document.createElementNS("http://www.w3.org/2000/svg", "path");
      p.setAttribute("d", window.SM_STATES[c]); p.setAttribute("data-st", c); g.appendChild(p);
    });
    g.setAttribute("transform", "translate(" + v.ox + " " + v.oy + ") scale(" + v.s + ")");
    AU.forEach(function (c) { g.querySelector('[data-st="' + c + '"]').setAttribute("fill", S.ticks[c] ? "#FBFCFD" : "#DCE2E8"); });

    var vis = visible();
    var sel = selStates();
    $("count").textContent = vis.length + " customers in " + (sel.length === AU.length ? "all states" : sel.join(", ") || "no states") +
      (S.testMode ? " · test mode: postcodes are made up" : "");
    var bb = $("bubbles"); bb.innerHTML = "";
    clusters(vis).forEach(function (q) {
      var n = q.items.length, d, b;
      if (n === 1) {
        var c = q.items[0], on = S.selId === c.id; d = on ? 16 : 12;
        b = el("button", { type: "button", "class": "bub one", "aria-label": c.name,
          style: "left:" + (q.sx - d / 2) + "px;top:" + (q.sy - d / 2) + "px;width:" + d + "px;height:" + d + "px;background:" + ST[c.status].c +
            ";box-shadow:0 0 0 " + (on ? "3px #1C2833" : "1px " + ST[c.status].c) + ";z-index:" + (on ? 3 : 2),
          onclick: function () { if (!moved) { S.selId = c.id; S.listIds = null; redrawMap(); } } });
      } else {
        d = Math.round(24 + 6 * Math.log2(n));
        var cnt = {}; q.items.forEach(function (c) { cnt[c.status] = (cnt[c.status] || 0) + 1; });
        var acc = 0, segs = [];
        STATUS.forEach(function (s) { if (!cnt[s[0]]) return; var a = acc; acc += cnt[s[0]] / n * 100; segs.push(s[1] + " " + a + "% " + acc + "%"); });
        b = el("button", { type: "button", "class": "bub grp", "aria-label": n + " customers, zoom in",
          style: "left:" + (q.sx - d / 2) + "px;top:" + (q.sy - d / 2) + "px;width:" + d + "px;height:" + d + "px;background:conic-gradient(" + segs.join(",") + ");z-index:1",
          onclick: function () {
            if (moved) return;
            var xs = q.items.map(function (c) { return c.x; }), ys = q.items.map(function (c) { return c.y; });
            var nv = fit([Math.min.apply(null, xs), Math.min.apply(null, ys), Math.max.apply(null, xs), Math.max.apply(null, ys)], 0.6);
            if (nv.s <= S.view.s * 1.05) { S.listIds = q.items.map(function (c) { return c.id; }); S.selId = null; redrawMap(); }
            else { S.view = nv; S.userMoved = true; redrawMap(); }
          } }, [el("span", { text: String(n) })]);
      }
      bb.appendChild(b);
    });
    drawSide();
    $("nolocation").textContent = S.noLoc.length ? S.noLoc.length + " customers have no Australian postcode (NZ, Other or blank) and are not on the map" : "";
  }

  function byId(id) {
    for (var i = 0; i < S.cust.length; i++) if (S.cust[i].id === id) return S.cust[i];
    return null;
  }

  function drawSide() {
    var side = $("side"); side.innerHTML = "";
    if (S.selId !== null) {
      var c = byId(S.selId); if (!c) return;
      var st = ST[c.status];
      var last = typeof c.last === "number" ? new Date(Math.round((c.last - 25569) * 864e5)).toLocaleDateString("en-AU", { day: "numeric", month: "short", year: "numeric" }) : (c.last || "—");
      side.appendChild(el("div", { "class": "card" }, [
        el("div", { style: "display:flex;justify-content:space-between;gap:8px" }, [
          el("div", {}, [el("h2", { text: c.name }), el("div", { "class": "sub", text: c.acct + " · " + c.state + " " + c.pc + " · " + c.species })]),
          el("span", { "class": "pill", text: c.status, style: "background:" + st.bg + ";color:" + st.fg })
        ]),
        el("div", { "class": "kv" }, [
          el("div", {}, [document.createTextNode("Repeat YTD"), el("b", { text: money(c.ty) })]),
          el("div", {}, [document.createTextNode("Last year YTD"), el("b", { text: money(c.ly) })]),
          el("div", {}, [document.createTextNode("Last purchase"), el("b", { text: last })])
        ]),
        el("button", { type: "button", "class": "primary", text: "Open customer card", onclick: function () { openCard(c); } })
      ]));
    } else if (S.listIds) {
      side.appendChild(el("div", { "class": "sub", text: S.listIds.length + " customers here" }));
      var l = el("div", { "class": "list" });
      S.listIds.forEach(function (id) {
        var c = byId(id);
        l.appendChild(el("button", { type: "button", onclick: function () { S.selId = id; redrawMap(); } },
          [document.createTextNode(c.name), el("small", { text: c.pc + " · " + c.status })]));
      });
      side.appendChild(l);
    } else {
      side.appendChild(el("p", { "class": "hint", text: "Scroll to zoom, drag to move. Click a numbered bubble to zoom into it, or a dot for the customer's card." }));
    }
  }

  /* pan and zoom */
  var drag = null, moved = false;
  function zoomAt(f, px, py) {
    var v = S.view, ns = Math.max(0.05, Math.min(6, v.s * f)), r = ns / v.s;
    S.view = { s: ns, ox: px - (px - v.ox) * r, oy: py - (py - v.oy) * r }; S.userMoved = true; redrawMap();
  }
  function local(e) { var r = $("map-box").getBoundingClientRect(); return [e.clientX - r.left, e.clientY - r.top]; }
  function wireMap() {
    var box = $("map-box");
    box.addEventListener("wheel", function (e) { e.preventDefault(); var p = local(e); zoomAt(e.deltaY < 0 ? 1.3 : 1 / 1.3, p[0], p[1]); }, { passive: false });
    box.addEventListener("pointerdown", function (e) { if (e.target.closest(".zoom")) return; var p = local(e); drag = { x: p[0], y: p[1], ox: S.view.ox, oy: S.view.oy }; moved = false; });
    window.addEventListener("pointermove", function (e) {
      if (!drag) return; var p = local(e), dx = p[0] - drag.x, dy = p[1] - drag.y;
      if (!moved && Math.abs(dx) + Math.abs(dy) < 5) return;
      moved = true; box.classList.add("drag");
      S.view = { s: S.view.s, ox: drag.ox + dx, oy: drag.oy + dy }; S.userMoved = true; redrawMap();
    });
    window.addEventListener("pointerup", function () { drag = null; box.classList.remove("drag"); setTimeout(function () { moved = false; }, 0); });
    $("z-in").onclick = function () { zoomAt(1.6, W / 2, H / 2); };
    $("z-out").onclick = function () { zoomAt(1 / 1.6, W / 2, H / 2); };
    $("z-fit").onclick = function () { S.view = null; redrawMap(true); };
    window.addEventListener("resize", function () { redrawMap(); });
  }

  function showTab(t) {
    S.tab = t;
    $("view-states").hidden = t !== "states"; $("view-map").hidden = t !== "map";
    $("tab-states").setAttribute("aria-selected", t === "states"); $("tab-map").setAttribute("aria-selected", t === "map");
    if (t === "map") redrawMap();
  }

  function loadAll() {
    msg("");
    return readTicks().then(readCustomers).then(function () { drawPicker(); redrawMap(true); })
      .catch(function (e) { msg("This panel works with the Annual Sales Report only. (" + e.message + ")"); });
  }

  // v1.2: mark this workbook so the panel opens by itself every time the file opens
  // (needs TaskpaneId Office.AutoShowTaskpaneWithDocument in the manifest).
  function autoOpen() {
    try {
      var st = Office.context.document.settings;
      if (st.get("Office.AutoShowTaskpaneWithDocument") === true) return;
      st.set("Office.AutoShowTaskpaneWithDocument", true);
      st.saveAsync(function () {});
    } catch (e) { /* not supported: ignore */ }
  }

  Office.onReady(function (info) {
    if (info.host !== Office.HostType.Excel) { msg("Open this in Excel."); return; }
    $("tab-states").onclick = function () { showTab("states"); };
    $("tab-map").onclick = function () { showTab("map"); };
    $("btn-all").onclick = function () { AU.forEach(function (c) { S.ticks[c] = true; }); changed(); };
    $("btn-home").onclick = function () { AU.forEach(function (c) { S.ticks[c] = S.home.indexOf(c) >= 0; }); changed(); };
    $("sw-nz").onchange = function () { S.ticks.NZ = this.checked; writeTicks(); };
    $("sw-other").onchange = function () { S.ticks.Other = this.checked; writeTicks(); };
    $("sw-ws").onchange = function () { S.ws = this.checked; writeTicks(); redrawMap(); };
    $("btn-reload").onclick = loadAll;
    drawChips(); wireMap();
    fetch("postcodes.json").then(function (r) { return r.json(); }).then(function (j) { PC = j; return loadAll(); })
      .then(function () { watchBackToMap(); watchDashboard(); showTab("map"); autoOpen(); })
      .catch(function (e) { msg("Couldn't load the postcode list: " + e.message); });
  });
})();
