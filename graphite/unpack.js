// Graphite's decoders for #pack= and #p2= links. The pages load this file only when a link needs it.
// It may be cached for a week: if it ever changes, raise the ?v= number in all seven index.html pages.

// PACK:BEGIN (the format is described in tools/table_pack.py)
// #pack= data -> the CSV's bytes. Throws if the link is damaged. Links already shared depend on every
// number and word in here: never change this block, add a new format under a new #name= instead.
function unpack(bytes) {
  var PRIMER = "\nYear,Month,Quarter,Date,Country,Town,Industry,Category,Status,Region,Name,Score,Mark,Grade,Age group,Hour,Week,Day\nTotal,Number of ,Average ,Median ,Percentage (%),Price ($),Rate (%),Index,Population,Sales,Revenue ($ million),Cost,Count,Students,Income,Temperature,Resale price\nMale,Female,Yes,No,Others,and above,and over,Below ,Under ,per month,per year,years\nJanuary,February,March,April,May,June,July,August,September,October,November,December\nMonday,Tuesday,Wednesday,Thursday,Friday,Saturday,Sunday\nSingapore,Malaysia,Indonesia,China,India,United States,Japan\nAng Mo Kio,Bedok,Bishan,Bukit Batok,Bukit Merah,Bukit Panjang,Bukit Timah,Central,Choa Chu Kang,Clementi,Geylang,Hougang,Jurong East,Jurong West,Kallang,Marine Parade,Pasir Ris,Punggol,Queenstown,Sembawang,Sengkang,Serangoon,Tampines,Toa Payoh,Woodlands,Yishun\n";
  var LISTS = ["Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec", "January February March April May June July August September October November December",
    "1st 2nd 3rd 4th 5th", "Mon Tue Wed Thu Fri Sat Sun", "Monday Tuesday Wednesday Thursday Friday Saturday Sunday"].map(function (s) { return s.split(" "); });
  function fail() { throw new Error("The data in that link is damaged."); }
  function crc32(b) {
    var c = -1;
    for (var i = 0; i < b.length; i++) { c ^= b[i]; for (var k = 0; k < 8; k++) c = c & 1 ? c >>> 1 ^ 0xEDB88320 : c >>> 1; }
    return ~c >>> 0;
  }
  // bytes 0-1: check of the rest of the link; 2-5: CRC-32 of the CSV; then the arithmetic-coded table
  if (bytes.length < 6 || (crc32(bytes.subarray(2)) & 65535) !== (bytes[0] | bytes[1] << 8)) fail();
  var wanted = (bytes[2] | bytes[3] << 8 | bytes[4] << 16 | bytes[5] << 24) >>> 0;

  // arithmetic decoder: p = chance of a 1, out of 65536
  var pos = 6, lo = 0, hi = 4294967295, x = 0;
  function next() { if (pos > bytes.length + 64) fail(); return pos < bytes.length ? bytes[pos++] : (pos++, 0); }
  for (var i = 0; i < 4; i++) x = (x << 8 | next()) >>> 0;
  function bit(p) {
    var r = hi - lo, m = lo + Math.floor(r / 65536) * p + Math.floor(r % 65536 * p / 65536), v = x <= m ? 1 : 0;
    if (v) hi = m; else lo = m + 1;
    while ((lo ^ hi) >>> 24 === 0) { lo = lo << 8 >>> 0; hi = (hi << 8 | 255) >>> 0; x = (x << 8 | next()) >>> 0; }
    return v;
  }

  // text: predicts each bit from the characters before it (whole-number maths only, so every browser agrees)
  var SQ = [1, 2, 3, 6, 10, 16, 27, 45, 73, 120, 194, 310, 488, 747, 1101, 1546, 2047, 2549, 2994, 3348, 3607, 3785, 3901, 3975, 4022, 4050, 4068, 4079, 4085, 4089, 4092, 4093, 4094];
  function squash(d) { if (d > 2047) return 4095; if (d < -2047) return 1; var w = d & 127, i = (d >> 7) + 16; return SQ[i] * (128 - w) + SQ[i + 1] * w + 64 >> 7; }
  var stretch = [], seen = new Map(), weights = {}, h = [0, 0, 0, 0, 0, 0], word = 0, textLeft = 200000;
  for (var d = -2047; d <= 2047; d++) while (stretch.length <= squash(d)) stretch.push(d);
  while (stretch.length < 4096) stretch.push(2047);
  function byte(known) {
    if (--textLeft < 0) fail();
    var c = 1, a = h[0] << 8 | h[1], ctx = ["0", "1," + h[0], "2," + a, "3," + a + "," + h[2], "4," + a + "," + (h[2] << 8 | h[3]), "w," + word, "6," + a + "," + (h[2] << 8 | h[3]) + "," + (h[4] << 8 | h[5])];
    for (var i = 7; i >= 0; i--) {
      var s = [], keys = [], deep = 0, dot = 0, k, e, p, n;
      for (k = 0; k < 7; k++) {
        keys.push(ctx[k] + "|" + c); e = seen.get(keys[k]);
        if (e === undefined) s.push(0, 0);
        else { p = e >> 10; s.push(stretch[p], (p - 2048) * Math.min(e & 63, 12) >> 4); if (k < 5) deep = k; }
      }
      s.push(256);
      var W = weights[deep] || (weights[deep] = s.map(function (_, j) { return j === 14 ? 0 : j & 1 ? 9000 : 15000; }));
      for (k = 0; k < 15; k++) dot += s[k] * W[k];
      var q = squash(Math.max(-2047, Math.min(2047, Math.trunc(dot / 65536))));
      var b = known === undefined ? bit(Math.max(24, Math.min(65512, q * 16 + 8))) : known >> i & 1, err = ((b << 12) - q) * 6;
      for (k = 0; k < 15; k++) W[k] += Math.trunc(s[k] * err / 1024);
      for (k = 0; k < 7; k++) {
        e = seen.get(keys[k]); p = e === undefined ? 32768 : e >> 6; n = e === undefined ? 0 : e & 63;
        p += Math.trunc(((b ? 65535 : 0) - p) * Math.floor(655360 / (10 * n + 16)) / 65536);
        seen.set(keys[k], Math.max(16, Math.min(65519, p)) * 64 + Math.min(n + 1, k ? 40 : 60));
      }
      c = c * 2 + b;
    }
    c &= 255; h.unshift(c); h.pop();
    word = c >= 65 && c <= 90 || c >= 97 && c <= 122 || c > 127 ? Math.imul(word, 271) + (c | 32) | 0 : 0;
    return c;
  }
  function utf8(a) { return new TextDecoder("utf-8", { ignoreBOM: true }).decode(Uint8Array.from(a)); }
  function str() { for (var a = [], c; (c = byte()) !== 10;) a.push(c); return utf8(a); }

  // yes/no answers and whole numbers, each with its own running odds (starting at a : z)
  var odds = {};
  function yes(key, a, z) {
    var e = odds[key] || (odds[key] = [(a || 1) * 10, (z || 1) * 10]);
    var v = bit(Math.max(200, Math.min(65336, Math.floor(65536 * e[0] / (e[0] + e[1])))));
    e[v ? 0 : 1] += 20;
    if (e[0] + e[1] > 1300) { e[0] = (e[0] >> 1) + 1; e[1] = (e[1] >> 1) + 1; }
    return v;
  }
  function three(key) { for (var i = 2, m = 0; i >= 0; i--) m = m * 2 + yes(key + i + m); return m; }
  function raw(n) { for (var r = 0; n-- > 0;) r = r * 2 + bit(32768); return r; }
  function count(key) { var n = 0; while (yes(key + n)) if (++n > 50) fail(); return Math.pow(2, n) + raw(n) - 1; }
  function len(a) { var n = 0; while (a >= 1) { a = Math.floor(a / 2); n++; } return n; }
  function signed(key, n, last) { // a number of about n bits
    var z = key + (n < 3 ? "z" + n : "z"), j = 0;
    if (yes(z + "u", 1, 2)) { n++; while (yes(key + "U" + Math.min(j++, 3), 1, 3)) if (++n > 50) fail(); }
    else while (n > 0 && yes(z + "D" + Math.min(j, 4), j ? 1 : 3, j ? 1 : 3)) { n--; j++; }
    if (!n) return 0;
    for (var r = 1, i = n - 2; i >= 0; i--) r = r * 2 + (i >= n - 3 ? yes(key + "m" + (n - 2 - i) + (r & 1), 5, 6) : bit(32768));
    return yes(key + "s" + last) ? -r : r;
  }

  // a column of numbers: differences from a prediction
  function show(v, d, f) { // d decimals (or trailing zeros); f: 0 fixed, 1 no trailing zeros, 2 at least ".0"
    if (d <= 0) return String(v * Math.pow(10, -d)) + (f === 2 ? ".0" : "");
    var s = String(Math.abs(v)).padStart(d + 1, "0"), q = s.slice(-d);
    if (f) q = q.replace(/0+$/, "") || (f === 2 ? "0" : "");
    return (v < 0 ? "-" : "") + s.slice(0, -d) + (q ? "." + q : "");
  }
  function predict(m, v, left, i) {
    var a = null, b = null, l = left && left[i] !== null ? left[i] : null;
    for (var j = i - 1; j >= 0 && b === null; j--) if (v[j] !== null) { if (a === null) a = v[j]; else b = v[j]; }
    if (m === 0) return 0;
    if (m === 1) return a || 0;
    if (m === 2) return b === null ? a || 0 : 2 * a - b;
    if (m === 3) return l === null ? a || 0 : l;
    if (m === 4) return a === null ? l || 0 : l === null || left[i - 1] === null ? a : a + l - left[i - 1];
    return i < 13 || v[i - 1] === null || v[i - 12] === null || v[i - 13] === null ? a || 0 : a + v[i - 12] - v[i - 13];
  }
  function numbers(rows, left) {
    var d = yes("dz") ? count("dn") : -1, f = yes("f", 1, 2) ? yes("f2", 2, 1) ? 2 : 1 : 0, m = three("m");
    d = d < 0 ? 0 : d % 2 ? -(d + 1) / 2 : d / 2 + 1;
    if (d > 8 || d < -14) fail();
    left = left && left.d === d ? left.v : null;
    var size = count("e0") * 16, gaps = yes("miss", 1, 5), v = [], last = 0, gap = 0, got = 0, r;
    if (size > 800) fail();
    for (var i = 0; i < rows; i++) {
      if (gaps && (gap = yes("M" + gap))) { v.push(null); continue; }
      if (!got && (m === 1 || m === 2 || m === 5)) { r = count("fst"); v.push(r && yes("fs", 1, 20) ? -r : r); }
      else {
        r = signed("n" + (m ? 1 : 0), size + 8 >> 4, last); v.push(predict(m, v, left, i) + r);
        size += Math.trunc((len(Math.abs(r)) * 16 - size) / 5); last = Math.sign(r);
      }
      got = 1;
    }
    return { d: d, v: v, text: v.map(function (a) { return a === null ? "" : show(a, d, f); }) };
  }

  // a column like "Jan 2024 (1st)": the fixed text once, then how each changing part steps
  function pattern(rows) {
    var fixed = str().split("\x01"), F = [], out = [], i, j;
    if (fixed.length > 40) fail();
    for (j = 1; j < fixed.length; j++) { var t = three("t"); F.push({ t: t, w: t === 1 ? count("w") : 0, v: 0, top: -1, size: 16, mem: {}, wrapped: 0 }); }
    var order = F.slice(); if (!yes("rtl")) order.reverse();
    for (i = 0; i < rows; i++) {
      var carry = "-";
      order.forEach(function (f, o) {
        if (f.w > 9 || f.t > 6) fail();
        if (!i) f.v = f.t >= 2 ? raw(4) : count("pf");
        else {
          var was = f.v, k = carry + (was >= f.top && i > 1 && f.wrapped ? "T" : ""), g = f.mem[k], known = g !== undefined;
          if (!known) g = carry === "S" ? 0 : 1;
          if (yes("same" + (known ? 1 : 0) + (f.mem[k + "n"] > 1 ? 1 : 0), 4, 1)) { f.v = was + g; f.mem[k + "n"] = (f.mem[k + "n"] || 0) + 1; }
          else { var r = signed("p", f.size + 8 >> 4, 0); f.v = was + g + r; f.size += Math.trunc((len(Math.abs(r)) * 16 - f.size) / 3); f.mem[k + "n"] = 0; }
          f.mem[k] = f.v - was;
          if (f.v < was) f.wrapped = 1;
          carry = o && carry === "S" ? "S" : f.v < was ? "W" : f.v === was ? "0" : "S";
        }
        if (f.v > f.top) f.top = f.v;
      });
      out.push(fixed.map(function (s, j) {
        if (j === F.length) return s;
        var f = F[j];
        return s + (f.t === 0 ? f.v : f.t === 1 ? String(f.v).padStart(f.w, "0") : LISTS[f.t - 2][f.v]);
      }).join(""));
    }
    return out;
  }

  function cell(c) { return /[",\n\r]/.test(c) ? '"' + c.replace(/"/g, '""') + '"' : c; }
  function table() {
    var eol = yes("crlf", 1, 4) ? "\r\n" : "\n", end = yes("end", 3, 1), rows = count("R"), n = count("C") + 1, cols = [], left = null, i, j;
    if (rows > 10000 || n > 101 || rows * n > 200000) fail();
    for (j = 0; j < n; j++) cols.push([str()]);
    for (j = 0; j < n; j++) {
      var c = [];
      if (yes("kn" + (j ? 1 : 0), j ? 6 : 1, 1)) c = (left = numbers(rows, left)).text;
      else { left = null; if (yes("kp")) c = pattern(rows); else for (i = 0; i < rows; i++) c.push(str()); }
      cols[j] = cols[j].concat(c);
    }
    return new TextEncoder().encode(cols[0].map(function (_, i) { return cols.map(function (c) { return cell(c[i]); }).join(","); }).join(eol) + (end ? eol : ""));
  }
  function plain() { var a = [], n = count("len"); while (n-- > 0) a.push(byte()); return Uint8Array.from(a); }

  new TextEncoder().encode(PRIMER).forEach(function (c) { byte(c); });
  var csv = yes("whole", 1, 15) ? plain() : table();
  if (crc32(csv) !== wanted) fail();
  return csv;
}
// PACK:END

// PACK2:BEGIN (the format is described in tools/table_pack2.py)
// #p2= text -> the CSV's bytes. Throws if the link is damaged. Links already shared depend on every
// number, word and calculation in here (even the order of additions): never change a result of this
// block, add a new format under a new #name= instead.
// Built for speed: the packer first trains on WORDS and example tables. Here the end result of that
// training is stored (ODDS, WEIGHTS, LETTERS, BLEND, STEPS), except 155,000 letter statistics: those are
// worked out from TRAINING when a link first needs them (see slot()).
function unpack2(link) {
  var WORDS = "Afghanistan|Argentina|Australia|Austria|Bangladesh|Belgium|Brazil|Brunei|Cambodia|Canada|Chile|Colombia|Czechia|Denmark|Egypt|Ethiopia|Finland|France|Germany|Greece|Hong Kong|Hungary|Iceland|Iran|Iraq|Ireland|Israel|Italy|Kenya|Laos|Mexico|Morocco|Myanmar|Nepal|Netherlands|New Zealand|Nigeria|Norway|Pakistan|Peru|Philippines|Poland|Portugal|Romania|Russia|Saudi Arabia|South Africa|South Korea|Spain|Sri Lanka|Sweden|Switzerland|Taiwan|Thailand|Turkey|Ukraine|United Arab Emirates|United Kingdom|Vietnam|Asia|Africa|Europe|North America|South America|Oceania|World|Rest of World|Manufacturing|Construction|Wholesale Trade|Retail Trade|Transportation & Storage|Accommodation & Food Services|Information & Communications|Finance & Insurance|Real Estate|Professional Services|Administrative & Support Services|Public Administration & Defence|Education|Health & Social Services|Arts, Entertainment & Recreation|Utilities|Agriculture|Mining|Other Services Industries|Below Primary|Primary|Lower Secondary|Secondary|Post-Secondary (Non-Tertiary)|Diploma & Professional Qualification|Polytechnic|University|Degree|Junior College|Chinese|Malays|Indians|Others|Citizens|Permanent Residents|Non-Residents|Single|Married|Widowed|Divorced|Managers|Professionals|Technicians|Clerical Support Workers|Service & Sales Workers|Cleaners|Labourers|Employers|Employees|Own Account Workers|HDB Dwellings|1- & 2-Room Flats|3-Room Flats|4-Room Flats|5-Room & Executive Flats|Condominiums & Other Apartments|Landed Properties|Ang Mo Kio GRC|Bishan-Toa Payoh GRC|Sembawang GRC|Bukit Panjang SMC|Hougang SMC|West Coast|East Coast|Marine Parade|Tanjong Pagar|Holland|Radin Mas|Bukit Gombak|Potong Pasir|Yio Chu Kang|North|South|East|West|Central|North-East|Total|Overall|Others|Not Stated|Running|Offline|Online|Error|Maintenance|Full|Empty|Open|Closed|Active|Inactive|Pending|Completed|Failed|Success|Unknown|Food|Clothing & Footwear|Housing|Household|Health Care|Transport|Communication|Recreation & Culture|Education|Miscellaneous|Petrol|Diesel|Electricity|Town gas|Natural gas|Oil|Coal|Solar|Water|Rice|Chicken|Fish|Meat|Pork|Beef|Eggs|Milk|Bread|Vegetables|Fruits|Coffee|Tea|Revenue|Expenditure|Profit|Loss|Budget|Actual|Target|Forecast|Growth (%)|Change (%)|Share (%)|Percentage|Ratio|Score|Rating|Rank|Amount|Volume|Value|Quantity|Units|Usage|Uptime (%)|Downtime (%)|Number of residents ('000)|Number of households ('000)|Number of students|Number of units|Resident population|Passengers|Visitors|Arrivals|Employed|Unemployment rate (%)|Labour force participation rate (%)|Under $1,000|Below $1,000|$1,000 - $1,999|$2,000 - $2,999|$10,000 - $14,999|$15,000 & over|$20,000 & above|200k-250k|250k-300k|$1M and above|Under 20|20-24 years|25-29 years|60-64 years|65 years & over|85 & over|1 person|2 persons|6 or more|GDP (current prices)|Consumer Price Index|Price ($/kg)|Price (S$)|Cost (US$ million)|Rate (per 1,000)|Speed (km/h)|Distance (km)|Area (sq m)|Energy (kWh)|Rainfall (mm)|Temperature (°C)|Weight (kg)|Time (min)|Median price ($)|Average price ($)|Total revenue ($ million)|Sales volume|Market share (%)|Year|Month|Quarter|Date|Time|Hour (SGT)|Period|Age group|Town|Region|Country|Industry|Category|Type|Status|Name||Year|Month|Quarter|Date|Country|Town|Industry|Category|Status|Region|Name|Score|Mark|Grade|Age group|Hour|Week|Day|Total|Number of |Average |Median |Percentage (%)|Price ($)|Rate (%)|Index|Population|Sales|Revenue ($ million)|Cost|Count|Students|Income|Temperature|Resale price|Male|Female|Yes|No|Others|and above|and over|Below |Under |per month|per year|years|January|February|March|April|May|June|July|August|September|October|November|December|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday|Singapore|Malaysia|Indonesia|China|India|United States|Japan|Ang Mo Kio|Bedok|Bishan|Bukit Batok|Bukit Merah|Bukit Panjang|Bukit Timah|Central|Choa Chu Kang|Clementi|Geylang|Hougang|Jurong East|Jurong West|Kallang|Marine Parade|Pasir Ris|Punggol|Queenstown|Sembawang|Sengkang|Serangoon|Tampines|Toa Payoh|Woodlands|Yishun|";
  var CELLS = [[0,"","Year"],[0,"Year","Total"],[0,"Total","Male"],[0,"Male","Female"],[0,"","Month"],[0,"Month","Price A ($)"],[0,"Price A ($)","Price B ($)"],[2,"","\x01 \x01 \x01"],[0,"","Quarter"],[0,"Quarter","Index"],[2,"","\x01 Q\x01"],[0,"","Month"],[0,"Month","Visitors"],[2,"","\x01 \x01"],[0,"","Hour"],[0,"Hour","Usage (%)"],[2,"","\x01:\x01"],[0,"","Score"],[0,"Score","Students"],[2,"","\x01-\x01"],[0,"","Age group"],[0,"Age group","Residents"],[2,"","\x01-\x01"],[0,"","Date"],[0,"Date","Value"],[2,"","\x01-\x01-\x01"],[0,"","Category"],[0,"Category","2024"],[0,"2024","2025"],[1,"","Food"],[1,"Food","Transport"],[1,"Transport","Housing"],[1,"Housing","Health"],[1,"Health","Education"],[1,"Education","Others"]]; // text of the example tables: [kind, cell above, cell]
  var ODDS = {"whole":[4,58],"crlf":[4,57],"end":[57,4],"R0":[57,4],"R1":[57,4],"R2":[39,21],"R3":[12,47],"C0":[57,4],"C1":[9,51],"C2":[10,30],"kn0":[9,51],"dz":[30,30],"f":[13,46],"miss":[4,58],"neg":[4,58],"L0":[4,58],"r00-":[6,53],"r00=":[4,59],"kn1":[58,4],"r02-":[4,56],"r02=":[4,55],"R4":[10,30],"kp":[50,10],"t20":[4,58],"t10":[8,51],"t00":[22,38],"w0":[55,5],"w1":[5,55],"t01":[10,50],"rtl":[18,41],"pf0":[46,14],"pf1":[37,22],"pf2":[41,18],"pf3":[55,5],"pf4":[45,15],"pf5":[54,6],"pf6":[54,6],"pf7":[54,6],"pf8":[54,6],"pf9":[54,6],"pf10":[6,54],"same00":[39,20],"pz1u":[44,15],"pz1D0":[18,42],"ps0":[30,30],"same10":[51,8],"pU0":[43,16],"pU1":[20,39],"pU2":[15,45],"pm01":[29,30],"pm11":[21,38],"pz2u":[50,9],"same11":[56,4],"pzu":[30,20],"dn0":[26,33],"dn1":[7,52],"f2":[13,46],"r10-":[15,45],"r00<":[33,26],"r10<":[33,26],"r10=":[4,56],"r01-":[6,54],"r01=":[18,41],"r12>":[5,55],"r01<":[11,48],"r11>":[6,54],"r12=":[6,54],"pm10":[21,38],"pU3":[10,50]};
  var WEIGHTS = {"0":[38633,1205,11000,6000,11000,6000,11000,6000,11000,6000,11000,6000,6468,-11615,25845,262,11000,6000,11000,6000,11000,6000,-15182],"1":[39405,-26705,40485,-9946,11000,6000,11000,6000,11000,6000,11000,6000,14170,-42828,32365,-20118,33220,-18811,39343,-9445,11000,6000,-13060],"2":[41147,-29255,39810,-12274,31058,12487,11000,6000,11000,6000,11000,6000,48720,-25718,14702,3690,29494,-16605,29044,-22923,11000,6000,-17259],"3":[33482,-32109,17779,-23231,33894,4192,40598,8412,11000,6000,11000,6000,56255,-8436,-2246,-12392,25716,-17855,26453,-14127,11000,6000,2206],"4":[20461,-20866,26353,-11316,25152,-21632,27432,-24725,41532,5784,11000,6000,75649,-15640,39829,-12569,22152,-14863,27697,-12227,11000,6000,4499],"5":[27353,-14225,12101,-20857,18166,-13934,21126,-17822,38636,-10012,28247,-13168,74955,-29524,40004,-21838,17788,-14310,30393,-1876,-6072,-4453,-3201],"b001":[-3986,-10322,26718,17390,-1836,109,4708,932,7469,3177,9659,4073,11462,3476,16051,8657,3131,3424,6591,-153,2762,2984,3143],"b010":[59070,-40809,28975,-20456,37843,-13611,54826,-11939,54816,5042,35425,3319,70368,-31060,19552,18195,24575,-21299,18990,-25518,21006,4190,-1909],"b000":[36841,-44806,27102,-16264,15518,-6701,10686,-1633,16782,1093,60,960,16166,-4509,45421,-24223,32609,-13790,24182,-18665,-4818,978,-3867],"b011":[7842,2252,11610,5978,12685,7119,15284,8663,14116,8369,12301,6872,14993,9099,13497,7506,11000,6000,11525,6207,11000,6000,1262],"b201":[11007,2183,-1976,-6953,-4032,-5702,-1044,-3949,-170,-1547,4582,1999,11048,-751,5878,-3117,22034,10303,35045,17602,7200,4926,-18374],"b200":[18571,-5317,11570,-5356,21460,8031,9606,5713,11856,5609,15610,7019,16531,-4326,20876,-972,11589,-5380,30242,13520,12545,6342,-16307],"b210":[14692,6721,6077,1912,8882,5531,11000,6000,11000,6000,11000,6000,6077,1912,6390,2024,6077,1912,11000,6000,11000,6000,-5455],"b101":[9042,3483,13064,7285,12624,6972,11960,6523,8768,6453,10390,5439,8751,2795,10262,4290,9784,6366,10877,7280,13798,7046,2330],"b110":[16554,9749,16185,8273,22534,11113,21299,9889,23725,11113,14232,6992,32950,17292,30737,12771,9973,3859,9487,5555,13100,6636,77],"b111":[12475,7652,10624,4161,10624,4161,8002,4806,8002,4806,9001,5555,10444,4023,10624,4161,11000,6000,9001,5555,9001,5555,-1462]};
  var LETTERS = [0,4028,3006076,2097154,1496188,3552252,3145665,1048577,4028,766460,1868988,1514684,0,3145665,1048577,0,3477116,0,1440956,487740,1971836,216188,2044028,303612,0,0,0,1048577,1048577,0,0,0,123600,4028,0,0,765308,1323708,858108,161484,1631420,2418236,1578172,262279,2542524,2951228,1992764,32828,0,0,0,0,0,0,1048577,0,1048577,0,0,0,0,0,0,0,123600,0,4190332,0,0,0,0,0,4796,1670645,30460,283876,1124796,1048593,484044,0,2863484,1862908,1357042,1883004,2587900,1374396,786567,0,809660,918268,653756,3208508,3679420,384508,286460,0,0,0,0,0,0,0,0,0,0,0,0,0,1048577,0,0,0,3145665,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,4070672,0,0,0,0,4028,0,0,0,0,0,0,0,0,0,0,4796,0,1461984,476757,2099708,0,2696098,3495170,877622,524563,2546381,419524,3669899,1048577,0,0,4132001,2847420,2464103,1507487,2336866,2343888,3462250,1689315,629425,2591420,1412720,2883415,3894534,1048577,0,0,4190332,3143164,3220092,3368700,3015804,3817382,1723324,2058428,191542,1664188,1753468,1850546,3753788,419524,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,1048577,0,0,0,0,0,0,0,0,1048577,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0]; // the statistics of single letters, without any context
  var BLEND = [0.0004614428665339861,0.0006230203534882334,0.0008380470546778923,0.0007308399484685797,0.0005788862500832806,0.000839368072942137,0.0013010687134264235,0.0012159815763495576,0.0011174269417616853,0.0035816136396551843,0.0027333132479124412,0.0019237485967765577,0.9010071535259835,0.06503327247362133,0.0008240165892857082,0.007855748794480083,0.0002998950367459718,0.00030292007110897806,0.0005735029397892336,0.00029991140335820294,0.0003004379561790613,0.00030802763806389436,0.0009930899314197121,0.0002998956939327158,0.0004534432190725871,0.0013869647864370943,0.004116962678446161], REL = 0.28093710625606044, STEPS = [1,10,[-103,-43,-149,-33,-51,-135,-13,-155],[1,3,1,1,1,1,1,1]];
  var LISTS = ["Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec", "January February March April May June July August September October November December",
    "1st 2nd 3rd 4th 5th", "Mon Tue Wed Thu Fri Sat Sun", "Monday Tuesday Wednesday Thursday Friday Saturday Sunday"].map(function (s) { return s.split(" "); });
  var AZ = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";
  function fail() { throw new Error("The data in that link is damaged."); }
  function crc32(b) {
    var c = -1;
    for (var i = 0; i < b.length; i++) { c ^= b[i]; for (var k = 0; k < 8; k++) c = c >>> 1 ^ 0xEDB88320 & -(c & 1); }
    return ~c >>> 0;
  }
  function bytesOf(s) { return new TextEncoder().encode(s); }
  function check(n, b) { for (var c = crc32(b), s = "", i = 0; i < n; i++) s += AZ[c >>> 6 * i & 63]; return s; }
  // characters 0-1: check of the rest of the link; 2-5: check of the CSV; then the arithmetic-coded table
  if (!/^[\w-]{6,}$/.test(link) || check(2, bytesOf(link.slice(2))) !== link.slice(0, 2)) fail();
  var input = [], spare = 0, held = 0, i;
  for (i = 6; i < link.length; i++) {
    spare = (spare << 6 | AZ.indexOf(link[i])) & 65535; held += 6;
    if (held >= 8) { held -= 8; input.push(spare >> held & 255); }
  }
  if (held) input.push(spare << 8 - held & 255);

  // arithmetic decoder: p = chance of a 1, out of 65536
  var pos = 0, lo = 0, hi = 4294967295, x = 0;
  function next() { if (pos > input.length + 64) fail(); return pos < input.length ? input[pos++] : (pos++, 0); }
  for (i = 0; i < 4; i++) x = (x << 8 | next()) >>> 0;
  function bit(p) {
    var r = hi - lo, m = lo + (r >>> 16) * p + ((r & 65535) * p >>> 16), v = x <= m ? 1 : 0;
    if (v) hi = m; else lo = m + 1;
    while ((lo ^ hi) >>> 24 === 0) { lo = lo << 8 >>> 0; hi = (hi << 8 | 255) >>> 0; x = (x << 8 | next()) >>> 0; }
    return v;
  }
  function chance(p) { return Math.max(3, Math.min(65533, Math.floor(p * 65536))); }

  // ---- text: predicts each bit from the characters before it and the cell above (whole numbers only)
  var SQ = [1, 2, 3, 6, 10, 16, 27, 45, 73, 120, 194, 310, 488, 747, 1101, 1546, 2047, 2549, 2994, 3348, 3607, 3785, 3901, 3975, 4022, 4050, 4068, 4079, 4085, 4089, 4092, 4093, 4094];
  function squash(d) {
    if (d > 2047) d = 2047; else if (d < -2047) d = -2047; else d = Math.trunc(d);
    var w = d & 127, i = (d >> 7) + 16;
    return SQ[i] * (128 - w) + SQ[i + 1] * w + 64 >> 7;
  }
  var stretch = new Int32Array(4096).fill(2047), rate = new Int32Array(61);
  for (var d = -2047, n = 0; d <= 2047; d++) for (var to = squash(d); n <= to; n++) stretch[n] = d;
  for (i = 0; i < 61; i++) rate[i] = Math.floor(655360 / (10 * i + 20));

  // TRAINING: every character of WORDS and CELLS, with what was known just before it
  var words = bytesOf(WORDS.split("|").join("\n")), size = words.length;
  CELLS = CELLS.map(function (c) { c[2] = bytesOf(c[2] + "\n"); size += c[2].length; return c; });
  var T = new Uint8Array(size + 8), tWord = new Int32Array(size), tBefore = new Int32Array(size), tAbove = new Int32Array(size), tStart = new Int32Array(size), N = 0;
  var h0 = 0, h1 = 0, h2 = 0, h3 = 0, h4 = 0, h5 = 0, h6 = 0, h7 = 0, word = 0, before = 0, kind = 0, above = [10], at = 0, same = 1, up = 10;
  function begin(k, a) { kind = k; above = a; at = 0; same = 1; up = above[0]; }
  function typed(c) { // c was the next character
    if (c !== up) same = 0;
    at++; up = at < above.length ? above[at] : 0;
    h7 = h6; h6 = h5; h5 = h4; h4 = h3; h3 = h2; h2 = h1; h1 = h0; h0 = c;
    if (c >= 65 && c <= 90 || c >= 97 && c <= 122 || c > 127) word = Math.imul(word, 271) + (c | 32) | 0;
    else { if (word) before = word; if (c === 10) before = 0; word = 0; }
  }
  function train(b) {
    for (var i = 0; i < b.length; i++) {
      tWord[N] = word; tBefore[N] = before; tAbove[N] = same << 16 | up << 8 | h0; tStart[N] = kind << 16 | Math.min(at, 2) << 8 | (at ? h0 : 0);
      T[8 + N++] = b[i]; typed(b[i]); // (T starts with 8 zeros: "nothing before it")
    }
  }
  train(words);
  CELLS.forEach(function (c) { begin(c[0], bytesOf(c[1] + "\n")); train(c[2]); });
  // where to find a context in there: chains of places with the same last one / two characters, or same word
  var one = new Int32Array(256).fill(-1), two = new Int32Array(65536).fill(-1), same1 = new Int32Array(N), same2 = new Int32Array(N), sameW = new Int32Array(N), wordAt = new Int32Array(1024).fill(-1);
  for (i = N - 1; i >= 0; i--) {
    var a1 = T[i + 7], a2 = a1 << 8 | T[i + 6], aw = (tWord[i] ^ tWord[i] >>> 10) & 1023;
    same1[i] = one[a1]; one[a1] = i; same2[i] = two[a2]; two[a2] = i; sameW[i] = wordAt[aw]; wordAt[aw] = i;
  }

  // letter statistics: counters[slot] = chance << 6 | times seen, for slots[slot] = context number << 8 | bits so far
  var slots = new Int32Array(1 << 12), counters = new Int32Array(1 << 12), used = 0, places = [null];
  function learn(e, v, most) { // a counter after one more bit
    var p = e ? e >> 6 : 32768, n = e & 63, q = ((v ? 65535 : 0) - p) * rate[n];
    p += q + (q >> 31 & 65535) >> 16;
    return (p < 16 ? 16 : p > 65519 ? 65519 : p) * 64 + (n < most ? n + 1 : most);
  }
  function find(key) {
    var m = slots.length - 1, i = Math.imul(key, -1640531527) >>> 12 & m;
    while (slots[i] !== key && slots[i] !== 0) i = i + 1 & m;
    return i;
  }
  function slot(id, c, most) { // new ones start with what TRAINING had to say
    var key = id << 8 | c, i = find(key);
    if (slots[i] === 0) {
      slots[i] = key; used++;
      for (var seen = places[id], n = seen.length, shift = Math.clz32(c) - 23, e = id === 1 ? LETTERS[c] : 0, j = 0; j < n; j++) {
        var t = seen[j] | 256;
        if (t >> shift === c) e = learn(e, t >> shift - 1 & 1, most);
      }
      counters[i] = e;
    }
    return i;
  }
  function room() { // before each character: grow the table when half full
    if (used * 2 < slots.length - 256) return;
    var s = slots, c = counters;
    slots = new Int32Array(s.length * 4); counters = new Int32Array(s.length * 4);
    for (var i = 0; i < s.length; i++) if (s[i]) { var j = find(s[i]); slots[j] = s[i]; counters[j] = c[i]; }
  }
  var known = new Int32Array(1 << 11), kk = new Int32Array(1 << 11), kx = new Int32Array(1 << 11), ky = new Int32Array(1 << 11), contexts = 0;
  function context(k, x, y) { // the number of context k with contents x, y; places = the characters that followed it in TRAINING
    var m = known.length - 1, i = Math.imul(Math.imul(x, -1640531527) ^ y, 668265263) + Math.imul(k, 40503) >>> 7 & m, j;
    while (known[i]) { if (kk[i] === k && kx[i] === x && ky[i] === y) return known[i]; i = i + 1 & m; }
    known[i] = ++contexts; kk[i] = k; kx[i] = x; ky[i] = y;
    var id = contexts, list = places[id] = [];
    if (contexts * 2 > m) {
      var old = [known, kk, kx, ky];
      known = new Int32Array(m * 4 + 4); kk = new Int32Array(m * 4 + 4); kx = new Int32Array(m * 4 + 4); ky = new Int32Array(m * 4 + 4); m = m * 4 + 3;
      for (j = 0; j < old[0].length; j++) if (old[0][j]) {
        i = Math.imul(Math.imul(old[2][j], -1640531527) ^ old[3][j], 668265263) + Math.imul(old[1][j], 40503) >>> 7 & m;
        while (known[i]) i = i + 1 & m;
        known[i] = old[0][j]; kk[i] = old[1][j]; kx[i] = old[2][j]; ky[i] = old[3][j];
      }
    }
    if (k === 0) return id; // (always number 1: the first one asked for; see LETTERS)
    var chain = null;
    if (k === 9 && !(x & 65280)) j = 0;
    else if (k === 1 || k === 8 || k === 9) { j = one[x & 255]; chain = same1; }
    else if (k === 6 || k === 7) { j = wordAt[(x ^ x >>> 10) & 1023]; chain = sameW; }
    else { j = two[k < 4 ? k === 2 ? x : x >>> 8 : x >>> 16]; chain = same2; }
    for (; j >= 0 && j < N; j = chain ? chain[j] : j + 1) {
      if (k === 3 ? T[j + 5] !== (x & 255) : k === 6 ? tWord[j] !== x : k === 7 ? tWord[j] !== x || tBefore[j] !== y : k === 8 ? tAbove[j] !== x : k === 9 ? tStart[j] !== x
        : (k === 4 || k === 5 || k === 10) && ((T[j + 5] << 8 | T[j + 4]) !== (x & 65535) || k !== 4 && (T[j + 3] << 8 | T[j + 2]) !== (k === 5 ? y : y >>> 16) || k === 10 && (T[j + 1] << 8 | T[j]) !== (y & 65535))) continue;
      list.push(T[j + 8]);
    }
    return id;
  }
  function weightsFor(key) {
    if (!WEIGHTS[key]) { WEIGHTS[key] = []; for (var j = 0; j < 11; j++) WEIGHTS[key].push(11000, 6000); WEIGHTS[key].push(0); }
    return WEIGHTS[key];
  }
  var ids = new Int32Array(11), at11 = new Int32Array(11), S = new Int32Array(23), textLeft = 30000;
  S[22] = 256;
  function byte() {
    if (--textLeft < 0) fail();
    var a = h0 << 8 | h1, b = h2 << 8 | h3, d = h4 << 8 | h5, c = 1, k, j;
    ids[0] = context(0, 0, 0); ids[1] = context(1, h0, 0); ids[2] = context(2, a, 0); ids[3] = context(3, a << 8 | h2, 0);
    ids[4] = context(4, a << 16 | b, 0); ids[5] = context(5, a << 16 | b, d); ids[6] = context(6, word, 0); ids[7] = context(7, word, before);
    ids[8] = context(8, same << 16 | up << 8 | h0, 0); ids[9] = context(9, kind << 16 | Math.min(at, 2) << 8 | (at ? h0 : 0), 0); ids[10] = context(10, a << 16 | b, d << 16 | h6 << 8 | h7);
    room();
    var W2 = weightsFor("b" + kind + (word ? 1 : 0) + same);
    for (var i = 7; i >= 0; i--) {
      var deep = 0, d1 = 0, d2 = 0;
      for (k = 0; k < 11; k++) {
        j = at11[k] = slot(ids[k], c, k ? 40 : 60);
        var e = counters[j], p = e >> 10, n = e & 63;
        if (e) { S[2 * k] = stretch[p]; S[2 * k + 1] = (p - 2048) * (n < 5 ? n : 5) >> 4; if (k < 6) deep = k; }
        else S[2 * k] = S[2 * k + 1] = 0;
      }
      var W1 = weightsFor(deep);
      for (k = 0; k < 23; k++) { d1 += S[k] * W1[k]; d2 += S[k] * W2[k]; }
      var v = bit(Math.max(24, Math.min(65512, squash((d1 + d2) / 131072) * 16 + 8)));
      var e1 = ((v << 12) - squash(d1 / 65536)) * 2, e2 = ((v << 12) - squash(d2 / 65536)) * 2;
      for (k = 0; k < 23; k++) { j = S[k] * e1; W1[k] += j + (j >> 31 & 1023) >> 10; j = S[k] * e2; W2[k] += j + (j >> 31 & 1023) >> 10; }
      for (k = 0; k < 11; k++) counters[at11[k]] = learn(counters[at11[k]], v, k ? 40 : 60);
      c = c * 2 + v;
    }
    c &= 255; typed(c);
    return c;
  }
  function str() {
    for (var a = [], c; (c = byte()) !== 10;) a.push(c);
    return new TextDecoder("utf-8", { ignoreBOM: true }).decode(Uint8Array.from(a));
  }

  // ---- yes/no answers and whole numbers, each with its own running odds (starting at a : z)
  function yes(key, a, z) {
    var e = ODDS[key] || (ODDS[key] = [(a || 1) * 10, (z || 1) * 10]);
    var v = bit(Math.max(200, Math.min(65336, Math.floor(65536 * e[0] / (e[0] + e[1])))));
    e[v ? 0 : 1] += 20;
    if (e[0] + e[1] > 1300) { e[0] = (e[0] >> 1) + 1; e[1] = (e[1] >> 1) + 1; }
    return v;
  }
  function three(key) { for (var i = 2, m = 0; i >= 0; i--) m = m * 2 + yes(key + i + m); return m; }
  function raw(n) { for (var r = 0; n-- > 0;) r = r * 2 + bit(32768); return r; }
  function len(a) { var n = 0; while (a >= 1) { a = Math.floor(a / 2); n++; } return n; }
  function count(key) { var n = 0; while (yes(key + n)) if (++n > 50) fail(); return Math.pow(2, n) + raw(n) - 1; }
  function signed(key, n, last) { // a number of about n bits
    var z = key + (n < 3 ? "z" + n : "z"), j = 0;
    if (yes(z + "u", 1, 2)) { n++; while (yes(key + "U" + Math.min(j++, 3), 1, 3)) if (++n > 50) fail(); }
    else while (n > 0 && yes(z + "D" + Math.min(j, 4), j ? 1 : 3, j ? 1 : 3)) { n--; j++; }
    if (!n) return 0;
    for (var r = 1, i = n - 2; i >= 0; i--) r = r * 2 + (i >= n - 3 ? yes(key + "m" + (n - 2 - i) + (r & 1), 5, 6) : bit(32768));
    return yes(key + "s" + last) ? -r : r;
  }

  // ---- a column of numbers: 27 bell curves (guess + width), blended by how well each has done so far
  function curve(z) { // Student-t, 4 degrees of freedom; only + - * / and sqrt, so every browser agrees
    if (z > 1e8) return 1;
    if (z < -1e8) return 0;
    var u = z / Math.sqrt(4 + z * z);
    return 0.5 + 0.75 * u * (1 - u * u / 3);
  }
  function Fit(n) { // running least squares
    var A = new Float64Array(n * n), B = new Float64Array(n), M = new Float64Array(n * (n + 1)), y = new Float64Array(n), K = 0, w = n + 1;
    this.guess = function (f) {
      var out = 0, i, r, c, t;
      for (i = 0; i < n; i++) { for (c = 0; c < n; c++) M[i * w + c] = A[i * n + c]; M[i * w + n] = B[i]; }
      for (i = 0; i < n; i++) M[i * w + i] = M[i * w + i] + 0.5 * (M[i * w + i] / K) + 1e-9;
      for (i = 0; i < n; i++) {
        if (!(M[i * w + i] > 1e-12)) return null;
        for (r = i + 1; r < n; r++) { t = M[r * w + i] / M[i * w + i]; if (t) for (c = i; c <= n; c++) M[r * w + c] -= t * M[i * w + c]; }
      }
      for (i = n - 1; i >= 0; i--) { t = M[i * w + n]; for (c = i + 1; c < n; c++) t -= M[i * w + c] * y[c]; y[i] = t / M[i * w + i]; }
      for (i = 0; i < n; i++) out += y[i] * f[i];
      return out;
    };
    this.add = function (f, v) {
      K = K * 0.985 + 1;
      for (var i = 0; i < n; i++) { B[i] = B[i] * 0.985 + f[i] * v; for (var j = 0; j < n; j++) A[i * n + j] = A[i * n + j] * 0.985 + f[i] * f[j]; }
    };
  }
  function Steps(d, steps, times, n) { // how often each small step has been seen (kept in order of first sight)
    this.d = d;
    this.below = function (t) { var y = 1.5 * (curve(t / 2) + curve(t / 12)); for (var i = 0; i < steps.length; i++) if (steps[i] < t) y += times[i]; return y / (n + 3); };
    this.add = function (step) { var i = steps.indexOf(step); if (i < 0) { steps.push(step); times.push(1); } else times[i]++; n++; };
  }
  function show(v, d, f) { // d decimals (or trailing zeros); f: 0 fixed, 1 no trailing zeros, 2 at least ".0"
    if (d <= 0) return String(v * Math.pow(10, -d)) + (f === 2 ? ".0" : "");
    var s = String(Math.abs(v)).padStart(d + 1, "0"), q = s.slice(-d);
    if (f) q = q.replace(/0+$/, "") || (f === 2 ? "0" : "");
    return (v < 0 ? "-" : "") + s.slice(0, -d) + (q ? "." + q : "");
  }
  var blend = BLEND, rel = REL, every = new Steps(STEPS[0], STEPS[2], STEPS[3], STEPS[1]); // what one column teaches the next
  function numbers(rows, columns) {
    var d = 0, f = 0, digits = 0, n, k, q;
    if (yes("dz")) { n = count("dn"); d = n % 2 ? -(n + 1) / 2 : n / 2 + 1; }
    if (yes("f", 1, 2)) f = yes("f2", 2, 1) ? 2 : 1;
    var gaps = yes("miss", 1, 5), neg = yes("neg", 1, 6);
    while (digits < 3 && yes("L" + digits, 1, digits ? 1 : 2)) digits++;
    if (d < -14 || d > 8) fail();
    if (every.d !== d) every = new Steps(d, [], [], 0);
    var own = new Steps(d, [], [], 0), w0 = new Float64Array(27), w = new Float64Array(27), centre = new Float64Array(25), width = new Float64Array(25);
    for (k = 0; k < 27; k++) w[k] = w0[k] = blend[k] * 0.6 + 0.4 / 27;
    var near = columns.slice(-4).reverse(), left = near[0], fit = new Fit(3 + near.length), features = new Float64Array(3 + near.length), guess = new Float64Array(5), err = new Float64Array(5), tries = new Float64Array(5);
    var past = [], out = [], counts = {}, gap = 0, hit = 0, run = 0, lastRun = -1, r0 = 0, top = 0, under = 0, moved = 0, size = 0;
    var unit = Math.pow(10, digits), a = 0, min = 0, max = 0, fmin = 0, fmax = 0;
    features[0] = 1; centre[17] = centre[18] = centre[19] = centre[24] = 0;
    width[15] = width[16] = 0.02; width[17] = 10; width[18] = 1000; width[19] = 200000; width[23] = 1;
    function below(t) {
      for (var y = 0, k = 0; k < 25; k++) y += w[k] * curve((t - centre[k]) / width[k]);
      return y + w[25] * own.below(t - a) + w[26] * every.below(t - a);
    }
    function least(t) { // is the value at least t?
      var q = below(t - 0.5), room = fmax - fmin, v = bit(chance(room > 1e-13 ? (fmax - q) / room : 0.5));
      if (v) { min = t; fmin = q; } else { max = t; fmax = q; }
      return v;
    }
    function digit(j, was) { // one of the last digits, with its own statistics
      var one = Math.pow(10, j), key = j + "," + (was === 0 ? 1 : was === 9 ? 2 : 0), c = counts[key] || (counts[key] = Array(10).fill(1)), edges = [fmin], odd = [], q, p0 = 0, p1 = 10;
      for (q = 1; q < 10; q++) edges.push(below(min + q * one - 0.5));
      edges.push(fmax);
      for (q = 0; q < 10; q++) odd.push((Math.max(0, edges[q + 1] - edges[q]) + 1e-9) * c[q]);
      while (p1 - p0 > 1) {
        var mid = p0 + p1 >> 1, up = 0, both = 0;
        for (q = p0; q < p1; q++) { both += odd[q]; if (q >= mid) up += odd[q]; }
        if (bit(chance(up / both))) p0 = mid; else p1 = mid;
      }
      c[p0]++; min += p0 * one; fmin = edges[p0]; fmax = edges[p0 + 1];
      return p0;
    }
    for (var i = 0; i < rows; i++) {
      if (gaps && (gap = yes("M" + gap))) { out.push(null); continue; }
      n = past.length; a = n ? past[n - 1] : 0;
      var b = n > 1 ? past[n - 2] : a, big = Math.abs(a) + 1, value;
      features[1] = a - b;
      features[2] = n >= 13 ? past[n - 12] - past[n - 13] : n >= 5 ? past[n - 4] - past[n - 5] : 0;
      for (k = 0; k < near.length; k++) features[3 + k] = n ? near[k][i] - near[k][r0] : 0;
      var line = n > 2 ? fit.guess(features) : null;
      guess[0] = a; guess[1] = 2 * a - b; guess[2] = left && left[r0] ? a * (left[i] / left[r0]) : a;
      guess[3] = line === null ? a : a + line; guess[4] = left ? under ? left[i] * (top / under) : left[i] : a;
      if (n) for (k = 0; k < 5; k++) if (!(Math.abs(guess[k] - a) < 1e6 + 20 * big)) guess[k] = a;
      var start = 0.6 * rel * (n ? big : left ? Math.abs(left[i]) + 1 : 100);
      for (k = 0; k < 5; k++) {
        q = (err[k] + start) / (tries[k] + 0.6);
        centre[3 * k] = centre[3 * k + 1] = centre[3 * k + 2] = guess[k];
        width[3 * k] = Math.max(0.04, q * 0.35); width[3 * k + 1] = Math.max(0.04, q * 0.8); width[3 * k + 2] = Math.max(0.04, q * 1.8);
      }
      centre[15] = guess[1]; centre[16] = centre[20] = centre[21] = centre[22] = centre[23] = a;
      width[20] = big * 0.002; width[21] = big * 0.02; width[22] = big * 0.2; width[24] = big;

      if (n) hit = yes("r" + hit + (left ? left[i] === left[r0] ? 1 : 2 : 0) + (lastRun < 0 ? "-" : run < lastRun ? "<" : run === lastRun ? "=" : ">"), 1, 7); // unchanged?
      if (hit) value = a;
      else {
        min = neg ? -Infinity : 0; max = Infinity; fmin = neg ? 0 : below(-0.5); fmax = 1;
        var best = 0, side = 0;
        for (k = 1; k < 25; k++) if (w[k] > w[best]) best = k;
        var t = Math.floor(centre[best] / unit) * unit, step = Math.max(1, Math.floor(width[best] / unit)) * unit;
        if (t <= min) t = min + step;
        if (n && !digits && a >= min) { // up or down? (it's not a again)
          var f1 = below(a - 0.5), f2 = below(a + 0.5), more = Math.max(0, fmax - f2) + 1e-9, less = a > min ? Math.max(0, f1 - fmin) + 1e-9 : 0;
          if (less === 0 || bit(chance(more / (more + less)))) { side = 1; min = a + 1; fmin = f2; }
          else { side = -1; max = a; fmax = f1; }
          if (t <= min || t >= max) t = side > 0 ? min + 1 : max - 1;
        }
        if (t > min) {
          if (least(t)) while (max === Infinity) { t += step; least(t); step *= 2; if (step > 1e16) fail(); }
          else while (min === -Infinity || min === 0 && !neg && side <= 0) { t -= step; if (!neg && t <= 0 || least(t)) break; step *= 2; if (step > 1e16) fail(); }
        }
        while (max - min > unit) least(min + Math.floor((max - min) / unit / 2) * unit);
        for (var j = digits - 1, was = 5; j >= 0; j--) was = digit(j, was);
        value = min;
        if (Math.abs(value) >= 1125899906842624) fail();
      }

      out.push(value); // then learn from it
      if (n) { if (hit) run++; else { lastRun = run; run = 0; } }
      w[25] *= own.below(value + 1 - a) - own.below(value - a) + 1e-12;
      w[26] *= every.below(value + 1 - a) - every.below(value - a) + 1e-12;
      var total = w[25] + w[26];
      for (k = 0; k < 25; k++) { w[k] *= curve((value + 0.5 - centre[k]) / width[k]) - curve((value - 0.5 - centre[k]) / width[k]) + 1e-12; total += w[k]; }
      for (k = 0; k < 27; k++) w[k] = w[k] / total * 0.98 + 0.02 * w0[k];
      for (k = n ? 0 : 4; k < 5; k++) { err[k] = err[k] * 0.88 + Math.abs(value - guess[k]); tries[k] = tries[k] * 0.88 + 1; }
      if (n) {
        if (!hit && Math.abs(value - a) < 200) { own.add(value - a); every.add(value - a); }
        fit.add(features, value - a); moved += Math.abs(value - a); size += big;
      }
      if (left) { top += value; under += left[i]; }
      past.push(value); r0 = i;
    }
    blend = w;
    if (size) rel = (rel + 2 * moved / size) / 3 + 1e-6;
    var last = 0;
    columns.push(out.map(function (v) { return v === null ? last : last = v; }));
    return out.map(function (v) { return v === null ? "" : show(v, d, f); });
  }

  // ---- a column like "Jan 2024 (1st)": the fixed text once, then how each changing part steps
  function pattern(rows) {
    begin(2, [10]);
    var fixed = str().split("\x01"), F = [], out = [], i, j;
    if (fixed.length > 40) fail();
    for (j = 0; j < fixed.length - 1; j++) { var t = three("t"); F.push({ t: t, w: t === 1 ? count("w") : 0, v: 0, top: -1, size: 16, mem: {}, wrapped: 0 }); }
    var order = F.slice(); if (!yes("rtl")) order.reverse();
    for (i = 0; i < rows; i++) {
      var carry = "-";
      order.forEach(function (f, o) {
        if (f.w > 9 || f.t > 6) fail();
        if (!i) f.v = f.t >= 2 ? raw(4) : count("pf");
        else {
          var was = f.v, k = carry + (was >= f.top && i > 1 && f.wrapped ? "T" : ""), g = f.mem[k], had = g !== undefined;
          if (!had) g = carry === "S" ? 0 : 1;
          if (yes("same" + (had ? 1 : 0) + (f.mem[k + "n"] > 1 ? 1 : 0), 4, 1)) { f.v = was + g; f.mem[k + "n"] = (f.mem[k + "n"] || 0) + 1; }
          else { var r = signed("p", f.size + 8 >> 4, 0); f.v = was + g + r; f.size += Math.trunc((len(Math.abs(r)) * 16 - f.size) / 3); f.mem[k + "n"] = 0; }
          f.mem[k] = f.v - was;
          if (f.v < was) f.wrapped = 1;
          carry = o && carry === "S" ? "S" : f.v < was ? "W" : f.v === was ? "0" : "S";
        }
        if (f.v > f.top) f.top = f.v;
      });
      out.push(fixed.map(function (s, j) {
        if (j === F.length) return s;
        var f = F[j];
        return s + (f.t === 0 ? f.v : f.t === 1 ? String(f.v).padStart(f.w, "0") : LISTS[f.t - 2][f.v]);
      }).join(""));
    }
    return out;
  }

  // ---- the whole table
  function cell(c) { return /[",\n\r]/.test(c) ? '"' + c.replace(/"/g, '""') + '"' : c; }
  function table() {
    var eol = yes("crlf", 1, 4) ? "\r\n" : "\n", end = yes("end", 3, 1), rows = count("R"), n = count("C") + 1, cols = [], numeric = [], i, j;
    if (rows > 10000 || n > 101 || rows * n > 10000) fail();
    for (j = 0; j < n; j++) { begin(0, bytesOf((j ? cols[j - 1][0] : "") + "\n")); cols.push([str()]); }
    for (j = 0; j < n; j++) {
      var c = [];
      if (yes("kn" + (j ? 1 : 0), j ? 6 : 1, 1)) c = numbers(rows, numeric);
      else if (yes("kp")) c = pattern(rows);
      else for (i = 0; i < rows; i++) { begin(1, bytesOf((i ? c[i - 1] : "") + "\n")); c.push(str()); }
      cols[j] = cols[j].concat(c);
    }
    return bytesOf(cols[0].map(function (_, i) { return cols.map(function (c) { return cell(c[i]); }).join(","); }).join(eol) + (end ? eol : ""));
  }
  function plain() { var a = [], n = count("len"); begin(1, [10]); while (n-- > 0) a.push(byte()); return Uint8Array.from(a); }

  var csv = yes("whole", 1, 15) ? plain() : table();
  if (check(4, csv) !== link.slice(2, 6)) fail();
  return csv;
}
// PACK2:END
