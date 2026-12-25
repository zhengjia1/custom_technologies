"""Packs a small CSV table into fewer bytes than gzip, for #pack= links (see csv_to_link.py).

    pack(csv_bytes) -> bytes      unpack(packed_bytes) -> csv_bytes

Lossless: the CSV comes back byte for byte. pack() unpacks its own result before returning it.

Format: 2 bytes  low half of the CRC-32 of everything after them (a damaged link is refused at once)
        4 bytes  CRC-32 of the CSV (nothing is shown unless the finished table matches)
        rest     arithmetic-coded table, column by column:
                 numbers  as differences from a prediction (previous row, trend, column to the left, a year ago)
                 patterns such as "Jan 2024 (1st)", as the steps between rows
                 text     predicted letter by letter from the text before it, starting from PRIMER
                 (a file that isn't a clean table is packed as plain text)

FROZEN: links already shared can only be read while every number and word here stays the same, here and
in the unpack() of all seven index.html pages. For a better format, add a new one under a new #name=.
Only whole-number maths is used, so Python and every browser make identical predictions.
Reading and writing share one code path: a function given no value reads it, given a value it writes it.
"""
import csv
import io
import math
import re
import zlib

PRIMER = (
    "\n"
    "Year,Month,Quarter,Date,Country,Town,Industry,Category,Status,Region,Name,Score,Mark,Grade,Age group,"
    "Hour,Week,Day\n"
    "Total,Number of ,Average ,Median ,Percentage (%),Price ($),Rate (%),Index,Population,Sales,"
    "Revenue ($ million),Cost,Count,Students,Income,Temperature,Resale price\n"
    "Male,Female,Yes,No,Others,and above,and over,Below ,Under ,per month,per year,years\n"
    "January,February,March,April,May,June,July,August,September,October,November,December\n"
    "Monday,Tuesday,Wednesday,Thursday,Friday,Saturday,Sunday\n"
    "Singapore,Malaysia,Indonesia,China,India,United States,Japan\n"
    "Ang Mo Kio,Bedok,Bishan,Bukit Batok,Bukit Merah,Bukit Panjang,Bukit Timah,Central,Choa Chu Kang,"
    "Clementi,Geylang,Hougang,Jurong East,Jurong West,Kallang,Marine Parade,Pasir Ris,Punggol,Queenstown,"
    "Sembawang,Sengkang,Serangoon,Tampines,Toa Payoh,Woodlands,Yishun\n")
LISTS = [s.split() for s in (
    "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec",
    "January February March April May June July August September October November December",
    "1st 2nd 3rd 4th 5th",
    "Mon Tue Wed Thu Fri Sat Sun",
    "Monday Tuesday Wednesday Thursday Friday Saturday Sunday")]
MAX_ROWS, MAX_COLUMNS, MAX_CELLS, MAX_TEXT = 10000, 101, 200000, 200000  # the pages refuse more


def _div(a, b):
    """a / b rounded towards zero, like JavaScript's Math.trunc."""
    return a // b if a >= 0 else -(-a // b)


# ---------- arithmetic coder: p = chance of a 1, out of 65536 ----------
def _split(lo, hi, p):
    r = hi - lo
    return lo + (r >> 16) * p + ((r & 65535) * p >> 16)


class _Writer:
    def __init__(self):
        self.lo, self.hi, self.out = 0, 0xFFFFFFFF, bytearray()

    def bit(self, p, v):
        m = _split(self.lo, self.hi, p)
        if v:
            self.hi = m
        else:
            self.lo = m + 1
        while (self.lo ^ self.hi) >> 24 == 0:
            self.out.append(self.hi >> 24)
            self.lo = self.lo << 8 & 0xFFFFFFFF
            self.hi = (self.hi << 8 | 255) & 0xFFFFFFFF
        return v

    def finish(self):
        """The fewest bytes that still land in the range; the reader sees zeros after the end."""
        for n in range(5):
            step = 1 << 32 - 8 * n
            v = -(-self.lo // step) * step
            if v <= self.hi:
                self.out += v.to_bytes(5, "big")[1:1 + n]
                break
        return bytes(self.out).rstrip(b"\0")


class _Reader:
    def __init__(self, data):
        self.data, self.pos, self.lo, self.hi, self.x = data, 0, 0, 0xFFFFFFFF, 0
        for _ in range(4):
            self.x = self.x << 8 | self._next()

    def _next(self):
        self.pos += 1
        if self.pos > len(self.data) + 65:
            raise ValueError("damaged data")
        return self.data[self.pos - 1] if self.pos <= len(self.data) else 0

    def bit(self, p, _=None):
        m = _split(self.lo, self.hi, p)
        v = 1 if self.x <= m else 0
        if v:
            self.hi = m
        else:
            self.lo = m + 1
        while (self.lo ^ self.hi) >> 24 == 0:
            self.lo = self.lo << 8 & 0xFFFFFFFF
            self.hi = (self.hi << 8 | 255) & 0xFFFFFFFF
            self.x = (self.x << 8 | self._next()) & 0xFFFFFFFF
        return v


class _Cost:
    """Stands in for a writer to measure a choice: counts bits, writes nothing."""
    def __init__(self):
        self.bits = 0.0

    def bit(self, p, v):
        self.bits -= math.log2((p if v else 65536 - p) / 65536)
        return v


# ---------- text ----------
_SQ = [1, 2, 3, 6, 10, 16, 27, 45, 73, 120, 194, 310, 488, 747, 1101, 1546, 2047, 2549, 2994, 3348, 3607, 3785,
       3901, 3975, 4022, 4050, 4068, 4079, 4085, 4089, 4092, 4093, 4094]


def _squash(d):
    if d > 2047:
        return 4095
    if d < -2047:
        return 1
    w, i = d & 127, (d >> 7) + 16
    return _SQ[i] * (128 - w) + _SQ[i + 1] * w + 64 >> 7


_STRETCH = []
for _d in range(-2047, 2048):
    while len(_STRETCH) <= _squash(_d):
        _STRETCH.append(_d)
_STRETCH += [2047] * (4096 - len(_STRETCH))


class _Text:
    primed = None

    def __init__(self):
        self.seen, self.weights, self.h, self.word, self.left = {}, {}, [0] * 6, 0, MAX_TEXT

    def copy(self):
        t = _Text()
        t.seen, t.weights = dict(self.seen), {k: w[:] for k, w in self.weights.items()}
        t.h, t.word, t.left = self.h[:], self.word, self.left
        return t

    @classmethod
    def start(cls):
        if cls.primed is None:
            cls.primed = cls()
            for c in PRIMER.encode():
                cls.primed.byte(_Cost(), c)
        return cls.primed.copy()

    def byte(self, coder, value=None):
        self.left -= 1
        if self.left < 0:
            raise ValueError("too much text to pack")
        h, seen, c = self.h, self.seen, 1
        a, b2, b3 = h[0] << 8 | h[1], h[2] << 8 | h[3], h[4] << 8 | h[5]
        contexts = ((0,), (1, h[0]), (2, a), (3, a, h[2]), (4, a, b2), (5, self.word), (6, a, b2, b3))
        for i in range(7, -1, -1):
            s, keys, deep = [], [], 0
            for k in range(7):
                key = (contexts[k], c)
                keys.append(key)
                e = seen.get(key)
                if e is None:
                    s += (0, 0)
                else:
                    p = e >> 10
                    s += (_STRETCH[p], (p - 2048) * min(e & 63, 12) >> 4)
                    if k < 5:
                        deep = k
            s.append(256)
            w = self.weights.get(deep)
            if w is None:
                w = self.weights[deep] = [15000, 9000] * 7 + [0]
            q = _squash(max(-2047, min(2047, _div(sum(x * y for x, y in zip(s, w)), 65536))))
            bit = coder.bit(max(24, min(65512, q * 16 + 8)), None if value is None else value >> i & 1)
            err = ((bit << 12) - q) * 6
            for j in range(15):
                w[j] += _div(s[j] * err, 1024)
            for k in range(7):
                e = seen.get(keys[k])
                p, n = (32768, 0) if e is None else (e >> 6, e & 63)
                p += _div(((65535 if bit else 0) - p) * (655360 // (10 * n + 16)), 65536)
                seen[keys[k]] = max(16, min(65519, p)) * 64 + min(n + 1, 40 if k else 60)
            c = c * 2 + bit
        c &= 255
        h.insert(0, c)
        h.pop()
        letter = 65 <= c <= 90 or 97 <= c <= 122 or c > 127
        self.word = (self.word * 271 + (c | 32)) & 0xFFFFFFFF if letter else 0
        return c

    def string(self, coder, value=None):
        if value is not None:
            for c in (value + "\n").encode():
                self.byte(coder, c)
            return value
        out = bytearray()
        while (c := self.byte(coder)) != 10:
            out.append(c)
        return out.decode("utf-8", "replace")


# ---------- yes/no answers and whole numbers, each with its own running odds ----------
class _Numbers:
    def __init__(self, coder, odds=None):
        self.coder, self.odds = coder, {k: e[:] for k, e in odds.items()} if odds else {}

    def yes(self, key, value=None, a=1, z=1):
        e = self.odds.get(key)
        if e is None:
            e = self.odds[key] = [a * 10, z * 10]
        p = max(200, min(65336, 65536 * e[0] // (e[0] + e[1])))
        v = self.coder.bit(p, None if value is None else 1 if value else 0)
        e[0 if v else 1] += 20
        if e[0] + e[1] > 1300:
            e[0], e[1] = (e[0] >> 1) + 1, (e[1] >> 1) + 1
        return v

    def three(self, key, value=None):
        m = 0
        for i in (2, 1, 0):
            m = m * 2 + self.yes(f"{key}{i}{m}", None if value is None else value >> i & 1)
        return m

    def raw(self, n, value=None):
        r = 0
        for i in range(n - 1, -1, -1):
            r = r * 2 + self.coder.bit(32768, None if value is None else value >> i & 1)
        return r

    def count(self, key, value=None):
        t, n = None if value is None else value + 1, 0
        while self.yes(f"{key}{n}", None if t is None else t.bit_length() - 1 > n):
            n += 1
            if n > 50:
                raise ValueError("damaged data")
        return (1 << n) + self.raw(n, None if t is None else t - (1 << n)) - 1

    def signed(self, key, n, last, value=None):
        """A number of about n bits: how many exactly, then the bits, then the sign."""
        read = value is None
        a = 0 if read else abs(value)
        size, z, j = a.bit_length(), f"{key}z{n}" if n < 3 else key + "z", 0
        if self.yes(z + "u", None if read else size > n, 1, 2):
            n += 1
            while self.yes(f"{key}U{min(j, 3)}", None if read else size > n, 1, 3):
                n, j = n + 1, j + 1
                if n > 50:
                    raise ValueError("damaged data")
        else:
            while n > 0 and self.yes(f"{z}D{min(j, 4)}", None if read else size < n, 1 if j else 3, 1 if j else 3):
                n, j = n - 1, j + 1
        if not n:
            return 0
        r = 1
        for i in range(n - 2, -1, -1):
            b = None if read else a >> i & 1
            r = r * 2 + (self.yes(f"{key}m{n - 2 - i}{r & 1}", b, 5, 6) if i >= n - 3 else self.coder.bit(32768, b))
        return -r if self.yes(f"{key}s{last}", None if read else value < 0) else r


def _sign(r):
    return (r > 0) - (r < 0)


# ---------- a column of numbers ----------
def _show(v, d, f):
    """d decimals (or trailing zeros); f: 0 fixed, 1 no trailing zeros, 2 at least ".0"."""
    if d <= 0:
        return str(v * 10 ** -d) + (".0" if f == 2 else "")
    s = str(abs(v)).rjust(d + 1, "0")
    q = s[-d:]
    if f:
        q = q.rstrip("0") or ("0" if f == 2 else "")
    return ("-" if v < 0 else "") + s[:-d] + ("." + q if q else "")


def _as_numbers(cells):
    some = [c for c in cells if c]
    if not some or not all(re.fullmatch(r"-?[0-9]{1,14}(\.[0-9]{1,8})?", c) for c in some):
        return None
    d = max(len(c.partition(".")[2]) for c in some)
    if d == 0:
        ints = [int(c) for c in some]
        while d > -9 and any(ints) and all(v % 10 ** (1 - d) == 0 for v in ints):
            d -= 1
    if d == 1 and all(c.endswith(".0") for c in some):
        d = 0

    def scaled(c):
        whole, _, part = c.partition(".")
        return int(whole + part.ljust(d, "0")) if d > 0 else int(whole) // 10 ** -d
    v = [scaled(c) if c else None for c in cells]
    if any(x is not None and abs(x) >= 1 << 48 for x in v):
        return None
    for f in (0, 1, 2):
        if all(x is None or _show(x, d, f) == c for x, c in zip(v, cells)):
            return {"d": d, "f": f, "v": v}
    return None


def _predict(m, v, left, i):
    a = b = None
    for j in range(i - 1, -1, -1):
        if v[j] is not None:
            if a is None:
                a = v[j]
            else:
                b = v[j]
                break
    near = left[i] if left else None
    if m == 0:
        return 0
    if m == 1:
        return a or 0
    if m == 2:
        return (a or 0) if b is None else 2 * a - b
    if m == 3:
        return (a or 0) if near is None else near
    if m == 4:
        if a is None:
            return near or 0
        return a if near is None or left[i - 1] is None else a + near - left[i - 1]
    if i < 13 or v[i - 1] is None or v[i - 12] is None or v[i - 13] is None:
        return a or 0
    return a + v[i - 12] - v[i - 13]


def _number_column(x, rows, left, o=None):
    def get(k):
        return None if o is None else o[k]
    d, f, m = get("d"), get("f"), get("m")
    if x.yes("dz", None if o is None else d != 0):
        n = x.count("dn", None if o is None else d * 2 - 2 if d > 0 else -d * 2 - 1)
        d = -(n + 1) // 2 if n % 2 else n // 2 + 1
    else:
        d = 0
    if x.yes("f", None if o is None else f > 0, 1, 2):
        f = 2 if x.yes("f2", None if o is None else f == 2, 2, 1) else 1
    else:
        f = 0
    left = left["v"] if left and left["d"] == d else None
    m = x.three("m", m)
    size = x.count("e0", get("e0")) * 16
    real = get("v")
    gaps = x.yes("miss", None if o is None else None in real, 1, 5)
    v, last, gap, got = [], 0, 0, False
    for i in range(rows):
        if gaps:
            gap = x.yes(f"M{gap}", None if o is None else real[i] is None)
            if gap:
                v.append(None)
                continue
        if not got and m in (1, 2, 5):
            r = x.count("fst", None if o is None else abs(real[i]))
            v.append(-r if r and x.yes("fs", None if o is None else real[i] < 0, 1, 20) else r)
        else:
            p = _predict(m, v, left, i)
            r = x.signed("n1" if m else "n0", size + 8 >> 4, last, None if o is None else real[i] - p)
            v.append(p + r)
            size += _div(abs(r).bit_length() * 16 - size, 5)
            last = _sign(r)
        got = True
    return {"d": d, "v": v, "text": ["" if a is None else _show(a, d, f) for a in v]}


# ---------- a column like "Jan 2024 (1st)" ----------
_FIELD = re.compile(r"(?<![A-Za-z])(?:" + "|".join(
    LISTS[1] + LISTS[4] + [w for w in LISTS[0] if w != "May"] + LISTS[3]) + r"|[1-5](?:st|nd|rd|th))(?![A-Za-z])|[0-9]{1,9}")


def _as_pattern(cells):
    if len(cells) < 3 or any("\x01" in c for c in cells):
        return None
    fixed = _FIELD.sub("\x01", cells[0])
    if not 0 < fixed.count("\x01") < 40 or any(_FIELD.sub("\x01", c) != fixed for c in cells):
        return None
    fields = []
    for column in zip(*(_FIELD.findall(c) for c in cells)):
        words = next((n for n, w in enumerate(LISTS) if all(c in w for c in column)), None)
        if words is not None:
            fields.append({"t": 2 + words, "w": 0, "v": [LISTS[words].index(c) for c in column]})
        elif not all(c.isdigit() for c in column):
            return None
        elif all(str(int(c)) == c for c in column):
            fields.append({"t": 0, "w": 0, "v": [int(c) for c in column]})
        elif len({len(c) for c in column}) == 1:
            fields.append({"t": 1, "w": len(column[0]), "v": [int(c) for c in column]})
        else:
            return None
    return {"fixed": fixed, "fields": fields}


def _pattern_column(x, text, rows, o=None):
    fixed = text.string(x.coder, None if o is None else o["fixed"]).split("\x01")
    fields = []
    for j in range(len(fixed) - 1):
        real = None if o is None else o["fields"][j]
        t = x.three("t", real and real["t"])
        w = x.count("w", real and real["w"]) if t == 1 else 0
        fields.append({"t": t, "w": w, "v": 0, "top": -1, "size": 16, "mem": {}, "wrapped": False, "real": real and real["v"]})
    order = fields[:] if x.yes("rtl", None if o is None else o["rtl"]) else fields[::-1]
    out = []
    for i in range(rows):
        carry = "-"
        for n, f in enumerate(order):
            real = None if o is None else f["real"][i]
            if i == 0:
                f["v"] = x.raw(4, real) if f["t"] >= 2 else x.count("pf", real)
            else:
                was, mem = f["v"], f["mem"]
                k = carry + ("T" if was >= f["top"] and i > 1 and f["wrapped"] else "")
                known = k in mem
                step = mem[k] if known else 0 if carry == "S" else 1
                runs = mem.get(k + "n", 0)
                if x.yes(f"same{int(known)}{int(runs > 1)}", None if o is None else real == was + step, 4, 1):
                    f["v"], mem[k + "n"] = was + step, runs + 1
                else:
                    r = x.signed("p", f["size"] + 8 >> 4, 0, None if o is None else real - was - step)
                    f["v"], mem[k + "n"] = was + step + r, 0
                    f["size"] += _div(abs(r).bit_length() * 16 - f["size"], 3)
                mem[k] = f["v"] - was
                f["wrapped"] = f["wrapped"] or f["v"] < was
                if n == 0 or carry != "S":
                    carry = "W" if f["v"] < was else "0" if f["v"] == was else "S"
            f["top"] = max(f["top"], f["v"])
        out.append("".join(s + (_field_text(fields[j]) if j < len(fields) else "") for j, s in enumerate(fixed)))
    return out


def _field_text(f):
    return str(f["v"]) if f["t"] == 0 else str(f["v"]).rjust(f["w"], "0") if f["t"] == 1 else LISTS[f["t"] - 2][f["v"]]


# ---------- the whole table ----------
def _write_csv(rows, eol, end):
    def cell(c):
        return '"' + c.replace('"', '""') + '"' if re.search(r'[",\n\r]', c) else c
    return (eol.join(",".join(map(cell, r)) for r in rows) + (eol if end else "")).encode()


def _best_way(cells, rows, left, x, text):
    """Tries every way of packing a column; returns the cheapest as (kind, settings)."""
    best = (float("inf"), "text", None)

    def attempt(kind, o, run, extra=0):
        nonlocal best
        trial = _Numbers(_Cost(), x.odds)
        run(trial, o)
        if trial.coder.bits + extra < best[0]:
            best = (trial.coder.bits + extra, kind, o)
    found = _as_numbers(cells)
    if found:
        for m in range(6):
            if m in (3, 4) and not (left and left["d"] == found["d"]):
                continue
            v, sizes = found["v"], {0}
            for i in range(min(rows, 6)):  # good starting sizes are close to the first few differences
                if v[i] is not None:
                    n = abs(v[i] - _predict(m, v, left and left["v"], i)).bit_length()
                    sizes |= {max(0, n - 1), n, n + 1}
            for e0 in sizes:
                attempt("numbers", {**found, "m": m, "e0": e0}, lambda t, o: _number_column(t, rows, left, o))
    pattern = _as_pattern(cells)
    if pattern:
        for rtl in (0, 1):
            attempt("pattern", {**pattern, "rtl": rtl}, lambda t, o: _pattern_column(t, text.copy(), rows, o), 3)
    if not found:
        cost, t = _Cost(), text.copy()
        for c in cells:
            t.string(cost, c)
        if cost.bits < best[0]:
            best = (cost.bits, "text", None)
    return best[1:]


def _code(coder, rows=None, eol="\n", end=False, plain=None):
    """Writes the table (or the plain bytes) given, or reads one; returns the CSV's bytes."""
    x, text, read = _Numbers(coder), _Text.start(), rows is None and plain is None
    if x.yes("whole", None if read else plain is not None, 1, 15):
        n = x.count("len", None if read else len(plain))
        return bytes(text.byte(coder, None if read else plain[i]) for i in range(n))
    eol = "\r\n" if x.yes("crlf", None if read else eol == "\r\n", 1, 4) else "\n"
    end = x.yes("end", None if read else end, 3, 1)
    n = x.count("R", None if read else len(rows) - 1)
    width = x.count("C", None if read else len(rows[0]) - 1) + 1
    if n > MAX_ROWS or width > MAX_COLUMNS or n * width > MAX_CELLS:
        raise ValueError("table too big to pack")
    head = [text.string(coder, None if read else rows[0][j]) for j in range(width)]
    columns, left = [], None
    for j in range(width):
        cells = None if read else [r[j] for r in rows[1:]]
        kind, o = (None, None) if read else _best_way(cells, n, left, x, text)
        if x.yes(f"kn{int(j > 0)}", None if read else kind == "numbers", 6 if j else 1, 1):
            left = _number_column(x, n, left, o)
            columns.append(left["text"])
        else:
            left = None
            if x.yes("kp", None if read else kind == "pattern"):
                columns.append(_pattern_column(x, text, n, o))
            else:
                columns.append([text.string(coder, None if read else cells[i]) for i in range(n)])
    return _write_csv([head] + [[c[i] for c in columns] for i in range(n)], eol, end)


def pack(data):
    """Raises ValueError if the table is too big (use gzip, or Save to Cloud)."""
    eol = "\r\n" if b"\r\n" in data else "\n"
    end = data.endswith(eol.encode())
    writer = _Writer()
    rows = None
    try:
        text = data.decode("utf-8")
        rows = list(csv.reader(io.StringIO(text.replace("\r\n", "\n"), newline="")))
        if not (len(rows) > 1 and rows[0] and all(len(r) == len(rows[0]) for r in rows)
                and not any("\n" in c for r in rows for c in r) and _write_csv(rows, eol, end) == data):
            rows = None
    except (UnicodeDecodeError, csv.Error):
        rows = None
    if rows:
        _code(writer, rows, eol, end)
    else:
        _code(writer, plain=data)
    body = zlib.crc32(data).to_bytes(4, "little") + writer.finish()
    packed = (zlib.crc32(body) & 0xFFFF).to_bytes(2, "little") + body
    if unpack(packed) != data:
        raise AssertionError("pack() did not reproduce the CSV - please keep the file, this is a bug")
    return packed


def unpack(packed):
    if len(packed) < 6 or (zlib.crc32(packed[2:]) & 0xFFFF).to_bytes(2, "little") != packed[:2]:
        raise ValueError("damaged data")
    data = _code(_Reader(packed[6:]))
    if zlib.crc32(data).to_bytes(4, "little") != packed[2:6]:
        raise ValueError("damaged data")
    return data
