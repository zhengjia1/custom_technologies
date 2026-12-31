"""pack2: packs a small CSV table into the shortest text it can, for #p2= links (see csv_to_link.py).

    pack2(csv_bytes) -> link text      unpack2(link_text) -> csv_bytes (ValueError if damaged)

Lossless: the CSV comes back byte for byte. pack2() unpacks its own result before returning it.
About 15-35% shorter than table_pack.py (#pack=), whose helpers it uses.

Format (base64url characters, 6 bits each):
    2  check of all the characters after them: a damaged link is refused at once
    4  low 24 bits of the CSV's CRC-32: nothing is shown unless the finished table matches
    .. arithmetic-coded table, column by column
Numbers: each value is predicted by a blend of 27 bell curves (last value, trend, the columns to the left,
steps seen before...), reweighted after every value. Text: letter by letter from 11 contexts.
Both start already trained on WORDS and TABLES.

FROZEN: links already shared can only be read while every number, word and calculation (even the order of
additions) stays the same, here, in table_pack.py and in unpack2() of unpack.js. For a
better format, add a new one under a new #name=.
The number model uses floating point, but only + - * / and sqrt, which are rounded identically everywhere.
Never use sum(), pow, exp or log on those values: they can differ between Python and browsers.
"""
import csv
import io
import zlib
from math import floor, inf, sqrt

from table_pack import (_Cost, _Numbers, _Reader, _STRETCH, _Writer, _as_numbers, _as_pattern, _div,
                        _pattern_column, _show, _squash, _write_csv)

MAX_ROWS, MAX_COLUMNS, MAX_CELLS, MAX_TEXT = 10000, 101, 10000, 30000  # the pages refuse more
ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_"

# | stands for a line break
WORDS = (
    "Afghanistan|Argentina|Australia|Austria|Bangladesh|Belgium|Brazil|Brunei|Cambodia|Canada|Chile|"
    "Colombia|Czechia|Denmark|Egypt|Ethiopia|Finland|France|Germany|Greece|Hong Kong|Hungary|Iceland|Iran|"
    "Iraq|Ireland|Israel|Italy|Kenya|Laos|Mexico|Morocco|Myanmar|Nepal|Netherlands|New Zealand|Nigeria|"
    "Norway|Pakistan|Peru|Philippines|Poland|Portugal|Romania|Russia|Saudi Arabia|South Africa|"
    "South Korea|Spain|Sri Lanka|Sweden|Switzerland|Taiwan|Thailand|Turkey|Ukraine|United Arab Emirates|"
    "United Kingdom|Vietnam|Asia|Africa|Europe|North America|South America|Oceania|World|Rest of World|"
    "Manufacturing|Construction|Wholesale Trade|Retail Trade|Transportation & Storage|"
    "Accommodation & Food Services|Information & Communications|Finance & Insurance|Real Estate|"
    "Professional Services|Administrative & Support Services|Public Administration & Defence|Education|"
    "Health & Social Services|Arts, Entertainment & Recreation|Utilities|Agriculture|Mining|"
    "Other Services Industries|Below Primary|Primary|Lower Secondary|Secondary|"
    "Post-Secondary (Non-Tertiary)|Diploma & Professional Qualification|Polytechnic|University|Degree|"
    "Junior College|Chinese|Malays|Indians|Others|Citizens|Permanent Residents|Non-Residents|Single|"
    "Married|Widowed|Divorced|Managers|Professionals|Technicians|Clerical Support Workers|"
    "Service & Sales Workers|Cleaners|Labourers|Employers|Employees|Own Account Workers|HDB Dwellings|"
    "1- & 2-Room Flats|3-Room Flats|4-Room Flats|5-Room & Executive Flats|Condominiums & Other Apartments|"
    "Landed Properties|Ang Mo Kio GRC|Bishan-Toa Payoh GRC|Sembawang GRC|Bukit Panjang SMC|Hougang SMC|"
    "West Coast|East Coast|Marine Parade|Tanjong Pagar|Holland|Radin Mas|Bukit Gombak|Potong Pasir|"
    "Yio Chu Kang|North|South|East|West|Central|North-East|Total|Overall|Others|Not Stated|Running|"
    "Offline|Online|Error|Maintenance|Full|Empty|Open|Closed|Active|Inactive|Pending|Completed|Failed|"
    "Success|Unknown|Food|Clothing & Footwear|Housing|Household|Health Care|Transport|Communication|"
    "Recreation & Culture|Education|Miscellaneous|Petrol|Diesel|Electricity|Town gas|Natural gas|Oil|Coal|"
    "Solar|Water|Rice|Chicken|Fish|Meat|Pork|Beef|Eggs|Milk|Bread|Vegetables|Fruits|Coffee|Tea|Revenue|"
    "Expenditure|Profit|Loss|Budget|Actual|Target|Forecast|Growth (%)|Change (%)|Share (%)|Percentage|"
    "Ratio|Score|Rating|Rank|Amount|Volume|Value|Quantity|Units|Usage|Uptime (%)|Downtime (%)|"
    "Number of residents ('000)|Number of households ('000)|Number of students|Number of units|"
    "Resident population|Passengers|Visitors|Arrivals|Employed|Unemployment rate (%)|"
    "Labour force participation rate (%)|Under $1,000|Below $1,000|$1,000 - $1,999|$2,000 - $2,999|"
    "$10,000 - $14,999|$15,000 & over|$20,000 & above|200k-250k|250k-300k|$1M and above|Under 20|"
    "20-24 years|25-29 years|60-64 years|65 years & over|85 & over|1 person|2 persons|6 or more|"
    "GDP (current prices)|Consumer Price Index|Price ($/kg)|Price (S$)|Cost (US$ million)|"
    "Rate (per 1,000)|Speed (km/h)|Distance (km)|Area (sq m)|Energy (kWh)|Rainfall (mm)|Temperature (°C)|"
    "Weight (kg)|Time (min)|Median price ($)|Average price ($)|Total revenue ($ million)|Sales volume|"
    "Market share (%)|Year|Month|Quarter|Date|Time|Hour (SGT)|Period|Age group|Town|Region|Country|"
    "Industry|Category|Type|Status|Name||Year|Month|Quarter|Date|Country|Town|Industry|Category|Status|"
    "Region|Name|Score|Mark|Grade|Age group|Hour|Week|Day|Total|Number of |Average |Median |"
    "Percentage (%)|Price ($)|Rate (%)|Index|Population|Sales|Revenue ($ million)|Cost|Count|Students|"
    "Income|Temperature|Resale price|Male|Female|Yes|No|Others|and above|and over|Below |Under |per month|"
    "per year|years|January|February|March|April|May|June|July|August|September|October|November|December|"
    "Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday|Singapore|Malaysia|Indonesia|China|India|"
    "United States|Japan|Ang Mo Kio|Bedok|Bishan|Bukit Batok|Bukit Merah|Bukit Panjang|Bukit Timah|"
    "Central|Choa Chu Kang|Clementi|Geylang|Hougang|Jurong East|Jurong West|Kallang|Marine Parade|"
    "Pasir Ris|Punggol|Queenstown|Sembawang|Sengkang|Serangoon|Tampines|Toa Payoh|Woodlands|Yishun|").replace("|", "\n")
TABLES = [t.replace("|", "\n") for t in (
    "Year,Total,Male,Female|2001,41250,20410,20840|2002,42318,20933,21385|2003,43127,21322,21805|"
    "2004,43902,21698,22204|2005,45011,22236,22775|2006,46290,22854,23436|2007,48105,23740,24365|"
    "2008,49873,24601,25272|2009,50241,24776,25465|2010,51926,25598,26328",
    "Month,Price A ($),Price B ($)|01 Nov 2018,2.35,3.1|01 Dec 2018,2.35,3.12|01 Jan 2019,2.35,3.12|"
    "01 Feb 2019,2.41,3.15|01 Mar 2019,2.41,3.18|01 Apr 2019,2.41,3.18|01 May 2019,2.44,3.17|"
    "01 Jun 2019,2.44,3.2|01 Jul 2019,2.44,3.21|01 Aug 2019,2.48,3.21|01 Sep 2019,2.48,3.24|"
    "01 Oct 2019,2.48,3.24|01 Nov 2019,2.5,3.26|01 Dec 2019,2.5,3.3|01 Jan 2020,2.5,3.31|"
    "01 Feb 2020,2.53,3.31",
    "Quarter,Index|2015 Q2,104.6|2015 Q3,105.1|2015 Q4,105.9|2016 Q1,106.2|2016 Q2,107.4|2016 Q3,108|"
    "2016 Q4,107.7|2017 Q1,108.9|2017 Q2,110.3|2017 Q3,111.2",
    "Month,Visitors|Oct 2021,18250|Nov 2021,19741|Dec 2021,23016|Jan 2022,20188|Feb 2022,19067|"
    "Mar 2022,21530|Apr 2022,20904",
    "Hour,Usage (%)|00:00,12.4|01:00,9.8|02:00,8.1|03:00,7.7|04:00,8.6|05:00,13.9|06:00,25.2",
    "Score,Students|1-5,2|6-10,5|11-15,9|16-20,14|21-25,21|26-30,17|31-35,8",
    "Age group,Residents|0-4,18230|5-9,19412|10-14,20177|15-19,21866|20-24,23540",
    "Date,Value|2024-01-29,151.32|2024-01-30,152.08|2024-01-31,150.94|2024-02-01,151.77|2024-02-02,153.41|"
    "2024-02-03,153.02",
    "Category,2024,2025|Food,42.1,43.7|Transport,31.8,30.2|Housing,27.5,28.9|Health,12.6,13.4|"
    "Education,9.3,9.1|Others,4.2,4.8")]


# ---------- text ----------
class _Text:
    def __init__(self):
        self.seen, self.weights, self.h, self.left = {}, {}, [0] * 8, 1 << 30
        self.word = self.before = self.kind = 0
        self.begin(0)

    def copy(self):
        t = _Text()
        t.__dict__.update(self.__dict__)
        t.seen, t.weights, t.h = dict(self.seen), {k: w[:] for k, w in self.weights.items()}, self.h[:]
        return t

    def begin(self, kind, above=""):
        """Before each cell. kind: 0 column name, 1 cell, 2 pattern; above: the cell above (or name to the left)."""
        self.kind, self.above, self.pos, self.same = kind, (above + "\n").encode(), 0, 1

    def byte(self, coder, value=None):
        self.left -= 1
        if self.left < 0:
            raise ValueError("too much text to pack")
        h, seen, pos, word, c = self.h, self.seen, self.pos, self.word, 1
        up = self.above[pos] if pos < len(self.above) else 0
        a, b, d, e = h[0] << 8 | h[1], h[2] << 8 | h[3], h[4] << 8 | h[5], h[6] << 8 | h[7]
        contexts = ((0,), (1, h[0]), (2, a), (3, a, h[2]), (4, a, b), (5, a, b, d), (6, word), (7, word, self.before),
                    (8, self.same, up, h[0]), (9, self.kind, min(pos, 2), h[0] if pos else 0), (10, a, b, d, e))
        second = ("b", self.kind, word != 0, self.same)
        for i in range(7, -1, -1):
            s, keys, deep = [], [], 0
            for k in range(11):
                key = (contexts[k], c)
                keys.append(key)
                v = seen.get(key)
                if v is None:
                    s += (0, 0)
                else:
                    p = v >> 10
                    s += (_STRETCH[p], (p - 2048) * min(v & 63, 5) >> 4)
                    if k < 6:
                        deep = k
            s.append(256)
            w1, w2 = self.weights.get(deep), self.weights.get(second)
            if w1 is None:
                w1 = self.weights[deep] = [11000, 6000] * 11 + [0]
            if w2 is None:
                w2 = self.weights[second] = [11000, 6000] * 11 + [0]
            d1 = d2 = 0
            for x, y, z in zip(s, w1, w2):
                d1 += x * y
                d2 += x * z
            q = _squash(_clip(_div(d1 + d2, 131072)))
            bit = coder.bit(max(24, min(65512, q * 16 + 8)), None if value is None else value >> i & 1)
            e1 = ((bit << 12) - _squash(_clip(_div(d1, 65536)))) * 2
            e2 = ((bit << 12) - _squash(_clip(_div(d2, 65536)))) * 2
            for j in range(23):
                x = s[j]
                if x:
                    w1[j] += _div(x * e1, 1024)
                    w2[j] += _div(x * e2, 1024)
            goal = 65535 if bit else 0
            for k in range(11):
                v = seen.get(keys[k])
                p, n = (32768, 0) if v is None else (v >> 6, v & 63)
                p += _div((goal - p) * (655360 // (10 * n + 20)), 65536)
                seen[keys[k]] = max(16, min(65519, p)) * 64 + min(n + 1, 40 if k else 60)
            c = c * 2 + bit
        c &= 255
        if c != up:
            self.same = 0
        self.pos += 1
        h.insert(0, c)
        h.pop()
        if 65 <= c <= 90 or 97 <= c <= 122 or c > 127:
            self.word = (word * 271 + (c | 32)) & 0xFFFFFFFF
        else:
            if word:
                self.before = word
            if c == 10:
                self.before = 0
            self.word = 0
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


def _clip(d):
    return max(-2047, min(2047, d))


# ---------- numbers: all calculations on floats, exactly as in the pages ----------
def _curve(z):
    """Chance that a Student-t variable (4 degrees of freedom) is below z."""
    if z > 1e8:
        return 1.0
    if z < -1e8:
        return 0.0
    u = z / sqrt(4 + z * z)
    return 0.5 + 0.75 * u * (1 - u * u / 3)


class _Fit:
    """Running least-squares fit; old rows count less and less."""
    def __init__(self, n):
        self.n, self.k, self.A, self.b = n, 0.0, [[0.0] * n for _ in range(n)], [0.0] * n

    def guess(self, f):
        n = self.n
        M = [row + [self.b[i]] for i, row in enumerate(self.A)]
        for i in range(n):
            M[i][i] = M[i][i] + 0.5 * (M[i][i] / self.k) + 1e-9
        for i in range(n):
            p = M[i][i]
            if not p > 1e-12:
                return None
            for r in range(i + 1, n):
                q = M[r][i] / p
                if q:
                    for c in range(i, n + 1):
                        M[r][c] -= q * M[i][c]
        y = [0.0] * n
        for i in range(n - 1, -1, -1):
            t = M[i][n]
            for c in range(i + 1, n):
                t -= M[i][c] * y[c]
            y[i] = t / M[i][i]
        out = 0.0
        for i in range(n):
            out += y[i] * f[i]
        return out

    def add(self, f, y):
        self.k = self.k * 0.985 + 1
        for i in range(self.n):
            self.b[i] = self.b[i] * 0.985 + f[i] * y
            row = self.A[i]
            for j in range(self.n):
                row[j] = row[j] * 0.985 + f[i] * f[j]


class _Steps:
    """How often each small step has been seen."""
    def __init__(self, d=0):
        self.d, self.n, self.c = d, 0, {}

    def below(self, t):
        y = 1.5 * (_curve(t / 2) + _curve(t / 12))
        for step, n in self.c.items():
            if step < t:
                y += n
        return y / (self.n + 3)

    def add(self, step):
        self.c[step] = self.c.get(step, 0) + 1
        self.n += 1


class _Memory:
    """What one number column teaches the next."""
    def __init__(self):
        self.w, self.rel, self.steps = [1 / 27] * 27, 0.06, _Steps()

    def copy(self):
        m = _Memory()
        m.w, m.rel, m.steps = self.w[:], self.rel, _Steps(self.steps.d)
        m.steps.n, m.steps.c = self.steps.n, dict(self.steps.c)
        return m


def _number_column(x, mem, rows, columns, o=None):
    def ask(key, test, a=1, z=1):
        return x.yes(key, None if o is None else test(), a, z)
    d = 0
    if ask("dz", lambda: o["d"] != 0):
        n = x.count("dn", None if o is None else o["d"] * 2 - 2 if o["d"] > 0 else -o["d"] * 2 - 1)
        d = -(n + 1) // 2 if n % 2 else n // 2 + 1
    f = (2 if ask("f2", lambda: o["f"] == 2, 2, 1) else 1) if ask("f", lambda: o["f"] > 0, 1, 2) else 0
    gaps = ask("miss", lambda: None in o["v"], 1, 5)
    neg = ask("neg", lambda: any(c is not None and c < 0 for c in o["v"]), 1, 6)
    digits = 0  # how many last digits get their own statistics
    while digits < 3 and ask(f"L{digits}", lambda: o["digits"] > digits, 1, 1 if digits else 2):
        digits += 1
    if not -14 <= d <= 8:
        raise ValueError("damaged data")
    if mem.steps.d != d:
        mem.steps = _Steps(d)
    every, own = mem.steps, _Steps()
    w0 = [q * 0.6 + 0.4 / 27 for q in mem.w]
    w = w0[:]
    near = columns[-4:][::-1]
    left = near[0] if near else None
    fit = _Fit(3 + len(near))
    err, seen = [0.0] * 5, [0.0] * 5
    past, out, counts = [], [], {}
    gap = hit = run = 0
    last_run, r0 = -1, 0
    top = under = moved = size = 0.0
    unit = float(10 ** digits)
    coder = x.coder

    def below(t):
        y = 0.0
        for q, c, z in zip(w, centre, width):
            y += q * _curve((t - c) / z)
        return y + w[25] * own.below(t - a) + w[26] * every.below(t - a)

    for i in range(rows):
        real = None if o is None else o["v"][i]
        if gaps:
            gap = x.yes(f"M{gap}", None if o is None else real is None)
            if gap:
                out.append(None)
                continue
        if real is not None:
            real = float(real)
        n = len(past)
        a = past[-1] if n else 0.0
        b = past[-2] if n > 1 else a
        big = abs(a) + 1
        season = past[-12] - past[-13] if n >= 13 else past[-4] - past[-5] if n >= 5 else 0.0
        features = [1.0, a - b, season] + [q[i] - q[r0] if n else 0.0 for q in near]
        line = fit.guess(features) if n > 2 else None
        guess = [a, 2 * a - b, a * (left[i] / left[r0]) if left and left[r0] else a, a if line is None else a + line,
                 (left[i] * (top / under) if under else left[i]) if left else a]
        if n:
            guess = [q if abs(q - a) < 1e6 + 20 * big else a for q in guess]
        start = 0.6 * mem.rel * (big if n else abs(left[i]) + 1 if left else 100.0)
        centre, width = [], []
        for k in range(5):
            s = (err[k] + start) / (seen[k] + 0.6)
            for z in (0.35, 0.8, 1.8):
                centre.append(guess[k])
                width.append(max(0.04, s * z))
        centre += [guess[1], a, 0.0, 0.0, 0.0, a, a, a, a, 0.0]
        width += [0.02, 0.02, 10.0, 1000.0, 200000.0, big * 0.002, big * 0.02, big * 0.2, 1.0, big]

        if n:  # unchanged? (knows how long values usually stay the same)
            beside = (1 if left[i] == left[r0] else 2) if left else 0
            when = "-" if last_run < 0 else "<" if run < last_run else "=" if run == last_run else ">"
            hit = x.yes(f"r{hit}{beside}{when}", None if o is None else real == a, 1, 7)
        if hit:
            value = a
        else:
            lo, hi, flo, fhi, side = -inf if neg else 0.0, inf, 0.0 if neg else below(-0.5), 1.0, 0

            def least(t):  # is the value at least t?
                nonlocal lo, hi, flo, fhi
                q, room = below(t - 0.5), fhi - flo
                p = (fhi - q) / room if room > 1e-13 else 0.5
                yes = coder.bit(max(3, min(65533, floor(p * 65536))), None if o is None else int(real >= t))
                if yes:
                    lo, flo = t, q
                else:
                    hi, fhi = t, q
                return yes
            best = 0
            for k in range(1, 25):
                if w[k] > w[best]:
                    best = k
            t = floor(centre[best] / unit) * unit
            step = max(1, floor(width[best] / unit)) * unit
            if t <= lo:
                t = lo + step
            if n and not digits and a >= lo:  # up or down? (it's not a again)
                f1, f2 = below(a - 0.5), below(a + 0.5)
                more = max(0.0, fhi - f2) + 1e-9
                less = max(0.0, f1 - flo) + 1e-9 if a > lo else 0.0
                if less == 0 or coder.bit(max(3, min(65533, floor(more / (more + less) * 65536))),
                                          None if o is None else int(real > a)):
                    side, lo, flo = 1, a + 1, f2
                else:
                    side, hi, fhi = -1, a, f1
                if t <= lo or t >= hi:
                    t = lo + 1 if side > 0 else hi - 1
            if t > lo:
                if least(t):
                    while hi == inf:
                        t += step
                        least(t)
                        step *= 2
                        if step > 1e16:
                            raise ValueError("damaged data")
                else:
                    while lo == -inf or lo == 0 and not neg and side <= 0:
                        t -= step
                        if not neg and t <= 0 or least(t):
                            break
                        step *= 2
                        if step > 1e16:
                            raise ValueError("damaged data")
            while hi - lo > unit:
                least(lo + floor((hi - lo) / unit / 2) * unit)
            before = 5
            for j in range(digits - 1, -1, -1):
                one = float(10 ** j)
                c = counts.setdefault((j, 1 if before == 0 else 2 if before == 9 else 0), [1] * 10)
                edges = [flo] + [below(lo + q * one - 0.5) for q in range(1, 10)] + [fhi]
                chance = [(max(0.0, edges[q + 1] - edges[q]) + 1e-9) * c[q] for q in range(10)]
                digit = None if o is None else floor((real - lo) / one)
                p0, p1 = 0, 10
                while p1 - p0 > 1:
                    mid, up, both = p0 + p1 >> 1, 0.0, 0.0
                    for q in range(p0, p1):
                        both += chance[q]
                        if q >= mid:
                            up += chance[q]
                    if coder.bit(max(3, min(65533, floor(up / both * 65536))), None if o is None else int(digit >= mid)):
                        p0 = mid
                    else:
                        p1 = mid
                c[p0] += 1
                before, lo, flo, fhi = p0, lo + p0 * one, edges[p0], edges[p0 + 1]
            value = lo
            if abs(value) >= 1 << 50:
                raise ValueError("damaged data")

        # learn from it
        out.append(value)
        if n:
            if hit:
                run += 1
            else:
                last_run, run = run, 0
        w[25] *= own.below(value + 1 - a) - own.below(value - a) + 1e-12
        w[26] *= every.below(value + 1 - a) - every.below(value - a) + 1e-12
        total = w[25] + w[26]
        for k in range(25):
            w[k] *= _curve((value + 0.5 - centre[k]) / width[k]) - _curve((value - 0.5 - centre[k]) / width[k]) + 1e-12
            total += w[k]
        for k in range(27):
            w[k] = w[k] / total * 0.98 + 0.02 * w0[k]
        for k in range(5):
            if n or k == 4:
                err[k] = err[k] * 0.88 + abs(value - guess[k])
                seen[k] = seen[k] * 0.88 + 1
        if n:
            if not hit and abs(value - a) < 200:
                own.add(value - a)
                every.add(value - a)
            fit.add(features, value - a)
            moved += abs(value - a)
            size += big
        if left:
            top += value
            under += left[i]
        past.append(value)
        r0 = i
    mem.w = w
    if size:
        mem.rel = (mem.rel + 2 * moved / size) / 3 + 1e-6
    filled, was = [], 0.0
    for v in out:
        was = was if v is None else v
        filled.append(was)
    return filled, ["" if v is None else _show(int(v), d, f) for v in out]


# ---------- the whole table ----------
def _best_way(cells, x, mem, text, columns):
    """Tries every way of packing a column; returns the cheapest as (kind, settings)."""
    rows = len(cells)
    found, pattern = _as_numbers(cells), _as_pattern(cells)
    best = (inf, "text", None)
    if found:
        for digits in range(4):
            trial, o = _Numbers(_Cost(), x.odds), {**found, "digits": digits}
            _number_column(trial, mem.copy(), rows, columns, o)
            if trial.coder.bits >= best[0]:
                break
            best = (trial.coder.bits, "numbers", o)
    if pattern:
        for rtl in (0, 1):
            trial, t, o = _Numbers(_Cost(), x.odds), text.copy(), {**pattern, "rtl": rtl}
            t.begin(2)
            _pattern_column(trial, t, rows, o)
            if trial.coder.bits < best[0]:
                best = (trial.coder.bits, "pattern", o)
        if not found:
            cost, t = _Cost(), text.copy()
            for i, c in enumerate(cells):
                t.begin(1, cells[i - 1] if i else "")
                t.string(cost, c)
            if cost.bits < best[0]:
                best = (cost.bits, "text", None)
    return best[1:]


def _code(x, mem, text, rows=None, eol="\n", end=False, plain=None, example=False):
    """Writes the table (or the plain bytes) given, or reads one; returns the CSV's bytes."""
    coder, read = x.coder, rows is None and plain is None
    if x.yes("whole", None if read else plain is not None, 1, 15):
        n = x.count("len", None if read else len(plain))
        text.begin(1)
        return bytes(text.byte(coder, None if read else plain[i]) for i in range(n))
    eol = "\r\n" if x.yes("crlf", None if read else eol == "\r\n", 1, 4) else "\n"
    end = x.yes("end", None if read else end, 3, 1)
    n = x.count("R", None if read else len(rows) - 1)
    width = x.count("C", None if read else len(rows[0]) - 1) + 1
    if n > MAX_ROWS or width > MAX_COLUMNS or n * width > MAX_CELLS:
        raise ValueError("table too big to pack")
    head = []
    for j in range(width):
        text.begin(0, head[-1] if j else "")
        head.append(text.string(coder, None if read else rows[0][j]))
    columns, numeric = [], []
    for j in range(width):
        cells = None if read else [r[j] for r in rows[1:]]
        if read:
            kind = o = None
        elif example:  # the pages work these out for themselves
            o = _as_numbers(cells) or _as_pattern(cells)
            kind = "text" if o is None else "numbers" if "v" in o else "pattern"
            o = o and {**o, "digits": 0, "rtl": any(c.islower() for c in cells[0])}
        else:
            kind, o = _best_way(cells, x, mem, text, numeric)
        if x.yes(f"kn{int(j > 0)}", None if read else kind == "numbers", 6 if j else 1, 1):
            filled, column = _number_column(x, mem, n, numeric, o)
            numeric.append(filled)
        elif x.yes("kp", None if read else kind == "pattern"):
            text.begin(2)
            column = _pattern_column(x, text, n, o)
        else:
            column = []
            for i in range(n):
                text.begin(1, column[-1] if i else "")
                column.append(text.string(coder, None if read else cells[i]))
        columns.append(column)
    return _write_csv([head] + [[c[i] for c in columns] for i in range(n)], eol, end)


class _Known:
    """Stands in for a reader when the answers are already known (training)."""
    def bit(self, p, v):
        return v


_trained = None


def _start(coder):
    global _trained
    if _trained is None:
        x, mem, text = _Numbers(_Known()), _Memory(), _Text()
        for c in WORDS.encode():
            text.byte(x.coder, c)
        for table in TABLES:
            _code(x, mem, text, [r.split(",") for r in table.split("\n")], end=True, example=True)
        for e in x.odds.values():  # keep what was learned, but stay quick to change
            n = e[0] + e[1]
            if n > 60:
                e[0], e[1] = max(4, e[0] * 60 // n), max(4, e[1] * 60 // n)
        text.left = MAX_TEXT
        _trained = x, mem, text
    x, mem, text = _trained
    return _Numbers(coder, x.odds), mem.copy(), text.copy()


def _characters(n, value):
    return "".join(ALPHABET[value >> 6 * i & 63] for i in range(n))


def _finish(writer):
    """The fewest characters that still land in the writer's range."""
    done, bits = int.from_bytes(writer.out, "big") << 32, len(writer.out) * 8 + 32
    lo, hi, n = done + writer.lo, done + writer.hi, -(-len(writer.out) * 8 // 6)
    while True:
        spare = bits - 6 * n
        v = -(-lo >> spare) if spare > 0 else lo << -spare
        if spare <= 0 or v << spare <= hi:
            return "".join(ALPHABET[v >> 6 * i & 63] for i in range(n - 1, -1, -1))
        n += 1


def pack2(data):
    """Raises ValueError if the table is too big (use pack or gzip, or Save to Cloud)."""
    eol = "\r\n" if b"\r\n" in data else "\n"
    end = data.endswith(eol.encode())
    rows = None
    try:
        rows = list(csv.reader(io.StringIO(data.decode("utf-8").replace("\r\n", "\n"), newline="")))
        if not (len(rows) > 1 and rows[0] and all(len(r) == len(rows[0]) for r in rows)
                and not any("\n" in c for r in rows for c in r) and _write_csv(rows, eol, end) == data):
            rows = None
    except (UnicodeDecodeError, csv.Error):
        pass
    if len(data) > MAX_TEXT and not rows:
        raise ValueError("too much text to pack")
    writer = _Writer()
    _code(*_start(writer), rows, eol, end, None if rows else data)
    body = _characters(4, zlib.crc32(data)) + _finish(writer)
    packed = _characters(2, zlib.crc32(body.encode())) + body
    if unpack2(packed) != data:
        raise AssertionError("pack2() did not reproduce the CSV - please keep the file, this is a bug")
    return packed


def unpack2(packed):
    if len(packed) < 6 or _characters(2, zlib.crc32(packed[2:].encode())) != packed[:2]:
        raise ValueError("damaged data")
    value = 0
    for c in packed[6:]:
        value = value << 6 | ALPHABET.index(c)
    n = len(packed) - 6
    size = (n * 6 + 7) // 8
    reader = _Reader((value << size * 8 - n * 6).to_bytes(size, "big"))
    data = _code(*_start(reader))
    if _characters(4, zlib.crc32(data)) != packed[2:6]:
        raise ValueError("damaged data")
    return data
