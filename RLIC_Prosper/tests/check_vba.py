"""Static check of the VBA module: every variable declared (Option Explicit stops Excel from compiling otherwise), Excel's line limits, CRLF and ASCII.
Usage: python3 tests/check_vba.py vba/RLIC_Prosper_Link.bas"""
import re, sys
raw = open(sys.argv[1], "rb").read(); s = raw.decode("ascii"); assert raw.count(b"\r\n") == raw.count(b"\n"), "line endings must be CRLF"
s = s.replace("\r\n", "\n"); run = most = 0
for l in s.split("\n"): run = run + 1 if l.rstrip().endswith(" _") else 0; most = max(most, run)
assert most <= 24 and max(map(len, s.split("\n"))) < 1024
L = [re.sub(r"'.*", "", re.sub(r'"[^"]*"', '""', l)) for l in re.sub(r" _\n\s*", " ", s).split("\n")]; txt = "\n".join(L)
decl = lambda t: [m.lower() for d in re.findall(r"(?:^|:)\s*(?:Dim|Private|Public|Static|Const|Private Const|ReDim(?: Preserve)?)\s+(.*)$", t, re.M) for m in re.findall(r"(?:^|,)\s*(?:Const\s+)?([A-Za-z_]\w*)(?=\s*(?:\(|As|=|,|$))", d)]
glob = set(decl("\n".join(L[:next(i for i, l in enumerate(L) if re.match(r"(Private|Public) (Sub|Function)", l))]))) | {m.lower() for m in re.findall(r"^(?:Private|Public) (?:Sub|Function) (\w+)", txt, re.M)}
kw = set("""if then else elseif end for each in next to step do loop while until exit sub function dim as long double string boolean variant object integer collection worksheet workbook date new set nothing true false
empty null and or not mod is call with select case goto on error resume byval byref optional const redim preserve private public err raise number description me now abs int val len left right mid trim str cstr clng cdbl
cdate instr ucase lcase replace split ubound lbound array iif format chr asc ascw rgb isempty isnull iserror isdate isnumeric dateserial round xlcalculationautomatic vartype year month day hour minute second dir filecopy filedatetime getattr mkdir doevents
createobject msgbox application thisworkbook workbooks choose vbstring vbdate vbboolean vbdirectory vbobjecterror vbinformation vbexclamation xlup xltoleft xlcalculationmanual""".split())
n, bad = 0, []
for m in re.finditer(r"^(?:Private|Public) (?:Sub|Function) (\w+)\((.*?)\)(?: As \w+)?\n(.*?)^End (?:Sub|Function)", txt, re.M | re.S):
    name, args, body = m.groups(); own = [x for x in decl("\n".join(l for l in body.split("\n") if not re.match(r"\s*ReDim", l)))] + [a.lower() for a in re.findall(r"(\w+)(?:\(\))? As", args)]
    used = {x.lower() for x in re.findall(r"(?<![\w.#&])([A-Za-z_]\w*)", re.sub(r"\b\w+:=", "", body))}; n += 1
    miss = used - glob - set(own) - {name.lower()} - {x.lower() for x in re.findall(r"^\s*(\w+):", body, re.M)} - kw; twice = {x for x in own if own.count(x) > 1}
    if miss or twice: bad.append((name, "undeclared", sorted(miss), "declared twice", sorted(twice)))
for b in bad: print("  ", *b)
print(f"check_vba: {n} procedures, {len(bad)} with problems"); sys.exit(1 if bad else 0)
