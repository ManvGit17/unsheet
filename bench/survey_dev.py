"""How many development files hold formulas with saved answers, and which functions they use.

Usage: python bench/survey_dev.py          (prints totals only, never names or cells)
"""

from __future__ import annotations

import json
import os
import re
import sys
import time
from collections import Counter
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

from unsheet.reader import WorkbookError, read_workbook

DATA = Path(os.environ.get("UNSHEET_DATA", "D:/unsheet-data"))
CALL = re.compile(r"([A-Za-z_][A-Za-z0-9_.]*)\(")
TEXT = re.compile(r'"[^"]*"')
# Only Microsoft's own function names may be printed; macro and add-in names come from the files.
STANDARD = frozenset(["ABS", "ACCRINT", "ACCRINTM", "ACOS", "ACOSH", "ADDRESS", "AND", "ASIN", "ASINH", "ATAN", "ATAN2", "ATANH", "AVEDEV", "AVERAGE", "AVERAGEA", "AVERAGEIF", "AVERAGEIFS", "BETADIST", "BETAINV", "BINOMDIST", "CEILING", "CELL", "CHAR", "CHIDIST", "CHIINV", "CHITEST", "CHOOSE", "CLEAN", "CODE", "COLUMN", "COLUMNS", "COMBIN", "CONCATENATE", "CONFIDENCE", "CORREL", "COS", "COSH", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "COUNTIFS", "COUPDAYBS", "COUPDAYS", "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD", "COVAR", "CRITBINOM", "CUMIPMT", "CUMPRINC", "DATE", "DATEDIF", "DATEVALUE", "DAVERAGE", "DAY", "DAYS360", "DB", "DCOUNT", "DCOUNTA", "DDB", "DEGREES", "DEVSQ", "DGET", "DISC", "DMAX", "DMIN", "DOLLAR", "DOLLARDE", "DOLLARFR", "DPRODUCT", "DSTDEV", "DSUM", "DURATION", "DVAR", "EDATE", "EFFECT", "EOMONTH", "ERF", "ERFC", "ERROR.TYPE", "EVEN", "EXACT", "EXP", "EXPONDIST", "FACT", "FALSE", "FDIST", "FIND", "FINV", "FISHER", "FISHERINV", "FIXED", "FLOOR", "FORECAST", "FREQUENCY", "FTEST", "FV", "FVSCHEDULE", "GAMMADIST", "GAMMAINV", "GAMMALN", "GCD", "GEOMEAN", "GETPIVOTDATA", "GROWTH", "HARMEAN", "HLOOKUP", "HOUR", "HYPERLINK", "HYPGEOMDIST", "IF", "IFERROR", "IFNA", "INDEX", "INDIRECT", "INFO", "INT", "INTERCEPT", "INTRATE", "IPMT", "IRR", "ISBLANK", "ISERR", "ISERROR", "ISEVEN", "ISLOGICAL", "ISNA", "ISNONTEXT", "ISNUMBER", "ISODD", "ISPMT", "ISREF", "ISTEXT", "KURT", "LARGE", "LCM", "LEFT", "LEN", "LINEST", "LN", "LOG", "LOG10", "LOGEST", "LOGINV", "LOGNORMDIST", "LOOKUP", "LOWER", "MATCH", "MAX", "MAXA", "MDETERM", "MDURATION", "MEDIAN", "MID", "MIN", "MINA", "MINUTE", "MINVERSE", "MIRR", "MMULT", "MOD", "MODE", "MONTH", "MROUND", "MULTINOMIAL", "N", "NA", "NEGBINOMDIST", "NETWORKDAYS", "NOMINAL", "NORMDIST", "NORMINV", "NORMSDIST", "NORMSINV", "NOT", "NOW", "NPER", "NPV", "ODD", "OFFSET", "OR", "PEARSON", "PERCENTILE", "PERCENTRANK", "PERMUT", "PI", "PMT", "POISSON", "POWER", "PPMT", "PRICE", "PRICEDISC", "PRICEMAT", "PROB", "PRODUCT", "PROPER", "PV", "QUARTILE", "QUOTIENT", "RADIANS", "RAND", "RANDBETWEEN", "RANK", "RATE", "RECEIVED", "REPLACE", "REPT", "RIGHT", "ROMAN", "ROUND", "ROUNDDOWN", "ROUNDUP", "ROW", "ROWS", "RSQ", "RTD", "SEARCH", "SECOND", "SERIESSUM", "SIGN", "SIN", "SINH", "SKEW", "SLN", "SLOPE", "SMALL", "SQRT", "STANDARDIZE", "STDEV", "STDEVA", "STDEVP", "STDEVPA", "STEYX", "SUBSTITUTE", "SUBTOTAL", "SUM", "SUMIF", "SUMIFS", "SUMPRODUCT", "SUMSQ", "SUMX2MY2", "SUMX2PY2", "SUMXMY2", "SYD", "T", "TAN", "TANH", "TBILLEQ", "TBILLPRICE", "TBILLYIELD", "TDIST", "TEXT", "TIME", "TIMEVALUE", "TINV", "TODAY", "TRANSPOSE", "TREND", "TRIM", "TRIMMEAN", "TRUE", "TRUNC", "TTEST", "TYPE", "UPPER", "VALUE", "VAR", "VARA", "VARP", "VARPA", "VDB", "VLOOKUP", "WEEKDAY", "WEEKNUM", "WEIBULL", "WORKDAY", "XIRR", "XNPV", "YEAR", "YEARFRAC", "YIELD", "YIELDDISC", "YIELDMAT", "ZTEST"])


def survey(path: str) -> dict[str, object]:
    try:
        book = read_workbook(path)
    except WorkbookError as problem:
        return {"path": path, "error": str(problem)}
    formulas = saved = 0
    functions: Counter[str] = Counter()
    for sheet in book.sheets:
        for cell in sheet.cells.values():
            if cell.formula is None:
                continue
            formulas += 1
            saved += cell.has_saved
            found = {f.upper() for f in CALL.findall(TEXT.sub("", cell.formula))}
            functions.update({f if f in STANDARD else "(add-in or macro)" for f in found})
    external = any("[" in (c.formula or "") for s in book.sheets for c in s.cells.values())
    return {"path": path, "formulas": formulas, "saved": saved, "functions": functions, "external": external}


def main() -> None:
    start = time.time()
    paths = (DATA / "split" / "dev.txt").read_text(encoding="utf-8").split("\n")
    paths = [p for p in paths if p]
    with ProcessPoolExecutor(max_workers=6) as pool:
        rows = list(pool.map(survey, sorted(paths, key=lambda p: -Path(p).stat().st_size), chunksize=4))
    errors = Counter(str(r["error"]) for r in rows if "error" in r)
    good = [r for r in rows if "error" not in r]
    with_formulas = [r for r in good if r["saved"]]
    cells: Counter[str] = Counter()
    files: Counter[str] = Counter()
    for row in good:
        cells.update(row["functions"])  # type: ignore[arg-type]
        files.update(set(row["functions"]))  # type: ignore[call-overload]
    print(f"development files:                       {len(rows)}")
    print(f"unreadable:                              {sum(errors.values())} {dict(errors)}")
    print(f"files with formulas and saved answers:   {len(with_formulas)}")
    print(f"formula cells:                           {sum(int(r['formulas']) for r in good)}")  # type: ignore[call-overload]
    print(f"formula cells with a saved answer:       {sum(int(r['saved']) for r in good)}")  # type: ignore[call-overload]
    print(f"files that refer to other workbooks:     {sum(bool(r['external']) for r in good)}")
    print("\nfunction                cells   files")
    for name, count in cells.most_common(int(sys.argv[1]) if len(sys.argv) > 1 else 60):
        print(f"{name:20} {count:8} {files[name]:7}")
    listing = DATA / "split" / "dev_with_formulas.json"
    listing.write_text(json.dumps([[r["path"], r["saved"]] for r in with_formulas]), encoding="utf-8")
    print(f"\n{time.time() - start:.0f} s")


if __name__ == "__main__":
    main()
