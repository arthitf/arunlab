"""ฟีเจอร์เสริม (ติ๊กเปิดเอง ไม่เปลี่ยนการจับคู่เดิม)
- quality_report: ตรวจคุณภาพข้อมูลในคอลัมน์ key ก่อนจับคู่ -> ชีต "ปัญหาข้อมูล"
- suggest_pairs: แถวที่จับคู่ไม่ได้ ลองหาคู่ที่ "เกือบตรง" -> ชีต "อาจเป็นคู่เดียวกัน" (ไม่รวมให้เอง)
- group_summary: สรุปผลแยกตามคอลัมน์ของ A (เช่น หน่วยบริการ หรือเดือน) -> ชีต "สรุปตามกลุ่ม"
- compare_versions: เทียบไฟล์สองรุ่น (A = รุ่นเก่า, B = รุ่นใหม่) แถวเพิ่ม/หาย/ค่าเปลี่ยน
"""
from __future__ import annotations

import polars as pl

from . import engine as E

MAX_ISSUES = 200_000
MAX_SUGGEST = 50_000
FUZZY_MIN = 85


# ---------------------------------------------------------------- ตรวจคุณภาพข้อมูล
def thai_id_ok(d: pl.Expr) -> pl.Expr:
    """เลขเฉพาะ 13 หลัก: หลักที่ 13 = (11 - (ผลรวมหลักที่ 1-12 × น้ำหนัก 13..2) mod 11) mod 10"""
    s = sum(d.str.slice(i, 1).cast(pl.Int32, strict=False) * (13 - i) for i in range(12))
    return ((11 - s % 11) % 10) == d.str.slice(12, 1).cast(pl.Int32, strict=False)


def _issues_for(df: pl.DataFrame, side: str, col: str, kind: str) -> pl.DataFrame:
    base = df.select(pl.col(col).alias("v"), pl.int_range(1, df.height + 1).alias("row"),
                     *([pl.col(E.SOURCE_COL)] if E.SOURCE_COL in df.columns else []))
    raw = pl.col("v")
    clean = E._vector_clean(raw)
    probs = []

    def add(mask: pl.Expr, text: str):
        probs.append(base.filter(mask.fill_null(False)).with_columns(pl.lit(text).alias("ปัญหา")))

    add(raw.is_null() | (clean == ""), "ค่าว่าง (จับคู่ไม่ได้)")
    if kind in ("digits",):
        sci = clean.str.contains(r"^[+-]?\d+(\.\d+)?[eE][+-]?\d+$")
        add(sci, "เป็นตัวเลขแบบ E+ (Excel อาจทำให้หลักท้ายหายไปแล้ว)")
        d = clean.str.replace(r"^(\d+)\.0+$", "${1}").str.replace_all(r"\D", "")
        digit_only = clean.str.contains(r"^[\d\s\-]+(\.0+)?$")
        lens = base.filter(digit_only.fill_null(False)).select(d.str.len_chars().alias("n")).get_column("n")
        if lens.len() and (lens == 13).mean() >= 0.7:          # คอลัมน์นี้เป็นเลขเฉพาะ 13 หลัก
            ok_shape = digit_only & ~sci
            add(ok_shape & (d.str.len_chars() != 13), "ความยาวไม่ใช่ 13 หลัก")
            add(ok_shape & (d.str.len_chars() == 13) & ~thai_id_ok(d), "เลขตรวจสอบ (หลักที่ 13) ไม่ถูกต้อง อาจพิมพ์ผิด")
        add((clean != "") & ~sci & clean.str.contains(r"[A-Za-zก-๙]"), "มีตัวอักษรปนอยู่ในเลข")
    elif kind in ("date", "date_range"):
        vals = base.get_column("v").drop_nulls().unique().to_list()
        order = E.detect_date_order(vals)
        bad = [v for v in vals if str(v).strip() and E.parse_date(str(v), order) is None]
        if bad:
            add(raw.is_in(bad), "อ่านเป็นวันที่ไม่ได้")
        ok = [v for v in vals if v not in bad]
        future = [v for v in ok if (E.parse_date(str(v), order) or "") > _future_limit()]
        if future:
            add(raw.is_in(future), "วันที่อยู่ในอนาคตเกิน 1 ปี (ปี พ.ศ./ค.ศ. อาจสลับกัน)")
    elif kind == "number":
        num = clean.str.replace_all(r"[\s,฿]|บาท", "").str.replace(r"^\((.*)\)$", "-${1}")
        add((clean != "") & num.cast(pl.Float64, strict=False).is_null(), "อ่านเป็นตัวเลขไม่ได้")
    out = pl.concat(probs, how="diagonal_relaxed") if probs else base.clear()
    if out.height == 0:
        return pl.DataFrame()
    return out.select(pl.lit(side).alias("ไฟล์"), pl.col("row").alias("ลำดับแถวข้อมูล"),
                      pl.lit(col).alias("คอลัมน์"), pl.col("v").alias("ค่าในไฟล์"), pl.col("ปัญหา"),
                      *([pl.col(E.SOURCE_COL)] if E.SOURCE_COL in out.columns else []))


def _future_limit() -> str:
    import datetime as dt
    t = dt.date.today()
    try:
        return t.replace(year=t.year + 1).isoformat()
    except ValueError:
        return t.replace(year=t.year + 1, day=28).isoformat()


def quality_report(a: pl.DataFrame, b: pl.DataFrame, st: E.MergeSettings) -> pl.DataFrame:
    parts = []
    for p in st.pairs:
        kind = E._BASE_KIND.get(p.kind, p.kind)
        parts.append(_issues_for(a, "A", p.col_a, kind))
        parts.append(_issues_for(b, "B", p.col_b, kind))
        if p.kind == "date_range" and p.col_b2:
            vals = _issues_for(b, "B", p.col_b2, "date")
            if vals.height:   # วันสิ้นสุดว่าง = ยังมีผล ไม่ใช่ปัญหา
                vals = vals.filter(pl.col("ปัญหา") != "ค่าว่าง (จับคู่ไม่ได้)")
            parts.append(vals)
    parts = [x for x in parts if x.height]
    if not parts:
        return pl.DataFrame(schema={"ไฟล์": pl.String, "ลำดับแถวข้อมูล": pl.Int64, "คอลัมน์": pl.String,
                                    "ค่าในไฟล์": pl.String, "ปัญหา": pl.String})
    out = pl.concat(parts, how="diagonal_relaxed").sort(["ไฟล์", "คอลัมน์", "ลำดับแถวข้อมูล"])
    return out.head(MAX_ISSUES)


# ---------------------------------------------------------------- แนะนำคู่ที่อาจเป็นคนเดียวกัน
def _near_digits(A: pl.DataFrame, B: pl.DataFrame, k: str, others: list[str]) -> pl.DataFrame:
    """เลขต่างกัน 1 หลัก (พิมพ์ผิด) หรือหลักติดกันสลับที่ — ความยาวเท่ากัน"""
    A = A.filter(pl.col(k).str.len_chars().is_between(4, 20))
    B = B.filter(pl.col(k).str.len_chars().is_between(4, 20))
    if A.height == 0 or B.height == 0:
        return pl.DataFrame()
    L = int(max(A.get_column(k).str.len_chars().max(), B.get_column(k).str.len_chars().max()))
    out = []

    def masks(df):
        return df.with_columns(pl.concat_list([
            pl.when(pl.col(k).str.len_chars() > i).then(
                pl.concat_str([pl.lit(f"{i}:"), pl.col(k).str.slice(0, i), pl.lit("*"), pl.col(k).str.slice(i + 1)]))
            for i in range(L)]).alias("__m")).explode("__m").drop_nulls("__m")
    ma, mb = masks(A.select("__ra", k, *others)), masks(B.select("__rb", k, *others))
    sub = ma.join(mb.select("__rb", "__m", *others, pl.col(k).alias("__kb")), on=["__m", *others], how="inner")
    sub = sub.filter(pl.col(k) != pl.col("__kb"))
    if sub.height:
        out.append(sub.select("__ra", "__rb", pl.concat_str([
            pl.lit("เลขต่างกัน 1 หลัก (หลักที่ "),
            (pl.col("__m").str.split(":").list.first().cast(pl.Int32) + 1).cast(pl.String), pl.lit(")")]).alias("เหตุผล"),
            pl.lit(1).alias("__rank")))
    sw = A.select("__ra", k, *others).with_columns(pl.concat_list([
        pl.when((pl.col(k).str.len_chars() > i + 1) & (pl.col(k).str.slice(i, 1) != pl.col(k).str.slice(i + 1, 1))).then(
            pl.concat_str([pl.lit(f"{i}:"), pl.col(k).str.slice(0, i), pl.col(k).str.slice(i + 1, 1),
                           pl.col(k).str.slice(i, 1), pl.col(k).str.slice(i + 2)]))
        for i in range(L - 1)]).alias("__t")).explode("__t").drop_nulls("__t")
    sw = sw.with_columns(pl.col("__t").str.split_exact(":", 1).struct.rename_fields(["__i", "__v"])).unnest("__t")
    tr = sw.join(B.select("__rb", pl.col(k).alias("__v"), *others), on=["__v", *others], how="inner")
    if tr.height:
        out.append(tr.select("__ra", "__rb", pl.concat_str([
            pl.lit("เลขสลับที่กัน (หลักที่ "), (pl.col("__i").cast(pl.Int32) + 1).cast(pl.String), pl.lit("–"),
            (pl.col("__i").cast(pl.Int32) + 2).cast(pl.String), pl.lit(")")]).alias("เหตุผล"), pl.lit(1).alias("__rank")))
    return pl.concat(out) if out else pl.DataFrame()


def _near_dates(A: pl.DataFrame, B: pl.DataFrame, k: str, others: list[str]) -> pl.DataFrame:
    """วันกับเดือนสลับกัน เช่น 05/01 กับ 01/05"""
    sw = A.select("__ra", k, *others).filter(pl.col(k).str.len_chars() == 10).with_columns(
        pl.concat_str([pl.col(k).str.slice(0, 5), pl.col(k).str.slice(8, 2), pl.lit("-"), pl.col(k).str.slice(5, 2)])
        .alias("__v")).filter(pl.col("__v") != pl.col(k))
    j = sw.join(B.select("__rb", pl.col(k).alias("__v"), *others), on=["__v", *others], how="inner")
    if j.height == 0:
        return pl.DataFrame()
    return j.select("__ra", "__rb", pl.lit("วันกับเดือนสลับกัน").alias("เหตุผล"), pl.lit(2).alias("__rank"))


def _near_names(A: pl.DataFrame, B: pl.DataFrame, k: str, others: list[str]) -> pl.DataFrame:
    """ชื่อ/ข้อความคล้ายกัน (คะแนนความเหมือน ≥ 85) ภายในกลุ่มที่ key อื่นตรงกัน"""
    from rapidfuzz import fuzz, process
    if others:
        groups = A.select(*others).unique().join(B.select(*others).unique(), on=others, how="inner")
        blocks = [(A.join(g, on=others), B.join(g, on=others)) for g in groups.partition_by(others)] \
            if groups.height <= 5000 else []
    else:
        blocks = [(A, B)] if A.height * B.height <= 25_000_000 else [
            (A.filter(pl.col(k).str.slice(0, 1) == c), B.filter(pl.col(k).str.slice(0, 1) == c))
            for c in A.get_column(k).str.slice(0, 1).unique().drop_nulls().to_list()]
    rows = []
    for ba, bb in blocks:
        if ba.height == 0 or bb.height == 0 or ba.height * bb.height > 25_000_000:
            continue
        xs, ys = ba.get_column(k).to_list(), bb.get_column(k).to_list()
        ra, rb = ba.get_column("__ra").to_list(), bb.get_column("__rb").to_list()
        for i, x in enumerate(xs):     # extract ทำงานใน C ไม่ต้องใช้ numpy (โปรแกรมเล็ก)
            for _y, sc, j in process.extract(x, ys, scorer=fuzz.ratio, score_cutoff=FUZZY_MIN, limit=3):
                if x != ys[j]:
                    rows.append((ra[i], rb[j], f"ชื่อคล้ายกัน {sc:.0f}%", 3, -float(sc)))
    if not rows:
        return pl.DataFrame()
    df = pl.DataFrame(rows, schema=["__ra", "__rb", "เหตุผล", "__rank", "__sc"], orient="row")
    return df.sort("__sc").drop("__sc")


def suggest_pairs(a: pl.DataFrame, b: pl.DataFrame, st: E.MergeSettings, ra: list[int], rb: list[int]
                  ) -> tuple[pl.DataFrame, str]:
    """คืน (ตารางคู่ที่อาจเป็นคนเดียวกัน, หมายเหตุ) — ra/rb = แถวของ A/B ที่ยังไม่มีคู่"""
    if any(p.is_special() for p in st.pairs):
        return pl.DataFrame(), "แนะนำคู่ใช้กับ key แบบพิเศษ (วันที่ ±วัน / ช่วงวันที่ / ชื่อใกล้เคียง) ไม่ได้"
    if not ra or not rb:
        return pl.DataFrame(), ""
    keys = [f"__k{i}" for i in range(len(st.pairs))]
    A = a.with_row_index("__ra").filter(pl.col("__ra").is_in(ra))
    B = b.with_row_index("__rb").filter(pl.col("__rb").is_in(rb))
    A = A.with_columns([E._key_expr(A, p.col_a, p, k, {}) for p, k in zip(st.pairs, keys)])
    B = B.with_columns([E._key_expr(B, p.col_b, p, k, {}) for p, k in zip(st.pairs, keys)])
    A = A.with_columns(pl.col("__ra").cast(pl.Int64)).drop_nulls(keys)
    B = B.with_columns(pl.col("__rb").cast(pl.Int64)).drop_nulls(keys)
    found = []
    for i, p in enumerate(st.pairs):
        k, others = keys[i], [x for j, x in enumerate(keys) if j != i]
        kind = p.kind
        if kind == "digits":
            found.append(_near_digits(A, B, k, others))
        elif kind == "date":
            found.append(_near_dates(A, B, k, others))
        elif kind in ("name", "text"):
            found.append(_near_names(A, B, k, others))
    found = [f for f in found if f.height]
    if not found:
        return pl.DataFrame(), ""
    cand = (pl.concat(found, how="diagonal_relaxed").unique(["__ra", "__rb"], keep="first", maintain_order=True)
            .with_columns(pl.int_range(pl.len()).over("__ra").alias("__n")).filter(pl.col("__n") < 3)
            .sort(["__ra", "__rank"]).head(MAX_SUGGEST))
    key_a = [p.col_a for p in st.pairs]
    key_b = [p.col_b for p in st.pairs]
    more_a = [c for c in a.columns if c not in key_a][:6]
    more_b = [c for c in b.columns if c not in key_b][:6]
    av = a.with_row_index("__ra").with_columns(pl.col("__ra").cast(pl.Int64)).select(
        "__ra", *[pl.col(c).alias(f"A: {c}") for c in key_a + more_a])
    bv = b.with_row_index("__rb").with_columns(pl.col("__rb").cast(pl.Int64)).select(
        "__rb", *[pl.col(c).alias(f"B: {c}") for c in key_b + more_b])
    out = (cand.join(av, on="__ra", how="left").join(bv, on="__rb", how="left")
           .with_columns((pl.col("__ra") + 1).alias("แถวใน A"), (pl.col("__rb") + 1).alias("แถวใน B"))
           .drop("__ra", "__rb", "__rank", "__n"))
    first = ["เหตุผล", "แถวใน A", "แถวใน B"]
    return out.select(first + [c for c in out.columns if c not in first]), ""


# ---------------------------------------------------------------- สรุปตามกลุ่ม
def group_summary(res: E.MergeResult, st: E.MergeSettings, a: pl.DataFrame) -> pl.DataFrame | None:
    col = st.group_by
    if not col or col not in res.result.columns or st.how in ("anti_a", "anti_b"):
        return None
    ver = st.how == "versions"
    df = res.result if ver else res.result.filter(pl.col(res.status_col) != E.ST_NOT_IN_A)
    vals = a.get_column(col).drop_nulls().head(300).to_list()
    kind, _ = E.guess_kind(vals, col)
    label = col
    g = pl.col(col).fill_null("(ว่าง)")
    if kind == "date":
        uniq = df.get_column(col).drop_nulls().unique().to_list()
        order = E.detect_date_order(uniq)
        months = [(E.parse_date(str(v), order) or "")[:7] or "(อ่านวันที่ไม่ได้)" for v in uniq]
        g = pl.col(col).replace_strict(uniq, months, default="(ว่าง)", return_dtype=pl.String)
        label = f"เดือน ({col})"
    if ver:      # นับสถานะการเปลี่ยนแปลงแยกตามกลุ่ม
        sc = res.status_col
        aggs = [pl.len().alias("จำนวนแถว")] + [(pl.col(sc) == v).sum().alias(v)
                                                 for v in (ST_ADDED, ST_REMOVED, ST_CHANGED, ST_SAME)]
        out = df.with_columns(g.alias("__g")).group_by("__g").agg(aggs).sort("__g").rename({"__g": label})
        total = out.select(pl.lit("รวม").alias(label), *[pl.col(c).sum() for c in out.columns if c != label])
        return pl.concat([out, total.cast(out.schema)])
    mm = None
    if res.mismatch_mask is not None:
        keep = res.result.get_column(res.status_col) != E.ST_NOT_IN_A
        mm = res.mismatch_mask.select(pl.any_horizontal(pl.all())).to_series().filter(keep)
    work = df.with_columns(g.alias("__g"), (pl.col(res.status_col) == E.ST_MATCH).alias("__ok"))
    if mm is not None:
        work = work.with_columns(mm.alias("__mm"))
    aggs = [pl.len().alias("จำนวนแถว"), pl.col("__ok").sum().alias("จับคู่ได้"),
            (~pl.col("__ok")).sum().alias("ไม่พบใน B")]
    if mm is not None:
        aggs.append(pl.col("__mm").sum().alias("ค่าไม่ตรงกัน"))
    out = work.group_by("__g").agg(aggs).sort("__g").rename({"__g": label})
    total = out.select(pl.lit("รวม").alias(label), *[pl.col(c).sum() for c in out.columns if c != label])
    out = pl.concat([out, total.cast(out.schema)])
    return out.with_columns((pl.col("จับคู่ได้") / pl.col("จำนวนแถว") * 100).round(1).alias("จับคู่ได้ (%)"))


# ---------------------------------------------------------------- เทียบไฟล์สองรุ่น
ST_ADDED, ST_REMOVED, ST_CHANGED, ST_SAME = "เพิ่มใหม่", "หายไป", "ค่าเปลี่ยน", "เหมือนเดิม"
VSTATUS = "สถานะการเปลี่ยนแปลง"


def compare_versions(a: pl.DataFrame, b: pl.DataFrame, st: E.MergeSettings) -> E.MergeResult:
    """A = ไฟล์รุ่นเก่า, B = ไฟล์รุ่นใหม่ จับคู่ด้วย key แล้วบอกแถวที่เพิ่ม หาย และค่าที่เปลี่ยน"""
    if any(p.is_special() for p in st.pairs):
        raise E.MergeError("เทียบไฟล์สองรุ่นใช้ key ที่ตรงกันพอดีเท่านั้น (ไม่ใช้ วันที่ ±วัน / ช่วงวันที่ / ชื่อใกล้เคียง)")
    keys = [f"__k{i}" for i in range(len(st.pairs))]
    notes_a, notes_b = {}, {}
    ka = [E._key_expr(a, p.col_a, p, k, notes_a) for p, k in zip(st.pairs, keys)]
    kb = [E._key_expr(b, p.col_b, p, k, notes_b) for p, k in zip(st.pairs, keys)]
    key_a = [p.col_a for p in st.pairs]
    key_b = {p.col_b for p in st.pairs}
    b_cols = [c for c in (st.b_columns if st.b_columns is not None else b.columns) if c not in key_b]
    cmp_cols = [c for c in b_cols if c in a.columns and c not in key_a]
    if not cmp_cols:
        raise E.MergeError("ไม่มีคอลัมน์ชื่อเดียวกันในไฟล์ทั้งสองให้เทียบ — ติ๊กคอลัมน์ใน ③ ที่มีชื่อเดียวกับไฟล์ A")
    A = a.with_columns(ka).with_row_index("__ra")
    B = b.with_columns(kb).with_row_index("__rb")
    dup_a = A.drop_nulls(keys).filter(pl.struct(keys).is_duplicated()).height
    dup_b = B.drop_nulls(keys).filter(pl.struct(keys).is_duplicated()).height
    A1 = A.drop_nulls(keys).unique(keys, keep="first", maintain_order=True)
    B1 = B.drop_nulls(keys).unique(keys, keep="first", maintain_order=True)
    j = A1.join(B1.select("__rb", *keys, *[pl.col(c).alias(f"__new_{c}") for c in b.columns]),
                on=keys, how="full", coalesce=True, maintain_order="left_right")
    in_a, in_b = pl.col("__ra").is_not_null(), pl.col("__rb").is_not_null()
    changed_masks, change_txt = [], []
    for c in cmp_cols:
        kind, _ = E.guess_kind(a.get_column(c).drop_nulls().head(300).to_list(), c,
                               b.get_column(c).drop_nulls().head(300).to_list(), c)
        if kind == "number":
            va = j.select(E._num_expr(c)).to_series()
            vb = j.select(E._num_expr(f"__new_{c}")).to_series()
            same = (va.is_null() & vb.is_null()) | ((va - vb).abs() <= 0.005)
        else:
            k = "date" if kind == "date" else ("digits" if kind == "digits" else "text")
            na = E._key_expr(j, c, E.KeyPair(c, c, k), "x", {})
            nb = E._key_expr(j, f"__new_{c}", E.KeyPair(c, c, k), "y", {})
            same = (na.is_null() & nb.is_null()) | (na == nb)
        both = j.select(in_a & in_b).to_series()
        m = (both & ~same.fill_null(False)).fill_null(False)
        changed_masks.append(m.alias(c))
        old = j.get_column(c).fill_null("(ว่าง)")
        new = j.get_column(f"__new_{c}").fill_null("(ว่าง)")
        change_txt.append(pl.Series([f"{c}: {o} → {n}" if x else None for x, o, n in
                                     zip(m.to_list(), old.to_list(), new.to_list())], dtype=pl.String))
    mask_df = pl.DataFrame(changed_masks)
    anych = mask_df.select(pl.any_horizontal(pl.all())).to_series()
    names_changed = pl.Series([", ".join(c for c, x in zip(cmp_cols, row) if x) or None
                               for row in mask_df.iter_rows()], dtype=pl.String)
    old_vals = pl.DataFrame([s.alias(str(i)) for i, s in enumerate(change_txt)]).select(
        pl.concat_str(pl.all(), separator="; ", ignore_nulls=True)).to_series() if change_txt else None
    j = j.with_columns(anych.alias("__ch"), names_changed.alias("__names"),
                       (old_vals if old_vals is not None else pl.lit(None)).alias("__old"))
    status = (pl.when(in_a & in_b & pl.col("__ch")).then(pl.lit(ST_CHANGED))
              .when(in_a & in_b).then(pl.lit(ST_SAME))
              .when(in_a).then(pl.lit(ST_REMOVED)).otherwise(pl.lit(ST_ADDED)))
    out_cols = list(a.columns) + [c for c in b.columns if c not in a.columns]
    sel = []
    for c in out_cols:
        if c in b.columns:     # ค่าล่าสุด (รุ่นใหม่) ถ้ามี ไม่งั้นค่ารุ่นเก่า
            sel.append(pl.when(in_b).then(pl.col(f"__new_{c}")).otherwise(pl.col(c) if c in a.columns else None).alias(c))
        else:
            sel.append(pl.col(c))
    taken = set(out_cols)
    st_col = E._unique_name(VSTATUS, taken)
    names_col = E._unique_name("คอลัมน์ที่เปลี่ยน", taken | {st_col})
    old_col = E._unique_name("ค่าเดิม → ค่าใหม่", taken | {st_col, names_col})
    result = j.select(*sel, pl.col("__names").alias(names_col), pl.col("__old").alias(old_col),
                      status.alias(st_col))
    stv = result.get_column(st_col)
    removed = a.with_row_index("__ra").join(j.filter(in_a & ~in_b).select("__ra"), on="__ra").drop("__ra")
    added = b.with_row_index("__rb").join(j.filter(in_b & ~in_a).select("__rb"), on="__rb").drop("__rb")
    changed = result.filter(stv == ST_CHANGED)
    cell_mask = pl.DataFrame([pl.Series(c, mask_df.get_column(c).to_list()) for c in cmp_cols])
    stats = {"rows_a": a.height, "rows_b": b.height, "added": added.height, "removed": removed.height,
             "changed": changed.height, "same": int((stv == ST_SAME).sum()), "compared_cols": cmp_cols,
             "result_rows": result.height, "result_cols": result.width,
             "null_key_a": int(A.height - A.drop_nulls(keys).height), "null_key_b": int(B.height - B.drop_nulls(keys).height),
             "per_col": {c: int(mask_df.get_column(c).sum()) for c in cmp_cols},
             # ค่าที่หน้าจอ/ชีตสรุปเดิมใช้
             "matched_a": int(((stv == ST_SAME) | (stv == ST_CHANGED)).sum()), "unmatched_a": removed.height,
             "matched_b": int(((stv == ST_SAME) | (stv == ST_CHANGED)).sum()), "unmatched_b": added.height,
             "mismatch_rows": changed.height}
    warnings = []
    if dup_a:
        warnings.append(f"ไฟล์ A (รุ่นเก่า) มี key ซ้ำ {dup_a:,} แถว — เทียบเฉพาะแถวแรกของแต่ละ key")
    if dup_b:
        warnings.append(f"ไฟล์ B (รุ่นใหม่) มี key ซ้ำ {dup_b:,} แถว — เทียบเฉพาะแถวแรกของแต่ละ key")
    if stats["null_key_a"]:
        warnings.append(f"ไฟล์ A มี {stats['null_key_a']:,} แถวที่ key ว่าง (ไม่ได้เทียบ)")
    if stats["null_key_b"]:
        warnings.append(f"ไฟล์ B มี {stats['null_key_b']:,} แถวที่ key ว่าง (ไม่ได้เทียบ)")
    not_cmp = [c for c in b_cols if c not in a.columns]
    if not_cmp:
        warnings.append("คอลัมน์ที่มีเฉพาะในรุ่นใหม่ (ไม่ได้เทียบ): " + ", ".join(not_cmp[:8]) + (" …" if len(not_cmp) > 8 else ""))
    r = E.MergeResult(result=result, only_a=removed, only_b=added, stats=stats, warnings=warnings,
                      status_col=st_col, mismatch=changed, mismatch_mask=cell_mask)
    r.mode = "versions"
    return r
