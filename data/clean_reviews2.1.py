"""
clean_reviews.py
────────────────
Cleans review files for any of the six smart-home product categories,
merges them with product-level info from 手动归类.xlsx, and outputs a
single analysis-ready file per category.

Usage:
    # Process one category:
    python clean_reviews.py --category fcr

    # Process all categories that have review files present:
    python clean_reviews.py --all

    # List supported categories:
    python clean_reviews.py --list

Supported category keys and their Chinese names:
    fcr   → 扫地机器人       (Floor Cleaning Robot)
    swm   → 智能联网洗衣机   (Smart Washing Machine)
    ss    → 智能音箱         (Smart Speaker)
    stv   → 智能电视         (Smart TV)
    sl    → 智能门锁         (Smart Locker)
    ssc   → 智能安防摄像头   (Smart Security Camera)

Expected input files:
    手动归类.xlsx                        (product master, shared by all categories)
    <category_prefix>评论1.xlsx  ...     (review files, any number ≥ 1)
    e.g.  扫地机器人评论1.xlsx, 扫地机器人评论2.xlsx, …

Output per category:
    <category_key>_reviews_clean.xlsx
    e.g.  fcr_reviews_clean.xlsx

Skips output file creation if the output already exists.

Columns dropped from review files (always empty in JD exports):
    级别, 好评度, 评价关键词, 页码

Changes vs previous version
────────────────────────────
- 商品属性_产品页 dropped; 商品属性 (from review scrape) kept as sole SKU attribute column.
- 页面标题 dropped; 商品名称 kept as sole product-name column.
- 商品链接_评论 dropped; 商品链接 (from product master) kept as sole URL column.
- 点赞数 / 回复数 NaN filled with 0 (integer).
- 销量_类别 column removed entirely; 销量 kept as-is.
- 追评 rows: each 追评 becomes a NEW row (same product metadata, 追评 text
  as 评论文本, 追评时间 as 评论时间, 是否追评 = True). The original row gets
  是否追评 = False. Columns 追评原文, 追评时间, has_追评 are removed.
- 评论原文 column dropped from output.
"""

import argparse
import glob
import os
import re
import sys

import pandas as pd

# ── 0. CONFIG ─────────────────────────────────────────────────────────────────

PRODUCT_FILE = "手动归类.xlsx"

# Map short key → (Chinese category name in 手动归类.xlsx, review file prefix)
CATEGORY_MAP = {
    "fcr": ("扫地机器人",     "扫地机器人"),
    "swm": ("智能联网洗衣机", "智能联网洗衣机"),
    "ss":  ("智能音箱",       "智能音箱"),
    "stv": ("智能电视",       "智能电视"),
    "sl":  ("智能门锁",       "智能门锁"),
    "ssc": ("智能安防摄像头", "智能安防摄像头"),
}

# JD placeholder that means "user left no review body"
EMPTY_PLACEHOLDER = "此用户未填写任何评价内容"

# Columns that are always empty in JD review exports — drop them silently
DROP_REVIEW_COLS = {"级别", "好评度", "评价关键词", "页码"}

# Rename map: raw JD column names → standardised names
REVIEW_COL_MAP = {
    "评价内容": "评论原文",
    "追评内容": "追评原文",
    "时间":     "评论时间",
    "追评时间": "追评时间",
    "评价星级": "星级评分",
    "点赞数":   "点赞数",
    "评论数":   "回复数",
    "商品属性": "商品属性",
    "页面网址": "商品链接_评论",
    "页面标题": "页面标题",
}

# Preferred column order in output
PREFERRED_ORDER = [
    "商品名称", "品类", "商品属性", "款式",
    "店铺", "价格", "销量", "评论总数", "销量排名",
    "评论文本",
    "星级评分",
    "评论时间",
    "点赞数", "回复数",
    "是否追评",
    "来源文件",
    "商品链接",
]


# ── 1. PRODUCT INFO ───────────────────────────────────────────────────────────

def load_product_info(category_cn: str) -> pd.DataFrame:
    """
    Read 手动归类.xlsx and return only rows belonging to *category_cn*.
    Category-header / spacer rows (no 商品链接) are filtered out first.
    """
    raw = pd.read_excel(PRODUCT_FILE, dtype=str)

    # Derive 品类 for every data row from 搜索关键词 on that same row.
    # Category headers appear as rows where 商品链接 is NaN; they label the
    # *next* block, so we forward-fill across blanks.
    raw["品类"] = (
        raw["搜索关键词"]
        .where(raw["商品链接"].notna())
        .ffill()
    )

    products = raw[raw["商品链接"].notna()].copy()
    cat_df   = products[products["品类"] == category_cn].copy()

    if cat_df.empty:
        raise ValueError(
            f"No products found for category '{category_cn}' in {PRODUCT_FILE}."
        )

    # 销量_类别 is no longer created here
    keep = [c for c in [
        "商品链接", "商品名称", "商品属性",
        "店铺", "价格", "销量",
        "评论总数", "款式", "销量排名", "品类",
    ] if c in cat_df.columns]
    return cat_df[keep].reset_index(drop=True)


# ── 2. LOAD REVIEWS ───────────────────────────────────────────────────────────

def find_review_files(prefix: str) -> list:
    """
    Glob for all files matching  <prefix>评论*.xlsx  in the current directory.
    Returns a sorted list.  Raises if none found.
    """
    pattern = f"{prefix}评论*.xlsx"
    files   = sorted(glob.glob(pattern))
    if not files:
        raise FileNotFoundError(
            f"No review files found matching '{pattern}'. "
            "Make sure the files are in the same directory as this script."
        )
    return files


def load_reviews(file_list: list) -> pd.DataFrame:
    frames = []
    for fp in file_list:
        df = pd.read_excel(fp, dtype=str)
        # Drop always-empty columns before anything else
        cols_to_drop = [c for c in df.columns if c in DROP_REVIEW_COLS]
        if cols_to_drop:
            df = df.drop(columns=cols_to_drop)
        df["来源文件"] = fp
        frames.append(df)
    reviews = pd.concat(frames, ignore_index=True)
    reviews = reviews.rename(columns={
        k: v for k, v in REVIEW_COL_MAP.items() if k in reviews.columns
    })
    return reviews


# ── 3. CLEAN REVIEWS ──────────────────────────────────────────────────────────

def clean_reviews(df: pd.DataFrame) -> pd.DataFrame:

    # Strip whitespace from all string columns
    str_cols = df.select_dtypes("object").columns
    df[str_cols] = df[str_cols].apply(lambda s: s.str.strip())

    # Star rating: "5星" → int
    if "星级评分" in df.columns:
        df["星级评分"] = (
            df["星级评分"]
            .str.replace("星", "", regex=False)
            .pipe(pd.to_numeric, errors="coerce")
            .round()
            .astype("Int64")
            .clip(1, 5)
        )

    # Parse dates
    for col in ["评论时间", "追评时间"]:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce")

    # Numeric engagement fields — fill NaN with 0
    for col in ["点赞数", "回复数"]:
        if col in df.columns:
            df[col] = (
                pd.to_numeric(df[col], errors="coerce")
                .fillna(0)
                .astype("Int64")
            )

    # Ensure source columns exist
    for col in ["评论原文", "追评原文", "追评时间"]:
        if col not in df.columns:
            df[col] = pd.NA

    # ── Expand 追评 into separate rows ───────────────────────────────────────
    followup_mask = df["追评原文"].notna() & (df["追评原文"] != "")

    # Original rows: 评论文本 = 评论原文 (fall back to placeholder note if empty),
    # 是否追评 = False
    original_text = df["评论原文"].copy()
    empty_original = (
        original_text.isna() |
        (original_text == EMPTY_PLACEHOLDER) |
        (original_text == "")
    )
    # For originals that have no body and also no followup, we'll drop them later
    df["评论文本"] = original_text.where(~empty_original, pd.NA)
    df["是否追评"] = False

    # Build followup rows: copy all columns from the matching original row,
    # then overwrite 评论文本, 评论时间, 是否追评
    followup_df = df[followup_mask].copy()
    followup_df["评论文本"] = followup_df["追评原文"]
    followup_df["评论时间"] = followup_df["追评时间"]
    followup_df["是否追评"] = True

    # Concatenate originals + followup rows
    df = pd.concat([df, followup_df], ignore_index=True)

    # Drop columns no longer needed
    # Note: 商品链接_评论 is kept here — merge() still needs it to join on.
    # It is dropped inside merge() after the join completes.
    drop_cols = [c for c in ["追评原文", "追评时间", "has_追评", "评论原文",
                              "商品属性_产品页", "页面标题"] if c in df.columns]
    df = df.drop(columns=drop_cols)

    # Drop rows with no usable text
    PLACEHOLDER_FRAGMENTS = ["未填写任何评价内容", "此用户未填写"]
    def _is_empty(text):
        if not isinstance(text, str) or text.strip() == "":
            return True
        return any(frag in text for frag in PLACEHOLDER_FRAGMENTS)

    before = len(df)
    df = df[~df["评论文本"].apply(_is_empty)].copy()
    dropped = before - len(df)
    if dropped:
        print(f"  ⚠  Dropped {dropped} empty/placeholder rows (追评 rows kept separately).")
        
    # Deduplicate on (商品属性 + 评论文本 + 评论时间)
    dedup_cols = [c for c in ["商品属性", "评论文本", "评论时间"] if c in df.columns]
    before = len(df)
    df = df.drop_duplicates(subset=dedup_cols).copy()
    dropped = before - len(df)
    if dropped:
        print(f"  ⚠  Dropped {dropped} exact duplicate reviews.")

    return df.reset_index(drop=True)


# ── 4. MERGE ──────────────────────────────────────────────────────────────────

def merge(reviews: pd.DataFrame, products: pd.DataFrame) -> pd.DataFrame:
    """Join on JD item ID extracted from the product URL."""

    def extract_item_id(url):
        m = re.search(r"item\.jd\.com/(\d+)\.html", str(url))
        return m.group(1) if m else None

    reviews["_item_id"]  = reviews["商品链接_评论"].apply(extract_item_id) \
                           if "商品链接_评论" in reviews.columns \
                           else reviews.get("商品链接", pd.Series(dtype=str)).apply(extract_item_id)
    products["_item_id"] = products["商品链接"].apply(extract_item_id)

    # Rename product-side 商品属性 to avoid collision with review-side 商品属性
    prod_for_merge = products.rename(columns={"商品属性": "商品属性_产品页"})
    merged = reviews.merge(prod_for_merge, on="_item_id", how="left",
                           suffixes=("", "_prod"))

    # Drop the product-page duplicate attribute column — keep review-scraped one
    if "商品属性_产品页" in merged.columns:
        merged = merged.drop(columns=["商品属性_产品页"])

    # Drop 商品链接_评论 now that the join is done — 商品链接 from product master is kept
    merged.drop(columns=["商品链接_评论", "_item_id"], errors="ignore", inplace=True)
    products.drop(columns=["_item_id"], errors="ignore", inplace=True)

    unmatched = merged["商品名称"].isna().sum()
    if unmatched:
        print(f"  ⚠  {unmatched} reviews could not be matched to a product.")
    else:
        print(f"  ✓  All {len(merged)} reviews matched to a product.")

    return merged


# ── 5. COLUMN ORDER ───────────────────────────────────────────────────────────

def reorder_columns(df: pd.DataFrame) -> pd.DataFrame:
    ordered   = [c for c in PREFERRED_ORDER if c in df.columns]
    remaining = [c for c in df.columns if c not in ordered]
    return df[ordered + remaining]


# ── 6. PROCESS ONE CATEGORY ───────────────────────────────────────────────────

def process_category(key: str) -> None:
    if key not in CATEGORY_MAP:
        print(f"  ✗  Unknown category key '{key}'. Run --list to see options.")
        return

    category_cn, review_prefix = CATEGORY_MAP[key]
    output_file = f"{key}_reviews_clean.xlsx"

    # ── Skip if output already exists ──────────────────────────────────────
    if os.path.exists(output_file):
        print(f"  ↷  {output_file} already exists — skipping.")
        return

    print(f"\n{'═'*60}")
    print(f"  Category : {category_cn}  [{key}]")
    print(f"{'═'*60}")

    # ── Find review files ──────────────────────────────────────────────────
    try:
        review_files = find_review_files(review_prefix)
    except FileNotFoundError as e:
        print(f"  ✗  {e}")
        return
    print(f"  Review files : {review_files}")

    # ── Pipeline ───────────────────────────────────────────────────────────
    print("  Loading product info …")
    products = load_product_info(category_cn)
    print(f"    {len(products)} products loaded.")

    print("  Loading review files …")
    reviews_raw = load_reviews(review_files)
    print(f"    {len(reviews_raw)} raw review rows loaded.")

    print("  Cleaning reviews …")
    reviews_clean = clean_reviews(reviews_raw)
    print(f"    {len(reviews_clean)} reviews after cleaning.")

    print("  Merging with product info …")
    final = merge(reviews_clean, products)
    final = reorder_columns(final)

    print(f"  Saving → {output_file}")
    final.to_excel(output_file, index=False)

    # ── Summary ────────────────────────────────────────────────────────────
    followup_rows = final["是否追评"].sum() if "是否追评" in final.columns else 0
    print(f"\n  ── Summary ───────────────────────────────────────────────")
    print(f"     Total rows (incl. 追评 rows) : {len(final)}")
    if "商品属性" in final.columns:
        print(f"     Unique SKU variants         : {final['商品属性'].nunique()}")
    if "商品名称" in final.columns:
        print(f"     Unique products             : {final['商品名称'].nunique()}")
    if "星级评分" in final.columns:
        dist = final["星级评分"].value_counts().sort_index()
        print(f"     Star rating dist.           :\n{dist.to_string()}")
    print(f"     追评 rows (是否追评=True)     : {followup_rows}")
    if "评论时间" in final.columns:
        print(f"     Date range                  : {final['评论时间'].min()} → "
              f"{final['评论时间'].max()}")
    print(f"  Done ✓  →  {output_file}")


# ── 7. CLI ────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Clean JD review files for smart-home product categories."
    )
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument(
        "--category", "-c",
        metavar="KEY",
        help="Process one category (e.g. fcr, swm, ss, stv, sl, ssc).",
    )
    group.add_argument(
        "--all", "-a",
        action="store_true",
        help="Process all categories that have review files present.",
    )
    group.add_argument(
        "--list", "-l",
        action="store_true",
        help="List supported category keys and exit.",
    )
    args = parser.parse_args()

    if args.list:
        print("\nSupported category keys:")
        print(f"  {'Key':<6}  {'Chinese name':<16}  Output file")
        print(f"  {'─'*6}  {'─'*16}  {'─'*30}")
        for k, (cn, _) in CATEGORY_MAP.items():
            print(f"  {k:<6}  {cn:<16}  {k}_reviews_clean.xlsx")
        print()
        sys.exit(0)

    if not os.path.exists(PRODUCT_FILE):
        print(f"✗  Product file not found: {PRODUCT_FILE}")
        sys.exit(1)

    if args.all:
        for key in CATEGORY_MAP:
            process_category(key)
        print("\nAll done.")
    else:
        process_category(args.category)


if __name__ == "__main__":
    main()
