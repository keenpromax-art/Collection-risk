"""
convert_to_parquet.py - turn a big CSV / Excel base-data file into Parquet (5-10x smaller to upload, faster to read).

Usage:   python convert_to_parquet.py  base_data.csv  [base_data.parquet]

CSV is converted in chunks, so a 1,000,000-row file needs very little memory. Every column is stored as text exactly as in
your file; the app does the parsing, so nothing is changed or lost.
"""
import sys
from pathlib import Path

import pandas as pd
import pyarrow as pa
import pyarrow.parquet as pq


def main(src, dst=None):
    src = Path(src); dst = Path(dst) if dst else src.with_suffix(".parquet")
    rows = 0
    if src.suffix.lower() in (".csv", ".txt"):
        writer = None
        for chunk in pd.read_csv(src, dtype=str, keep_default_na=False, chunksize=200_000):
            table = pa.Table.from_pandas(chunk, preserve_index=False)
            writer = writer or pq.ParquetWriter(dst, table.schema, compression="zstd")
            writer.write_table(table); rows += len(chunk); print(f"  {rows:,} rows ...", flush=True)
        writer.close()
    else:                                          # Excel (read in one go)
        df = pd.read_excel(src, dtype=str).fillna("")
        rows = len(df); df.to_parquet(dst, index=False, compression="zstd")
    print(f"Done: {rows:,} rows -> {dst}  ({src.stat().st_size / 1e6:,.1f} MB -> {dst.stat().st_size / 1e6:,.1f} MB)")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    main(*sys.argv[1:3])
