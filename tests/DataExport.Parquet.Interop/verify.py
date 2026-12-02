import datetime as dt
from decimal import Decimal
from pathlib import Path
import sys
import pyarrow as pa
import pyarrow.parquet as pq

root = Path(sys.argv[1])
expected_names = ["Id", "Large", "Measure", "Active", "Name", "Amount", "Day", "Instant"]
for file, codec in [("Uncompressed", "UNCOMPRESSED"), ("Snappy", "SNAPPY"), ("Gzip", "GZIP")]:
    pf = pq.ParquetFile(root / (file + ".parquet"))
    assert pf.num_row_groups == 2
    schema = pf.schema_arrow
    assert schema.names == expected_names
    assert schema.field("Id").type == pa.int32() and not schema.field("Id").nullable
    assert schema.field("Large").type == pa.int64()
    assert schema.field("Measure").type == pa.float64()
    assert schema.field("Active").type == pa.bool_()
    assert schema.field("Name").type == pa.string()
    assert schema.field("Amount").type == pa.decimal128(12, 2)
    assert schema.field("Day").type == pa.date32()
    timestamp = schema.field("Instant").type
    assert pa.types.is_timestamp(timestamp) and timestamp.unit == "ms"
    for group in range(pf.num_row_groups):
        metadata = pf.metadata.row_group(group)
        for column in range(metadata.num_columns):
            assert metadata.column(column).compression == codec
    rows = pf.read().to_pylist()
    assert len(rows) == 3
    for i, row in enumerate(rows):
        day = dt.date(2026, 12, 1) + dt.timedelta(days=i)
        assert row["Id"] == i + 1
        assert row["Large"] == 5_000_000_000 + i
        assert row["Measure"] == i + 0.25
        assert row["Active"] == (i % 2 == 0)
        assert row["Name"] == (None if i == 1 else "café")
        assert row["Amount"] == (None if i == 1 else Decimal("123.45") + i)
        assert row["Day"] == day
        instant = row["Instant"]
        if instant.tzinfo is not None:
            instant = instant.astimezone(dt.timezone.utc).replace(tzinfo=None)
        assert instant == dt.datetime.combine(day, dt.time()) + dt.timedelta(milliseconds=123)
    print(f"{file}: independent Arrow schema, codec and value checks passed")
empty = pq.ParquetFile(root / "empty.parquet")
assert empty.schema_arrow.names == expected_names
assert empty.read().num_rows == 0
print("Empty schema verified")
