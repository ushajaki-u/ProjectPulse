"""Timeline bucket calculations shared by output renderers."""
from datetime import date, timedelta


def timeline_buckets(
    start: date, end: date, division: str
) -> list[tuple[date, date, str]]:
    """Return inclusive timeline buckets and their display labels."""
    buckets = []

    if division == "daily":
        current = start
        while current <= end:
            buckets.append((current, current, current.strftime("%b %d")))
            current += timedelta(days=1)

    elif division == "weekly":
        current = start
        while current <= end:
            bucket_end = min(current + timedelta(days=6), end)
            label = f"{current.strftime('%b %d')}–{bucket_end.strftime('%b %d')}"
            buckets.append((current, bucket_end, label))
            current = bucket_end + timedelta(days=1)

    elif division == "monthly":
        current = start
        while current <= end:
            next_month = date(
                current.year + (current.month // 12),
                (current.month % 12) + 1,
                1,
            )
            bucket_end = min(next_month - timedelta(days=1), end)
            buckets.append((current, bucket_end, current.strftime("%b %Y")))
            current = bucket_end + timedelta(days=1)

    else:  # quarterly; division is validated before this helper is called.
        current = start
        while current <= end:
            quarter_index = (current.month - 1) // 3
            quarter_end = date(
                current.year + (quarter_index == 3),
                ((quarter_index * 3 + 3) % 12) + 1,
                1,
            ) - timedelta(days=1)
            bucket_end = min(quarter_end, end)
            buckets.append(
                (current, bucket_end, f"Q{quarter_index + 1} {current.year}")
            )
            current = bucket_end + timedelta(days=1)

    return buckets
