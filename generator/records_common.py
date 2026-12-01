"""Helpers shared by the per-document record builders."""
from datetime import date, timedelta

from reference import gbp


def month_window(as_of, months_back):
    """Return (start, end) dates of a whole month, months_back months before as_of."""
    end = as_of.replace(day=1) - timedelta(days=1)
    for _ in range(months_back - 1):
        end = end.replace(day=1) - timedelta(days=1)
    return end.replace(day=1), end


def share_table(labels, counts):
    """Rows of label, count and share (%), with a total row whose shares sum to 100.0."""
    total = sum(counts)
    shares = [round(count * 100 / total, 1) for count in counts]
    shares[-1] = round(100 - sum(shares[:-1]), 1)
    rows = [[label, f"{count:,}", f"{share:.1f}"] for label, count, share in zip(labels, counts, shares)]
    rows.append(["Total", f"{total:,}", "100.0"])
    return rows


def money_table(labels, amounts):
    """Rows of label and amount in pounds, with a total row."""
    rows = [[label, gbp(amount)] for label, amount in zip(labels, amounts)]
    rows.append(["Total", gbp(round(sum(amounts), 2))])
    return rows


def weights_table(labels, weights):
    """Rows of objective and weighting (%), with a total row that sums to 100%."""
    rows = [[label, f"{weight}%"] for label, weight in zip(labels, weights)]
    rows.append(["Total", f"{sum(weights)}%"])
    return rows


def pick_distinct(rng, options, count):
    return rng.sample(options, count)


def iso(day):
    return day.isoformat()


def as_date(text):
    return date.fromisoformat(text)
