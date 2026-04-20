from datetime import date


def normalize_reference_date(reference_date=None):
    return reference_date or date.today()


def format_elapsed_time(start_date, reference_date=None):
    if not start_date:
        return "-"

    end_date = normalize_reference_date(reference_date)
    if start_date > end_date:
        return "-"

    total_months = (end_date.year - start_date.year) * 12 + (end_date.month - start_date.month)
    if end_date.day < start_date.day:
        total_months -= 1

    total_months = max(total_months, 0)
    years, months = divmod(total_months, 12)
    return f"{years} Th, {months} Bln"


def coalesce_display(*values):
    for value in values:
        if value not in (None, ""):
            return value
    return "-"
