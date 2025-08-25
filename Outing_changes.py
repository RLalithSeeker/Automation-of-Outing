import os
import re
from datetime import datetime, timedelta
from docx import Document

# Verbose logging toggle for diagnostics only
VERBOSE = False

def log(message: str) -> None:
    if VERBOSE:
        print(message)


def format_human_date(dt: datetime) -> str:
    """Return a human-readable date like 'August 29, 2025' without leading zero on day.
    Uses dt.day to avoid platform-specific %-d/%#d differences.
    """
    return f"{dt.strftime('%B')} {dt.day}, {dt.year}"


def _set_paragraph_text(paragraph, new_text: str) -> None:
    # Ensure at least one run exists
    if not paragraph.runs:
        paragraph.add_run(new_text)
        return
    paragraph.runs[0].text = new_text
    for run in paragraph.runs[1:]:
        run.text = ""


def replace_in_paragraph(paragraph, old_text: str, new_text: str) -> None:
    """Exact-string replacement in a paragraph even if target spans multiple runs."""
    if not old_text:
        return
    full_text = paragraph.text
    if old_text not in full_text:
        return
    replaced_text = full_text.replace(old_text, new_text)
    _set_paragraph_text(paragraph, replaced_text)


def replace_in_paragraph_by_patterns(paragraph, dmy_values: list[str], dmy4_value_box: list[str]) -> None:
    """Replace date patterns in a paragraph.

    - Replaces sequential occurrences of DD/MM/YY with values popped from dmy_values.
    - Replaces the first occurrence of DD-MM-YYYY with dmy4_value_box[0] if present,
      and then sets dmy4_value_box[0] to None to consume it.
    """
    if not dmy_values and not dmy4_value_box[0]:
        return

    original = paragraph.text
    changed = original

    # Replace DD/MM/YY occurrences sequentially
    def _dmy_repl(match):
        if dmy_values:
            return dmy_values.pop(0)
        return match.group(0)

    changed = re.sub(r"\b\d{2}/\d{2}/\d{2}\b", _dmy_repl, changed)

    # Replace one DD-MM-YYYY (signature) if available
    if dmy4_value_box[0]:
        replaced_once = False

        def _dmy4_repl(match):
            nonlocal replaced_once
            if not replaced_once and dmy4_value_box[0]:
                replaced_once = True
                return dmy4_value_box[0]
            return match.group(0)

        new_changed = re.sub(r"\b\d{2}-\d{2}-\d{4}\b", _dmy4_repl, changed, count=0)
        if replaced_once:
            dmy4_value_box[0] = None
        changed = new_changed

    if changed != original:
        _set_paragraph_text(paragraph, changed)


def replace_in_table(table, old_text: str, new_text: str) -> None:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_in_paragraph(paragraph, old_text, new_text)
            for nested in cell.tables:
                replace_in_table(nested, old_text, new_text)


def replace_in_table_by_patterns(table, dmy_values: list[str], dmy4_value_box: list[str]) -> None:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_in_paragraph_by_patterns(paragraph, dmy_values, dmy4_value_box)
            for nested in cell.tables:
                replace_in_table_by_patterns(nested, dmy_values, dmy4_value_box)


def replace_in_header_footer(hf, old_text: str, new_text: str) -> None:
    if hf is None:
        return
    for paragraph in hf.paragraphs:
        replace_in_paragraph(paragraph, old_text, new_text)
    for table in hf.tables:
        replace_in_table(table, old_text, new_text)


def replace_in_header_footer_by_patterns(hf, dmy_values: list[str], dmy4_value_box: list[str]) -> None:
    if hf is None:
        return
    for paragraph in hf.paragraphs:
        replace_in_paragraph_by_patterns(paragraph, dmy_values, dmy4_value_box)
    for table in hf.tables:
        replace_in_table_by_patterns(table, dmy_values, dmy4_value_box)


def search_and_replace(doc_obj: Document, old_text: str, new_text: str) -> None:
    """Search and replace exact text across body, tables, headers, and footers."""
    for paragraph in doc_obj.paragraphs:
        replace_in_paragraph(paragraph, old_text, new_text)
    for table in doc_obj.tables:
        replace_in_table(table, old_text, new_text)
    for section in doc_obj.sections:
        replace_in_header_footer(section.header, old_text, new_text)
        replace_in_header_footer(section.footer, old_text, new_text)


def replace_dates_everywhere(doc_obj: Document, leave_dmy: str, return_dmy: str, signature_dmy4: str) -> None:
    """Replace first two DD/MM/YY dates and first DD-MM-YYYY date across the document."""
    dmy_values = [leave_dmy, return_dmy]
    dmy4_value_box = [signature_dmy4]  # boxed to allow consumption

    for paragraph in doc_obj.paragraphs:
        replace_in_paragraph_by_patterns(paragraph, dmy_values, dmy4_value_box)
    for table in doc_obj.tables:
        replace_in_table_by_patterns(table, dmy_values, dmy4_value_box)
    for section in doc_obj.sections:
        replace_in_header_footer_by_patterns(section.header, dmy_values, dmy4_value_box)
        replace_in_header_footer_by_patterns(section.footer, dmy_values, dmy4_value_box)


def count_occurrences(doc_obj: Document, target_text: str) -> int:
    """Count how many paragraphs/cells/headers/footers contain the target text (approximate)."""
    count = 0

    def _count_pars(pars):
        return sum(1 for p in pars if target_text in p.text)

    count += _count_pars(doc_obj.paragraphs)
    for table in doc_obj.tables:
        for row in table.rows:
            for cell in row.cells:
                count += _count_pars(cell.paragraphs)
                for nested in cell.tables:
                    for nrow in nested.rows:
                        for ncell in nrow.cells:
                            count += _count_pars(ncell.paragraphs)

    for section in doc_obj.sections:
        if section.header:
            count += _count_pars(section.header.paragraphs)
            for table in section.header.tables:
                for row in table.rows:
                    for cell in row.cells:
                        count += _count_pars(cell.paragraphs)
        if section.footer:
            count += _count_pars(section.footer.paragraphs)
            for table in section.footer.tables:
                for row in table.rows:
                    for cell in row.cells:
                        count += _count_pars(cell.paragraphs)

    return count


# =============================================================================
# Python Script for Robust DOCX Date Replacement
# =============================================================================

# The path to the DOCX document file you want to update.
DOCUMENT_FILE = "Letter_of_Consent_format_for_outing[Lalith](3).docx"

# The dates the script will look for to replace if exact strings are used
OLD_LEAVE_DATE = "14/08/25"
OLD_RETURN_DATE = "18/08/25"
OLD_SIGNATURE_DATE = "11-08-2025"


def get_next_leave_dates():
    today = datetime.now().date()
    days_until_friday = (4 - today.weekday() + 7) % 7
    leave_start_date = today + timedelta(days=days_until_friday)
    leave_end_date = leave_start_date + timedelta(days=3)
    return leave_start_date, leave_end_date


def _compute_next_friday_and_monday(from_date: datetime.date) -> tuple[datetime.date, datetime.date]:
    days_until_friday = (4 - from_date.weekday() + 7) % 7
    leave = from_date + timedelta(days=days_until_friday)
    # Monday after leave
    days_until_monday = (0 - leave.weekday()) % 7
    if days_until_monday == 0:
        days_until_monday = 7
    ret = leave + timedelta(days=days_until_monday)
    return leave, ret


def _extract_first_dmy_from_docx(path: str) -> datetime | None:
    """Read a docx and extract the first DD/MM/YY as a datetime.date (year 20YY)."""
    try:
        d = Document(path)
        pattern = re.compile(r"\b(\d{2})/(\d{2})/(\d{2})\b")
        def _scan_pars(pars):
            for p in pars:
                m = pattern.search(p.text)
                if m:
                    dd, mm, yy = map(int, m.groups())
                    return datetime(2000 + yy, mm, dd)
            return None
        # body
        v = _scan_pars(d.paragraphs)
        if v:
            return v
        # tables
        for t in d.tables:
            for row in t.rows:
                for cell in row.cells:
                    v = _scan_pars(cell.paragraphs)
                    if v:
                        return v
        # headers/footers
        for s in d.sections:
            v = _scan_pars(s.header.paragraphs)
            if v:
                return v
            for t in s.header.tables:
                for row in t.rows:
                    for cell in row.cells:
                        v = _scan_pars(cell.paragraphs)
                        if v:
                            return v
            v = _scan_pars(s.footer.paragraphs)
            if v:
                return v
            for t in s.footer.tables:
                for row in t.rows:
                    for cell in row.cells:
                        v = _scan_pars(cell.paragraphs)
                        if v:
                            return v
    except Exception:
        return None
    return None


def _resolve_input_docx_path() -> str:
    # Prefer a stable base template (no trailing (N) and no _updated)
    base_prefix = "Letter_of_Consent_format_for_outing"
    all_docs = [
        name for name in os.listdir('.')
        if name.lower().endswith('.docx') and name.startswith(base_prefix)
    ]
    def is_base_template(name: str) -> bool:
        base, ext = os.path.splitext(name)
        # exclude numbered outputs like '(N)' and any '_updated' suffixes
        if re.search(r"\(\d+\)$", base):
            return False
        if base.lower().endswith("_updated"):
            return False
        return True

    base_candidates = [n for n in all_docs if is_base_template(n)]

    if base_candidates:
        base_candidates.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        chosen = base_candidates[0]
        if DOCUMENT_FILE != chosen:
            print(f"Using base template: '{chosen}'")
        return chosen

    # Fallback: if no base template found, use the newest matching docx
    if all_docs:
        all_docs.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        chosen = all_docs[0]
        print(f"No base template found; using latest matching file: '{chosen}'")
        return chosen

    raise FileNotFoundError(
        f"No suitable DOCX found. Expected any '{base_prefix}*.docx' in this folder."
    )


def _next_parenthesized_output_filename(input_file: str) -> str:
    """Return next available filename like '<base>(N).docx' (N starts at 1).

    Normalizes the base by stripping any trailing '_updated' segments and
    any existing '(N)' numeric suffixes before computing the next number.
    """
    base, ext = os.path.splitext(input_file)

    # Iteratively strip trailing '(N)' and '_updated' tokens
    while True:
        m_num = re.match(r"^(.*)\((\d+)\)$", base)
        if m_num:
            base = m_num.group(1)
            continue
        m_upd = re.match(r"^(.*)_updated$", base, flags=re.IGNORECASE)
        if m_upd:
            base = m_upd.group(1)
            continue
        break

    base_without_num = base

    # Find the maximum existing N for files following '<base>(N).ext'
    pattern = re.compile(re.escape(base_without_num) + r"\((\d+)\)" + re.escape(ext) + r"$", re.IGNORECASE)
    max_n = 0
    for name in os.listdir('.'):
        if not name.lower().endswith(ext.lower()):
            continue
        m2 = pattern.match(name)
        if m2:
            try:
                max_n = max(max_n, int(m2.group(1)))
            except ValueError:
                pass

    return f"{base_without_num}({max_n + 1}){ext}"


def update_docx_document_dates(start_date, end_date):
    try:
        input_file = _resolve_input_docx_path()
        doc = Document(input_file)

        current_date_for_signature = datetime.now().strftime('%d-%m-%Y')
        planned_leave = start_date
        planned_return = end_date

        # If the latest generated numbered output already contains the same upcoming
        # Friday/Monday, advance by one additional week so consecutive runs differ.
        base, ext = os.path.splitext(input_file)
        # Normalize base like in the saver
        while True:
            m_num = re.match(r"^(.*)\((\d+)\)$", base)
            if m_num:
                base = m_num.group(1)
                continue
            m_upd = re.match(r"^(.*)_updated$", base, flags=re.IGNORECASE)
            if m_upd:
                base = m_upd.group(1)
                continue
            break
        pattern = re.compile(re.escape(base) + r"\((\d+)\)" + re.escape(ext) + r"$", re.IGNORECASE)
        numbered = [n for n in os.listdir('.') if pattern.match(n)]
        if numbered:
            latest = max(numbered, key=lambda p: os.path.getmtime(p))
            first_date = _extract_first_dmy_from_docx(latest)
            if first_date and first_date.date() == planned_leave:
                planned_leave = planned_leave + timedelta(days=7)
                planned_return = planned_return + timedelta(days=7)

        new_leave_date_formatted = planned_leave.strftime('%d/%m/%y')
        new_return_date_formatted = planned_return.strftime('%d/%m/%y')

        # Diagnostics: count before for both exact placeholders and generic patterns
        before_exact = {
            OLD_LEAVE_DATE: count_occurrences(doc, OLD_LEAVE_DATE),
            OLD_RETURN_DATE: count_occurrences(doc, OLD_RETURN_DATE),
            OLD_SIGNATURE_DATE: count_occurrences(doc, OLD_SIGNATURE_DATE),
        }

        # Apply pattern-based replacements (robust to any existing dates)
        replace_dates_everywhere(doc, new_leave_date_formatted, new_return_date_formatted, current_date_for_signature)

        # Also try exact-string replacements in case the document uses specific constants elsewhere
        replacements = {
            OLD_LEAVE_DATE: new_leave_date_formatted,
            OLD_RETURN_DATE: new_return_date_formatted,
            OLD_SIGNATURE_DATE: current_date_for_signature,
        }
        for old_text, replacement_text in replacements.items():
            search_and_replace(doc, old_text, replacement_text)

        # Save using parenthesized numbering: <base>(1).docx, <base>(2).docx, …
        output_file = _next_parenthesized_output_filename(input_file)
        doc.save(output_file)

        doc_after = Document(output_file)
        after_counts = {
            new_leave_date_formatted: count_occurrences(doc_after, new_leave_date_formatted),
            new_return_date_formatted: count_occurrences(doc_after, new_return_date_formatted),
            current_date_for_signature: count_occurrences(doc_after, current_date_for_signature),
        }

        print(f"Successfully updated document saved as: '{output_file}'.")
        print(f"Leave date changed to: {new_leave_date_formatted}")
        print(f"Return date changed to: {new_return_date_formatted}")
        print(f"Signature date changed to: {current_date_for_signature}")
        log("Diagnostics:")
        for k, v in before_exact.items():
            log(f"  occurrences of '{k}' before: {v}")
        for k, v in after_counts.items():
            log(f"  occurrences of '{k}' after: {v}")

    except FileNotFoundError as e:
        print(str(e))
    except Exception as e:
        print(f"An unexpected error occurred while updating the DOCX document: {e}")


if __name__ == "__main__":
    leave_start, leave_end = get_next_leave_dates()
    update_docx_document_dates(leave_start, leave_end)
