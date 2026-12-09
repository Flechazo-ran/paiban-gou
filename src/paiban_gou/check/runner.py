"""Run every rule of the check command on one file."""
from __future__ import annotations

from pathlib import Path
from typing import Callable, Optional

from paiban_gou.check.context import build_context
from paiban_gou.check.report import Report
from paiban_gou.check.rules_citations import check_citations
from paiban_gou.check.rules_format import check_format
from paiban_gou.check.rules_misc import (add_manual_items, check_declaration, check_environment, check_placeholders,
                                            installed_fonts)
from paiban_gou.check.rules_numbering import check_numbering
from paiban_gou.check.rules_page import check_page
from paiban_gou.check.rules_tables import check_tables
from paiban_gou.profile import Profile

RULES = (check_format, check_tables, check_page, check_citations, check_numbering, check_placeholders, check_declaration)


def run_check(path: Path, profile: Profile, structure_path: Optional[Path] = None,
              fonts_probe: Optional[Callable[[], Optional[str]]] = None) -> Report:
    """Check any .docx against ``profile``; ``structure_path`` is a confirmed structure.json of this very file."""
    report = Report(source=path.name, school=f"{profile.name}（{profile.school}）")
    ctx = build_context(path, profile, structure_path, report)
    for rule in RULES:
        rule(ctx)
    check_environment(ctx, fonts_probe or installed_fonts)
    add_manual_items(ctx)
    return report
