from thesis_format.check.runner import run_check
from thesis_format.profile import load_profile

PROFILE = load_profile("bigc")


def test_the_built_compliant_draft_has_zero_errors(clean, run_source):
    run = run_source(clean(), ["figures", "tables"])
    report = run_check(run.output, PROFILE)
    assert report.errors == 0, report.markdown()
    assert set(report.undetermined) <= {"缩进"}  # the kept numbered list takes its indent from the numbering level


def test_a_draft_with_a_missing_part_gets_placeholders_and_check_reports_them(clean, run_source):
    report = run_check(run_source(clean("no_abstract")).output, PROFILE)
    # no_abstract drops the Chinese and the English abstract: each comes back as a red text and a red keywords line
    assert report.codes() == ["placeholder.left"] * 4, report.markdown()


def test_partial_mode_leaves_nothing_to_report(clean, run_source):
    run = run_source(clean("no_abstract"), partial=True)
    assert run_check(run.output, PROFILE).errors == 0


def test_the_raw_draft_is_checked_without_a_crash(built_draft):
    report = run_check(built_draft.source, PROFILE)
    codes = set(report.codes())
    assert report.errors > 0
    assert "format.size" in codes or "format.line" in codes
    assert report.markdown().startswith("# 格式检查报告")


def test_the_raw_draft_uses_its_own_confirmed_structure(built_draft):
    report = run_check(built_draft.source, PROFILE, built_draft.structure)
    assert built_draft.structure.name in report.roles_from and "已人工确认" in report.roles_from


def test_a_reference_list_with_a_gap_is_found_in_the_raw_draft(make_draft):
    assert "reference.numbering" in run_check(make_draft("reference_gap"), PROFILE).codes()
