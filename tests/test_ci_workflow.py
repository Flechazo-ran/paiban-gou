import re
from pathlib import Path

import yaml

try:
    import tomllib
except ModuleNotFoundError:  # Python 3.10
    import tomli as tomllib

ROOT = Path(__file__).resolve().parents[1]
WORKFLOW = yaml.safe_load((ROOT / ".github/workflows/ci.yml").read_text(encoding="utf-8"))
PYPROJECT = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))


def steps(job: str) -> list[dict]:
    return WORKFLOW["jobs"][job]["steps"]


def test_the_matrix_covers_every_supported_python():
    matrix = WORKFLOW["jobs"]["test"]["strategy"]["matrix"]["python-version"]
    classifiers = [c.rsplit(" ", 1)[1] for c in PYPROJECT["project"]["classifiers"]
                   if re.fullmatch(r"Programming Language :: Python :: 3\.\d+", c)]
    assert matrix == classifiers == ["3.10", "3.11", "3.12", "3.13"]
    assert PYPROJECT["project"]["requires-python"] == ">=3.10"


def test_jobs_and_their_gates():
    assert set(WORKFLOW["jobs"]) == {"test", "schema", "skill", "render-smoke", "render"}
    assert WORKFLOW["jobs"]["render"]["needs"] == "render-smoke"
    # the assertions were checked against the PDFs of the first runs, so a red render job fails the workflow
    assert "continue-on-error" not in WORKFLOW["jobs"]["render"]
    assert "continue-on-error" not in WORKFLOW["jobs"]["render-smoke"]


def test_every_action_is_pinned_to_a_commit_and_the_dependencies_are_locked():
    text = (ROOT / ".github/workflows/ci.yml").read_text(encoding="utf-8")
    uses = re.findall(r"^\s*(?:- )?uses: (\S+)(.*)$", text, flags=re.M)
    assert len(uses) >= 8
    for action, comment in uses:
        assert re.fullmatch(r"[\w.-]+/[\w.-]+@[0-9a-f]{40}", action), action
        assert re.fullmatch(r" # v\d+\.\d+\.\d+", comment), (action, comment)  # the version the SHA stands for
    syncs = [s["run"] for job in WORKFLOW["jobs"].values() for s in job["steps"] if s.get("run", "").startswith("uv sync")]
    assert syncs and all(run == "uv sync --locked" for run in syncs)
    for name in ("render-smoke", "render"):
        assert WORKFLOW["jobs"][name]["runs-on"] == "ubuntu-24.04"


def test_no_job_is_allowed_to_fail():
    text = (ROOT / ".github/workflows/ci.yml").read_text(encoding="utf-8")
    assert "continue-on-error" not in text
    assert "NOT a release gate" not in text


def test_the_render_marker_is_off_by_default_and_the_render_jobs_switch_it_on():
    options = PYPROJECT["tool"]["pytest"]["ini_options"]
    assert any(m.startswith("render:") for m in options["markers"])
    assert "not render" in options["addopts"]
    smoke = " ".join(s.get("run", "") for s in steps("render-smoke"))
    full = " ".join(s.get("run", "") for s in steps("render"))
    assert "-m render" in smoke and "-k smoke" in smoke
    assert "-m render" in full and "-k smoke" not in full


def test_the_schema_job_downloads_and_verifies_the_schemas():
    text = " ".join(s.get("run", "") for s in steps("schema")) + str(steps("schema"))
    assert "scripts/fetch_xsd.py" in text and "OOXML_XSD_DIR" in text
    assert "fonts-lmodern" in " ".join(s.get("run", "") for s in steps("render"))  # the math font


def test_the_fetch_script_pins_the_download():
    source = (ROOT / "scripts/fetch_xsd.py").read_text(encoding="utf-8")
    assert "ECMA-376-4_5th_edition_december_2016.zip" in source
    assert "bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd" in source


def test_the_font_mapping_names_the_two_school_fonts():
    text = (ROOT / "ci/fonts.conf").read_text(encoding="utf-8")
    for family in ("宋体", "SimSun", "黑体", "SimHei", "Times New Roman", "Cambria Math", "Noto Serif CJK SC",
                   "Noto Sans CJK SC", "Liberation Serif", "Latin Modern Math"):
        assert f"<family>{family}</family>" in text, family
    cambria = text.split("<family>Cambria Math</family>")[1].split("</alias>")[0]
    assert "Latin Modern Math" in cambria and "Liberation" not in cambria  # a text font is no math font


def test_every_job_has_a_timeout():
    for name, job in WORKFLOW["jobs"].items():
        assert isinstance(job.get("timeout-minutes"), int) and 0 < job["timeout-minutes"] <= 60, name


def test_the_skill_job_runs_the_validator_without_installing_anything():
    runs = [s.get("run", "") for s in steps("skill")]
    assert "python3 scripts/validate_skill.py" in runs
    assert not any(run.startswith(("uv ", "pip ")) for run in runs)


RELEASE = yaml.safe_load((ROOT / ".github/workflows/release.yml").read_text(encoding="utf-8"))


def test_a_published_release_gets_the_skill_zip_that_was_checked_to_run():
    assert RELEASE[True]["release"]["types"] == ["published"]  # yaml reads the key "on" as True
    assert RELEASE["permissions"] == {"contents": "read"}
    job = RELEASE["jobs"]["skill-zip"]
    assert job["permissions"] == {"contents": "write"} and 0 < job["timeout-minutes"] <= 60
    runs = [s.get("run", "") for s in job["steps"]]
    build = next(n for n, r in enumerate(runs) if "scripts/build_skill_zip.py" in r)
    check = next(n for n, r in enumerate(runs) if "paiban-gou --version" in r and "--no-dev" in r)
    upload = next(n for n, r in enumerate(runs) if r.startswith("gh release upload") and "paiban-gou.zip" in r)
    assert build < check < upload
    text = (ROOT / ".github/workflows/release.yml").read_text(encoding="utf-8")
    for action, comment in re.findall(r"^\s*(?:- )?uses: (\S+)(.*)$", text, flags=re.M):
        assert re.fullmatch(r"[\w.-]+/[\w.-]+@[0-9a-f]{40}", action) and re.fullmatch(r" # v\d+\.\d+\.\d+", comment)
