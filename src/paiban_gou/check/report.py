"""Findings of the check command and their Markdown report."""
from __future__ import annotations

from dataclasses import dataclass, field

ERROR, WARNING, MANUAL = "error", "warning", "manual"
TITLES = {ERROR: "错误", WARNING: "警告", MANUAL: "需人工核对"}
MAX_PLACES = 8  # places named under one grouped finding


@dataclass(frozen=True)
class Finding:
    severity: str
    code: str  # "format.size", "citation.uncited" ...
    message: str  # the same text for the same problem, so that equal problems group
    where: str = ""  # "第 12 块「近年来…」（第1章 引言）"


@dataclass
class Report:
    source: str
    school: str
    roles_from: str = ""
    findings: list[Finding] = field(default_factory=list)
    #: property -> number of places it could not be read for (shown, never counted as an error)
    undetermined: dict[str, int] = field(default_factory=dict)

    def add(self, severity: str, code: str, message: str, where: str = "") -> None:
        self.findings.append(Finding(severity, code, message, where))

    def of(self, severity: str) -> list[Finding]:
        return [f for f in self.findings if f.severity == severity]

    def codes(self, severity: str = ERROR) -> list[str]:
        """The codes of the findings of one level, one entry per finding (a code can repeat)."""
        return [f.code for f in self.of(severity)]

    @property
    def errors(self) -> int:
        return len(self.of(ERROR))

    def mark_undetermined(self, prop: str) -> None:
        self.undetermined[prop] = self.undetermined.get(prop, 0) + 1

    def summary(self) -> str:
        counts = [len(self.of(s)) for s in (ERROR, WARNING, MANUAL)]
        return f"错误 {counts[0]} 条，警告 {counts[1]} 条，需人工核对 {counts[2]} 条"

    def markdown(self) -> str:
        lines = ["# 格式检查报告", "", f"- 文件：{self.source}", f"- 学校：{self.school}"]
        if self.roles_from:
            lines.append(f"- 段落角色来源：{self.roles_from}")
        lines += [f"- 结果：{self.summary()}", ""]
        for severity in (ERROR, WARNING, MANUAL):
            found = self.of(severity)
            lines += [f"## {TITLES[severity]}（{len(found)}）", ""]
            lines += _group_lines(found) or ["（无）"]
            lines.append("")
        if self.undetermined:
            lines += ["## 未判定的属性", "",
                      "下面这些属性程序读不出来（比如表格条件样式、自动编号带来的缩进），没有当作错误：", ""]
            lines += [f"- {prop}：{n} 处" for prop, n in sorted(self.undetermined.items())]
            lines.append("")
        return "\n".join(lines)


def _group_lines(findings: list[Finding]) -> list[str]:
    """One bullet per distinct problem, in order of first appearance, with every place it happens."""
    groups: dict[tuple[str, str], list[str]] = {}
    for f in findings:
        places = groups.setdefault((f.code, f.message), [])
        if f.where:
            places.append(f.where)
    lines = []
    for (_, message), places in groups.items():
        if not places:
            lines.append(f"- {message}")
            continue
        shown = "；".join(places[:MAX_PLACES]) + (" 等" if len(places) > MAX_PLACES else "")
        lines.append(f"- {message}（{len(places)} 处）：{shown}")
    return lines
