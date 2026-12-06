"""Convert LaTeX math into OMML (the formula format used by Word and WPS).

Two steps: `latex2mathml` turns LaTeX into MathML, then the mapping in this
module turns MathML into an `m:oMath` element. Microsoft's MML2OMML.XSL is not
used. Anything the mapping cannot translate faithfully raises `UnsupportedMath`,
so that the caller can keep the LaTeX source instead of emitting a formula
whose meaning changed.
"""

from __future__ import annotations

import re
import unicodedata

import latex2mathml.converter
from lxml import etree

from thesis_format.math.omml import el, mark_alignment, omath, run


class UnsupportedMath(Exception):
    """A formula uses a construct the converter cannot map safely."""

    def __init__(self, node: str, latex: str, detail: str = "") -> None:
        self.node = node
        self.latex = latex
        self.detail = detail
        message = f"unsupported math node {node!r} in {latex!r}"
        if detail:
            message += f" ({detail})"
        super().__init__(message)


# Environments the mapping knows. latex2mathml silently drops the name of an
# unknown environment and keeps its body, which would change the meaning.
_ENVIRONMENTS = {
    "matrix", "pmatrix", "bmatrix", "Bmatrix", "vmatrix", "Vmatrix",
    "cases", "aligned", "split", "array",
}
_ENV_RE = re.compile(r"\\begin\{([A-Za-z*]+)\}")
# \begin{aligned}[t]: latex2mathml cannot parse the optional alignment argument.
_ENV_OPTION = re.compile(r"\\begin\{(aligned|array)\}\[")
# latex2mathml turns these into plain text or garbage without any error.
_UNSUPPORTED_SOURCE = re.compile(r"\\tag\b|\\operatorname\*")
# latex2mathml loses the upright style of a single-letter \mathrm{d}.
_SINGLE_MATHRM = re.compile(r"\\mathrm\{\s*([A-Za-z])\s*\}")

# <mi mathvariant=...> to m:sty. Anything else (script, fraktur, ...) is refused.
_VARIANT_STY = {"normal": "p", "bold": "b", "italic": "i", "bold-italic": "bi"}

# <mspace width=...> to a Unicode space character.
_SPACES = {
    "0.167em": "\u2009",
    "0.222em": "\u2005",
    "0.278em": "\u2004",
    "0.333em": "\u2004",
    "1em": "\u2003",
    "2em": "\u2003\u2003",
}


def _preprocess(latex: str) -> str:
    """Reject or rewrite LaTeX that latex2mathml would mishandle."""
    match = _UNSUPPORTED_SOURCE.search(latex)
    if match:
        raise UnsupportedMath(match.group(0), latex, "not supported")
    option = _ENV_OPTION.search(latex)
    if option:
        raise UnsupportedMath(
            f"\\begin{{{option.group(1)}}}[", latex, "optional alignment argument"
        )
    for name in _ENV_RE.findall(latex):
        if name not in _ENVIRONMENTS:
            raise UnsupportedMath(f"\\begin{{{name}}}", latex, "unknown environment")
    # `aligned` comes out of latex2mathml as a flat row with a bare `&`, which is
    # not even valid XML. `split` produces a proper table with the same layout.
    latex = latex.replace(r"\begin{aligned}", r"\begin{split}")
    latex = latex.replace(r"\end{aligned}", r"\end{split}")
    return _SINGLE_MATHRM.sub(r"\\text{\1}", latex)


def _local(node: etree._Element) -> str:
    return etree.QName(node).localname


def _text(node: etree._Element) -> str:
    return node.text or ""


def _mi_style(text: str, variant: str | None) -> tuple[str, str | None]:
    """Return the text and `m:sty` value for an `<mi>`; None means default italic."""
    sty = _VARIANT_STY.get(variant) if variant else None
    if len(text) == 1:
        # \mathbf{x} arrives as a Unicode bold letter. Use the plain letter plus sty.
        name = unicodedata.name(text, "")
        if name.startswith("MATHEMATICAL BOLD ITALIC "):
            return unicodedata.normalize("NFKC", text), "bi"
        if name.startswith("MATHEMATICAL BOLD "):
            return unicodedata.normalize("NFKC", text), "b"
        if name.startswith("MATHEMATICAL ITALIC "):
            return unicodedata.normalize("NFKC", text), "i"
    if sty is None and (len(text) > 1 or not text.isalpha()):
        sty = "p"
    return text, sty


class _Converter:
    """Walks a MathML tree and builds OMML elements."""

    def __init__(self, latex: str) -> None:
        self.latex = latex
        # Rules look at a position in a sibling list and may consume several
        # siblings at once. Each returns (elements, next_index) or None.
        self._rules = [self._rule_merge_runs]

    def fail(self, node: str, detail: str = "") -> None:
        raise UnsupportedMath(node, self.latex, detail)

    # -- sibling sequences ------------------------------------------------

    def seq(self, nodes: list[etree._Element]) -> list[etree._Element]:
        out: list[etree._Element] = []
        i = 0
        while i < len(nodes):
            for rule in self._rules:
                result = rule(nodes, i)
                if result is not None:
                    elements, i = result
                    out.extend(elements)
                    break
            else:
                out.extend(self.node(nodes[i]))
                i += 1
        return out

    def node(self, node: etree._Element) -> list[etree._Element]:
        tag = _local(node)
        handler = getattr(self, f"_t_{tag}", None)
        if handler is None:
            self.fail(tag)
        return handler(node)

    def container(self, tag: str, nodes: list[etree._Element]) -> etree._Element:
        return el(tag, *self.seq(nodes))

    def need(self, node: etree._Element, count: int) -> list[etree._Element]:
        kids = list(node)
        if len(kids) != count:
            self.fail(f"{_local(node)}[{len(kids)} children]", f"expected {count}")
        return kids

    def _rule_merge_runs(self, nodes, i):
        """Merge neighbouring `<mi>` that share a mathvariant (\\mathrm{max})."""
        first = nodes[i]
        variant = first.get("mathvariant")
        if _local(first) != "mi" or variant is None:
            return None
        j = i
        while (
            j < len(nodes)
            and _local(nodes[j]) == "mi"
            and nodes[j].get("mathvariant") == variant
        ):
            j += 1
        if j == i + 1:
            return None
        if variant not in _VARIANT_STY:
            self.fail(f"mi[mathvariant={variant}]")
        text, sty = _mi_style("".join(_text(n) for n in nodes[i:j]), variant)
        return [run(text, sty)], j

    # -- leaves -----------------------------------------------------------

    def _t_mi(self, node):
        text = _text(node)
        if text.startswith("\\"):
            self.fail(f"mi({text})", "unknown LaTeX command")
        if not text:
            return []
        variant = node.get("mathvariant")
        if variant is not None and variant not in _VARIANT_STY:
            self.fail(f"mi[mathvariant={variant}]")
        text, sty = _mi_style(text, variant)
        return [run(text, sty)]

    def _t_mn(self, node):
        return [run(_text(node))] if _text(node) else []

    def _t_mo(self, node):
        text = _text(node)
        if text.startswith("\\"):
            self.fail(f"mo({text})", "unknown LaTeX command")
        if not text:
            return []
        return [run(text, "p" if text.isalpha() else None)]

    def _t_mtext(self, node):
        return [run(_text(node), nor=True)] if _text(node) else []

    def _t_mspace(self, node):
        width = node.get("width", "")
        if node.get("linebreak"):
            self.fail("mspace[linebreak]", "line breaks need an aligned environment")
        if width.startswith("negative"):
            return []
        if width in _SPACES:
            return [run(_SPACES[width], nor=True)]
        self.fail(f"mspace[width={width}]")

    # -- grouping ---------------------------------------------------------

    def _t_mrow(self, node):
        return self.seq(list(node))

    def _t_mstyle(self, node):
        if set(node.attrib) - {"displaystyle", "scriptlevel"} or node.get(
            "scriptlevel", "0"
        ) != "0":
            self.fail("mstyle", "only displaystyle is supported")
        return self.seq(list(node))

    # -- fractions, roots, scripts ---------------------------------------

    def _t_mfrac(self, node):
        if node.get("linethickness") == "0":
            self.fail("mfrac[linethickness=0]", "binomial coefficients are not supported")
        num, den = self.need(node, 2)
        return [el("f", self.container("num", [num]), self.container("den", [den]))]

    def _t_msqrt(self, node):
        return [
            el(
                "rad",
                el("radPr", el("degHide", val=1)),
                el("deg"),
                self.container("e", list(node)),
            )
        ]

    def _t_mroot(self, node):
        base, degree = self.need(node, 2)
        return [
            el("rad", el("radPr"), self.container("deg", [degree]), self.container("e", [base]))
        ]

    def _t_msub(self, node):
        base, sub = self.need(node, 2)
        return [el("sSub", self.container("e", [base]), self.container("sub", [sub]))]

    def _t_msup(self, node):
        base, sup = self.need(node, 2)
        return [el("sSup", self.container("e", [base]), self.container("sup", [sup]))]

    def _t_msubsup(self, node):
        base, sub, sup = self.need(node, 3)
        return [
            el(
                "sSubSup",
                self.container("e", [base]),
                self.container("sub", [sub]),
                self.container("sup", [sup]),
            )
        ]


def latex_to_omml(latex: str, display: bool = True) -> etree._Element:
    """Convert one LaTeX formula (no `$` delimiters) into an `m:oMath` element.

    display=True converts in display style: limits of sums and products go above
    and below the symbol. display=False converts in inline style, where they go
    to the side.

    Raises UnsupportedMath when the formula cannot be converted faithfully.
    """
    prepared = _preprocess(latex)
    try:
        mathml = latex2mathml.converter.convert(
            prepared, display="block" if display else "inline"
        )
    except Exception as exc:  # latex2mathml raises many unrelated exception types
        raise UnsupportedMath("latex2mathml", latex, f"{type(exc).__name__}: {exc}") from exc
    try:
        root = etree.fromstring(mathml.encode("utf-8"))
    except etree.XMLSyntaxError as exc:
        raise UnsupportedMath("mathml", latex, "latex2mathml produced invalid XML") from exc
    return omath(_Converter(latex).seq(list(root)))
