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
# latex2mathml loses the upright style of a single-letter \mathrm{d}. A doubled brace
# makes it keep mathvariant="normal", the same as \mathrm{dx}.
_SINGLE_MATHRM = re.compile(r"\\mathrm\{\s*([A-Za-z])\s*\}")

# \big \Big \bigg \Bigg with an optional l, r or m. latex2mathml turns them into
# a stretchy size hint that has no OMML counterpart, or drops them. \bigcup and
# friends do not match: a letter after the command name means a different command.
_BIG_DELIMITER = re.compile(r"\\(?:big|Big|bigg|Bigg)[lrm]?(?![A-Za-z])")
# Han ideographs, CJK punctuation, full-width forms.
_CJK = re.compile("[\u3000-\u303f\u3400-\u4dbf\u4e00-\u9fff\uff00-\uffef\U00020000-\U0002a6df]")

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


def _check_braces_and_dollars(latex: str) -> None:
    """Refuse unpaired { } and any unescaped $. `\\{`, `\\}` and `\\$` are literals."""
    depth = 0
    i = 0
    while i < len(latex):
        char = latex[i]
        if char == "\\":
            i += 2
            continue
        if char == "$":
            raise UnsupportedMath("$", latex, "strip the $ delimiters before converting")
        if char == "{":
            depth += 1
        elif char == "}":
            depth -= 1
            if depth < 0:
                raise UnsupportedMath("}", latex, "unpaired closing brace")
        i += 1
    if depth:
        raise UnsupportedMath("{", latex, "unpaired opening brace")


def _check_text_groups(latex: str) -> None:
    """Refuse \\mathrm inside \\text{...}: latex2mathml turns it into garbage."""
    for found in re.finditer(r"\\text\{", latex):
        depth = 1
        i = found.end()
        while i < len(latex) and depth:
            if latex[i] == "\\":
                if latex.startswith("\\mathrm", i):
                    raise UnsupportedMath("\\mathrm", latex, "\\mathrm inside \\text")
                i += 2
                continue
            depth += {"{": 1, "}": -1}.get(latex[i], 0)
            i += 1


def _preprocess(latex: str) -> str:
    """Reject or rewrite LaTeX that latex2mathml would mishandle."""
    _check_braces_and_dollars(latex)
    _check_text_groups(latex)
    big = _BIG_DELIMITER.search(latex)
    if big:
        raise UnsupportedMath(big.group(0), latex, "sized delimiters are not supported")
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
    return _SINGLE_MATHRM.sub(r"\\mathrm{{\1}}", latex)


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
        self._rules = [
            self._rule_matrix_fence,
            self._rule_scripted_group,
            self._rule_nary,
            self._rule_function,
            self._rule_merge_runs,
        ]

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
        if _CJK.search(text):
            return [run(text, nor=True)]  # Chinese outside \\text: upright body font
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

    # -- big operators, function names, accents ----------------------------

    _SCRIPTS = ("msub", "msup", "msubsup", "munder", "mover", "munderover")
    # \sum \prod \coprod \int \iint \iiint \oint \oiint \oiiint \bigcup \bigcap \bigvee \bigwedge
    _NARY = {
        "∑", "∏", "∐", "∫", "∬", "∭",
        "∮", "∯", "∰", "⋃", "⋂", "⋁", "⋀",
    }
    _INTEGRALS = {"∫", "∬", "∭", "∮", "∯", "∰"}
    _OPENERS = {"(", "[", "{", "⟨"}
    _CLOSERS = {")", "]", "}", "⟩"}
    _BARS = {"|", "\u2016"}  # |x| and ‖x‖ open and close with the same character
    # Where the operand of a big operator ends (outside brackets). A character is
    # a break when it is one of:
    #   * ASCII + - = < > ~ , ;  (latex2mathml writes \\sim as ~)
    #   * the binary operators U+2212 U+00B1 U+2213 and the set operators U+222A U+2229 U+2293 U+2294
    #   * an arrow (Unicode blocks Arrows, Supplemental Arrows-A and -B)
    #   * a relation: a math symbol (category Sm) in Mathematical Operators,
    #     Miscellaneous Mathematical Symbols-A or Supplemental Mathematical Operators
    #     (from U+2A66, where the relations start), except the characters in
    #     _NOT_BREAKS.
    # Everything else stays in the operand: products (· × ÷ ∘ ∗ ⊕ ⊗), logic
    # (∧ ∨), dots (⋯ …), atoms (∞ ∅), prefix operators (∇ ∂) and big operators.
    _BREAK_CHARS = {"+", "-", "=", "<", ">", "~", ",", ";", "\u2212", "\u00b1", "\u2213", "\u222a", "\u2229",
        "\u2293", "\u2294"}  # ⊓ ⊔ behave like ∩ ∪
    _BREAK_RANGES = (
        (0x2190, 0x21FF), (0x27F0, 0x27FF), (0x2900, 0x297F),  # arrows
        (0x2200, 0x22FF), (0x27C0, 0x27EF), (0x2A66, 0x2AFF),  # relations (Sm only)
    )
    _ARROW_RANGES = _BREAK_RANGES[:3]
    _NOT_BREAKS = {
        # quantifiers and prefix operators
        "\u2200", "\u2201", "\u2202", "\u2203", "\u2204", "\u2207",
        # big operators and integrals
        "\u220f", "\u2210", "\u2211", *map(chr, range(0x222B, 0x2234)),
        *map(chr, range(0x22C0, 0x22C4)),
        # products and other binary operators that are not + - ∪ ∩
        *map(chr, range(0x2214, 0x221D)), "\u2227", "\u2228",
        *map(chr, range(0x2295, 0x22A2)), *map(chr, range(0x22C4, 0x22C8)),
        # atoms, angles and dots
        *map(chr, range(0x221E, 0x2223)), "\u2205", *map(chr, range(0x22EE, 0x22F2)),
    }
    # Symbols after which a + or - is a sign, not a subtraction.
    _OPERAND_SYMBOLS = {"\u221e", "\u2205"}
    _INFIX_EXTRA = {"*", "/", "\u00b7"}

    @staticmethod
    def _symbol(node):
        """The character of an operator-like node, else "". latex2mathml wraps
        some symbols (\\sim, \\pm, \\implies) in <mi> instead of <mo>."""
        if _local(node) in ("mo", "mi") and len(_text(node)) == 1 and not _text(node).isalnum():
            return _text(node)
        return ""

    def _is_break(self, text):
        if text in self._BREAK_CHARS:
            return True
        if len(text) != 1 or text in self._NOT_BREAKS:
            return False
        code = ord(text)
        if any(lo <= code <= hi for lo, hi in self._ARROW_RANGES):
            return True
        return unicodedata.category(text) == "Sm" and any(
            lo <= code <= hi for lo, hi in self._BREAK_RANGES[3:]
        )

    def _is_infix(self, text):
        """Binary operator or relation: a following + or - is a sign."""
        if self._is_break(text) or text in self._INFIX_EXTRA:
            return True
        return (
            len(text) == 1
            and unicodedata.category(text) == "Sm"
            and text not in self._OPERAND_SYMBOLS
            and not 0x22EE <= ord(text) <= 0x22F1  # ⋮ ⋯ ⋰ ⋱ are operands
            and text not in self._BARS
        )
    _FUNCTIONS = {
        "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
        "sinh", "cosh", "tanh", "coth", "exp", "ln", "log", "lg", "det", "dim",
        "ker", "deg", "gcd", "arg", "Pr", "hom",
    }
    # Functions whose subscript sits under the name (m:limLow).
    _LIMIT_FUNCTIONS = {"lim", "limsup", "liminf", "max", "min", "sup", "inf"}
    # Accent characters from latex2mathml, and the combining characters Word uses
    # in `m:chr` (UnicodeMath, Unicode TR25).
    _ACCENTS = {
        "^": "\u0302", "ˇ": "\u030c", "˘": "\u0306", "´": "\u0301",
        "`": "\u0300", "~": "\u0303", "¯": "\u0305", "˙": "\u0307",
        "¨": "\u0308", "→": "\u20d7",
    }
    # latex2mathml uses U+2015 as the bar of both \overline and \underline.
    _BAR = "\u2015"

    def _paren_delta(self, node):
        """+1 for an opening bracket, -1 for a closing one, else 0."""
        if _local(node) in self._SCRIPTS and len(node):
            node = node[0]  # a closing bracket that carries a script: (x)^2
        if _local(node) == "mo" and node.get("fence") != "true":
            if _text(node) in self._OPENERS:
                return 1
            if _text(node) in self._CLOSERS:
                return -1
        return 0

    def _bracket(self, node):
        """Classify a node as ("open"|"close"|"bar", char), or None."""
        if _local(node) in self._SCRIPTS and len(node):
            node = node[0]  # a closing bracket that carries a script: (x)^2
        if _local(node) != "mo" or node.get("fence") == "true":
            return None
        text = _text(node)
        if text in self._OPENERS:
            return "open", text
        if text in self._CLOSERS:
            return "close", text
        if text in self._BARS:
            return "bar", text
        return None

    def _body_end(self, nodes, start):
        """Index after the operand of a big operator.

        Brackets nest. | and ‖ pair up: one that meets an open | closes it, any
        other opens a new one. A + or - is a sign (not a break) at the start of
        the operand, and after an opening bracket, a binary operator or a relation.
        """
        stack: list[str] = []
        sign_allowed = True
        j = start
        while j < len(nodes):
            node = nodes[j]
            bracket = self._bracket(node)
            kind = bracket[0] if bracket else None
            if kind == "bar" and stack and stack[-1] == bracket[1]:
                kind = "close"
            elif kind == "bar":
                kind = "open"
            text = self._symbol(node)
            if not stack:
                if kind == "close":
                    break
                if text and self._is_break(text):
                    if not (text in {"+", "-", "\u2212"} and sign_allowed):
                        break
            if kind == "open":
                stack.append(bracket[1])
            elif kind == "close":
                if stack and stack[-1] in self._BARS and bracket[0] != "bar":
                    self.fail(f"mo({stack[-1]})", "unpaired vertical bar")
                if stack:
                    stack.pop()
            sign_allowed = kind == "open" or (bool(text) and kind is None and self._is_infix(text))
            j += 1
        if any(item in self._BARS for item in stack):
            bar = next(item for item in stack if item in self._BARS)
            self.fail(f"mo({bar})", "unpaired vertical bar")
        return j

    def _nary_parts(self, node):
        """Return (char, script_tag, sub, sup) if node is a big operator, else None."""
        tag = _local(node)
        if tag == "mo" and _text(node) in self._NARY:
            return _text(node), None, None, None
        if tag in self._SCRIPTS and len(node):
            base = node[0]
            if _local(base) == "mo" and _text(base) in self._NARY:
                kids = self.need(node, 3 if tag in ("msubsup", "munderover") else 2)
                if tag in ("msub", "munder"):
                    return _text(base), tag, kids[1], None
                if tag in ("msup", "mover"):
                    return _text(base), tag, None, kids[1]
                return _text(base), tag, kids[1], kids[2]
        return None

    def _rule_nary(self, nodes, i):
        parts = self._nary_parts(nodes[i])
        if parts is None:
            return None
        char, tag, sub, sup = parts
        end = self._body_end(nodes, i + 1)
        stacked = tag in ("munder", "mover", "munderover") or (
            tag is None and char not in self._INTEGRALS
        )
        props = [el("chr", val=char), el("limLoc", val="undOvr" if stacked else "subSup")]
        if sub is None:
            props.append(el("subHide", val=1))
        if sup is None:
            props.append(el("supHide", val=1))
        nary = el(
            "nary",
            el("naryPr", *props),
            self.container("sub", [] if sub is None else [sub]),
            self.container("sup", [] if sup is None else [sup]),
            self.container("e", nodes[i + 1 : end]),
        )
        return [nary], end

    def _func_base(self, node):
        """Return (base_node, name) if node is a function name, possibly with scripts."""
        base = node[0] if _local(node) in self._SCRIPTS and len(node) else node
        text = _text(base)
        if _local(base) == "mi" and text in self._FUNCTIONS:
            return base, text
        if _local(base) == "mo" and len(text) > 1 and text.isalpha():
            return base, text  # \lim \max \min \det \operatorname{...}
        return None

    def _func_name(self, node, base, name):
        """Elements for the function name itself, scripts included."""
        name_run = run(name, "p")
        if node is base:
            return [name_run]
        tag = _local(node)
        if tag in ("munderover", "mover"):  # \max\limits_a^b, \lim\limits^a
            self.fail(f"{tag}({name})", "limits above a function name are not supported")
        kids = self.need(node, 3 if tag == "msubsup" else 2)
        if tag in ("msub", "munder") and name in self._LIMIT_FUNCTIONS:
            return [el("limLow", el("e", name_run), self.container("lim", [kids[1]]))]
        if tag == "msub":
            return [el("sSub", el("e", name_run), self.container("sub", [kids[1]]))]
        if tag == "msup":
            return [el("sSup", el("e", name_run), self.container("sup", [kids[1]]))]
        if tag == "msubsup":
            return [
                el(
                    "sSubSup",
                    el("e", name_run),
                    self.container("sub", [kids[1]]),
                    self.container("sup", [kids[2]]),
                )
            ]
        self.fail(f"{tag}({name})", "limits below this function name are not supported")

    def _func_arg(self, nodes, start):
        """The argument of a function: one atom, or a whole bracketed group."""
        if start >= len(nodes):
            return [], start
        first = nodes[start]
        if _local(first) == "mspace" or self._func_base(first) is not None:
            return [], start
        if _local(first) == "mo":
            if self._paren_delta(first) <= 0:
                return [], start  # an operator follows: the function has no argument
            depth = 0
            for j in range(start, len(nodes)):
                depth += self._paren_delta(nodes[j])
                if depth == 0:
                    return nodes[start : j + 1], j + 1
            return nodes[start:], len(nodes)
        return [first], start + 1

    def _rule_function(self, nodes, i):
        found = self._func_base(nodes[i])
        if found is None:
            return None
        name = self._func_name(nodes[i], *found)
        arg, end = self._func_arg(nodes, i + 1)
        if not arg:
            return name, i + 1  # no argument (e.g. y_{\max}): keep the name as text
        func = el("func", el("fName", *name), self.container("e", arg))
        return [func], end

    def _bar(self, position, base):
        return el("bar", el("barPr", el("pos", val=position)), self.container("e", [base]))

    def _t_mover(self, node):
        base, mark = self.need(node, 2)
        char = _text(mark) if _local(mark) == "mo" else ""
        if char in self._ACCENTS:
            chr_el = el("chr", val=self._ACCENTS[char])
            return [el("acc", el("accPr", chr_el), self.container("e", [base]))]
        if char == self._BAR:
            return [self._bar("top", base)]
        self.fail(f"mover({char})", "only accents and \\overline are supported")

    def _t_munder(self, node):
        base, mark = self.need(node, 2)
        if _local(mark) == "mo" and _text(mark) == self._BAR:
            return [self._bar("bot", base)]
        self.fail("munder", "only \\underline is supported")

    # -- delimiters, matrices, equation arrays -----------------------------

    _PAIRS = {"(": ")", "[": "]", "{": "}", "|": "|", "\u2016": "\u2016"}
    _XALIGN = {"left", "center", "right"}

    @staticmethod
    def _is_fence(node, form):
        return _local(node) == "mo" and node.get("fence") == "true" and node.get("form") == form

    def _delimited(self, begin, end, content):
        props = el("dPr", el("begChr", val=begin), el("endChr", val=end))
        return el("d", props, self.container("e", content))

    def _t_mrow(self, node):
        kids = list(node)
        if len(kids) >= 2 and self._is_fence(kids[0], "prefix"):
            if self._is_fence(kids[-1], "postfix"):  # \left( ... \right)
                return [self._delimited(_text(kids[0]), _text(kids[-1]), kids[1:-1])]
            if _local(kids[-1]) == "mtable":  # cases: opening brace only
                return [self._delimited(_text(kids[0]), "", kids[1:])]
        return self.seq(kids)

    def _matching_bar(self, nodes, i):
        """Index of the next bar equal to nodes[i] outside nested brackets, else None."""
        depth = 0
        for j in range(i + 1, len(nodes)):
            delta = self._paren_delta(nodes[j])
            bar = nodes[j]
            if _local(bar) in self._SCRIPTS and len(bar):
                bar = bar[0]
            if depth == 0 and _local(bar) == "mo" and _text(bar) == _text(nodes[i]):
                return j
            depth += delta
            if depth < 0:
                return None
        return None

    def _rule_scripted_group(self, nodes, i):
        """(a+b)^2: latex2mathml puts the script on the closing bracket alone.

        Find the bracket that closes the one at `i`. If it carries a script, build
        the script element around an m:d holding everything in between.
        """
        opener = nodes[i]
        if _local(opener) != "mo":
            return None
        if _text(opener) in self._BARS and opener.get("fence") != "true":
            j = self._matching_bar(nodes, i)
        elif self._paren_delta(opener) > 0:
            j = None
            depth = 0
            for j in range(i, len(nodes)):
                depth += self._paren_delta(nodes[j])
                if depth == 0:
                    break
            else:
                j = None
        else:
            return None
        if j is None:
            return None
        closer = nodes[j]
        tag = _local(closer)
        if tag not in ("msub", "msup", "msubsup"):
            return None
        kids = self.need(closer, 3 if tag == "msubsup" else 2)
        if _text(kids[0]) in self._BARS and _text(kids[0]) != _text(opener):
            return None
        group = self._delimited(_text(opener), _text(kids[0]), nodes[i + 1 : j])
        base = el("e", group)
        if tag == "msub":
            parts = [base, self.container("sub", [kids[1]])]
        elif tag == "msup":
            parts = [base, self.container("sup", [kids[1]])]
        else:
            parts = [base, self.container("sub", [kids[1]]), self.container("sup", [kids[2]])]
        name = {"msub": "sSub", "msup": "sSup", "msubsup": "sSubSup"}[tag]
        return [el(name, *parts)], j + 1

    def _rule_matrix_fence(self, nodes, i):
        """pmatrix, bmatrix, vmatrix: bracket, table, bracket as three siblings."""
        if i + 2 >= len(nodes):
            return None
        opener, table, closer = nodes[i : i + 3]
        if (
            _local(opener) == "mo"
            and _local(table) == "mtable"
            and _local(closer) == "mo"
            and self._PAIRS.get(_text(opener)) == _text(closer)
        ):
            return [self._delimited(_text(opener), _text(closer), [table])], i + 3
        return None

    def _t_mtable(self, node):
        rows = []
        for row in node:
            if _local(row) != "mtr":
                self.fail(f"mtable/{_local(row)}")
            rows.append(list(row))
        width = max((len(row) for row in rows), default=0)
        aligns = [cell.get("columnalign") or "center" for cell in rows[0]] if rows else []
        aligns += ["center"] * (width - len(aligns))
        if aligns and aligns[0] == "right":
            return [self._equation_array(rows, aligns)]
        return [self._matrix(rows, width, aligns)]

    def _equation_array(self, rows, aligns):
        """aligned/split: right-aligned left part, left-aligned part after `&`."""
        if len(aligns) > 2 or (len(aligns) == 2 and aligns[1] != "left"):
            self.fail("mtable[aligned]", "only one alignment point per row is supported")
        entries = []
        for row in rows:
            content = self.seq(list(row[0]))
            if len(row) > 1:
                content += mark_alignment(self.seq(list(row[1])))
            entries.append(el("e", *content))
        return el("eqArr", *entries)

    def _matrix(self, rows, width, aligns):
        for align in aligns:
            if align not in self._XALIGN:
                self.fail(f"mtable[columnalign={align}]")
        columns = [
            el("mc", el("mcPr", el("count", val=1), el("mcJc", val=align))) for align in aligns
        ]
        table_rows = []
        for row in rows:
            cells = [self.container("e", list(cell)) for cell in row]
            cells += [el("e") for _ in range(width - len(cells))]
            table_rows.append(el("mr", *cells))
        return el("m", el("mPr", el("mcs", *columns)), *table_rows)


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
