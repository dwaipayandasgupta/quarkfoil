"""Convert Office Math Markup (OMML) to LaTeX for KaTeX.

PowerPoint and Word store equations as OMML: a tree of fractions, scripts,
delimiters, n-ary operators and runs of text. Runs hold Unicode, often the
Mathematical Alphanumeric Symbols (italic ``𝐸``, bold ``𝐀``) rather than ASCII
letters with a style. This converter maps the structure to LaTeX and the
characters back to letters and commands. What it does not recognise is kept
literally and reported through ``Conversion.unknown``, so a caller can flag the
equation for review instead of trusting it silently.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from xml.etree.ElementTree import Element

M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"

_GREEK = {
    "ALPHA": "alpha", "BETA": "beta", "GAMMA": "gamma", "DELTA": "delta", "EPSILON": "varepsilon",
    "ZETA": "zeta", "ETA": "eta", "THETA": "theta", "IOTA": "iota", "KAPPA": "kappa",
    "LAMDA": "lambda", "LAMBDA": "lambda", "MU": "mu", "NU": "nu", "XI": "xi", "OMICRON": "o",
    "PI": "pi", "RHO": "rho", "SIGMA": "sigma", "FINAL SIGMA": "varsigma", "TAU": "tau",
    "UPSILON": "upsilon", "PHI": "varphi", "CHI": "chi", "PSI": "psi", "OMEGA": "omega",
    "THETA SYMBOL": "vartheta", "PHI SYMBOL": "phi", "EPSILON SYMBOL": "epsilon",
    "LUNATE EPSILON SYMBOL": "epsilon", "RHO SYMBOL": "varrho", "KAPPA SYMBOL": "varkappa",
    "PI SYMBOL": "varpi", "PARTIAL DIFFERENTIAL": "partial", "NABLA": "nabla",
}
# Capital Greek letters without a LaTeX command of their own look like Latin ones.
_GREEK_CAPITAL_LATIN = {
    "ALPHA": "A", "BETA": "B", "EPSILON": "E", "ZETA": "Z", "ETA": "H", "IOTA": "I", "KAPPA": "K",
    "MU": "M", "NU": "N", "OMICRON": "O", "RHO": "P", "TAU": "T", "CHI": "X",
}
_ALPHABETS = (
    ("BOLD ITALIC", "boldsymbol"), ("BOLD SCRIPT", "mathcal"), ("BOLD FRAKTUR", "mathfrak"),
    ("SANS-SERIF BOLD ITALIC", "mathsf"), ("SANS-SERIF BOLD", "mathsf"), ("SANS-SERIF ITALIC", "mathsf"),
    ("SANS-SERIF", "mathsf"), ("DOUBLE-STRUCK", "mathbb"), ("MONOSPACE", "mathtt"),
    ("FRAKTUR", "mathfrak"), ("SCRIPT", "mathcal"), ("BOLD", "mathbf"), ("ITALIC", ""),
)

SYMBOLS = {
    "ℏ": r"\hbar", "ℎ": "h", "∞": r"\infty", "±": r"\pm", "∓": r"\mp", "×": r"\times", "÷": r"\div",
    "·": r"\cdot", "⋅": r"\cdot", "∙": r"\cdot", "≈": r"\approx", "≃": r"\simeq", "≅": r"\cong",
    "∼": r"\sim", "~": r"\sim", "≠": r"\neq", "≡": r"\equiv", "≤": r"\leq", "≥": r"\geq",
    "≦": r"\leqq", "≧": r"\geqq", "≪": r"\ll", "≫": r"\gg", "∝": r"\propto", "≲": r"\lesssim",
    "≳": r"\gtrsim", "≺": r"\prec", "≻": r"\succ", "→": r"\rightarrow", "←": r"\leftarrow",
    "↔": r"\leftrightarrow", "⇒": r"\Rightarrow", "⇐": r"\Leftarrow", "⇔": r"\Leftrightarrow",
    "⟶": r"\longrightarrow", "⟵": r"\longleftarrow", "⟹": r"\Longrightarrow", "↦": r"\mapsto",
    "↑": r"\uparrow", "↓": r"\downarrow", "⇄": r"\rightleftarrows", "⇌": r"\rightleftharpoons",
    "∂": r"\partial", "∇": r"\nabla", "∑": r"\sum", "∏": r"\prod", "∐": r"\coprod", "∫": r"\int",
    "∬": r"\iint", "∭": r"\iiint", "∮": r"\oint", "√": r"\surd", "⟨": r"\langle", "⟩": r"\rangle",
    "〈": r"\langle", "〉": r"\rangle", "⌊": r"\lfloor", "⌋": r"\rfloor", "⌈": r"\lceil",
    "⌉": r"\rceil", "‖": r"\|", "∥": r"\parallel", "⊥": r"\perp", "⟂": r"\perp", "∈": r"\in",
    "∉": r"\notin", "∋": r"\ni", "⊂": r"\subset", "⊃": r"\supset", "⊆": r"\subseteq",
    "⊇": r"\supseteq", "∪": r"\cup", "∩": r"\cap", "∅": r"\emptyset", "∀": r"\forall",
    "∃": r"\exists", "¬": r"\neg", "∧": r"\wedge", "∨": r"\vee", "⊗": r"\otimes", "⊕": r"\oplus",
    "⊙": r"\odot", "⊖": r"\ominus", "†": r"\dagger", "‡": r"\ddagger", "∗": "*", "⋆": r"\star",
    "′": "'", "″": "''", "‴": "'''", "…": r"\ldots", "⋯": r"\cdots", "⋮": r"\vdots",
    "⋱": r"\ddots", "°": r"^{\circ}", "∘": r"\circ", "ℓ": r"\ell", "ℜ": r"\Re", "ℑ": r"\Im",
    "ℵ": r"\aleph", "−": "-", "∖": r"\setminus", "∣": r"\mid", "∠": r"\angle", "△": r"\triangle",
    "⊤": r"\top", "⊢": r"\vdash", "≔": r"\coloneqq", "∶": ":", "∕": "/", "⨂": r"\bigotimes",
    "⨁": r"\bigoplus", "⋃": r"\bigcup", "⋂": r"\bigcap", "⋁": r"\bigvee", "⋀": r"\bigwedge",
    "ℤ": r"\mathbb{Z}", "ℝ": r"\mathbb{R}", "ℂ": r"\mathbb{C}", "ℕ": r"\mathbb{N}",
    "ℚ": r"\mathbb{Q}", "ℙ": r"\mathbb{P}", "ℋ": r"\mathcal{H}", "ℒ": r"\mathcal{L}",
    "ℰ": r"\mathcal{E}", "ℱ": r"\mathcal{F}", "ℳ": r"\mathcal{M}", "ℬ": r"\mathcal{B}",
    "ℛ": r"\mathcal{R}", "ℐ": r"\mathcal{I}", "ℭ": r"\mathfrak{C}", "ℌ": r"\mathfrak{H}",
    "∆": r"\Delta", "\u2329": r"\langle", "\u232a": r"\rangle", "⇓": r"\Downarrow", "⇑": r"\Uparrow",
    "⟸": r"\Longleftarrow", "⟺": r"\Longleftrightarrow",
    "µ": r"\mu", "Å": r"\text{Å}", "♯": r"\sharp", "♭": r"\flat", "♮": r"\natural",
    "⊲": r"\lhd", "⊳": r"\rhd", "⊴": r"\unlhd", "⊵": r"\unrhd", "≝": r"\stackrel{\text{def}}{=}",
    "≜": r"\triangleq", "∡": r"\measuredangle", "⊚": r"\circledcirc", "⨯": r"\times",
    "{": r"\{", "}": r"\}", "#": r"\#", "%": r"\%", "$": r"\$", "_": r"\_", "\\": r"\backslash",
    "&": r"\&", "^": r"\hat{}",
    "\u2061": "", "\u2062": "", "\u2063": "", "\u2064": "", "\u200b": "", "\ufeff": "",
    "\u00a0": " ", "\u2009": r"\,", "\u2005": r"\:", "\u2004": r"\;", "\u2002": r"\enspace",
    "\u2003": r"\quad", "\u205f": r"\:", "\u200a": r"\,", "\u202f": r"\,",
}
FUNCTIONS = frozenset(
    "sin cos tan cot sec csc sinh cosh tanh coth arcsin arccos arctan exp log ln lg det dim "
    "ker lim liminf limsup max min sup inf arg deg gcd hom Pr".split()
)
_OPERATORS_WITH_LIMITS = frozenset((r"\lim", r"\max", r"\min", r"\sup", r"\inf", r"\liminf", r"\limsup", r"\det", r"\gcd", r"\Pr"))
_NARY = {
    "∑": r"\sum", "∏": r"\prod", "∐": r"\coprod", "∫": r"\int", "∬": r"\iint", "∭": r"\iiint",
    "∮": r"\oint", "∯": r"\oiint", "⋃": r"\bigcup", "⋂": r"\bigcap", "⨁": r"\bigoplus",
    "⨂": r"\bigotimes", "⨀": r"\bigodot", "⋁": r"\bigvee", "⋀": r"\bigwedge", "⨄": r"\biguplus",
}
_DELIMITERS = {
    "(": "(", ")": ")", "[": "[", "]": "]", "{": r"\{", "}": r"\}", "|": "|", "‖": r"\|",
    "⟨": r"\langle", "⟩": r"\rangle", "〈": r"\langle", "〉": r"\rangle", "⌊": r"\lfloor",
    "⌋": r"\rfloor", "⌈": r"\lceil", "⌉": r"\rceil", "/": "/", "\\": r"\backslash",
    "⟦": r"[\![", "⟧": r"]\!]", "": ".",
}
_ACCENTS = {
    "\u0302": "hat", "^": "hat", "\u0303": "tilde", "~": "tilde", "\u0307": "dot", "\u0308": "ddot",
    "\u20db": "dddot", "\u0304": "bar", "\u00af": "bar", "\u0305": "overline", "\u20d7": "vec",
    "\u2192": "vec", "\u20d6": "overleftarrow", "\u20e1": "overleftrightarrow", "\u0306": "breve",
    "\u030c": "check", "\u0301": "acute", "\u0300": "grave", "\u030a": "mathring",
}
_WIDE_ACCENTS = {"hat": "widehat", "tilde": "widetilde", "bar": "overline", "vec": "overrightarrow"}
_SINGLE_TOKEN = re.compile(r"^(?:\\[A-Za-z]+|\\.|[^\\{}\s])$")


@dataclass
class Conversion:
    latex: str
    unknown: list[str] = field(default_factory=list)


def _alphanumeric(character: str) -> str | None:
    """Map a Mathematical Alphanumeric or Greek character to LaTeX, if it is one."""
    try:
        name = unicodedata.name(character)
    except ValueError:
        return None
    command = ""
    body = name
    if name.startswith("MATHEMATICAL "):
        body = name[len("MATHEMATICAL "):]
        for prefix, alphabet in _ALPHABETS:
            if body.startswith(prefix + " "):
                command = alphabet
                body = body[len(prefix) + 1:]
                break
    elif not name.startswith("GREEK "):
        return None
    if body.startswith("GREEK "):
        body = body[len("GREEK "):]
    if body.startswith("DIGIT "):
        digit = str(unicodedata.digit(character))
        return f"\\{command}{{{digit}}}" if command else digit
    small = capital = None
    for marker in ("SMALL LETTER ", "SMALL "):
        if body.startswith(marker):
            small = body[len(marker):]
            break
    for marker in ("CAPITAL LETTER ", "CAPITAL "):
        if body.startswith(marker):
            capital = body[len(marker):]
            break
    if body in _GREEK:
        value = "\\" + _GREEK[body]
    elif small is not None:
        if len(small) == 1:
            value = small.lower()
        elif small == "DOTLESS I":
            value = r"\imath"
        elif small == "DOTLESS J":
            value = r"\jmath"
        elif small in _GREEK:
            value = "\\" + _GREEK[small]
        else:
            return None
    elif capital is not None:
        if len(capital) == 1:
            value = capital
        elif capital in _GREEK_CAPITAL_LATIN:
            value = _GREEK_CAPITAL_LATIN[capital]
        elif capital in _GREEK:
            value = "\\" + _GREEK[capital].capitalize().replace("Var", "Var")
            if value in (r"\Varepsilon", r"\Varphi"):
                value = {r"\Varepsilon": "E", r"\Varphi": r"\Phi"}[value]
        else:
            return None
    else:
        return None
    if command == "boldsymbol" and value.isalpha():
        command = "mathbf"
    return f"\\{command}{{{value}}}" if command else value


def character(character: str, unknown: list[str] | None = None) -> str:
    """LaTeX for one character in math mode."""
    if character in SYMBOLS:
        return SYMBOLS[character]
    if character.isascii():
        return character
    mapped = _alphanumeric(character)
    if mapped is not None:
        return mapped
    if unicodedata.category(character)[0] in "LP":
        # Prose typed inside an equation, such as an accented word: KaTeX
        # sets it correctly only in text mode.
        return r"\text{" + character + "}"
    if unknown is not None and character not in unknown:
        unknown.append(character)
    return character


def _text(value: str, unknown: list[str]) -> str:
    parts: list[str] = []
    for char in value:
        mapped = character(char, unknown)
        if parts and mapped[:1].isalpha() and re.search(r"\\[A-Za-z]+$", parts[-1]):
            parts.append(" ")
        parts.append(mapped)
    return "".join(parts)


def join(parts: list[str]) -> str:
    """Concatenate LaTeX fragments, keeping a command apart from a following letter."""
    result = ""
    for part in parts:
        if part and result and part[0].isalpha() and re.search(r"\\[A-Za-z]+$", result):
            result += " "
        result += part
    return result


def _group(value: str) -> str:
    value = value.strip()
    return value if _SINGLE_TOKEN.match(value) else "{" + value + "}"


def _property(element: Element | None, name: str, default: str | None = None) -> str | None:
    if element is None:
        return default
    child = element.find(M + name)
    if child is None:
        return default
    return child.get(M + "val", "" if default is None else default)


def _on(element: Element | None, name: str) -> bool:
    value = _property(element, name)
    return value is not None and value.lower() not in ("0", "off", "false")


class _Converter:
    def __init__(self) -> None:
        self.unknown: list[str] = []
        self.arrays = 0  # Inside an equation array, "&" is an alignment point.

    def children(self, element: Element | None) -> str:
        if element is None:
            return ""
        return join([self.convert(child) for child in element])

    def part(self, element: Element, name: str) -> str:
        return self.children(element.find(M + name))

    def convert(self, element: Element) -> str:
        tag = element.tag
        if not tag.startswith(M):
            return ""
        name = tag[len(M):]
        method = getattr(self, "_" + name, None)
        if method is not None:
            return method(element)
        if name.endswith("Pr"):
            return ""
        return self.children(element)

    def _r(self, element: Element) -> str:
        text = "".join(t.text or "" for t in element.iter(M + "t"))
        if not text:
            return ""
        properties = element.find(M + "rPr")
        if properties is not None and properties.find(M + "nor") is not None:
            escaped = text.replace("\\", r"\textbackslash{}").replace("{", r"\{").replace("}", r"\}")
            return r"\text{" + escaped + "}"
        style = _property(properties, "sty", "i")
        if style in ("p", "b") and re.fullmatch(r"[A-Za-z]+", text):
            if text in FUNCTIONS:
                return "\\" + text + " "
            command = "mathrm" if style == "p" else "mathbf"
            return f"\\{command}{{{text}}}"
        if self.arrays:
            converted = "&".join(_text(piece, self.unknown) for piece in text.split("&"))
        else:
            converted = _text(text, self.unknown)
        if style == "b" and converted.strip():
            return r"\mathbf{" + converted + "}"
        return converted

    def _f(self, element: Element) -> str:
        kind = _property(element.find(M + "fPr"), "type", "bar")
        numerator, denominator = self.part(element, "num"), self.part(element, "den")
        if kind in ("lin", "skw"):
            return f"{_group(numerator)}/{_group(denominator)}"
        if kind == "noBar":
            return r"\genfrac{}{}{0pt}{}{" + numerator + "}{" + denominator + "}"
        return r"\frac{" + numerator + "}{" + denominator + "}"

    def _sSub(self, element: Element) -> str:
        return _group(self.part(element, "e")) + "_{" + self.part(element, "sub") + "}"

    def _sSup(self, element: Element) -> str:
        return _group(self.part(element, "e")) + "^{" + self.part(element, "sup") + "}"

    def _sSubSup(self, element: Element) -> str:
        return (
            _group(self.part(element, "e")) + "_{" + self.part(element, "sub") + "}^{"
            + self.part(element, "sup") + "}"
        )

    def _sPre(self, element: Element) -> str:
        return "{}_{" + self.part(element, "sub") + "}^{" + self.part(element, "sup") + "}" + _group(self.part(element, "e"))

    def _rad(self, element: Element) -> str:
        degree = self.part(element, "deg").strip()
        body = self.part(element, "e")
        if _on(element.find(M + "radPr"), "degHide") or not degree:
            return r"\sqrt{" + body + "}"
        return r"\sqrt[" + degree + "]{" + body + "}"

    def _nary(self, element: Element) -> str:
        properties = element.find(M + "naryPr")
        symbol = _property(properties, "chr", "∫") or "∫"
        operator = _NARY.get(symbol) or character(symbol, self.unknown)
        location = _property(properties, "limLoc", "undOvr" if symbol not in "∫∬∭∮∯" else "subSup")
        if location == "undOvr" and operator in (r"\int", r"\iint", r"\iiint", r"\oint"):
            operator += r"\limits"
        result = operator
        sub, sup = self.part(element, "sub").strip(), self.part(element, "sup").strip()
        if sub and not _on(properties, "subHide"):
            result += "_{" + sub + "}"
        if sup and not _on(properties, "supHide"):
            result += "^{" + sup + "}"
        body = self.part(element, "e")
        return result + " " + body if body else result

    def _d(self, element: Element) -> str:
        properties = element.find(M + "dPr")
        begin = _property(properties, "begChr", "(")
        end = _property(properties, "endChr", ")")
        separator = _property(properties, "sepChr", "|")
        parts = [self.children(child) for child in element.findall(M + "e")]
        left = _DELIMITERS.get(begin or "", None)
        right = _DELIMITERS.get(end or "", None)
        if left is None:
            left = character(begin or "", self.unknown)
        if right is None:
            right = character(end or "", self.unknown)
        middle = _DELIMITERS.get(separator or "", character(separator or "", self.unknown))
        joined = (" \\middle" + middle + " ").join(parts) if len(parts) > 1 else "".join(parts)
        return r"\left" + left + " " + joined + r" \right" + right

    def _func(self, element: Element) -> str:
        name = self.part(element, "fName").strip()
        if re.fullmatch(r"\\mathrm\{[A-Za-z]+\}", name):
            name = r"\operatorname{" + name[8:-1] + "}"
        body = self.part(element, "e").strip()
        if body.startswith(r"\left"):
            return name + body
        return name + "{" + body + "}"

    def _limLow(self, element: Element) -> str:
        base = self.part(element, "e").strip()
        limit = self.part(element, "lim")
        if base in _OPERATORS_WITH_LIMITS or base.startswith((r"\underbrace", r"\operatorname")):
            if base.startswith(r"\operatorname{"):
                base = r"\operatorname*{" + base[len(r"\operatorname{"):]
            return base + "_{" + limit + "}"
        return r"\underset{" + limit + "}{" + base + "}"

    def _limUpp(self, element: Element) -> str:
        base = self.part(element, "e").strip()
        limit = self.part(element, "lim")
        if base.startswith(r"\overbrace"):
            return base + "^{" + limit + "}"
        return r"\overset{" + limit + "}{" + base + "}"

    def _acc(self, element: Element) -> str:
        symbol = _property(element.find(M + "accPr"), "chr", "\u0302") or "\u0302"
        body = self.part(element, "e").strip()
        accent = _ACCENTS.get(symbol)
        if accent is None:
            return r"\overset{" + character(symbol, self.unknown) + "}{" + body + "}"
        if not _SINGLE_TOKEN.match(body) and accent in _WIDE_ACCENTS:
            accent = _WIDE_ACCENTS[accent]
        return "\\" + accent + "{" + body + "}"

    def _bar(self, element: Element) -> str:
        position = _property(element.find(M + "barPr"), "pos", "bot")
        command = r"\overline" if position == "top" else r"\underline"
        return command + "{" + self.part(element, "e") + "}"

    def _groupChr(self, element: Element) -> str:
        properties = element.find(M + "groupChrPr")
        symbol = _property(properties, "chr", "\u23df") or "\u23df"
        position = _property(properties, "pos", "bot")
        body = self.part(element, "e")
        if symbol in ("\u23df", "\u23b5"):
            return r"\underbrace{" + body + "}"
        if symbol in ("\u23de", "\u23b4"):
            return r"\overbrace{" + body + "}"
        mark = character(symbol, self.unknown)
        command = r"\overset" if position == "top" else r"\underset"
        return command + "{" + mark + "}{" + body + "}"

    def _box(self, element: Element) -> str:
        return self.part(element, "e")

    def _borderBox(self, element: Element) -> str:
        return r"\boxed{" + self.part(element, "e") + "}"

    def _phant(self, element: Element) -> str:
        body = self.part(element, "e")
        properties = element.find(M + "phantPr")
        if properties is not None and _property(properties, "show", "1") in ("0", "off", "false"):
            return r"\phantom{" + body + "}"
        return body

    def _eqArr(self, element: Element) -> str:
        self.arrays += 1
        try:
            rows = [self.children(row).strip() for row in element.findall(M + "e")]
        finally:
            self.arrays -= 1
        environment = "aligned" if any("&" in row for row in rows) else "gathered"
        return r"\begin{" + environment + "}" + r" \\ ".join(rows) + r"\end{" + environment + "}"

    def _m(self, element: Element) -> str:
        rows = []
        for row in element.findall(M + "mr"):
            rows.append(" & ".join(self.children(cell).strip() for cell in row.findall(M + "e")))
        return r"\begin{matrix}" + r" \\ ".join(rows) + r"\end{matrix}"


def _tidy(latex: str) -> str:
    latex = re.sub(r"[ \t\r\n]+", " ", latex)
    latex = re.sub(r" +(?=[}_^)\]])", "", latex)
    latex = re.sub(r"(?<=[{(\[]) +", "", latex)
    return latex.strip()


def convert(element: Element) -> Conversion:
    """Convert an ``m:oMath`` or ``m:oMathPara`` element to LaTeX.

    Several ``m:oMath`` children of one ``m:oMathPara`` are stacked lines.
    """
    converter = _Converter()
    if element.tag == M + "oMathPara":
        lines = [_tidy(converter.convert(child)) for child in element.findall(M + "oMath")]
        lines = [line for line in lines if line]
        if len(lines) == 1:
            latex = lines[0]
        else:
            latex = r"\begin{gathered}" + r" \\ ".join(lines) + r"\end{gathered}" if lines else ""
    else:
        latex = _tidy(converter.convert(element))
    return Conversion(latex, converter.unknown)


def is_display(element: Element) -> bool:
    return element.tag == M + "oMathPara"
