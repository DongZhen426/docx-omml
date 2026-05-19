"""
OMML (Office Math Markup Language) helpers for python-docx.
Insert proper Word equations without needing docx-js.
"""
from lxml import etree
from docx.oxml.ns import qn

MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


class OMML:
    """Builder for OMML equations. Usage:

        p = doc.add_paragraph()
        with OMML(p) as eq:
            eq.run("τ = -")
            eq.frac("1", "m")
            eq.run("· ln")
            eq.delim("(", ")",
                eq.group(eq.run("V")),
                eq.group(eq.sub("V", "0"))
            )
    """

    def __init__(self, paragraph):
        self.para = paragraph
        self.omath = None

    def __enter__(self):
        self.omath = etree.SubElement(self.para._p, qn("m:oMath"), nsmap={"m": MATH_NS})
        return self

    def __exit__(self, *args):
        pass

    def _m(self, tag, parent=None, **attrs):
        p = self.omath if parent is None else parent
        el = etree.SubElement(p, qn(f"m:{tag}"))
        for k, v in attrs.items():
            el.set(qn(f"m:{k}"), str(v))
        return el

    def run(self, text):
        """Add a text run."""
        r = self._m("r")
        t = self._m("t", r)
        t.text = text
        return r

    def frac(self, num_text, den_text):
        """Fraction: num_text / den_text."""
        f = self._m("f")
        num = self._m("num", f)
        self._m("t", self._m("r", num)).text = num_text
        den = self._m("den", f)
        self._m("t", self._m("r", den)).text = den_text
        return f

    def sub(self, base_text, sub_text):
        """Subscript: base_sub."""
        ss = self._m("sSub")
        e = self._m("e", ss)
        self._m("t", self._m("r", e)).text = base_text
        s = self._m("sub", ss)
        self._m("t", self._m("r", s)).text = sub_text
        return ss

    def sup(self, base_text, sup_text):
        """Superscript: base^sup."""
        ss = self._m("sSup")
        e = self._m("e", ss)
        self._m("t", self._m("r", e)).text = base_text
        s = self._m("sup", ss)
        self._m("t", self._m("r", s)).text = sup_text
        return ss

    def delim(self, left, right, *elements):
        """Parenthesized group with elements."""
        d = self._m("d")
        dpr = self._m("dPr", d)
        self._m("begChr", dpr, val=left)
        self._m("endChr", dpr, val=right)
        for el in elements:
            e = self._m("e", d)
            e.append(el)
        return d

    def group(self, *elements):
        """Group elements (for use inside delim). Returns a throwaway container."""
        # Just return the elements as a list
        return elements

    def radical(self, degree_text=None):
        """Square root (or nth root)."""
        rad = self._m("rad")
        if degree_text:
            deg = self._m("deg", rad)
            self._m("t", self._m("r", deg)).text = degree_text
        e = self._m("e", rad)
        return rad, e

    def func(self, func_name, *args_elements):
        """Function application: f(arg1, arg2, ...)."""
        f = self._m("func")
        fn = self._m("fName", f)
        self._m("t", self._m("r", fn)).text = func_name
        e = self._m("e", f)
        for arg in args_elements:
            e.append(arg)
        return f


# ── Equation Builder (simpler API) ──

class Eq:
    """Context manager for building an equation paragraph.

    Usage:
        with Eq(doc) as eq:
            eq("τ(λ) = -")
            eq.frac("1", "m")
            eq(" · ln")
            eq.delim("(", ")",
                eq.run("V(λ)"),
                eq.run(" / "),
                eq.run("V", sub="0", paren="(λ)")
            )
    """

    class _Builder:
        def __init__(self, omath):
            self.o = omath
            self._pending = None  # last standalone m:r for merging with sub/sup

        def __call__(self, text):
            """Add plain text. If followed by sub/sup with empty base, they merge."""
            r = self.o.run(text)
            self._pending = r  # remember for possible merge
            return r

        def frac(self, num, den):
            self._pending = None
            self.o.frac(num, den)

        def sub(self, base, s):
            self._pending = None
            self.o.sub(base, s)

        def sup(self, base, s):
            self._pending = None
            self.o.sup(base, s)

        def delim(self, left, right, *items):
            self._pending = None
            els = [self.o.run(t) if isinstance(t, str) else t for t in items]
            self.o.delim(left, right, *els)

        def run(self, text, sub=None, sup=None, paren=None):
            """Create a text run, optionally with sub/superscript.

            If text is empty and a sub/sup is provided, merges with the
            previously emitted standalone text run to avoid an empty base
            placeholder in Word (which causes an unwanted gap).
            """
            if not text and (sub or sup) and self._pending is not None:
                # Merge: move the pending standalone m:r into this sSub/sSup
                base_r = self._pending
                self._pending = None
                if sub:
                    ss = self.o._m("sSub")
                    self.o._m("e", ss).append(base_r)
                    sr = self.o._m("r", self.o._m("sub", ss))
                    self.o._m("t", sr).text = sub
                    return ss
                if sup:
                    ss = self.o._m("sSup")
                    self.o._m("e", ss).append(base_r)
                    sr = self.o._m("r", self.o._m("sup", ss))
                    self.o._m("t", sr).text = sup
                    return ss

            self._pending = None
            r = self.o._m("r")
            t = self.o._m("t", r)
            if paren:
                t.text = paren[0] + text + paren[-1]
            else:
                t.text = text
            if sub:
                ss = self.o._m("sSub")
                self.o._m("e", ss).append(r)
                sr = self.o._m("r", self.o._m("sub", ss))
                self.o._m("t", sr).text = sub
                return ss
            if sup:
                ss = self.o._m("sSup")
                self.o._m("e", ss).append(r)
                sr = self.o._m("r", self.o._m("sup", ss))
                self.o._m("t", sr).text = sup
                return ss
            return r

    def __init__(self, doc_or_para):
        if hasattr(doc_or_para, "add_paragraph"):
            self.para = doc_or_para.add_paragraph()
        else:
            self.para = doc_or_para
        self._builder = None

    def __enter__(self):
        omm = OMML.__new__(OMML)
        omm.para = self.para
        omm.omath = etree.SubElement(self.para._p, qn("m:oMath"), nsmap={"m": MATH_NS})
        self._builder = self._Builder(omm)
        return self._builder

    def __exit__(self, *args):
        pass
