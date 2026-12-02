"""Detached XML expression builder for SpreadsheetML escape hatches.

```{python}
assert str(e.autoFilter(ref="A1:D10")) == '<autoFilter ref="A1:D10"/>'
assert str(e.c(e.v("42"), r="B2", s=14)) == '<c r="B2" s="14"><v>42</v></c>'
```
"""
# - order: 2
# - title: XML builder

from __future__ import annotations

from xml.sax.saxutils import escape, quoteattr

__all__ = ["E", "XmlExpr", "e"]


def _format_attr_name(name: str, attr_prefix: str | None) -> str:
    if name.endswith("_"): name = name[:-1]
    if "__" in name:
        prefix, local = name.split("__", 1)
        return f"{prefix}:{local}"
    if attr_prefix: return f"{attr_prefix}:{name}"
    return name


def _format_attr_val(val: object) -> str:
    if isinstance(val, bool): return "1" if val else "0"
    return str(val)


class XmlExpr:
    "Detached XML expression tree that can be chained and attached to a live sheet XML tree."

    def __init__(self, tag: str, *children: object, attrs_: dict[str, object] | None = None,
        attr_prefix: str | None = None, **attrs: object) -> None:
        self.tag, self.children, self.attrs = tag, [], []
        for k, v in attrs.items():
            if v is not None: self.attrs.append((_format_attr_name(k, attr_prefix), _format_attr_val(v)))
        if attrs_:
            for k, v in attrs_.items():
                if v is not None: self.attrs.append((k, _format_attr_val(v)))
        self(*children)

    def __call__(self, *children: object) -> XmlExpr:
        for child in children:
            if child is None: continue
            if isinstance(child, (list, tuple)): self(*child)
            else: self.children.append(child)
        return self

    def to_xml(self) -> str:
        attr_str = "".join(f" {k}={quoteattr(v)}" for k, v in self.attrs)
        if not self.children: return f"<{self.tag}{attr_str}/>"
        inner = "".join(c.to_xml() if isinstance(c, XmlExpr) else escape(str(c)) for c in self.children)
        return f"<{self.tag}{attr_str}>{inner}</{self.tag}>"

    def __str__(self) -> str: return self.to_xml()
    def __repr__(self) -> str: return f"XmlExpr({self.to_xml()!r})"


class E:
    "Namespace-aware XML tag factory (e.g. `e = E()`, `r = E('r')`)."

    def __init__(self, prefix: str = "", attr_prefix: str | None = None) -> None: self._prefix, self._attr_prefix = prefix, attr_prefix

    def __getattr__(self, tag: str):
        if tag.startswith("_"): raise AttributeError(tag)
        clean_tag = tag[:-1] if tag.endswith("_") else tag
        qname = f"{self._prefix}:{clean_tag}" if self._prefix else clean_tag
        def _make(*children: object, attrs_: dict[str, object] | None = None, **attrs: object) -> XmlExpr:
            return XmlExpr(qname, *children, attrs_=attrs_, attr_prefix=self._attr_prefix, **attrs)
        return _make


# Default SpreadsheetML element factory (unprefixed default namespace inside worksheet/workbook XML).
e = E()
