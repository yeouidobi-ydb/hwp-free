"""Cooperative per-document conversion budgets and HWPML format diagnosis."""
from __future__ import annotations

from contextvars import ContextVar
from dataclasses import dataclass
from functools import wraps
from pathlib import Path
import math
import re
import time
from lxml import etree


@dataclass(frozen=True)
class BudgetLimits:
    max_zip_entries: int = 50000
    max_zip_uncompressed: int = 2 * 1024 ** 3
    max_xml_depth: int = 256
    timeout_seconds: float = 1800

    def __post_init__(self):
        for name, value in vars(self).items():
            if not isinstance(value, (int, float)) or not math.isfinite(value) or value <= 0:
                raise ValueError(f"{name} must be positive")


class ConversionBudget:
    def __init__(self, limits):
        self.limits = limits
        self.deadline = time.monotonic() + limits.timeout_seconds

    def check(self):
        if time.monotonic() >= self.deadline:
            raise TimeoutError("Conversion time budget exceeded (cooperative checkpoint)")

    def zip_directory(self, archive):
        self.check()
        entries = archive.infolist()
        if len(entries) > self.limits.max_zip_entries:
            raise ValueError(f"HWPX ZIP entry count exceeds budget ({self.limits.max_zip_entries})")
        if sum(info.file_size for info in entries) > self.limits.max_zip_uncompressed:
            raise ValueError(f"HWPX ZIP uncompressed size exceeds budget ({self.limits.max_zip_uncompressed} bytes)")

    def xml_parts(self, archive):
        # Streaming scan bounds depth without building a second tree. Unreadable or
        # non-XML optional parts retain the converter's existing behavior; the
        # loader still diagnoses invalid parts it actually consumes.
        for info in archive.infolist():
            self.check()
            if not info.filename.lower().endswith((".xml", ".hpf", ".rels")):
                continue
            parser = etree.XMLPullParser(events=("start", "end"), resolve_entities=False,
                                         no_network=True, huge_tree=True)
            depth = 0
            try:
                with archive.open(info) as stream:
                    while True:
                        self.check()
                        chunk = stream.read(65536)
                        if not chunk:
                            break
                        parser.feed(chunk)
                        for event, node in parser.read_events():
                            if event == "start":
                                depth += 1
                                if depth > self.limits.max_xml_depth:
                                    raise ValueError(f"HWPX XML nesting depth exceeds budget ({self.limits.max_xml_depth}): {info.filename}")
                            else:
                                depth -= 1
                                node.clear()
                    parser.close()
            except etree.XMLSyntaxError:
                continue


_active = ContextVar("hwp_conversion_budget", default=None)


def current_budget():
    return _active.get()


def checkpoint():
    budget = current_budget()
    if budget is not None:
        budget.check()


def guarded_conversion(func):
    @wraps(func)
    def run(*args, budget_limits=None, **kwargs):
        budget = ConversionBudget(budget_limits or BudgetLimits())
        token = _active.set(budget)
        try:
            budget.check()
            return func(*args, **kwargs)
        finally:
            _active.reset(token)
    return run


def reject_hwpml(path):
    with Path(path).open("rb") as stream:
        prefix = stream.read(16384)
    if prefix.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = prefix.decode("utf-16", "ignore")
    elif prefix.startswith(b"\x00<"):
        text = prefix.decode("utf-16-be", "ignore")
    elif prefix.startswith(b"<\x00"):
        text = prefix.decode("utf-16-le", "ignore")
    else:
        text = prefix.decode("utf-8-sig", "ignore")
    if re.match(r"\s*(?:<\?xml\b.*?\?>\s*)?(?:(?:<!--.*?-->|<!DOCTYPE\s+[^>]*>)\s*)*<(?:[\w.-]+:)?HWPML(?:\s|/|>)", text, re.I | re.S):
        raise ValueError("HWPML 2.x 단일 XML 형식은 미지원입니다. 한글에서 HWP 5.x 또는 HWPX로 다시 저장해 주세요. HWPML 2.x single XML is unsupported; resave as HWP 5.x or HWPX in Hancom Office.")
