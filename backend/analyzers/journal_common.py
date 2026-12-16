#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Общее для анализаторов журналов событий (РиМ, Нартис, Энергомера):
полная дата события (день+год, а не только месяц), период «Ноя-Фев» по
порядку месяцев с учётом года и отбор событий ПОСЛЕ даты мероприятий —
для перепроверки (Node передаёт её вторым аргументом: YYYY-MM-DDTHH:MM).
"""
import re
from datetime import datetime

DT_RE = re.compile(r'(\d{2})\.(\d{2})\.(\d{4})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?')


def parse_dt(value):
    """'08.08.2025 07:34:16' -> datetime; без времени — полночь; мусор -> None."""
    m = DT_RE.match(str(value or '').strip())
    if not m:
        return None
    d, mo, y, hh, mi, ss = m.groups()
    try:
        return datetime(int(y), int(mo), int(d), int(hh or 0), int(mi or 0), int(ss or 0))
    except ValueError:
        return None


def parse_since(argv):
    """Дата мероприятий из argv[2] (YYYY-MM-DDTHH:MM) или None."""
    if len(argv) < 3 or not argv[2]:
        return None
    try:
        return datetime.strptime(argv[2][:16], '%Y-%m-%dT%H:%M')
    except ValueError:
        return None


def period_label(events, ru_months):
    """Период событий по порядку (год, месяц): 'Ноя-Фев', а не 'Фев-Ноя'."""
    keys = sorted({(e['dt'].year, e['dt'].month) for e in events})
    first, last = keys[0], keys[-1]
    if first == last:
        return ru_months[first[1] - 1]
    return f"{ru_months[first[1] - 1]}-{ru_months[last[1] - 1]}"


class JournalSpan:
    """Первая/последняя дата среди ВСЕХ строк журнала (любые события)."""
    def __init__(self):
        self.first = None
        self.last = None

    def see(self, dt):
        if dt is None:
            return
        if self.first is None or dt < self.first:
            self.first = dt
        if self.last is None or dt > self.last:
            self.last = dt


def finalize(result, events_data, generate, span, since):
    """Дописывает к результату охват журнала и, при since, отдельный итог
    только по событиям после мероприятий (result['since'])."""
    if not result.get('success'):
        return result
    result['journal_first'] = span.first.isoformat() if span.first else None
    result['journal_last'] = span.last.isoformat() if span.last else None
    if since is not None:
        after = {t: {p: [e for e in evs if e['dt'] >= since] for p, evs in phases.items()}
                 for t, phases in events_data.items()}
        result['since'] = generate(after)
        result['since']['from'] = since.isoformat()
    return result
