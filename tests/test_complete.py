import sqlite3
from pathlib import Path

import pandas as pd

from services.store import SHEETS, parse, persist, audit, evidence, weighted_opportunities, validate_citations, normalise
from services.ai import get_api_key, test_connection as ai_test_connection


def test_missing_workbook_sheets():
    from openpyxl import Workbook
    import io
    wb=Workbook(); wb.active.title='wrong'
    out=io.BytesIO(); wb.save(out)
    try:
        parse(out.getvalue())
        assert False, 'Expected missing worksheet error'
    except ValueError as exc:
        assert 'Missing worksheets' in str(exc)


def test_empty_tables_and_weight_validation():
    tables={name:[] for name in SHEETS}
    assert evidence(tables).empty
    assert audit(tables)['missing']==[]
    ranked=weighted_opportunities(tables)
    assert ranked.empty


def test_weighted_opportunity_scoring():
    raw=(Path(__file__).parents[1]/'data/knowledge_base.xlsx').read_bytes()
    tables=parse(raw)
    ranked=weighted_opportunities(tables)
    assert not ranked.empty
    assert ranked['Weighted Score'].between(0,100).all()


def test_multilabel_normalisation():
    assert normalise(' Beauty; Grooming ')=={'beauty','grooming'}


def test_citation_validation():
    valid,invalid=validate_citations(['ME001','ME999'],['ME001','ME002'])
    assert valid==['ME001']
    assert invalid==['ME999']


def test_missing_api_key():
    ok,message=ai_test_connection('', 'gemini-2.5-flash')
    assert not ok
    assert 'No Gemini' in message
