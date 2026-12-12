import sqlite3
from pathlib import Path
from services.store import *
RAW=(Path(__file__).parents[1]/'data/knowledge_base.xlsx').read_bytes()
def test_import():
 t=parse(RAW); assert len(t)==12; assert len(t[SHEETS[5]])==52; assert len(t[SHEETS[1]])==20; assert len(t[SHEETS[8]])==50; assert audit(t)['missing']==['ME021','ME041']; assert len(evidence(t))==52
 def_unused=None

def test_database():
 t=parse(RAW); c=sqlite3.connect(':memory:'); k=persist(c,RAW,t); assert load(c,k)[SHEETS[5]][0]['Master ID']=='ME001'; assert c.execute('select original from datasets').fetchone()[0]==RAW

def test_agreement():
 a=agreement(parse(RAW)); assert len(a)==160; assert set(a.Result)<= {'Match','Mismatch','Not evaluated'}
