"""Where the private files are. The scripts run inside a work folder made by start.sh: <work>/code holds them, <work> holds the data."""
import os,json,sys
WORK=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
def load(name,default):
    p=os.path.join(WORK,name); return json.load(open(p,encoding='utf-8')) if os.path.exists(p) else default
def config(*need):
    c=load('config.json',{}); miss=[k for k in need if not c.get(k)]
    if miss: sys.exit(f'STOP: config.json of the data folder has no value for {", ".join(miss)} (see config.example.json)')
    return c
def files(): return load('files.json',{})      # issue date -> Drive id of the stored PDF
