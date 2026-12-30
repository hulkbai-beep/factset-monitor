#!/bin/bash
# rev.sh <read_doc result.json> : revision id for writeControl.requiredRevisionId, and the end of the document body
python3 - "$1" <<'P'
import json,sys
d=json.load(open(sys.argv[1])); d=d.get('content',d); d=json.loads(d) if isinstance(d,str) else d
b=d['tabs'][0]['documentTab']['body']['content'] if 'tabs' in d else d['body']['content']
print('end',b[-1]['endIndex']); print(d['revisionId'])
P
