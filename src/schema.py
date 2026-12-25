from pathlib import Path
import json,urllib.request,functools,concurrent.futures
from jsonschema import Draft7Validator
from referencing import Registry,Resource
from referencing.jsonschema import DRAFT7
@functools.cache
def get(url):
    with urllib.request.urlopen(url,timeout=25) as f:return json.load(f)
def resource(url):return Resource.from_contents(get(url),default_specification=DRAFT7)
files=[p for p in Path('bi').rglob('*') if p.suffix in ('.json','.pbir','.pbip','.pbism') and '.pbi' not in p.parts]
def check(p):
    obj=json.loads(p.read_text())
    url=obj['$schema']
    try:
        schema=get(url)
        schema.setdefault('$id',url)
        return [e.json_path+' '+e.message[:140] for e in Draft7Validator(schema,registry=Registry(retrieve=resource)).iter_errors(obj)]
    except Exception as e:return [str(e)[:230],url]
with concurrent.futures.ThreadPoolExecutor(8) as pool:
    results=list(pool.map(check,files))
for file,errors in zip(files,results):
    if errors:print(file,errors[:3])
print(len(files),'files,',sum(bool(x) for x in results),'failures')
assert not any(results)
