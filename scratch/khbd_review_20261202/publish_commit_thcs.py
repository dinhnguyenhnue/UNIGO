from pathlib import Path
import os,subprocess,json
from datetime import datetime
wd=Path.cwd(); gd=(wd/'scratch/khbd-publish-20261203.git').resolve(); q=wd/'scratch/khbd_review_20261202'
env=dict(os.environ,GIT_INDEX_FILE=str(q/'thcs_publish.index'))
def git(*args):
 return subprocess.check_output(['git','--git-dir='+str(gd),'--work-tree='+str(wd),*args],env=env).decode('utf8').strip()
base=git('rev-parse','refs/heads/feature/khbd-v2');current=subprocess.check_output(['git','rev-parse','HEAD']).decode().strip()
tree=git('merge-tree','--write-tree',current,base)
git('read-tree',tree)
git('add','--force','--pathspec-from-file='+str(q/'publish_thcs_paths.bin'),'--pathspec-file-nul')
final=git('write-tree')
assert final!=tree
for key in ['name','email']:
 value=subprocess.check_output(['git','config','--get','user.'+key]).decode().strip()
 env['GIT_AUTHOR_'+key.upper()]=value;env['GIT_COMMITTER_'+key.upper()]=value
commit=git('commit-tree',final,'-p',current,'-p',base,'-m','Rà soát và hoàn thiện KHBD Tin học lớp 6–8')
rows=json.loads((q/'QA_THCS_108.json').read_text(encoding='utf8'))
expected={r['docx'] for r in rows}
index={line.split('\t',1)[1]:line.split()[1] for line in git('-c','core.quotePath=false','ls-files','-s').splitlines() if '\t' in line}
import hashlib
for p in expected:
 b=Path(p).read_bytes()
 assert index[p]==hashlib.sha1(('blob '+str(len(b))+'\0').encode()+b).hexdigest()
git('update-ref','refs/heads/feature/khbd-v2',commit,base)
print(commit,flush=True)

