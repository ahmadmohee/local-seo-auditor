"""Process-wide resource admission. Single worker required."""
import os, time, threading, shutil
from contextlib import contextmanager
from pathlib import Path
LOCK=threading.Lock()
last=[]
@contextmanager
def admission():
    if not LOCK.acquire(False): raise ValueError('Audit capacity reached; retry later')
    try:
        now=time.monotonic(); last[:]=[t for t in last if now-t<60]
        if len(last)>=6: raise ValueError('Audit rate limit reached; retry later')
        if os.environ.get('LOCAL_SEO_RESOURCE_CHECK','1')=='1':
            try:
                mem=next(int(l.split()[1]) for l in Path('/proc/meminfo').read_text().splitlines() if l.startswith('MemAvailable:'))
                if mem<1024*1024: raise ValueError('Server memory reserve reached; retry later')
                if os.getloadavg()[0]>=max(1,os.cpu_count() or 1)*.7: raise ValueError('Server load reserve reached; retry later')
            except (FileNotFoundError,AttributeError,StopIteration,OSError): pass
            if shutil.disk_usage(os.environ.get('LOCAL_SEO_DATA','./runtime')).free<500*1024**2: raise ValueError('Server disk reserve reached; retry later')
        last.append(now); yield
    finally: LOCK.release()
