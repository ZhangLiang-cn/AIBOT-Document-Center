"""Use skill-owned venv when installed, otherwise system interpreter; no implicit installs."""
import os,sys
from pathlib import Path

if __name__=='__main__':
    root=Path(__file__).resolve().parent.parent
    runtime=root/'.venv'/('Scripts/python.exe' if os.name=='nt' else 'bin/python')
    if runtime.is_file() and Path(sys.executable).resolve()!=runtime.resolve():
        os.execv(str(runtime),[str(runtime),str(root/'scripts'/'aibot.py'),*sys.argv[1:]])
    from documentflow_engine.cli import main
    sys.exit(main())
