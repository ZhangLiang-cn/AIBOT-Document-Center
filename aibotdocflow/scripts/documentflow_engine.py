"""AIBOT DocumentFlow: shallow-layout module namespace for WorkBuddy Skill ZIP.

Modules reside directly under scripts/ because the publishing portal does not
allow directories below a first-level resource directory. This module exposes
them with the original documentflow_engine.* import paths.
"""
from pathlib import Path as _Path
__path__ = [str(_Path(__file__).resolve().parent)]
__version__ = '2.1.1'
