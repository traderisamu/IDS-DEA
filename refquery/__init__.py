"""RefQuery (engineering reference search) embedded in DEA.

The modules in this folder are a copy of the standalone RefQuery project,
refreshed by sync_from_source.py on every DEA build when that project sits
next to this one. Edit RefQuery in its own project, not here.

RefQuery's modules import each other as top-level names (`from indexer
import ...`), so this folder goes on sys.path for source runs; build.bat
passes it to PyInstaller with --paths for the exe.
"""
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

MODULES = ("app", "auth", "chunker", "document_parser", "indexer", "pst_parser",
           "query_log", "search_engine", "semantic_index", "ai_export")
