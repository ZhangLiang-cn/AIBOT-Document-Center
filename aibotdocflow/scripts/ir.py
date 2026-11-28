"""Unified, JSON-serializable document IR. Describes content and honest losses."""
from __future__ import annotations
from dataclasses import dataclass, field, asdict
from typing import Any
import json, hashlib

@dataclass
class Cell:
    text: str = ''
    row_span: int = 1
    col_span: int = 1
    style: dict[str, Any] = field(default_factory=dict)
    formula: str | None = None
    source: str = ''

@dataclass
class Table:
    rows: list[list[Cell]] = field(default_factory=list)
    name: str = ''
    source: str = ''
    merge_ranges: list[str] = field(default_factory=list)
    widths: list[float] = field(default_factory=list)

@dataclass
class Block:
    type: str = 'paragraph'
    text: str = ''
    style: dict[str, Any] = field(default_factory=dict)
    source: str = ''
    table: Table | None = None

@dataclass
class DocumentIR:
    version: str = '2.0'
    origin_format: str = ''
    origin_sha256: str = ''
    origin_path: str = ''
    blocks: list[Block] = field(default_factory=list)
    pages: int = 0
    paper: dict[str, Any] = field(default_factory=dict)
    features: dict[str, int] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    fidelity: list[str] = field(default_factory=list)
    patches: list[dict] = field(default_factory=list)

    def to_dict(self) -> dict:
        return asdict(self)

    def save(self, path):
        with open(path, 'w', encoding='utf-8') as f: json.dump(self.to_dict(), f, ensure_ascii=False, indent=2)

    @classmethod
    def from_dict(cls, value):
        blocks=[]
        for b in value.get('blocks', []):
            b=dict(b)
            t=b.get('table')
            if t:
                t=dict(t)
                t['rows']=[[Cell(**c) for c in row] for row in t.get('rows', [])]
                b['table']=Table(**t)
            blocks.append(Block(**b))
        d=dict(value);d['blocks']=blocks
        return cls(**d)

    def plain_text(self) -> str:
        chunks=[]
        for b in self.blocks:
            if b.table:
                chunks.extend(c.text for row in b.table.rows for c in row if c.text)
            elif b.text: chunks.append(b.text)
        return '\n'.join(chunks)

    def stats(self):
        tables=[b.table for b in self.blocks if b.table]
        return {'blocks':len(self.blocks), 'tables':len(tables), 'rows':sum(len(t.rows) for t in tables),
                'cells':sum(len(row) for t in tables for row in t.rows),
                'merges':sum(len(t.merge_ranges) for t in tables),
                'characters':len(''.join(self.plain_text().split())),
                'images':self.features.get('images',0),'formulas':self.features.get('formulas',0),
                'charts':self.features.get('charts',0), 'macros':self.features.get('macros',0),
                'borders':sum(int(c.style.get('border',0)) for t in tables for row in t.rows for c in row)}

def sha256(path):
    h=hashlib.sha256()
    with open(path,'rb') as f:
        for c in iter(lambda:f.read(1024*1024),b''):h.update(c)
    return h.hexdigest()
