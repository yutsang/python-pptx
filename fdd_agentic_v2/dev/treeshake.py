"""Keep only the top-level definitions of a module that a set of seed names needs (development tool, not shipped).

    python dev/treeshake.py <source.py> <seed> [<seed> ...]  > trimmed.py

A definition is kept when a seed is it, or when something kept names it. The source lines of a kept definition are copied as they are, with the
comment block above it, so a comment that records why something is the way it is travels with the code it explains.
"""
from __future__ import annotations

import ast
import sys
from typing import Dict, List, Set, Tuple


def _targets(node: ast.AST) -> List[str]:
    if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
        return [node.name]
    if isinstance(node, ast.Assign):
        out: List[str] = []
        for target in node.targets:
            for sub in ast.walk(target):
                if isinstance(sub, ast.Name):
                    out.append(sub.id)
        return out
    if isinstance(node, (ast.AnnAssign, ast.AugAssign)) and isinstance(node.target, ast.Name):
        return [node.target.id]
    return []


def _names_used(node: ast.AST) -> Set[str]:
    return {sub.id for sub in ast.walk(node) if isinstance(sub, ast.Name)} | {
        sub.value.id for sub in ast.walk(node) if isinstance(sub, ast.Attribute) and isinstance(sub.value, ast.Name)}


def shake(source: str, seeds: List[str]) -> Tuple[str, List[str], List[str]]:
    tree = ast.parse(source)
    lines = source.splitlines(keepends=True)
    body = tree.body
    defined: Dict[str, List[int]] = {}
    for index, node in enumerate(body):
        for name in _targets(node):
            defined.setdefault(name, []).append(index)
    keep: Set[int] = set()
    stack = list(seeds)
    seen: Set[str] = set()
    missing = [s for s in seeds if s not in defined]
    while stack:
        name = stack.pop()
        if name in seen:
            continue
        seen.add(name)
        for index in defined.get(name, []):
            if index in keep:
                continue
            keep.add(index)
            stack.extend(_names_used(body[index]))
    # the module docstring, __future__ and plain imports are always kept; unused imports are dropped afterwards by name
    used_names: Set[str] = set()
    for index in keep:
        used_names |= _names_used(body[index])
    out: List[str] = []
    previous_end = 0
    for index, node in enumerate(body):
        start = node.lineno - 1
        if getattr(node, "decorator_list", None):
            start = min(start, min(d.lineno for d in node.decorator_list) - 1)
        # the comment block right above a definition belongs to it
        lead = start
        while lead > previous_end and lines[lead - 1].lstrip().startswith("#"):
            lead -= 1
        end = node.end_lineno
        is_import = isinstance(node, (ast.Import, ast.ImportFrom))
        is_doc = index == 0 and isinstance(node, ast.Expr) and isinstance(getattr(node, "value", None), ast.Constant)
        if is_doc:
            previous_end = end
            continue
        if is_import:
            if isinstance(node, ast.ImportFrom) and node.module == "__future__":
                out.append("".join(lines[start:end]))
            else:
                names = [(a.asname or a.name).split(".")[0] for a in node.names]
                kept = [a for a, n in zip(node.names, names) if n in used_names]
                if kept:
                    if len(kept) == len(node.names):
                        out.append("".join(lines[start:end]))
                    else:
                        text = ", ".join(a.name + (f" as {a.asname}" if a.asname else "") for a in kept)
                        if isinstance(node, ast.ImportFrom):
                            out.append(f"from {'.' * node.level}{node.module or ''} import {text}\n")
                        else:
                            out.append(f"import {text}\n")
        elif index in keep:
            out.append("\n\n" + "".join(lines[lead:end]) if isinstance(node, (ast.FunctionDef, ast.ClassDef)) else "".join(lines[lead:end]))
        previous_end = end
    kept_names = sorted(n for n, idx in defined.items() if any(i in keep for i in idx))
    return "".join(out), kept_names, missing


if __name__ == "__main__":
    text, kept, missing = shake(open(sys.argv[1], encoding="utf-8").read(), sys.argv[2:])
    sys.stdout.write(text)
    sys.stderr.write(f"kept {len(kept)} names; missing seeds: {missing}\n")
