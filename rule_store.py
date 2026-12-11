Attempting to perform the InitializeDefaultDrives operation on the 'FileSystem' provider failed.
import json
import os
import tempfile
from dataclasses import asdict
from pathlib import Path

from engine import DEFAULT_RULES, Rule, normalize

CONFIG = Path(os.getenv('APPDATA') or Path.home()) / 'AjustadorExcel' / 'regras.json'


def load_rules():
    if not CONFIG.exists():
        return list(DEFAULT_RULES)
    rules = {}
    for item in json.loads(CONFIG.read_text(encoding='utf-8')):
        rule = Rule(item['source'], item['destination'])
        rules.setdefault((normalize(rule.source), normalize(rule.destination)), rule)
    return list(rules.values())


def save_rules(rules):
    CONFIG.parent.mkdir(parents=True, exist_ok=True)
    output = tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', dir=CONFIG.parent,
                                         suffix='.tmp', delete=False)
    path = Path(output.name)
    try:
        with output:
            json.dump([asdict(rule) for rule in rules], output, ensure_ascii=False, indent=2)
        path.replace(CONFIG)
    finally:
        path.unlink(missing_ok=True)

