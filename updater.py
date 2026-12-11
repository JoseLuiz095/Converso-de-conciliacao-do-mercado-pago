import hashlib
import json
import re
import subprocess
import tempfile
from pathlib import Path
from urllib.error import HTTPError
from urllib.request import Request, urlopen

from version import INSTALLER, REPOSITORY, VERSION


def request(url):
    return urlopen(Request(url, headers={'User-Agent': 'AjustadorExcel/' + VERSION}), timeout=25)


def newer_release():
    try:
        with request(f'https://api.github.com/repos/{REPOSITORY}/releases/latest') as response:
            release = json.load(response)
    except HTTPError as error:
        if error.code == 404:
            return None
        raise
    tag = release.get('tag_name', '')
    if not re.fullmatch(r'v[0-9]+\.[0-9]+\.[0-9]+', tag):
        raise ValueError('A versão publicada deve ter o formato v1.0.0.')
    if tuple(map(int, tag[1:].split('.'))) <= tuple(map(int, VERSION.split('.'))):
        return None
    names = {asset['name'] for asset in release.get('assets', [])}
    if not {INSTALLER, INSTALLER + '.sha256'} <= names:
        raise ValueError('A versão publicada está sem o instalador ou sem o SHA-256.')
    return tag


def open_installer(tag):
    base = f'https://github.com/{REPOSITORY}/releases/download/{tag}/'
    with request(base + INSTALLER + '.sha256') as response:
        match = re.fullmatch(r'([0-9a-fA-F]{64})(?:[ \t]+\*?' + re.escape(INSTALLER) + r')?\s*',
                             response.read(1024).decode('ascii'))
    if not match:
        raise ValueError('SHA-256 da versão inválido.')
    folder = Path(tempfile.mkdtemp(prefix='AjustadorExcel-'))
    path = folder / INSTALLER
    digest = hashlib.sha256()
    try:
        with request(base + INSTALLER) as response, path.open('xb') as output:
            while chunk := response.read(1024 * 1024):
                digest.update(chunk)
                output.write(chunk)
        if digest.hexdigest() != match[1].lower():
            raise ValueError('A verificação de integridade do instalador falhou.')
        subprocess.Popen([str(path)], cwd=folder)
    except BaseException:
        path.unlink(missing_ok=True)
        folder.rmdir()
        raise
