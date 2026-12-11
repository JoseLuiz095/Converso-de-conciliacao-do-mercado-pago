import re
import subprocess
import sys
import webbrowser
from pathlib import Path

from version import REPOSITORY, VERSION

ROOT = Path(__file__).resolve().parent
REMOTE_URL = f'https://github.com/{REPOSITORY}.git'
ACCEPTED_URLS = {
    REMOTE_URL, REMOTE_URL.removesuffix('.git'),
    f'git@github.com:{REPOSITORY}.git', f'ssh://git@github.com/{REPOSITORY}.git',
}
BRANCH = 'refs/heads/main'
FILES = (
    '.github/workflows/publicar.yml', '.gitignore', 'ABRIR_AJUSTADOR.bat',
    'ENVIAR_GITHUB.bat', 'README.md', 'build.ps1', 'engine.py',
    'installer/AjustadorExcel.iss', 'main.py', 'publicar_github.py',
    'requirements-build.txt', 'requirements.txt', 'rule_store.py',
    'scripts/PREPARAR_PYTHON.bat', 'tests/test_engine.py',
    'tests/test_updater.py', 'updater.py', 'version.py',
)


class PublishError(RuntimeError):
    pass


def git(*args, capture=False, allow_failure=False):
    command = ['git', *args]
    result = subprocess.run(command, cwd=ROOT, text=True, capture_output=capture,
                            encoding='utf-8', errors='replace')
    if result.returncode and not allow_failure:
        detail = result.stderr.strip() if capture else ''
        raise PublishError(f'Falha em git {args[0]}. {detail}'.strip())
    return result


def output(*args):
    return git(*args, capture=True).stdout.strip()


def prepare_repository():
    current = git('rev-parse', '--show-toplevel', capture=True, allow_failure=True)
    if current.returncode:
        if output('ls-remote', '--refs', REMOTE_URL):
            raise PublishError('O GitHub já possui histórico. Use um clone atualizado da branch main e copie os arquivos da versão para ele.')
        git('init', '-b', 'main')
        git('remote', 'add', 'origin', REMOTE_URL)
    elif Path(current.stdout.strip()).resolve() != ROOT:
        raise PublishError('A pasta do Ajustador está dentro de outro repositório. Mova-a para uma pasta própria ou use o clone do Ajustador.')

    if output('branch', '--show-current') != 'main':
        raise PublishError('Execute na branch main do Ajustador Excel.')

    origins = output('remote').splitlines()
    if 'origin' not in origins:
        if output('ls-remote', '--refs', REMOTE_URL):
            raise PublishError('O GitHub já possui histórico. Use um clone atualizado da branch main.')
        git('remote', 'add', 'origin', REMOTE_URL)

    for flags in (('--all',), ('--all', '--push')):
        urls = output('remote', 'get-url', *flags, 'origin').splitlines()
        if len(urls) != 1 or urls[0] not in ACCEPTED_URLS:
            raise PublishError('O remoto origin aponta para outro destino. Use o clone do Ajustador Excel.')


def remote_state(tag_ref):
    refs = dict(
        (ref, sha) for sha, ref in
        (line.split('\t') for line in output('ls-remote', '--refs', 'origin', BRANCH, tag_ref).splitlines())
    )
    if BRANCH not in refs:
        return refs
    git('fetch', '--no-tags', 'origin', BRANCH)
    # Usar o commit efetivamente obtido pelo fetch protege contra envios concorrentes.
    remote_head = output('rev-parse', 'FETCH_HEAD')
    refs[BRANCH] = remote_head
    result = git('merge-base', '--is-ancestor', remote_head, 'HEAD', capture=True, allow_failure=True)
    if result.returncode:
        raise PublishError('A main local precisa incorporar os commits do GitHub. Atualize ou use um clone atual antes de enviar.')
    return refs


def tracked_index():
    raw = git('diff', '--cached', '--no-renames', '--name-only', '-z', capture=True).stdout
    return set(raw.split('\x00')) - {''}


def stage_version():
    outside = tracked_index() - set(FILES)
    if outside:
        raise PublishError('Há arquivos fora do pacote preparados para commit. Revise com git status.')
    git('add', '--', *FILES)
    if tracked_index():
        git('diff', '--cached', '--stat')
        git('commit', '-m', f'Ajustador Excel v{VERSION}')
    return output('rev-parse', 'HEAD')


def publish(release):
    if not re.fullmatch(r'[0-9]+\.[0-9]+\.[0-9]+', VERSION):
        raise PublishError('A versão em version.py deve seguir o formato 1.0.1.')
    tag = f'v{VERSION}'
    tag_ref = f'refs/tags/{tag}'
    prepare_repository()
    refs = remote_state(tag_ref)
    if release and tag_ref in refs:
        raise PublishError(f'A tag {tag} já existe no GitHub. Para outra versão, aumente VERSION em version.py. Se o build falhou, reexecute o workflow em Actions.')
    local_tag = git('rev-parse', '--verify', f'{tag_ref}^{{commit}}', capture=True, allow_failure=True)
    if release and local_tag.returncode == 0:
        head = output('rev-parse', 'HEAD')
        if local_tag.stdout.strip() != head or output('status', '--porcelain', '--', *FILES):
            raise PublishError(f'A tag local {tag} é de outro estado do projeto. Revise a versão antes de publicar.')
    commit = stage_version()
    refs_to_push = [f'{BRANCH}:{BRANCH}']
    if release:
        if local_tag.returncode:
            git('tag', tag, commit)
        refs_to_push.append(f'{tag_ref}:{tag_ref}')
    git('push', '--atomic', '-u', 'origin', *refs_to_push)


def main():
    print(f'=== AJUSTADOR EXCEL v{VERSION} ===')
    print(f'Repositório: {REPOSITORY} | Branch: main')
    print('1 - Enviar o código e disparar a publicação do instalador')
    print('2 - Enviar somente o código')
    print('0 - Sair')
    choice = input('Escolha [0]: ').strip()
    if choice in {'', '0'}:
        return 0
    if choice not in {'1', '2'}:
        raise PublishError('Escolha uma das opções informadas.')
    publish(release=(choice == '1'))
    print('Envio concluído.')
    if choice == '1':
        print(f'Acompanhe a geração do instalador em https://github.com/{REPOSITORY}/actions')
        webbrowser.open(f'https://github.com/{REPOSITORY}/actions')
    return 0


if __name__ == '__main__':
    try:
        raise SystemExit(main())
    except (PublishError, OSError) as error:
        print(f'ERRO: {error}', file=sys.stderr)
        raise SystemExit(1)
