"""Histórico de execuções e publicação dos comprovantes na pasta de saída."""
import json
import os
import shutil
import tempfile
from contextlib import contextmanager
from pathlib import Path


class Historico:
    """Registro, por pasta de PDFs + pasta de saída, das entradas e arquivos gerados."""

    def __init__(self, arquivo):
        self.arquivo = Path(arquivo)
        self.dados = self.carregar()

    def carregar(self):
        try:
            if self.arquivo.exists():
                with self.arquivo.open('r', encoding='utf-8') as f:
                    history = json.load(f)
                    return history if isinstance(history, dict) else {}
        except Exception:
            pass
        return {}

    @contextmanager
    def bloquear(self):
        """Serializa alterações no histórico e na saída entre instâncias do extrator."""
        lock_path = self.arquivo.with_suffix('.lock')
        with lock_path.open('a+b') as lock:
            try:
                if os.name == 'nt':
                    import msvcrt
                    lock.seek(0)
                    msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
                else:
                    import fcntl
                    fcntl.flock(lock.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            except OSError as error:
                raise OSError("O histórico está em uso. Aguarde a outra execução terminar.") from error
            yield

    def salvar(self, history):
        """Atualiza o histórico sem deixar um JSON incompleto se a gravação falhar."""
        path = self.arquivo.resolve()
        temp_path = None
        try:
            with tempfile.NamedTemporaryFile(
                mode='w', encoding='utf-8', dir=path.parent, delete=False
            ) as f:
                temp_path = Path(f.name)
                json.dump(history, f, indent=2, ensure_ascii=False)
            temp_path.replace(path)
        finally:
            if temp_path is not None:
                temp_path.unlink(missing_ok=True)
        self.dados = history

    def limpar(self):
        """Invalida as execuções e mantém o registro de arquivos gerados."""
        with self.bloquear():
            history = {
                key: {**run, 'inputs': None}
                for key, run in self.carregar().items()
                if isinstance(run, dict) and 'files' in run
            }
            self.salvar(history)

    def publicar(self, out_dir, workspace, staged_files, report, previous, scope, inputs, resumo=None):
        """Troca as saídas registradas depois que toda a extração termina."""
        output = Path(out_dir)
        backup = Path(tempfile.mkdtemp(prefix='.extrator-backup-', dir=output))
        files = dict(previous.get('files', {}))
        old_names = [name for pdf in staged_files for name in files.pop(pdf, [])]
        if previous.get('report'):
            old_names.append(previous['report'])

        backups = {}
        published = []
        renomeados = {}

        def publish(source):
            relative = source.relative_to(workspace / 'results')
            target = output / relative
            if not target.parent.resolve().is_relative_to(output.resolve()):
                raise ValueError(f"Pasta de saída inválida: {target.parent}")
            target.parent.mkdir(parents=True, exist_ok=True)
            candidate = target
            suffix = 1
            while candidate.exists() or candidate.is_symlink():
                candidate = target.with_stem(f'{target.stem}_{suffix}')
                suffix += 1
            source.rename(candidate)
            published.append(candidate)
            final = candidate.relative_to(output).as_posix()
            renomeados[relative.as_posix()] = final
            return final

        try:
            for relative in old_names:
                target = output / relative
                if target.is_file() and not target.is_symlink() and target.resolve().is_relative_to(output.resolve()):
                    saved = backup / target.relative_to(output)
                    saved.parent.mkdir(parents=True, exist_ok=True)
                    target.rename(saved)
                    backups[target] = saved

            for pdf, sources in staged_files.items():
                files[pdf] = [publish(source) for source in sources]
            report_name = publish(report) if report else None
            if resumo is not None:
                for item in resumo.get('extraidos', []):
                    item['arquivo'] = renomeados.get(item['arquivo'], item['arquivo'])
            run = {'inputs': inputs, 'files': files, 'report': report_name}
            if resumo is not None:
                run['resumo'] = resumo
            self.salvar({**self.dados, scope: run})
        except Exception:
            try:
                for target in published:
                    target.unlink(missing_ok=True)
                for target, saved in backups.items():
                    saved.rename(target)
            except OSError as error:
                raise OSError(f"Falha ao recuperar as saídas anteriores. Cópia de recuperação: {backup}") from error
            shutil.rmtree(backup, ignore_errors=True)
            raise
        shutil.rmtree(backup, ignore_errors=True)
        return report_name
