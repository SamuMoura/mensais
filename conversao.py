"""Conversões temporárias necessárias para exportar modelos XLSB.

A gravação preservadora existente opera sobre o pacote OOXML XLSX. O formato
XLSB pode ser lido pelo Calamine, mas não pode ser editado por esse gravador.
Quando LibreOffice está disponível, este módulo cria uma cópia XLSX temporária
para a exportação. O arquivo original nunca é alterado.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
from pathlib import Path


class ConversaoFormatoError(RuntimeError):
    """Falha controlada ao converter um modelo para um formato gravável."""


def _candidatos_program_files() -> list[Path]:
    """Caminhos do instalador padrão do LibreOffice no Windows.

    O instalador não coloca o ``soffice.exe`` no PATH, então ``shutil.which``
    não o encontra mesmo com o LibreOffice instalado.
    """
    candidatos = []
    for variavel in ("ProgramFiles", "ProgramFiles(x86)"):
        base = os.environ.get(variavel)
        if base:
            candidatos.append(Path(base) / "LibreOffice" / "program" / "soffice.exe")
    return candidatos


def executavel_libreoffice() -> str | None:
    encontrado = shutil.which("libreoffice") or shutil.which("soffice")
    if encontrado:
        return encontrado
    for candidato in _candidatos_program_files():
        if candidato.is_file():
            return str(candidato)
    return None


def _comando_libreoffice(executavel: str, origem: Path, destino_dir: Path,
                         perfil_dir: Path) -> list[str]:
    """Monta o comando de conversão com um perfil de usuário isolado.

    Com o LibreOffice já aberto pelo usuário, ``--convert-to`` costuma terminar
    sem gerar o arquivo; um perfil temporário próprio evita esse conflito.
    """
    perfil = (Path(perfil_dir).resolve() / "lo_profile").as_uri()
    return [
        executavel,
        f"-env:UserInstallation={perfil}",
        "--headless",
        "--convert-to", "xlsx",
        "--outdir", str(destino_dir),
        str(origem),
    ]


def conversao_xlsb_disponivel() -> bool:
    return executavel_libreoffice() is not None or excel_com_disponivel()


def excel_com_disponivel() -> bool:
    """Informa se pywin32 e Excel COM estão disponíveis no Windows."""
    try:
        import win32com.client  # noqa: F401
    except (ImportError, ModuleNotFoundError):
        return False
    return callable(getattr(win32com.client, "DispatchEx", None))


def _converter_com_excel(origem: Path, esperado: Path) -> bool:
    """Converte via Excel instalado, sem exibir janelas ao usuário."""
    try:
        import win32com.client
    except (ImportError, ModuleNotFoundError):
        return False

    excel = None
    livro = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        livro = excel.Workbooks.Open(str(origem), UpdateLinks=0, ReadOnly=True)
        # 51 = xlOpenXMLWorkbook (.xlsx), sem macros.
        livro.SaveAs(str(esperado), FileFormat=51)
        return esperado.is_file()
    except Exception:
        return False
    finally:
        if livro is not None:
            try:
                livro.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass


def converter_xlsb_para_xlsx(caminho: str | Path, diretorio_destino: str | Path) -> Path:
    """Converte *caminho* para XLSX em *diretorio_destino* e devolve o novo caminho."""
    origem = Path(caminho).expanduser().resolve()
    destino_dir = Path(diretorio_destino).expanduser().resolve()
    if origem.suffix.lower() != ".xlsb":
        return origem
    if not origem.is_file():
        raise ConversaoFormatoError(f"Modelo XLSB não encontrado: {origem}")
    executavel = executavel_libreoffice()
    if not executavel:
        raise ConversaoFormatoError(
            "Não foi possível exportar o modelo XLSB: LibreOffice não está instalado. "
            "Salve uma cópia .xlsx do modelo ou instale LibreOffice."
        )
    destino_dir.mkdir(parents=True, exist_ok=True)
    esperado = destino_dir / f"{origem.stem}.xlsx"
    if _converter_com_excel(origem, esperado):
        return esperado
    try:
        with tempfile.TemporaryDirectory(prefix="automacao_lo_perfil_",
                                         ignore_cleanup_errors=True) as perfil_dir:
            comando = _comando_libreoffice(executavel, origem, destino_dir, Path(perfil_dir))
            processo = subprocess.run(
                comando,
                check=False,
                capture_output=True,
                text=True,
                timeout=600,
            )
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise ConversaoFormatoError(
            f"Falha ao executar a conversão temporária do modelo XLSB: {type(exc).__name__}."
        ) from exc
    if processo.returncode != 0 or not esperado.is_file():
        detalhes = (processo.stderr or processo.stdout or "sem detalhes").strip()
        raise ConversaoFormatoError(
            "LibreOffice não conseguiu converter o modelo XLSB para XLSX. "
            f"Detalhes: {detalhes[:500]}"
        )
    return esperado


def diretorio_temporario() -> tempfile.TemporaryDirectory:
    """Fornece um diretório temporário para a conversão durante uma gravação."""
    return tempfile.TemporaryDirectory(prefix="automacao_relatorios_")
