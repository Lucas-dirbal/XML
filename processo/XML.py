import locale
import os
import re
import shutil
import smtplib
import subprocess
import sys
import json
from decimal import Decimal, ROUND_HALF_UP
from datetime import date, datetime
from email.message import EmailMessage
from pathlib import Path
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile

import fdb
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from rich.console import Console
from rich.progress import BarColumn, MofNCompleteColumn, Progress, SpinnerColumn, TaskProgressColumn, TextColumn, TimeElapsedColumn
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

CURRENT_DIR = Path(__file__).resolve().parent
if str(CURRENT_DIR) not in sys.path:
    sys.path.insert(0, str(CURRENT_DIR))

from listar_empresas_backup_monitor import (
    FIREBIRD_CHARSET as GERENCIADOR_FIREBIRD_CHARSET,
    FIREBIRD_PASSWORD as GERENCIADOR_FIREBIRD_PASSWORD,
    FIREBIRD_USER as GERENCIADOR_FIREBIRD_USER,
    preparar_snapshot_local_banco,
    resolver_caminho_gerenciador,
)


BASE_DIR = Path(__file__).resolve().parent
ROOT_DIR = BASE_DIR.parent

XML_TEMP_DIR_ENV = "XML_TEMP_DIR"
PASTA_TEMP_BASE = BASE_DIR / "tempBD"


def nome_pasta_temp_execucao() -> str:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    return f"_execucao_{timestamp}_{os.getpid()}"


def resolver_pasta_temp_execucao() -> Path:
    caminho_configurado = os.getenv(XML_TEMP_DIR_ENV, "").strip()
    if not caminho_configurado:
        return PASTA_TEMP_BASE / nome_pasta_temp_execucao()

    caminho = Path(caminho_configurado)
    if not caminho.is_absolute():
        caminho = (BASE_DIR / caminho).resolve()
    return caminho

PASTA_ZIPS = BASE_DIR / "BasesZip"
PASTA_TEMP = resolver_pasta_temp_execucao()
PASTA_SAIDA_ENVIO = BASE_DIR / "saida_envio"
PASTA_MONITOR = BASE_DIR / "monitor_data"
ARQUIVO_STATUS_MONITOR = PASTA_MONITOR / "status.json"
ARQUIVO_RELATORIO_TXT = BASE_DIR / "relatorio_xml_mes_passado.txt"
ARQUIVO_RELATORIO_XLSX = BASE_DIR / "relatorio_xml_mes_passado.xlsx"

FIREBIRD_BIN = Path(r"C:\Program Files\Firebird\Firebird_2_5\bin")
CAMINHO_GBAK = FIREBIRD_BIN / "gbak.exe"
CAMINHO_ISQL = FIREBIRD_BIN / "isql.exe"

FIREBIRD_USER = os.getenv("FIREBIRD_USER", "SYSDBA")
FIREBIRD_PASSWORD = os.getenv("FIREBIRD_PASSWORD", "masterkey")
ENCODING_SISTEMA = locale.getpreferredencoding(False) or "utf-8"
CHARSET_FIREBIRD = os.getenv("FIREBIRD_CHARSET", "WIN1252")
EMAIL_DESTINO_TESTE = os.getenv("EMAIL_DESTINO_TESTE", "")
SMTP_HOST = os.getenv("SMTP_HOST", "smtps.uhserver.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "465"))
SMTP_USER = os.getenv("SMTP_USER", "xml@interfacesi.com.br")
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD", "Inter@2026")
SMTP_SENDER = os.getenv("SMTP_SENDER", SMTP_USER)
SMTP_USE_TLS = os.getenv("SMTP_USE_TLS", "yes").lower() in {"1", "true", "yes", "sim"}
SMTP_USE_SSL = os.getenv("SMTP_USE_SSL", "").lower() in {"1", "true", "yes", "sim"}
LIMPAR_PROCESSADOS_ANTERIORES = os.getenv("LIMPAR_PROCESSADOS_ANTERIORES", "yes").lower() in {"1", "true", "yes", "sim"}

if not SMTP_USE_SSL and SMTP_PORT == 465:
    SMTP_USE_SSL = True

COR_TITULO = "1F4E78"
COR_CABECALHO = "D9EAF7"
COR_BORDA = "B7C9D6"
COR_VERDE = "E2F0D9"
COR_AMARELO = "FFF2CC"
COR_VERMELHO = "FCE4D6"
COR_CINZA = "F3F6F8"

STATUS_NFE_AUTORIZADA = "AUTORIZADA"
STATUS_NFE_CANCELADA = "CANCELADA"
STATUS_NFE_EM_DIGITACAO = "EM DIGITAÇÃO"
STATUS_NFE_INUTILIZADA = "INUTILIZADA"
STATUS_NFE_DENEGADA = "DENEGADA"

STATUS_NFCE_AUTORIZADA = "AUTORIZADA"
STATUS_NFCE_AGUARDANDO = "AGUARDANDO"
STATUS_NFCE_CANCELADA = "CANCELADA"
STATUS_NFCE_EM_DIGITACAO = "EM DIGITAÇÃO"
STATUS_NFCE_INUTILIZADA = "INUTILIZADA"

STATUSS_NFE_ENVIO = (
    STATUS_NFE_AUTORIZADA,
    STATUS_NFE_CANCELADA,
    STATUS_NFE_INUTILIZADA,
    STATUS_NFE_DENEGADA,
)

STATUSS_NFCE_ENVIO = (
    STATUS_NFCE_AUTORIZADA,
    STATUS_NFCE_CANCELADA,
    STATUS_NFCE_INUTILIZADA,
)

STATUS_CTE_AUTORIZADO = "AUTORIZADO"
STATUS_CTE_CANCELADO = "CANCELADO"
STATUS_CTE_INUTILIZADO = "INUTILIZADO"
STATUS_CTE_DENEGADO = "DENEGADO"

STATUSS_CTE_ENVIO = (
    STATUS_CTE_AUTORIZADO,
    STATUS_CTE_CANCELADO,
    STATUS_CTE_INUTILIZADO,
    STATUS_CTE_DENEGADO,
)

DOCUMENTOS_ENVIO_ORDEM = ("nfe", "nfce", "cte", "nf_entrada")
DOCUMENTO_LABELS_ENVIO = {
    "nfe": "NFe",
    "nfce": "NFCe",
    "cte": "CTe",
    "nf_entrada": "NF Entrada (Inotas)",
}
DOCUMENTO_PASTAS_ENVIO = {
    "nfe": "NFe",
    "nfce": "NFCe",
    "cte": "CTe",
    "nf_entrada": "NF Entrada (Inotas)",
}
DOCUMENTOS_ENVIO_LEGADO = ("nfe", "nfce")

ACAO_PODE_ENVIAR = "Pode seguir com o envio do XML"
STATUS_RESULTADO_PODE_ENVIAR = "PODE_ENVIAR"
STATUS_RESULTADO_NAO_PODE_ENVIAR = "NAO_PODE_ENVIAR"


class BarraProgresso:
    def __init__(self, on_update=None) -> None:
        self.total = 0
        self.atual = 0
        self.status = "Aguardando inicio"
        self.console = Console()
        self.on_update = on_update
        self.progress = Progress(
            SpinnerColumn(style="bold cyan"),
            TextColumn("[bold #1F4E78]{task.description}"),
            BarColumn(
                bar_width=32,
                style="#D9EAF7",
                complete_style="#1F4E78",
                finished_style="#1F4E78",
                pulse_style="#D89A2B",
            ),
            TaskProgressColumn(),
            MofNCompleteColumn(),
            TextColumn("[dim]•[/dim]"),
            TimeElapsedColumn(),
            console=self.console,
            transient=False,
            expand=False,
        )
        self.task_id: int | None = None
        self.iniciado = False

    def _garantir_iniciado(self) -> None:
        if self.iniciado:
            return
        self.progress.start()
        self.task_id = self.progress.add_task(self.status, total=max(self.total, 1), completed=self.atual)
        self.iniciado = True

    def _renderizar(self) -> None:
        if self.total <= 0:
            return
        self._garantir_iniciado()
        assert self.task_id is not None
        self.progress.update(
            self.task_id,
            description=self.status,
            total=max(self.total, 1),
            completed=min(self.atual, max(self.total, 1)),
            refresh=True,
        )
        self._notificar()

    def _notificar(self) -> None:
        if self.on_update:
            self.on_update(self.snapshot())

    def snapshot(self) -> dict[str, object]:
        percentual = 0.0
        if self.total > 0:
            percentual = round((self.atual / self.total) * 100, 1)
        return {
            "atual": self.atual,
            "total": self.total,
            "percentual": percentual,
            "status": self.status,
        }

    def adicionar_total(self, quantidade: int) -> None:
        if quantidade <= 0:
            return
        self.total += quantidade
        self._renderizar()

    def ajustar_total(self, diferenca: int) -> None:
        if diferenca == 0:
            return
        self.total = max(self.atual, self.total + diferenca)
        self._renderizar()

    def definir_status(self, status: str) -> None:
        self.status = status
        self._renderizar()

    def avancar(self, quantidade: int = 1, status: str | None = None) -> None:
        if status is not None:
            self.status = status
        self.atual += quantidade
        if self.total > 0:
            self.atual = min(self.atual, self.total)
        self._renderizar()

    def escrever_linha(self, mensagem: str) -> None:
        if self.iniciado:
            self.progress.console.print(mensagem)
            self._renderizar()
            return
        self.console.print(mensagem)

    def finalizar(self, status: str | None = None) -> None:
        if status is not None:
            self.status = status
        if self.total > 0:
            self.atual = self.total
        self._renderizar()
        if self.iniciado:
            self.progress.stop()
        self.iniciado = False
        self.task_id = None


def configurar_saida() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")


def primeiro_dia_mes_atual(referencia: date | None = None) -> date:
    referencia = referencia or date.today()
    return referencia.replace(day=1)


def periodo_mes_passado(referencia: date | None = None) -> tuple[date, date]:
    inicio_mes_atual = primeiro_dia_mes_atual(referencia)
    fim_mes_passado = inicio_mes_atual
    ultimo_dia_mes_passado = inicio_mes_atual.fromordinal(inicio_mes_atual.toordinal() - 1)
    inicio_mes_passado = ultimo_dia_mes_passado.replace(day=1)
    return inicio_mes_passado, fim_mes_passado


def formatar_data_br(data_valor: date) -> str:
    return data_valor.strftime("%d-%m-%Y")


def formatar_data_hora_br(data_valor: datetime) -> str:
    return data_valor.strftime("%d-%m-%Y %H:%M:%S")


def normalizar_valor_monetario(valor: Decimal | float | int | str | None) -> Decimal:
    if valor in (None, ""):
        return Decimal("0.00")
    if isinstance(valor, Decimal):
        decimal_valor = valor
    else:
        decimal_valor = Decimal(str(valor))
    return decimal_valor.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def serializar_valor_monetario(valor: Decimal | float | int | str | None) -> str:
    return f"{normalizar_valor_monetario(valor):.2f}"


def formatar_valor_monetario_br(valor: Decimal | float | int | str | None) -> str:
    decimal_valor = normalizar_valor_monetario(valor)
    texto = f"{decimal_valor:,.2f}"
    return f"R$ {texto.replace(',', 'X').replace('.', ',').replace('X', '.')}"


def formatar_cnpj(cnpj: str) -> str:
    numeros = re.sub(r"\D", "", cnpj or "")
    if len(numeros) != 14:
        return cnpj or "-"
    return f"{numeros[:2]}.{numeros[2:5]}.{numeros[5:8]}/{numeros[8:12]}-{numeros[12:]}"


def extrair_codigo_backup(nome_backup: str) -> str:
    codigo_bruto = Path(nome_backup).stem.split("_", 1)[0].strip()
    codigo_numerico = re.sub(r"\D", "", codigo_bruto)
    if codigo_numerico:
        return str(int(codigo_numerico))
    return codigo_bruto.lstrip("0") or codigo_bruto


def caminho_relativo_monitor(caminho: str | Path) -> str:
    caminho_path = Path(caminho)
    if not caminho_path.is_absolute():
        caminho_path = (BASE_DIR / caminho_path).resolve()
    return str(caminho_path.relative_to(ROOT_DIR)).replace("\\", "/")


def salvar_status_monitor(status_monitor: dict[str, object]) -> None:
    PASTA_MONITOR.mkdir(parents=True, exist_ok=True)
    status_monitor["atualizado_em"] = formatar_data_hora_br(datetime.now())
    ARQUIVO_STATUS_MONITOR.write_text(
        json.dumps(status_monitor, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def criar_status_monitor(inicio: date, fim: date) -> dict[str, object]:
    status_monitor: dict[str, object] = {
        "status_execucao": "executando",
        "mensagem": "Iniciando processamento",
        "iniciado_em": formatar_data_hora_br(datetime.now()),
        "atualizado_em": formatar_data_hora_br(datetime.now()),
        "finalizado_em": "",
        "periodo": {
            "inicio": formatar_data_br(inicio),
            "fim": formatar_data_br(fim.fromordinal(fim.toordinal() - 1)),
        },
        "progresso": {
            "atual": 0,
            "total": 0,
            "percentual": 0.0,
            "status": "Aguardando inicio",
        },
        "resumo_geral": {
            "bases_encontradas": 0,
            "bases_processadas": 0,
            "bases_aptas_envio": 0,
            "bases_bloqueadas": 0,
            "bases_sem_email": 0,
        },
        "arquivos": {
            "relatorio_txt": "",
            "relatorio_xlsx": "",
        },
        "bases": [],
        "detalhes_bloqueios": [],
        "resultados": [],
        "envios": [],
    }
    salvar_status_monitor(status_monitor)
    return status_monitor


def atualizar_progresso_monitor(status_monitor: dict[str, object], snapshot: dict[str, object]) -> None:
    status_monitor["mensagem"] = str(snapshot.get("status", ""))
    status_monitor["progresso"] = snapshot
    salvar_status_monitor(status_monitor)


def atualizar_resumo_geral_monitor(
    status_monitor: dict[str, object],
    resumo: list[dict[str, str]],
    detalhes: list[dict[str, str]],
    resultados_empresas: list[dict[str, str]],
) -> None:
    resumo_geral = status_monitor["resumo_geral"]  # type: ignore[index]
    assert isinstance(resumo_geral, dict)
    resumo_geral["bases_processadas"] = len(resumo)
    resumo_geral["bases_aptas_envio"] = sum(1 for item in resumo if item["acao_recomendada"] == ACAO_PODE_ENVIAR)
    resumo_geral["bases_bloqueadas"] = sum(1 for item in resumo if int(item["quantidade_bloqueios_envio"]) > 0)
    resumo_geral["bases_sem_email"] = sum(1 for item in resumo if item["possui_email_contador"] == "NAO")
    status_monitor["bases"] = resumo
    status_monitor["detalhes_bloqueios"] = detalhes
    status_monitor["resultados"] = resultados_empresas
    status_monitor["envios"] = []
    salvar_status_monitor(status_monitor)


def validar_ferramentas_firebird() -> None:
    faltando = [str(caminho) for caminho in (CAMINHO_GBAK, CAMINHO_ISQL) if not caminho.exists()]
    if faltando:
        raise FileNotFoundError(
            "Ferramentas do Firebird nao encontradas. Verifique estes caminhos:\n"
            + "\n".join(faltando)
        )


def _resolver_relativo_root(caminho: Path) -> str:
    try:
        return str(caminho.relative_to(ROOT_DIR)).replace("\\", "/")
    except ValueError:
        return str(caminho)


def _corrigir_permissao_remocao(func, caminho, exc_info) -> None:
    try:
        os.chmod(caminho, 0o700)
        func(caminho)
    except OSError:
        raise exc_info[1]


def remover_caminho_processado(caminho: Path) -> None:
    if not caminho.exists():
        return

    if caminho.is_symlink() or caminho.is_file():
        caminho.unlink()
        return

    shutil.rmtree(caminho, onerror=_corrigir_permissao_remocao)


def limpar_execucoes_temp_antigas() -> tuple[list[str], list[str]]:
    if PASTA_TEMP.parent != PASTA_TEMP_BASE or not PASTA_TEMP_BASE.exists():
        return [], []

    removidos: list[str] = []
    avisos: list[str] = []
    pasta_temp_atual = PASTA_TEMP.resolve(strict=False)

    for item in sorted(PASTA_TEMP_BASE.iterdir()):
        if item.resolve(strict=False) == pasta_temp_atual:
            continue

        try:
            remover_caminho_processado(item)
            removidos.append(_resolver_relativo_root(item))
        except OSError as erro:
            avisos.append(f"Nao foi possivel remover {_resolver_relativo_root(item)}: {erro}")

    return removidos, avisos


def limpar_processados_anteriores(barra_progresso: BarraProgresso | None = None) -> list[str]:
    itens_removidos: list[str] = []
    avisos_limpeza: list[str] = []

    removidos_execucoes_antigas, avisos_execucoes_antigas = limpar_execucoes_temp_antigas()
    itens_removidos.extend(removidos_execucoes_antigas)
    avisos_limpeza.extend(avisos_execucoes_antigas)

    for pasta in (PASTA_TEMP, PASTA_SAIDA_ENVIO):
        if not pasta.exists():
            continue
        remover_caminho_processado(pasta)
        itens_removidos.append(_resolver_relativo_root(pasta))

    for arquivo in (ARQUIVO_RELATORIO_TXT, ARQUIVO_RELATORIO_XLSX):
        if not arquivo.exists():
            continue
        remover_caminho_processado(arquivo)
        itens_removidos.append(_resolver_relativo_root(arquivo))

    if barra_progresso:
        if itens_removidos:
            barra_progresso.escrever_linha("Arquivos gerados anteriormente removidos:")
            for item in itens_removidos:
                barra_progresso.escrever_linha(f"- {item}")
        else:
            barra_progresso.escrever_linha("Nenhum arquivo processado anterior encontrado para limpeza.")
        for aviso in avisos_limpeza:
            barra_progresso.escrever_linha(f"Aviso: {aviso}")

    return itens_removidos


def descompactar_zips(
    pasta_origem: Path = PASTA_ZIPS,
    pasta_destino: Path = PASTA_TEMP,
    barra_progresso: BarraProgresso | None = None,
) -> list[Path]:
    if not pasta_origem.is_dir():
        if barra_progresso:
            barra_progresso.escrever_linha(f"Pasta de origem nao encontrada: {pasta_origem}")
        else:
            print(f"Pasta de origem nao encontrada: {pasta_origem}")
        return []

    pasta_destino.mkdir(parents=True, exist_ok=True)
    arquivos_zip = sorted(pasta_origem.glob("*.zip"))

    if not arquivos_zip:
        if barra_progresso:
            barra_progresso.escrever_linha(f"Nenhum arquivo .zip encontrado em {pasta_origem}")
        else:
            print(f"Nenhum arquivo .zip encontrado em {pasta_origem}")
        return []

    destinos: list[Path] = []
    if not barra_progresso:
        print(f"\nDescompactando arquivos de {pasta_origem} para {pasta_destino}...")

    for indice, caminho_zip in enumerate(arquivos_zip, start=1):
        if barra_progresso:
            barra_progresso.definir_status(f"Descompactando ZIP {indice}/{len(arquivos_zip)}: {caminho_zip.name}")
        destino_zip = pasta_destino / caminho_zip.stem
        destino_zip.mkdir(parents=True, exist_ok=True)

        if any(destino_zip.iterdir()):
            destinos.append(destino_zip)
            if barra_progresso:
                barra_progresso.avancar()
            else:
                print(f"- {caminho_zip.name} -> {destino_zip} (ja descompactado)")
            continue

        with ZipFile(caminho_zip, "r") as zip_ref:
            zip_ref.extractall(destino_zip)

        destinos.append(destino_zip)
        if barra_progresso:
            barra_progresso.avancar()
        else:
            print(f"- {caminho_zip.name} -> {destino_zip}")

    return destinos


def encontrar_fbks(pasta_base: Path = PASTA_TEMP) -> list[Path]:
    if not pasta_base.exists():
        return []

    arquivos_fbk: list[Path] = []
    vistos: set[str] = set()

    for caminho in sorted(pasta_base.rglob("*")):
        if not caminho.is_file() or caminho.suffix.lower() != ".fbk":
            continue

        chave = str(caminho.resolve()).lower()
        if chave in vistos:
            continue

        vistos.add(chave)
        arquivos_fbk.append(caminho)

    return arquivos_fbk


def caminho_marcador_restauracao(caminho_fdb: Path) -> Path:
    return caminho_fdb.with_suffix(".restore.json")


def salvar_marcador_restauracao(caminho_fbk: Path, caminho_fdb: Path, modo: str) -> None:
    caminho_marcador_restauracao(caminho_fdb).write_text(
        json.dumps(
            {
                "backup": caminho_fbk.name,
                "banco_restaurado": caminho_fdb.name,
                "modo": modo,
                "restaurado_em": datetime.now().isoformat(timespec="seconds"),
            },
            ensure_ascii=False,
            indent=2,
        )
        + "\n",
        encoding="utf-8",
    )


def remover_artefatos_restauracao(caminho_fdb: Path) -> None:
    for caminho in (caminho_fdb, caminho_marcador_restauracao(caminho_fdb)):
        if caminho.exists():
            caminho.unlink()


def banco_restaurado_acessivel(caminho_fdb: Path) -> bool:
    try:
        linhas = executar_isql(
            caminho_fdb,
            """
set heading off;
set list off;
select 1
from rdb$database;
quit;
""",
        )
    except Exception:
        return False

    return bool(linhas and linhas[0] == "1")


def erro_restauracao_permita_indices_inativos(mensagem: str) -> bool:
    mensagem_normalizada = mensagem.lower()
    return (
        "violation of primary or unique key constraint" in mensagem_normalizada
        or "problematic key value" in mensagem_normalizada
    )


def executar_restauracao_gbak(
    caminho_fbk: Path,
    caminho_fdb: Path,
    opcoes_restauracao: list[str] | None = None,
) -> subprocess.CompletedProcess[str]:
    comando = [
        str(CAMINHO_GBAK),
        "-c",
        *(opcoes_restauracao or []),
        "-user",
        FIREBIRD_USER,
        "-pas",
        FIREBIRD_PASSWORD,
        str(caminho_fbk),
        str(caminho_fdb),
    ]

    return subprocess.run(
        comando,
        capture_output=True,
        text=True,
        encoding=ENCODING_SISTEMA,
        errors="replace",
        check=False,
    )


def restaurar_fbk(caminho_fbk: Path, barra_progresso: BarraProgresso | None = None) -> Path:
    caminho_fdb = caminho_fbk.with_suffix(".FDB")
    marcador_restauracao = caminho_marcador_restauracao(caminho_fdb)

    if caminho_fdb.exists():
        if marcador_restauracao.exists() and banco_restaurado_acessivel(caminho_fdb):
            if not barra_progresso:
                print(f"\nBanco ja restaurado: {caminho_fdb}")
            return caminho_fdb

        if not barra_progresso:
            print(f"\nRemovendo restauracao parcial anterior: {caminho_fdb}")
        remover_artefatos_restauracao(caminho_fdb)

    if not barra_progresso:
        print(f"\nRestaurando backup: {caminho_fbk.name}")

    resultado = executar_restauracao_gbak(caminho_fbk, caminho_fdb)

    if resultado.returncode != 0:
        mensagem = (resultado.stderr or resultado.stdout).strip() or "Erro desconhecido ao restaurar backup."
        remover_artefatos_restauracao(caminho_fdb)

        if erro_restauracao_permita_indices_inativos(mensagem):
            if barra_progresso:
                barra_progresso.definir_status(
                    f"Repetindo restauracao com indices inativos: {caminho_fbk.name}"
                )
            else:
                print("Falha por conflito de chave/indice. Tentando restaurar com indices inativos...")

            resultado_inativo = executar_restauracao_gbak(caminho_fbk, caminho_fdb, ["-i"])
            if resultado_inativo.returncode == 0 and banco_restaurado_acessivel(caminho_fdb):
                salvar_marcador_restauracao(caminho_fbk, caminho_fdb, "indices_inativos")
                if not barra_progresso:
                    print(f"Banco restaurado com indices inativos em: {caminho_fdb}")
                return caminho_fdb

            mensagem_inativa = (
                (resultado_inativo.stderr or resultado_inativo.stdout).strip()
                or "Erro desconhecido ao restaurar backup com indices inativos."
            )
            remover_artefatos_restauracao(caminho_fdb)
            raise RuntimeError(
                f"Falha ao restaurar {caminho_fbk.name}: {mensagem}\n"
                f"Tentativa com indices inativos tambem falhou: {mensagem_inativa}"
            )

        raise RuntimeError(f"Falha ao restaurar {caminho_fbk.name}: {mensagem}")

    if not banco_restaurado_acessivel(caminho_fdb):
        remover_artefatos_restauracao(caminho_fdb)
        raise RuntimeError(
            f"Falha ao restaurar {caminho_fbk.name}: a base criada nao ficou acessivel apos o restore."
        )

    salvar_marcador_restauracao(caminho_fbk, caminho_fdb, "padrao")
    if not barra_progresso:
        print(f"Banco restaurado em: {caminho_fdb}")
    return caminho_fdb


def limpar_saida_isql(texto: str) -> list[str]:
    linhas_limpas: list[str] = []

    for linha in texto.replace("\r", "").split("\n"):
        linha = re.sub(r"\b(?:SQL>|CON>)\s*", "", linha).strip()
        if not linha or linha.startswith("Database:"):
            continue
        linhas_limpas.append(linha)

    return linhas_limpas


def executar_isql(caminho_fdb: Path, sql: str) -> list[str]:
    comando = [
        str(CAMINHO_ISQL),
        "-q",
        "-user",
        FIREBIRD_USER,
        "-password",
        FIREBIRD_PASSWORD,
        str(caminho_fdb),
    ]

    resultado = subprocess.run(
        comando,
        input=sql,
        capture_output=True,
        text=True,
        encoding=ENCODING_SISTEMA,
        errors="replace",
        check=False,
    )

    if resultado.returncode != 0:
        mensagem = (resultado.stderr or resultado.stdout).strip() or "Erro desconhecido ao executar consulta."
        raise RuntimeError(f"Falha ao consultar {caminho_fdb.name}: {mensagem}")

    return limpar_saida_isql(resultado.stdout)


def conectar_firebird(caminho_fdb: Path) -> fdb.Connection:
    return fdb.connect(
        dsn=str(caminho_fdb),
        user=FIREBIRD_USER,
        password=FIREBIRD_PASSWORD,
        charset=CHARSET_FIREBIRD,
    )


def nome_arquivo_xml(tipo_documento: str, numero: str, data_emissao: str, chave: str, sufixo: str = "") -> str:
    base = chave.strip() if chave else f"{tipo_documento}_{numero}_{data_emissao}"
    base = re.sub(r"[^A-Za-z0-9_-]", "_", base)
    return f"{base}{sufixo}.xml"


def normalizar_nome_arquivo_envio(nome: str) -> str:
    texto = re.sub(r'[<>:"/\\|?*]+', " ", (nome or "").strip())
    texto = re.sub(r"\s+", " ", texto).strip(" .")
    return texto or "Empresa"


def normalizar_destinatarios_email(destinatarios: str | list[str] | tuple[str, ...]) -> list[str]:
    if isinstance(destinatarios, (list, tuple)):
        origem = ",".join(str(item or "").strip() for item in destinatarios if str(item or "").strip())
    else:
        origem = str(destinatarios or "").strip()

    partes = re.split(r"[;,]+", origem)
    normalizados: list[str] = []
    vistos: set[str] = set()
    for parte in partes:
        email = parte.strip()
        chave = email.lower()
        if not email or chave in vistos:
            continue
        vistos.add(chave)
        normalizados.append(email)
    return normalizados


def flag_documento_habilitado(valor: object) -> bool:
    return str(valor or "").strip().upper() == "S"


def montar_documentos_configurados_texto(
    nfe: object,
    nfce: object,
    cte: object,
    nf_entrada: object,
) -> str:
    documentos: list[str] = []
    if flag_documento_habilitado(nfe):
        documentos.append(DOCUMENTO_LABELS_ENVIO["nfe"])
    if flag_documento_habilitado(nfce):
        documentos.append(DOCUMENTO_LABELS_ENVIO["nfce"])
    if flag_documento_habilitado(cte):
        documentos.append(DOCUMENTO_LABELS_ENVIO["cte"])
    if flag_documento_habilitado(nf_entrada):
        documentos.append(DOCUMENTO_LABELS_ENVIO["nf_entrada"])
    return " | ".join(documentos)


def consultar_documentos_configurados_gerenciador(
    codigos_empresas: list[str],
) -> tuple[dict[str, dict[str, str]], str]:
    codigos: list[str] = []
    vistos: set[str] = set()
    for codigo in codigos_empresas:
        codigo_limpo = re.sub(r"\D", "", str(codigo or ""))
        if not codigo_limpo:
            continue
        codigo_normalizado = str(int(codigo_limpo))
        if codigo_normalizado in vistos:
            continue
        vistos.add(codigo_normalizado)
        codigos.append(codigo_normalizado)

    if not codigos:
        return {}, ""

    try:
        caminho_origem = resolver_caminho_gerenciador()
        caminho_snapshot = preparar_snapshot_local_banco(caminho_origem)
        placeholders = ",".join("?" for _ in codigos)
        sql = f"""
            select
                cast(t001.t001_nr_codigo_cliente as varchar(20)) as codigo_cliente,
                coalesce(trim(t001.t001_ca_nome), '') as nome_empresa,
                coalesce(trim(t003.t003_ca_nfe), '') as nfe,
                coalesce(trim(t003.t003_ca_nfce), '') as nfce,
                coalesce(trim(t003.t003_ca_cte), '') as cte,
                coalesce(trim(t003.t003_ca_nf_entrada), '') as nf_entrada,
                t003.t003_dt_registro,
                t003.t003_hr_registro
            from t001_clientes t001
            left join t003_registros t003
                on t003.t001_nr_codigo = t001.t001_nr_codigo
            where cast(t001.t001_nr_codigo_cliente as varchar(20)) in ({placeholders})
            order by
                t001.t001_nr_codigo_cliente,
                t003.t003_dt_registro desc,
                t003.t003_hr_registro desc,
                t003.t003_nr_codigo desc
        """

        documentos_por_codigo: dict[str, dict[str, str]] = {}
        with fdb.connect(
            dsn=str(caminho_snapshot),
            user=GERENCIADOR_FIREBIRD_USER,
            password=GERENCIADOR_FIREBIRD_PASSWORD,
            charset=GERENCIADOR_FIREBIRD_CHARSET,
        ) as conexao:
            cursor = conexao.cursor()
            cursor.execute(sql, codigos)
            for (
                codigo_cliente,
                nome_empresa,
                nfe,
                nfce,
                cte,
                nf_entrada,
                data_registro,
                hora_registro,
            ) in cursor.fetchall():
                codigo = str(codigo_cliente or "").strip()
                if not codigo or codigo in documentos_por_codigo:
                    continue

                texto_documentos = montar_documentos_configurados_texto(nfe, nfce, cte, nf_entrada)
                if not texto_documentos and not data_registro and not hora_registro:
                    continue

                documentos_por_codigo[codigo] = {
                    "documentos_configurados": texto_documentos or "Sem Movimentacao",
                    "documento_nfe": "S" if flag_documento_habilitado(nfe) else "N",
                    "documento_nfce": "S" if flag_documento_habilitado(nfce) else "N",
                    "documento_cte": "S" if flag_documento_habilitado(cte) else "N",
                    "documento_nf_entrada": "S" if flag_documento_habilitado(nf_entrada) else "N",
                    "documentos_configurados_origem": "gerenciador",
                    "nome_empresa_gerenciador": str(nome_empresa or "").strip(),
                }

        return documentos_por_codigo, ""
    except Exception as erro:
        return {}, str(erro)


def documentos_habilitados_para_envio(resumo_item: dict[str, str]) -> list[str]:
    documentos = [
        chave
        for chave in DOCUMENTOS_ENVIO_ORDEM
        if flag_documento_habilitado(resumo_item.get(f"documento_{chave}", ""))
    ]
    if documentos:
        return documentos

    codigo_empresa = (
        str(resumo_item.get("codigo_empresa", "")).strip()
        or str(resumo_item.get("codigo_empresa_base", "")).strip()
        or extrair_codigo_backup(str(resumo_item.get("backup", "")))
    )
    if codigo_empresa:
        documentos_gerenciador, _ = consultar_documentos_configurados_gerenciador([codigo_empresa])
        dados_documentos = documentos_gerenciador.get(codigo_empresa, {})
        if dados_documentos:
            resumo_item.update(dados_documentos)
            documentos = [
                chave
                for chave in DOCUMENTOS_ENVIO_ORDEM
                if flag_documento_habilitado(resumo_item.get(f"documento_{chave}", ""))
            ]
            if documentos:
                return documentos

    texto_documentos = str(resumo_item.get("documentos_configurados", "")).strip().lower()
    if "sem movimentacao" in texto_documentos:
        return []

    inferidos: list[str] = []
    if "nfe" in texto_documentos:
        inferidos.append("nfe")
    if "nfce" in texto_documentos:
        inferidos.append("nfce")
    if "cte" in texto_documentos:
        inferidos.append("cte")
    if "inotas" in texto_documentos or "entrada" in texto_documentos:
        inferidos.append("nf_entrada")
    if inferidos:
        return inferidos

    return list(DOCUMENTOS_ENVIO_LEGADO)


def descrever_documentos_envio(documentos_habilitados: list[str]) -> str:
    if not documentos_habilitados:
        return "Nenhum documento configurado"
    return ", ".join(DOCUMENTO_LABELS_ENVIO[chave] for chave in documentos_habilitados)


def salvar_blob_xml(caminho_arquivo: Path, conteudo: bytes | None) -> bool:
    if not conteudo:
        return False

    caminho_arquivo.parent.mkdir(parents=True, exist_ok=True)
    caminho_arquivo.write_bytes(conteudo if isinstance(conteudo, (bytes, bytearray)) else bytes(conteudo))
    return True


def detectar_tabela_fazenda(caminho_fdb: Path) -> str:
    sql = """
set heading off;
set list off;
select first 1 trim(r.RDB$RELATION_NAME)
from RDB$RELATIONS r
where r.RDB$SYSTEM_FLAG = 0
  and upper(trim(r.RDB$RELATION_NAME)) containing 'T004_FAZENDA'
order by 1;
quit;
"""
    linhas = executar_isql(caminho_fdb, sql)
    if not linhas:
        raise RuntimeError(f"Nao foi possivel localizar a tabela T004_FAZENDA(S) em {caminho_fdb.name}.")
    return linhas[0]


def tabela_existe(caminho_fdb: Path, nome_tabela: str) -> bool:
    sql = f"""
set heading off;
set list off;
select first 1 trim(r.RDB$RELATION_NAME)
from RDB$RELATIONS r
where r.RDB$SYSTEM_FLAG = 0
  and trim(r.RDB$RELATION_NAME) = '{nome_tabela}';
quit;
"""
    return bool(executar_isql(caminho_fdb, sql))


def consultar_emails_contador(caminho_fdb: Path, tabela_fazenda: str) -> list[str]:
    sql = f"""
set heading off;
set list off;
select trim(f.t004_ca_email_exportacoes)
from {tabela_fazenda} f
where coalesce(trim(f.t004_ca_email_exportacoes), '') <> ''
order by f.t004_nr_codigo;
quit;
"""
    linhas = executar_isql(caminho_fdb, sql)

    emails: list[str] = []
    vistos: set[str] = set()
    for linha in linhas:
        email = linha.strip()
        chave = email.lower()
        if not email or chave in vistos:
            continue
        vistos.add(chave)
        emails.append(email)

    return emails


def consultar_dados_empresa(caminho_fdb: Path, tabela_fazenda: str) -> dict[str, str]:
    sql = f"""
set heading off;
set list off;
select first 1
    cast(f.t004_nr_codigo as varchar(20)) || '|' ||
    coalesce(trim(f.t004_ca_nome), '') || '|' ||
    coalesce(trim(f.t004_ca_razao_social), '') || '|' ||
    coalesce(trim(f.t004_ca_cnpj), '')
from {tabela_fazenda} f
order by f.t004_nr_codigo;
quit;
"""
    linhas = executar_isql(caminho_fdb, sql)
    if not linhas:
        return {
            "codigo_empresa": "",
            "nome_empresa": "",
            "razao_social": "",
            "cnpj_empresa": "",
        }

    partes = [parte.strip() for parte in linhas[0].split("|", 3)]
    while len(partes) < 4:
        partes.append("")

    return {
        "codigo_empresa": partes[0],
        "nome_empresa": partes[1],
        "razao_social": partes[2],
        "cnpj_empresa": partes[3],
    }


def montar_sql_contagem_status_nfe(inicio: date, fim: date) -> str:
    return f"""
set heading off;
set list off;
select
    cast(coalesce(sum(case when trim(t152_ca_status) = '{STATUS_NFE_AUTORIZADA}' then 1 else 0 end), 0) as varchar(20)) || '|' ||
    cast(coalesce(sum(case when trim(t152_ca_status) = '{STATUS_NFE_INUTILIZADA}' then 1 else 0 end), 0) as varchar(20)) || '|' ||
    cast(coalesce(sum(case when trim(t152_ca_status) = '{STATUS_NFE_CANCELADA}' then 1 else 0 end), 0) as varchar(20)) || '|' ||
    cast(coalesce(sum(case when trim(t152_ca_status) = '{STATUS_NFE_EM_DIGITACAO}' then 1 else 0 end), 0) as varchar(20)) || '|' ||
    cast(coalesce(sum(case when trim(t152_ca_status) = '{STATUS_NFE_DENEGADA}' then 1 else 0 end), 0) as varchar(20))
from t152_nfe
where t152_ch_ambiente = 'P'
  and t152_dt_emissao >= date '{inicio.isoformat()}'
  and t152_dt_emissao < date '{fim.isoformat()}';
quit;
"""


def consultar_contagem_status_nfe(caminho_fdb: Path, inicio: date, fim: date) -> dict[str, int]:
    linhas = executar_isql(caminho_fdb, montar_sql_contagem_status_nfe(inicio, fim))
    if not linhas:
        return {
            "nfe_autorizadas": 0,
            "nfe_inutilizadas": 0,
            "nfe_canceladas": 0,
            "nfe_digitacao": 0,
            "nfe_denegadas": 0,
        }

    partes = [parte.strip() for parte in linhas[0].split("|", 4)]
    if len(partes) != 5:
        raise RuntimeError(f"Nao foi possivel interpretar a contagem de status de NFe em {caminho_fdb.name}.")

    return {
        "nfe_autorizadas": int(partes[0] or 0),
        "nfe_inutilizadas": int(partes[1] or 0),
        "nfe_canceladas": int(partes[2] or 0),
        "nfe_digitacao": int(partes[3] or 0),
        "nfe_denegadas": int(partes[4] or 0),
    }


def consultar_valor_total_nfe(caminho_fdb: Path, inicio: date, fim: date) -> Decimal:
    sql = f"""
        select
            coalesce(sum(coalesce(t152_nr_total_nf, 0)), 0)
        from t152_nfe
        where t152_ch_ambiente = 'P'
          and t152_ca_status = 'AUTORIZADA'
          and t152_dt_emissao >= ?
          and t152_dt_emissao < ?
          and trim(t152_ca_status) in ('{STATUS_NFE_AUTORIZADA}', '{STATUS_NFE_CANCELADA}', '{STATUS_NFE_INUTILIZADA}', '{STATUS_NFE_DENEGADA}')
    """

    with conectar_firebird(caminho_fdb) as con:
        cur = con.cursor()
        cur.execute(sql, (inicio, fim))
        linha = cur.fetchone()
        return normalizar_valor_monetario(linha[0] if linha else Decimal("0"))


def montar_sql_contagem_status_nfce(inicio: date, fim: date) -> str:
    return f"""
set heading off;
set list off;
select
    cast(coalesce(sum(case when trim(t286_ca_status) = '{STATUS_NFCE_AUTORIZADA}' then 1 else 0 end), 0) as varchar(20)) || '|' ||
    cast(coalesce(sum(case when trim(t286_ca_status) = '{STATUS_NFCE_INUTILIZADA}' then 1 else 0 end), 0) as varchar(20)) || '|' ||
    cast(coalesce(sum(case when trim(t286_ca_status) = '{STATUS_NFCE_CANCELADA}' then 1 else 0 end), 0) as varchar(20)) || '|' ||
    cast(coalesce(sum(case when trim(t286_ca_status) = '{STATUS_NFCE_EM_DIGITACAO}' then 1 else 0 end), 0) as varchar(20)) || '|' ||
    cast(coalesce(sum(case when trim(t286_ca_status) = '{STATUS_NFCE_AGUARDANDO}' then 1 else 0 end), 0) as varchar(20))
from t286_nfce
where t286_ch_ambiente = 'P'
  and t286_dt_emissao >= date '{inicio.isoformat()}'
  and t286_dt_emissao < date '{fim.isoformat()}';
quit;
"""


def consultar_contagem_status_nfce(caminho_fdb: Path, inicio: date, fim: date) -> dict[str, int]:
    if not tabela_existe(caminho_fdb, "T286_NFCE"):
        return {
            "nfce_autorizadas": 0,
            "nfce_inutilizadas": 0,
            "nfce_canceladas": 0,
            "nfce_digitacao": 0,
            "nfce_aguardando": 0,
        }

    linhas = executar_isql(caminho_fdb, montar_sql_contagem_status_nfce(inicio, fim))
    if not linhas:
        return {
            "nfce_autorizadas": 0,
            "nfce_inutilizadas": 0,
            "nfce_canceladas": 0,
            "nfce_digitacao": 0,
            "nfce_aguardando": 0,
        }

    partes = [parte.strip() for parte in linhas[0].split("|", 4)]
    if len(partes) != 5:
        raise RuntimeError(f"Nao foi possivel interpretar a contagem de status de NFCe em {caminho_fdb.name}.")

    return {
        "nfce_autorizadas": int(partes[0] or 0),
        "nfce_inutilizadas": int(partes[1] or 0),
        "nfce_canceladas": int(partes[2] or 0),
        "nfce_digitacao": int(partes[3] or 0),
        "nfce_aguardando": int(partes[4] or 0),
    }


def consultar_valor_total_nfce(caminho_fdb: Path, inicio: date, fim: date) -> Decimal:
    if not tabela_existe(caminho_fdb, "T286_NFCE"):
        return Decimal("0.00")

    sql = f"""
        select
            coalesce(sum(coalesce(t286_nr_total_nf, 0)), 0)
        from t286_nfce
        where t286_ch_ambiente = 'P'
          and t286_dt_emissao >= ?
          and t286_dt_emissao < ?
          and trim(t286_ca_status) in ('{STATUS_NFCE_AUTORIZADA}', '{STATUS_NFCE_CANCELADA}', '{STATUS_NFCE_INUTILIZADA}')
    """

    with conectar_firebird(caminho_fdb) as con:
        cur = con.cursor()
        cur.execute(sql, (inicio, fim))
        linha = cur.fetchone()
        return normalizar_valor_monetario(linha[0] if linha else Decimal("0"))


def montar_sql_notas_em_digitacao(inicio: date, fim: date, tabela_fazenda: str) -> str:
    return f"""
set heading off;
set list off;
select
    cast(n.t152_nr_codigo as varchar(20)) || '|' ||
    cast(n.t152_nr_nf as varchar(20)) || '|' ||
    coalesce(trim(cast(n.t152_ca_serie as varchar(20))), '') || '|' ||
    cast(n.t152_dt_emissao as varchar(10)) || '|' ||
    coalesce(trim(n.t152_ca_status), '') || '|' ||
    coalesce(trim(n.t152_ca_chave), '') || '|' ||
    coalesce(trim(f.t004_ca_email_exportacoes), '')
from t152_nfe n
left join {tabela_fazenda} f on f.t004_nr_codigo = n.t004_nr_codigo
where n.t152_ch_ambiente = 'P'
  and trim(n.t152_ca_status) = '{STATUS_NFE_EM_DIGITACAO}'
  and n.t152_dt_emissao >= date '{inicio.isoformat()}'
  and n.t152_dt_emissao < date '{fim.isoformat()}'
order by n.t152_dt_emissao, n.t152_nr_nf;
quit;
"""


def consultar_notas_em_digitacao(
    caminho_fdb: Path,
    inicio: date,
    fim: date,
    tabela_fazenda: str,
) -> list[dict[str, str]]:
    sql = montar_sql_notas_em_digitacao(inicio, fim, tabela_fazenda)
    linhas = executar_isql(caminho_fdb, sql)
    registros: list[dict[str, str]] = []

    for linha in linhas:
        partes = [parte.strip() for parte in linha.split("|", 6)]
        if len(partes) != 7:
            continue

        registros.append(
            {
                "codigo": partes[0],
                "numero_nf": partes[1],
                "serie": partes[2],
                "data_emissao": partes[3],
                "status": partes[4],
                "chave": partes[5],
                "email_contador": partes[6],
            }
        )

    return registros


def montar_sql_nfce_bloqueios(inicio: date, fim: date, tabela_fazenda: str) -> str:
    return f"""
set heading off;
set list off;
select
    cast(n.t286_nr_codigo as varchar(20)) || '|' ||
    cast(n.t286_nr_numero as varchar(20)) || '|' ||
    coalesce(trim(cast(n.t286_ca_serie as varchar(20))), '') || '|' ||
    cast(n.t286_dt_emissao as varchar(10)) || '|' ||
    coalesce(trim(n.t286_ca_status), '') || '|' ||
    coalesce(trim(n.t286_ca_chave), '') || '|' ||
    coalesce(trim(f.t004_ca_email_exportacoes), '')
from t286_nfce n
left join {tabela_fazenda} f on f.t004_nr_codigo = n.t004_nr_codigo
where n.t286_ch_ambiente = 'P'
  and (
      trim(n.t286_ca_status) = '{STATUS_NFCE_EM_DIGITACAO}'
      or trim(n.t286_ca_status) = '{STATUS_NFCE_AGUARDANDO}'
  )
  and n.t286_dt_emissao >= date '{inicio.isoformat()}'
  and n.t286_dt_emissao < date '{fim.isoformat()}'
order by n.t286_dt_emissao, n.t286_nr_numero;
quit;
"""


def consultar_nfce_bloqueios(
    caminho_fdb: Path,
    inicio: date,
    fim: date,
    tabela_fazenda: str,
) -> list[dict[str, str]]:
    if not tabela_existe(caminho_fdb, "T286_NFCE"):
        return []

    linhas = executar_isql(caminho_fdb, montar_sql_nfce_bloqueios(inicio, fim, tabela_fazenda))
    registros: list[dict[str, str]] = []

    for linha in linhas:
        partes = [parte.strip() for parte in linha.split("|", 6)]
        if len(partes) != 7:
            continue

        registros.append(
            {
                "codigo": partes[0],
                "numero_documento": partes[1],
                "serie": partes[2],
                "data_emissao": partes[3],
                "status": partes[4],
                "chave": partes[5],
                "email_contador": partes[6],
                "tipo_documento": "NFCe",
            }
        )

    return registros


def consultar_xmls_nfe_para_envio(caminho_fdb: Path, inicio: date, fim: date) -> list[dict[str, object]]:
    sql = f"""
        select
            cast(t152_nr_nf as varchar(20)),
            coalesce(trim(cast(t152_ca_serie as varchar(20))), ''),
            cast(t152_dt_emissao as varchar(10)),
            trim(t152_ca_status),
            coalesce(trim(t152_ca_chave), ''),
            t152_bl_xml,
            t152_bl_xml_cancelamento
        from t152_nfe
        where t152_ch_ambiente = 'P'
          and t152_dt_emissao >= ?
          and t152_dt_emissao < ?
          and trim(t152_ca_status) in ('{STATUS_NFE_AUTORIZADA}', '{STATUS_NFE_CANCELADA}', '{STATUS_NFE_INUTILIZADA}', '{STATUS_NFE_DENEGADA}')
          and (t152_bl_xml is not null or t152_bl_xml_cancelamento is not null)
        order by t152_dt_emissao, t152_nr_nf
    """

    with conectar_firebird(caminho_fdb) as con:
        cur = con.cursor()
        cur.execute(sql, (inicio, fim))
        registros = []
        for row in cur.fetchall():
            registros.append(
                {
                    "tipo_documento": "NFe",
                    "numero_documento": row[0].strip() if row[0] else "",
                    "serie": row[1].strip() if row[1] else "",
                    "data_emissao": str(row[2]),
                    "status": row[3].strip() if row[3] else "",
                    "chave": row[4].strip() if row[4] else "",
                    "xml_principal": row[5],
                    "xml_cancelamento": row[6],
                }
            )
        return registros


def consultar_xmls_nfce_para_envio(caminho_fdb: Path, inicio: date, fim: date) -> list[dict[str, object]]:
    if not tabela_existe(caminho_fdb, "T286_NFCE"):
        return []

    sql = f"""
        select
            cast(t286_nr_numero as varchar(20)),
            coalesce(trim(cast(t286_ca_serie as varchar(20))), ''),
            cast(t286_dt_emissao as varchar(10)),
            trim(t286_ca_status),
            coalesce(trim(t286_ca_chave), ''),
            t286_bl_xml,
            t286_bl_xml_cancelamento
        from t286_nfce
        where t286_ch_ambiente = 'P'
          and t286_dt_emissao >= ?
          and t286_dt_emissao < ?
          and trim(t286_ca_status) in ('{STATUS_NFCE_AUTORIZADA}', '{STATUS_NFCE_CANCELADA}', '{STATUS_NFCE_INUTILIZADA}')
          and (t286_bl_xml is not null or t286_bl_xml_cancelamento is not null)
        order by t286_dt_emissao, t286_nr_numero
    """

    with conectar_firebird(caminho_fdb) as con:
        cur = con.cursor()
        cur.execute(sql, (inicio, fim))
        registros = []
        for row in cur.fetchall():
            registros.append(
                {
                    "tipo_documento": "NFCe",
                    "numero_documento": row[0].strip() if row[0] else "",
                    "serie": row[1].strip() if row[1] else "",
                    "data_emissao": str(row[2]),
                    "status": row[3].strip() if row[3] else "",
                    "chave": row[4].strip() if row[4] else "",
                    "xml_principal": row[5],
                    "xml_cancelamento": row[6],
                }
            )
        return registros


def consultar_xmls_cte_para_envio(caminho_fdb: Path, inicio: date, fim: date) -> list[dict[str, object]]:
    if not tabela_existe(caminho_fdb, "T123_CTE"):
        return []

    sql = f"""
        select
            cast(t123_nr_cte as varchar(20)),
            coalesce(trim(cast(t123_ca_serie as varchar(20))), ''),
            cast(t123_dt_data as varchar(10)),
            trim(t123_ca_status),
            coalesce(trim(t123_ca_chave), ''),
            t123_bl_xml,
            t123_bl_xml_cancelamento
        from t123_cte
        where t123_ch_ambiente = 'P'
          and t123_dt_data >= ?
          and t123_dt_data < ?
          and trim(t123_ca_status) in ('{STATUS_CTE_AUTORIZADO}', '{STATUS_CTE_CANCELADO}', '{STATUS_CTE_INUTILIZADO}', '{STATUS_CTE_DENEGADO}')
          and (t123_bl_xml is not null or t123_bl_xml_cancelamento is not null)
        order by t123_dt_data, t123_nr_cte
    """

    with conectar_firebird(caminho_fdb) as con:
        cur = con.cursor()
        cur.execute(sql, (inicio, fim))
        registros = []
        for row in cur.fetchall():
            registros.append(
                {
                    "tipo_documento": "CTe",
                    "numero_documento": row[0].strip() if row[0] else "",
                    "serie": row[1].strip() if row[1] else "",
                    "data_emissao": str(row[2]),
                    "status": row[3].strip() if row[3] else "",
                    "chave": row[4].strip() if row[4] else "",
                    "xml_principal": row[5],
                    "xml_cancelamento": row[6],
                }
            )
        return registros


def consultar_xmls_nf_entrada_para_envio(caminho_fdb: Path, inicio: date, fim: date) -> list[dict[str, object]]:
    if not tabela_existe(caminho_fdb, "T376_MANIFESTACOES"):
        return []

    sql = """
        select
            cast(t376_nr_codigo as varchar(20)),
            cast(cast(coalesce(t376_ts_emissao, cast(t376_dt_data as timestamp)) as date) as varchar(10)),
            coalesce(trim(t376_ca_chave), ''),
            coalesce(trim(t376_ch_confirmada), ''),
            t376_bl_xml,
            t376_bl_xml_evento
        from t376_manifestacoes
        where cast(coalesce(t376_ts_emissao, cast(t376_dt_data as timestamp)) as date) >= ?
          and cast(coalesce(t376_ts_emissao, cast(t376_dt_data as timestamp)) as date) < ?
          and coalesce(trim(t376_ch_download), 'N') = 'S'
          and t376_bl_xml is not null
        order by coalesce(t376_ts_emissao, cast(t376_dt_data as timestamp)), t376_nr_codigo
    """

    with conectar_firebird(caminho_fdb) as con:
        cur = con.cursor()
        cur.execute(sql, (inicio, fim))
        registros = []
        for row in cur.fetchall():
            confirmada = row[3].strip() if row[3] else ""
            registros.append(
                {
                    "tipo_documento": "NFEntrada",
                    "numero_documento": row[0].strip() if row[0] else "",
                    "serie": "",
                    "data_emissao": str(row[1]),
                    "status": "CONFIRMADA" if confirmada == "S" else "BAIXADA",
                    "chave": row[2].strip() if row[2] else "",
                    "xml_principal": row[4],
                    "xml_evento": row[5],
                }
            )
        return registros


def exportar_xmls_para_pacote(
    pasta_base: Path,
    documentos: list[dict[str, object]],
    pasta_tipo: str,
) -> int:
    pasta_destino = pasta_base / pasta_tipo
    pasta_destino.mkdir(parents=True, exist_ok=True)
    quantidade = 0

    for doc in documentos:
        nome_base = nome_arquivo_xml(
            str(doc["tipo_documento"]),
            str(doc["numero_documento"]),
            str(doc["data_emissao"]),
            str(doc["chave"]),
        )
        if salvar_blob_xml(pasta_destino / nome_base, doc["xml_principal"]):  # type: ignore[index]
            quantidade += 1

        if doc.get("xml_cancelamento"):
            nome_cancelamento = nome_arquivo_xml(
                str(doc["tipo_documento"]),
                str(doc["numero_documento"]),
                str(doc["data_emissao"]),
                str(doc["chave"]),
                "_cancelamento",
            )
            if salvar_blob_xml(pasta_destino / nome_cancelamento, doc.get("xml_cancelamento")):
                quantidade += 1

        if doc.get("xml_evento"):
            nome_evento = nome_arquivo_xml(
                str(doc["tipo_documento"]),
                str(doc["numero_documento"]),
                str(doc["data_emissao"]),
                str(doc["chave"]),
                "_evento",
            )
            if salvar_blob_xml(pasta_destino / nome_evento, doc.get("xml_evento")):
                quantidade += 1

    return quantidade


def definir_acao_recomendada(quantidade_bloqueios: int, possui_email_contador: bool) -> str:
    if quantidade_bloqueios > 0 and possui_email_contador:
        return "Entrar em contato com o cliente/contador"
    if quantidade_bloqueios > 0 and not possui_email_contador:
        return "Entrar em contato com o cliente e validar email do contador"
    if quantidade_bloqueios == 0 and possui_email_contador:
        return ACAO_PODE_ENVIAR
    return "Sem bloqueios, mas falta email do contador"


def empresa_pode_enviar(item: dict[str, str]) -> bool:
    return item.get("acao_recomendada") == ACAO_PODE_ENVIAR


def criar_resultado_empresa(resumo_item: dict[str, str]) -> dict[str, str]:
    pode_enviar = empresa_pode_enviar(resumo_item)
    return {
        "backup": resumo_item["backup"],
        "codigo_empresa": resumo_item.get("codigo_empresa", ""),
        "nome_empresa": resumo_item.get("nome_empresa", ""),
        "razao_social": resumo_item.get("razao_social", ""),
        "cnpj_empresa": resumo_item.get("cnpj_empresa", ""),
        "email_contador": resumo_item.get("email_contador", ""),
        "bloqueios": resumo_item.get("quantidade_bloqueios_envio", "0"),
        "pode_enviar": "SIM" if pode_enviar else "NAO",
        "status_resultado": STATUS_RESULTADO_PODE_ENVIAR if pode_enviar else STATUS_RESULTADO_NAO_PODE_ENVIAR,
        "status_texto": "Pode fazer o envio" if pode_enviar else "Nao pode fazer o envio",
        "acao_recomendada": resumo_item.get("acao_recomendada", ""),
    }


def resumo_linha_txt(item: dict[str, str]) -> str:
    situacao = "PODE FAZER O ENVIO" if empresa_pode_enviar(item) else "NAO PODE FAZER O ENVIO"
    empresa = item.get("nome_empresa") or Path(item["backup"]).stem
    return (
        f"- {empresa} | Base: {item['backup']} | Situacao: {situacao} | "
        f"Bloqueios: {item['quantidade_bloqueios_envio']} | "
        f"Valor NFe: {formatar_valor_monetario_br(item.get('nfe_valor_total', '0'))} | "
        f"Valor NFCe: {formatar_valor_monetario_br(item.get('nfce_valor_total', '0'))} | "
        f"Email contador: {item['email_contador'] or 'Nao informado'} | "
        f"Acao: {item['acao_recomendada']}"
    )


def gerar_relatorio_txt(caminho: Path, resumo: list[dict[str, str]], inicio: date, fim: date) -> Path:
    fim_periodo = fim.fromordinal(fim.toordinal() - 1)
    gerado_em = formatar_data_hora_br(datetime.now())
    empresas_aptas = [item for item in resumo if empresa_pode_enviar(item)]
    empresas_bloqueadas = [item for item in resumo if not empresa_pode_enviar(item)]
    total_bloqueios = sum(int(item["quantidade_bloqueios_envio"]) for item in resumo)
    total_valor_nfe = sum((normalizar_valor_monetario(item.get("nfe_valor_total")) for item in resumo), Decimal("0.00"))
    total_valor_nfce = sum((normalizar_valor_monetario(item.get("nfce_valor_total")) for item in resumo), Decimal("0.00"))

    linhas = [
        "RELATORIO DE ANALISE DE ENVIO DE XML",
        f"Gerado em: {gerado_em}",
        f"Periodo analisado: {formatar_data_br(inicio)} ate {formatar_data_br(fim_periodo)}",
        "",
        "EMPRESAS QUE PODEM FAZER O ENVIO",
        "--------------------------------",
    ]

    if empresas_aptas:
        for item in empresas_aptas:
            empresa = item.get("nome_empresa") or Path(item["backup"]).stem
            linhas.extend(
                [
                    f"Empresa: {empresa}",
                    f"Razao social: {item.get('razao_social') or empresa}",
                    f"CNPJ: {formatar_cnpj(item.get('cnpj_empresa', ''))}",
                    f"Base: {item['backup']}",
                    f"Email contador: {item['email_contador'] or 'Nao informado'}",
                    f"Bloqueios de envio: {item['quantidade_bloqueios_envio']}",
                    f"Acao recomendada: {item['acao_recomendada']}",
                    (
                        f"NFe - Autorizadas: {item['nfe_autorizadas']} | Inutilizadas: {item['nfe_inutilizadas']} | "
                        f"Canceladas: {item['nfe_canceladas']} | Digitacao: {item['nfe_digitacao']} | "
                        f"Denegadas: {item['nfe_denegadas']}"
                    ),
                    f"NFe - Valor total: {formatar_valor_monetario_br(item.get('nfe_valor_total', '0'))}",
                    (
                        f"NFCe - Autorizadas: {item['nfce_autorizadas']} | Inutilizadas: {item['nfce_inutilizadas']} | "
                        f"Canceladas: {item['nfce_canceladas']} | Digitacao: {item['nfce_digitacao']} | "
                        f"Aguardando: {item['nfce_aguardando']}"
                    ),
                    f"NFCe - Valor total: {formatar_valor_monetario_br(item.get('nfce_valor_total', '0'))}",
                    "",
                ]
            )
    else:
        linhas.extend(["Nenhuma empresa apta para envio no periodo.", ""])

    linhas.extend(
        [
            "EMPRESAS QUE NAO PODEM FAZER O ENVIO",
            "------------------------------------",
        ]
    )

    if empresas_bloqueadas:
        for item in empresas_bloqueadas:
            empresa = item.get("nome_empresa") or Path(item["backup"]).stem
            linhas.extend(
                [
                    f"Empresa: {empresa}",
                    f"Razao social: {item.get('razao_social') or empresa}",
                    f"CNPJ: {formatar_cnpj(item.get('cnpj_empresa', ''))}",
                    f"Base: {item['backup']}",
                    f"Email contador: {item['email_contador'] or 'Nao informado'}",
                    f"Bloqueios de envio: {item['quantidade_bloqueios_envio']}",
                    f"Acao recomendada: {item['acao_recomendada']}",
                    (
                        f"NFe - Autorizadas: {item['nfe_autorizadas']} | Inutilizadas: {item['nfe_inutilizadas']} | "
                        f"Canceladas: {item['nfe_canceladas']} | Digitacao: {item['nfe_digitacao']} | "
                        f"Denegadas: {item['nfe_denegadas']}"
                    ),
                    f"NFe - Valor total: {formatar_valor_monetario_br(item.get('nfe_valor_total', '0'))}",
                    (
                        f"NFCe - Autorizadas: {item['nfce_autorizadas']} | Inutilizadas: {item['nfce_inutilizadas']} | "
                        f"Canceladas: {item['nfce_canceladas']} | Digitacao: {item['nfce_digitacao']} | "
                        f"Aguardando: {item['nfce_aguardando']}"
                    ),
                    f"NFCe - Valor total: {formatar_valor_monetario_br(item.get('nfce_valor_total', '0'))}",
                    "",
                ]
            )
    else:
        linhas.extend(["Nenhuma empresa bloqueada no periodo.", ""])

    linhas.extend(
        [
            "RESUMO POR EMPRESA",
            "------------------",
        ]
    )

    if resumo:
        linhas.extend(resumo_linha_txt(item) for item in resumo)
    else:
        linhas.append("Nenhuma empresa analisada.")

    linhas.extend(
        [
            "",
            "RESUMO FINAL",
            "------------",
            f"Bases analisadas: {len(resumo)}",
            f"Empresas que podem fazer o envio: {len(empresas_aptas)}",
            f"Empresas que nao podem fazer o envio: {len(empresas_bloqueadas)}",
            f"Bases sem email do contador: {sum(1 for item in resumo if item['possui_email_contador'] == 'NAO')}",
            f"Total de bloqueios de envio: {total_bloqueios}",
            f"Valor total de NFe no periodo: {formatar_valor_monetario_br(total_valor_nfe)}",
            f"Valor total de NFCe no periodo: {formatar_valor_monetario_br(total_valor_nfce)}",
            "",
        ]
    )

    conteudo = "\n".join(linhas)

    try:
        caminho.write_text(conteudo, encoding="utf-8")
        return caminho
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        caminho_alternativo = caminho.with_name(f"{caminho.stem}_{timestamp}{caminho.suffix}")
        caminho_alternativo.write_text(conteudo, encoding="utf-8")
        return caminho_alternativo


def construir_bloco_cartao(titulo: str, valor: int | str, subtitulo: str) -> Paragraph:
    return Paragraph(
        (
            f'<para align="center">'
            f'<font size="8" color="#556370"><b>{escape(str(titulo))}</b></font><br/><br/>'
            f'<font size="20" color="#243B53"><b>{escape(str(valor))}</b></font><br/><br/>'
            f'<font size="7.5" color="#6B7280">{escape(str(subtitulo))}</font>'
            f"</para>"
        ),
        getSampleStyleSheet()["BodyText"],
    )


def gerar_pdf_envio(
    caminho_pdf: Path,
    resumo_item: dict[str, str],
    inicio: date,
    fim: date,
    quantidade_xml_nfe: int,
    quantidade_xml_nfce: int,
    quantidade_xml_cte: int = 0,
    quantidade_xml_nf_entrada: int = 0,
    documentos_pacote: list[str] | None = None,
) -> None:
    codigo_empresa = extrair_codigo_backup(resumo_item["backup"]) or resumo_item.get("codigo_empresa") or ""
    nome_empresa = (resumo_item.get("nome_empresa") or Path(resumo_item["backup"]).stem).strip()
    razao_social = (resumo_item.get("razao_social") or nome_empresa).strip()
    cnpj_empresa = formatar_cnpj(resumo_item.get("cnpj_empresa", ""))
    gerado_em = formatar_data_hora_br(datetime.now())
    periodo_texto = f"{formatar_data_br(inicio)} ate {formatar_data_br(fim.fromordinal(fim.toordinal() - 1))}"
    total_canceladas = int(resumo_item["nfe_canceladas"]) + int(resumo_item["nfce_canceladas"])
    total_inutilizadas = int(resumo_item["nfe_inutilizadas"]) + int(resumo_item["nfce_inutilizadas"])
    documentos_pacote = documentos_pacote or list(DOCUMENTOS_ENVIO_LEGADO)
    total_xml_pacote = quantidade_xml_nfe + quantidade_xml_nfce + quantidade_xml_cte + quantidade_xml_nf_entrada
    valor_total_nfe = formatar_valor_monetario_br(resumo_item.get("nfe_valor_total", "0"))
    valor_total_nfce = formatar_valor_monetario_br(resumo_item.get("nfce_valor_total", "0"))
    descricao_pacote = "Pacote XML com pastas " + ", ".join(
        DOCUMENTO_PASTAS_ENVIO[chave] for chave in documentos_pacote
    )

    estilos = getSampleStyleSheet()
    estilo_nome = ParagraphStyle(
        "NomeEmpresaPdf",
        parent=estilos["Title"],
        textColor=colors.HexColor("#334E68"),
        fontSize=15,
        leading=18,
        spaceAfter=2,
    )
    estilo_identificacao = ParagraphStyle(
        "IdentificacaoEmpresaPdf",
        parent=estilos["Normal"],
        textColor=colors.HexColor("#7B8794"),
        fontSize=8,
        leading=10,
        spaceAfter=10,
    )
    estilo_secao = ParagraphStyle(
        "SecaoPdf",
        parent=estilos["Heading3"],
        textColor=colors.HexColor("#334E68"),
        fontSize=10,
        leading=12,
        spaceAfter=5,
    )
    estilo_normal = ParagraphStyle(
        "NormalEnvio",
        parent=estilos["Normal"],
        fontSize=9.5,
        leading=13,
    )

    doc = SimpleDocTemplate(
        str(caminho_pdf),
        pagesize=A4,
        leftMargin=18 * mm,
        rightMargin=18 * mm,
        topMargin=35 * mm,
        bottomMargin=14 * mm,
    )

    def desenhar_cabecalho_rodape(canvas, documento) -> None:
        largura, altura = A4
        canvas.saveState()
        canvas.setFillColor(colors.HexColor("#17324D"))
        canvas.rect(0, altura - 30 * mm, largura, 30 * mm, stroke=0, fill=1)
        canvas.setFillColor(colors.HexColor("#D89A2B"))
        canvas.rect(0, altura - 32.5 * mm, largura, 2.5 * mm, stroke=0, fill=1)

        canvas.setFillColor(colors.white)
        canvas.setFont("Helvetica-Bold", 16)
        canvas.drawString(documento.leftMargin, altura - 18 * mm, "Relatorio Geral da Empresa")
        canvas.setFont("Helvetica", 8.5)
        canvas.drawRightString(largura - documento.rightMargin, altura - 18 * mm, f"Codigo {codigo_empresa}")

        canvas.setFillColor(colors.HexColor("#5B6670"))
        canvas.setFont("Helvetica", 8)
        canvas.drawString(documento.leftMargin, 10 * mm, nome_empresa[:70])
        canvas.drawRightString(largura - documento.rightMargin, 10 * mm, f"Pagina {canvas.getPageNumber()}")
        canvas.restoreState()

    elementos = [
        Paragraph(escape(nome_empresa.upper()), estilo_nome),
        Paragraph(escape(f"{razao_social.upper()} | CNPJ {cnpj_empresa}"), estilo_identificacao),
    ]

    tabela_identificacao = Table(
        [
            [
                Paragraph(
                    f'<font size="7.5" color="#7B8794">Empresa</font><br/><br/><b>{escape(nome_empresa.upper())}</b>',
                    estilo_normal,
                ),
                Paragraph(
                    f'<font size="7.5" color="#7B8794">Razao social</font><br/><br/><b>{escape(razao_social.upper())}</b>',
                    estilo_normal,
                ),
            ],
            [
                Paragraph(f'<font size="7.5" color="#7B8794">CNPJ</font><br/><br/><b>{escape(cnpj_empresa)}</b>', estilo_normal),
                Paragraph(f'<font size="7.5" color="#7B8794">Gerado em</font><br/><br/><b>{escape(gerado_em)}</b>', estilo_normal),
            ],
            [
                Paragraph(f'<font size="7.5" color="#7B8794">Periodo</font><br/><br/><b>{escape(periodo_texto)}</b>', estilo_normal),
                Paragraph(
                    f'<font size="7.5" color="#7B8794">Conteudo</font><br/><br/><b>{escape(descricao_pacote)}</b>',
                    estilo_normal,
                ),
            ],
        ],
        colWidths=[85 * mm, 85 * mm],
    )
    tabela_identificacao.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.white),
                ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#B7C9D6")),
                ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D8E1E8")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                ("TOPPADDING", (0, 0), (-1, -1), 7),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
            ]
        )
    )
    elementos.append(tabela_identificacao)
    elementos.append(Spacer(1, 8))
    elementos.append(Paragraph("Panorama da empresa", estilo_secao))

    tabela_cartoes_superior = Table(
        [
            [
                construir_bloco_cartao("NFe autorizadas", resumo_item["nfe_autorizadas"], "Notas autorizadas no periodo"),
                construir_bloco_cartao("NFCe autorizadas", resumo_item["nfce_autorizadas"], "Cupons autorizados no periodo"),
                construir_bloco_cartao("Canceladas", total_canceladas, "NFe e NFCe canceladas"),
            ],
        ],
        colWidths=[56.6 * mm, 56.6 * mm, 56.6 * mm],
        rowHeights=[28 * mm],
    )
    tabela_cartoes_superior.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#DCEFE2")),
                ("BACKGROUND", (1, 0), (1, 0), colors.HexColor("#D9E6F5")),
                ("BACKGROUND", (2, 0), (2, 0), colors.HexColor("#FBE7D6")),
                ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#B7C9D6")),
                ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D0DCE5")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                ("TOPPADDING", (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
            ]
        )
    )
    elementos.append(tabela_cartoes_superior)
    elementos.append(Spacer(1, 8))

    tabela_cartoes_inferior = Table(
        [
            [
                construir_bloco_cartao("Inutilizadas", total_inutilizadas, "Documentos listados no periodo"),
                construir_bloco_cartao("Arquivos XML", total_xml_pacote, "Arquivos exportados para o pacote"),
            ],
        ],
        colWidths=[85 * mm, 85 * mm],
        rowHeights=[28 * mm],
    )
    tabela_cartoes_inferior.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#E4EDF7")),
                ("BACKGROUND", (1, 0), (1, 0), colors.HexColor("#F4EDE2")),
                ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#B7C9D6")),
                ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D0DCE5")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                ("TOPPADDING", (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
            ]
        )
    )
    elementos.append(tabela_cartoes_inferior)
    elementos.append(Spacer(1, 8))
    elementos.append(Paragraph("Valores do periodo", estilo_secao))

    tabela_valores = Table(
        [
            [
                construir_bloco_cartao("Valor total NFe", valor_total_nfe, "Total fiscal das NFe no periodo"),
                construir_bloco_cartao("Valor total NFCe", valor_total_nfce, "Total fiscal das NFCe no periodo"),
            ],
        ],
        colWidths=[85 * mm, 85 * mm],
        rowHeights=[28 * mm],
    )
    tabela_valores.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#F7F0D8")),
                ("BACKGROUND", (1, 0), (1, 0), colors.HexColor("#E2F0E6")),
                ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#B7C9D6")),
                ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D0DCE5")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                ("TOPPADDING", (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
            ]
        )
    )
    elementos.append(tabela_valores)
    elementos.append(Spacer(1, 8))
    elementos.append(Paragraph("Conteudo do envio", estilo_secao))

    linhas_conteudo = [["Anexo", "Conteudo", "Qtde"]]
    quantidades_por_tipo = {
        "nfe": quantidade_xml_nfe,
        "nfce": quantidade_xml_nfce,
        "cte": quantidade_xml_cte,
        "nf_entrada": quantidade_xml_nf_entrada,
    }
    for chave in documentos_pacote:
        linhas_conteudo.append(
            [
                "ZIP",
                f"Arquivos XML na pasta {DOCUMENTO_PASTAS_ENVIO[chave]}",
                str(quantidades_por_tipo.get(chave, 0)),
            ]
        )

    tabela_conteudo = Table(linhas_conteudo, colWidths=[20 * mm, 110 * mm, 40 * mm])
    estilos_conteudo = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#17324D")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("ALIGN", (2, 1), (2, -1), "CENTER"),
        ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#B7C9D6")),
        ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D0DCE5")),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]
    for indice_linha in range(1, len(linhas_conteudo)):
        cor_fundo = colors.white if indice_linha % 2 else colors.HexColor("#F7F4EF")
        estilos_conteudo.append(("BACKGROUND", (0, indice_linha), (-1, indice_linha), cor_fundo))
    tabela_conteudo.setStyle(TableStyle(estilos_conteudo))
    elementos.append(tabela_conteudo)
    elementos.append(Spacer(1, 10))
    elementos.append(
        Paragraph(
            "Documento gerado automaticamente para conferencia e envio da contabilidade.",
            ParagraphStyle(
                "RodapeTextoPdf",
                parent=estilo_normal,
                textColor=colors.HexColor("#6B7280"),
                fontSize=8.5,
                leading=11,
            ),
        )
    )

    doc.build(elementos, onFirstPage=desenhar_cabecalho_rodape, onLaterPages=desenhar_cabecalho_rodape)


def criar_zip_envio(caminho_zip: Path, pasta_pacote: Path) -> None:
    with ZipFile(caminho_zip, "w", compression=ZIP_DEFLATED) as zip_ref:
        for arquivo in sorted(pasta_pacote.rglob("*")):
            if arquivo.is_file():
                zip_ref.write(arquivo, arquivo.relative_to(pasta_pacote))


def smtp_configurado() -> bool:
    return bool(SMTP_HOST and SMTP_SENDER)


def enviar_email_teste(assunto: str, corpo: str, destinatario: str | list[str], anexos: list[Path]) -> bool:
    if not smtp_configurado():
        return False

    destinatarios = normalizar_destinatarios_email(destinatario)
    if not destinatarios:
        raise ValueError("Nenhum destinatario valido foi informado para o envio do e-mail.")

    mensagem = EmailMessage()
    mensagem["Subject"] = assunto
    mensagem["From"] = SMTP_SENDER
    mensagem["To"] = ", ".join(destinatarios)
    mensagem.set_content(corpo)

    for anexo in anexos:
        mensagem.add_attachment(
            anexo.read_bytes(),
            maintype="application",
            subtype="octet-stream",
            filename=anexo.name,
        )

    smtp_factory = smtplib.SMTP_SSL if SMTP_USE_SSL else smtplib.SMTP
    with smtp_factory(SMTP_HOST, SMTP_PORT, timeout=60) as servidor:
        if not SMTP_USE_SSL and SMTP_USE_TLS:
            servidor.starttls()
        if SMTP_USER and SMTP_PASSWORD:
            servidor.login(SMTP_USER, SMTP_PASSWORD)
        servidor.send_message(mensagem)

    return True


def preparar_e_enviar_xmls_teste(
    caminho_fdb: Path,
    resumo_item: dict[str, str],
    inicio: date,
    fim: date,
    destinatario_email: str | None = None,
    barra_progresso: BarraProgresso | None = None,
) -> dict[str, str]:
    identificador = Path(resumo_item["backup"]).stem
    nome_empresa = normalizar_nome_arquivo_envio(resumo_item.get("nome_empresa") or identificador)
    destinatario_resolvido = ", ".join(
        normalizar_destinatarios_email(destinatario_email or EMAIL_DESTINO_TESTE)
    )
    if not destinatario_resolvido:
        raise ValueError(
            f"Nenhum destinatario valido foi encontrado para a empresa {resumo_item.get('nome_empresa', identificador)}."
        )
    documentos_pacote = documentos_habilitados_para_envio(resumo_item)
    if not documentos_pacote:
        raise ValueError(
            f"Nenhum documento configurado para envio foi encontrado para a empresa {resumo_item.get('nome_empresa', identificador)}."
        )
    pasta_base = PASTA_SAIDA_ENVIO / identificador
    pasta_pacote = pasta_base / "pacote"
    pasta_base.mkdir(parents=True, exist_ok=True)
    for chave in documentos_pacote:
        (pasta_pacote / DOCUMENTO_PASTAS_ENVIO[chave]).mkdir(parents=True, exist_ok=True)

    if barra_progresso:
        barra_progresso.definir_status(f"Preparando XMLs para envio: {identificador}")
    resumo_item_envio = dict(resumo_item)
    resumo_item_envio["documentos_configurados"] = descrever_documentos_envio(documentos_pacote)
    if not str(resumo_item_envio.get("nfe_valor_total", "")).strip():
        resumo_item_envio["nfe_valor_total"] = serializar_valor_monetario(
            consultar_valor_total_nfe(caminho_fdb, inicio, fim)
        )
    if not str(resumo_item_envio.get("nfce_valor_total", "")).strip():
        resumo_item_envio["nfce_valor_total"] = serializar_valor_monetario(
            consultar_valor_total_nfce(caminho_fdb, inicio, fim)
        )
    quantidades_xml = {
        "nfe": 0,
        "nfce": 0,
        "cte": 0,
        "nf_entrada": 0,
    }
    consultas_documentos = {
        "nfe": consultar_xmls_nfe_para_envio,
        "nfce": consultar_xmls_nfce_para_envio,
        "cte": consultar_xmls_cte_para_envio,
        "nf_entrada": consultar_xmls_nf_entrada_para_envio,
    }

    if barra_progresso:
        barra_progresso.definir_status(f"Exportando XMLs do pacote: {identificador}")
    for chave in documentos_pacote:
        documentos = consultas_documentos[chave](caminho_fdb, inicio, fim)
        quantidades_xml[chave] = exportar_xmls_para_pacote(
            pasta_pacote,
            documentos,
            DOCUMENTO_PASTAS_ENVIO[chave],
        )

    caminho_pdf = pasta_pacote / f"Relatorio_{identificador}.pdf"
    if barra_progresso:
        barra_progresso.definir_status(f"Gerando PDF do pacote: {identificador}")
    gerar_pdf_envio(
        caminho_pdf,
        resumo_item_envio,
        inicio,
        fim,
        quantidades_xml["nfe"],
        quantidades_xml["nfce"],
        quantidade_xml_cte=quantidades_xml["cte"],
        quantidade_xml_nf_entrada=quantidades_xml["nf_entrada"],
        documentos_pacote=documentos_pacote,
    )

    caminho_zip = pasta_base / f"XML - {nome_empresa}.zip"
    if barra_progresso:
        barra_progresso.definir_status(f"Compactando pacote final: {identificador}")
    criar_zip_envio(caminho_zip, pasta_pacote)

    assunto = f"Envio XML - {identificador} - {inicio.strftime('%m/%Y')}"
    linhas_corpo = [
        "Segue pacote de XML.",
        "",
        f"Periodo: {inicio.strftime('%d-%m-%Y')} ate {fim.fromordinal(fim.toordinal() - 1).strftime('%d-%m-%Y')}",
        f"Documentos configurados: {descrever_documentos_envio(documentos_pacote)}",
    ]
    for chave in documentos_pacote:
        linhas_corpo.append(f"{DOCUMENTO_LABELS_ENVIO[chave]} XMLs: {quantidades_xml[chave]}")
    if "nfe" in documentos_pacote:
        linhas_corpo.append(
            f"Valor total NFe: {formatar_valor_monetario_br(resumo_item_envio.get('nfe_valor_total', '0'))}"
        )
    if "nfce" in documentos_pacote:
        linhas_corpo.append(
            f"Valor total NFCe: {formatar_valor_monetario_br(resumo_item_envio.get('nfce_valor_total', '0'))}"
        )
    linhas_corpo.append(
        f"Email do contador cadastrado: {resumo_item_envio['email_contador'] or 'Nao informado'}"
    )
    corpo = "\n".join(linhas_corpo) + "\n"

    if barra_progresso:
        barra_progresso.definir_status(f"Enviando e-mail: {identificador}")
    enviado = enviar_email_teste(assunto, corpo, destinatario_resolvido, [caminho_zip])

    return {
        "backup": resumo_item["backup"],
        "destinatario": destinatario_resolvido,
        "zip": str(caminho_zip),
        "pdf": str(caminho_pdf),
        "status_envio": "ENVIADO" if enviado else "ARTEFATOS_GERADOS_SEM_ENVIO",
        "documentos_configurados": descrever_documentos_envio(documentos_pacote),
        "quantidade_xml_nfe": str(quantidades_xml["nfe"]),
        "quantidade_xml_nfce": str(quantidades_xml["nfce"]),
        "quantidade_xml_cte": str(quantidades_xml["cte"]),
        "quantidade_xml_nf_entrada": str(quantidades_xml["nf_entrada"]),
    }


def aplicar_titulo(planilha, titulo: str, subtitulo: str, ultima_coluna: int) -> None:
    planilha.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ultima_coluna)
    planilha["A1"] = titulo
    planilha["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    planilha["A1"].fill = PatternFill("solid", fgColor=COR_TITULO)
    planilha["A1"].alignment = Alignment(horizontal="center", vertical="center")

    planilha.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ultima_coluna)
    planilha["A2"] = subtitulo
    planilha["A2"].font = Font(italic=True, color="444444")
    planilha["A2"].alignment = Alignment(horizontal="center", vertical="center")
    planilha["A2"].fill = PatternFill("solid", fgColor=COR_CINZA)


def estilizar_celula(celula, preenchimento: str | None = None, negrito: bool = False, centralizar: bool = False) -> None:
    celula.font = Font(bold=negrito)
    celula.border = Border(
        left=Side(style="thin", color=COR_BORDA),
        right=Side(style="thin", color=COR_BORDA),
        top=Side(style="thin", color=COR_BORDA),
        bottom=Side(style="thin", color=COR_BORDA),
    )
    celula.alignment = Alignment(
        horizontal="center" if centralizar else "left",
        vertical="center",
        wrap_text=True,
    )
    if preenchimento:
        celula.fill = PatternFill("solid", fgColor=preenchimento)


def ajustar_larguras(planilha) -> None:
    for coluna in planilha.columns:
        tamanho = 0
        letra = get_column_letter(coluna[0].column)
        for celula in coluna:
            if celula.value is None:
                continue
            tamanho = max(tamanho, len(str(celula.value)))
        planilha.column_dimensions[letra].width = min(max(tamanho + 2, 12), 45)


def cor_por_acao(acao: str) -> str:
    if acao == ACAO_PODE_ENVIAR:
        return COR_VERDE
    if "falta email" in acao.lower():
        return COR_AMARELO
    return COR_VERMELHO


def preencher_aba_resumo(planilha, resumo: list[dict[str, str]], inicio: date, fim: date) -> None:
    aplicar_titulo(
        planilha,
        "Relatorio de Verificacao de XML",
        f"Periodo analisado: {inicio.isoformat()} ate {(fim.fromordinal(fim.toordinal() - 1)).isoformat()}",
        17,
    )

    metricas = [
        ("Bases analisadas", len(resumo)),
        ("Bases com bloqueios de envio", sum(1 for item in resumo if int(item["quantidade_bloqueios_envio"]) > 0)),
        ("Bases prontas para envio", sum(1 for item in resumo if item["acao_recomendada"] == ACAO_PODE_ENVIAR)),
        ("Bases sem email do contador", sum(1 for item in resumo if item["possui_email_contador"] == "NAO")),
        ("Valor total NFe", formatar_valor_monetario_br(sum((normalizar_valor_monetario(item.get("nfe_valor_total")) for item in resumo), Decimal("0.00")))),
        ("Valor total NFCe", formatar_valor_monetario_br(sum((normalizar_valor_monetario(item.get("nfce_valor_total")) for item in resumo), Decimal("0.00")))),
    ]

    linha_metrica = 4
    for rotulo, valor in metricas:
        planilha.cell(row=linha_metrica, column=1, value=rotulo)
        planilha.cell(row=linha_metrica, column=2, value=valor)
        estilizar_celula(planilha.cell(row=linha_metrica, column=1), preenchimento=COR_CABECALHO, negrito=True)
        estilizar_celula(planilha.cell(row=linha_metrica, column=2), preenchimento="FFFFFF", negrito=True, centralizar=True)
        linha_metrica += 1

    cabecalhos = [
        "Backup",
        "Banco Restaurado",
        "NFe Autorizadas",
        "NFe Inutilizadas",
        "NFe Canceladas",
        "NFe Em Digitacao",
        "NFe Denegadas",
        "Valor Total NFe",
        "NFCe Autorizadas",
        "NFCe Inutilizadas",
        "NFCe Canceladas",
        "NFCe Em Digitacao",
        "NFCe Aguardando",
        "Valor Total NFCe",
        "Email do Contador",
        "Possui Email",
        "Acao Recomendada",
    ]
    linha_cabecalho = linha_metrica + 1

    for indice, cabecalho in enumerate(cabecalhos, start=1):
        celula = planilha.cell(row=linha_cabecalho, column=indice, value=cabecalho)
        estilizar_celula(celula, preenchimento=COR_TITULO, negrito=True, centralizar=True)
        celula.font = Font(color="FFFFFF", bold=True)

    linha_dados = linha_cabecalho + 1
    for item in resumo:
        valores = [
            item["backup"],
            item["banco_restaurado"],
            int(item["nfe_autorizadas"]),
            int(item["nfe_inutilizadas"]),
            int(item["nfe_canceladas"]),
            int(item["nfe_digitacao"]),
            int(item["nfe_denegadas"]),
            float(item.get("nfe_valor_total", "0") or 0),
            int(item["nfce_autorizadas"]),
            int(item["nfce_inutilizadas"]),
            int(item["nfce_canceladas"]),
            int(item["nfce_digitacao"]),
            int(item["nfce_aguardando"]),
            float(item.get("nfce_valor_total", "0") or 0),
            item["email_contador"] or "",
            item["possui_email_contador"],
            item["acao_recomendada"],
        ]

        for indice, valor in enumerate(valores, start=1):
            celula = planilha.cell(row=linha_dados, column=indice, value=valor)
            preenchimento = None
            centralizar = indice in {3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 16}

            if indice in {6, 12, 13}:
                bloqueio = int(valor) > 0
                preenchimento = COR_VERMELHO if bloqueio else COR_VERDE
            elif indice in {8, 14}:
                celula.number_format = 'R$ #,##0.00'
            elif indice == 15 and not item["email_contador"]:
                preenchimento = COR_AMARELO
            elif indice == 17:
                preenchimento = cor_por_acao(item["acao_recomendada"])

            estilizar_celula(celula, preenchimento=preenchimento, centralizar=centralizar)

        linha_dados += 1

    planilha.freeze_panes = f"A{linha_cabecalho + 1}"
    planilha.auto_filter.ref = f"A{linha_cabecalho}:Q{max(linha_dados - 1, linha_cabecalho)}"
    ajustar_larguras(planilha)


def preencher_aba_detalhes(planilha, detalhes: list[dict[str, str]], inicio: date, fim: date) -> None:
    aplicar_titulo(
        planilha,
        "Detalhes dos Bloqueios de Envio",
        f"Periodo analisado: {inicio.isoformat()} ate {(fim.fromordinal(fim.toordinal() - 1)).isoformat()}",
        10,
    )

    cabecalhos = [
        "Tipo Documento",
        "Backup",
        "Banco Restaurado",
        "Codigo",
        "Numero",
        "Serie",
        "Data Emissao",
        "Status",
        "Chave",
        "Email do Contador",
    ]
    linha_cabecalho = 4

    for indice, cabecalho in enumerate(cabecalhos, start=1):
        celula = planilha.cell(row=linha_cabecalho, column=indice, value=cabecalho)
        estilizar_celula(celula, preenchimento=COR_TITULO, negrito=True, centralizar=True)
        celula.font = Font(color="FFFFFF", bold=True)

    if not detalhes:
        planilha.merge_cells(start_row=5, start_column=1, end_row=5, end_column=10)
        planilha["A5"] = "Nenhum bloqueio encontrado no periodo."
        estilizar_celula(planilha["A5"], preenchimento=COR_VERDE, negrito=True, centralizar=True)
        ajustar_larguras(planilha)
        return

    linha_dados = 5
    for item in detalhes:
        valores = [
            item["tipo_documento"],
            item["backup"],
            item["banco_restaurado"],
            item["codigo"],
            item["numero_documento"],
            item["serie"],
            item["data_emissao"],
            item["status"],
            item["chave"],
            item["email_contador"] or "",
        ]

        for indice, valor in enumerate(valores, start=1):
            celula = planilha.cell(row=linha_dados, column=indice, value=valor)
            preenchimento = COR_AMARELO if indice == 10 and not item["email_contador"] else None
            estilizar_celula(celula, preenchimento=preenchimento, centralizar=indice in {4, 5, 6, 7})

        linha_dados += 1

    planilha.freeze_panes = "A5"
    planilha.auto_filter.ref = f"A4:J{linha_dados - 1}"
    ajustar_larguras(planilha)


def gerar_relatorio_xlsx(caminho: Path, resumo: list[dict[str, str]], detalhes: list[dict[str, str]], inicio: date, fim: date) -> Path:
    workbook = Workbook()
    aba_resumo = workbook.active
    aba_resumo.title = "Resumo"
    preencher_aba_resumo(aba_resumo, resumo, inicio, fim)

    aba_detalhes = workbook.create_sheet("Detalhes")
    preencher_aba_detalhes(aba_detalhes, detalhes, inicio, fim)

    try:
        workbook.save(caminho)
        return caminho
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        caminho_alternativo = caminho.with_name(f"{caminho.stem}_{timestamp}{caminho.suffix}")
        workbook.save(caminho_alternativo)
        return caminho_alternativo


def imprimir_resultado(resumo: list[dict[str, str]], detalhes: list[dict[str, str]], inicio: date, fim: date) -> None:
    print(f"\nPeriodo analisado: {inicio.isoformat()} ate {(fim.fromordinal(fim.toordinal() - 1)).isoformat()}")

    print("\nResumo por empresa:")
    for item in resumo:
        print(resumo_linha_txt(item))

    total_bloqueios = sum(int(item["quantidade_bloqueios_envio"]) for item in resumo)
    if total_bloqueios == 0:
        print("\nNao ha bloqueios de envio no mes passado.")
        return

    print(f"\nForam encontrados {total_bloqueios} bloqueio(s) de envio no mes passado.")
    print("\nDetalhes:")
    for item in detalhes:
        print(
            f"- {item['tipo_documento']} | Backup {item['backup']} | Documento {item['numero_documento']} | "
            f"Data {item['data_emissao']} | Status {item['status']} | "
            f"Email contador {item['email_contador'] or '<vazio>'}"
        )


def main() -> None:
    configurar_saida()
    validar_ferramentas_firebird()
    inicio_mes_passado, inicio_mes_atual = periodo_mes_passado()
    status_monitor = criar_status_monitor(inicio_mes_passado, inicio_mes_atual)
    barra_progresso = BarraProgresso(on_update=lambda snapshot: atualizar_progresso_monitor(status_monitor, snapshot))

    if LIMPAR_PROCESSADOS_ANTERIORES:
        status_monitor["mensagem"] = "Limpando arquivos processados anteriormente"
        salvar_status_monitor(status_monitor)
        limpar_processados_anteriores(barra_progresso=barra_progresso)

    quantidade_zips = len(sorted(PASTA_ZIPS.glob("*.zip"))) if PASTA_ZIPS.is_dir() else 0
    bases_estimadas = max(quantidade_zips, len(encontrar_fbks()))
    etapas_relatorios = 2 if quantidade_zips or bases_estimadas else 0
    total_estimado = quantidade_zips + (bases_estimadas * 3) + etapas_relatorios
    barra_progresso.adicionar_total(total_estimado)
    resumo: list[dict[str, str]] = []
    detalhes: list[dict[str, str]] = []
    resultados_empresas: list[dict[str, str]] = []

    try:
        descompactar_zips(barra_progresso=barra_progresso)
        arquivos_fbk = encontrar_fbks()
        resumo_geral = status_monitor["resumo_geral"]  # type: ignore[index]
        assert isinstance(resumo_geral, dict)
        resumo_geral["bases_encontradas"] = len(arquivos_fbk)
        salvar_status_monitor(status_monitor)

        if not arquivos_fbk:
            barra_progresso.finalizar("Nenhum arquivo .FBK encontrado")
            status_monitor["status_execucao"] = "sem_dados"
            status_monitor["mensagem"] = "Nenhum arquivo .FBK encontrado apos a descompactacao."
            status_monitor["finalizado_em"] = formatar_data_hora_br(datetime.now())
            salvar_status_monitor(status_monitor)
            print("Nenhum arquivo .FBK encontrado apos a descompactacao.")
            return

        barra_progresso.ajustar_total((quantidade_zips + (len(arquivos_fbk) * 3) + etapas_relatorios) - total_estimado)
        barra_progresso.escrever_linha(f"Bases encontradas para analise: {len(arquivos_fbk)}")
        codigos_bases = [extrair_codigo_backup(caminho_fbk.name) for caminho_fbk in arquivos_fbk]
        documentos_gerenciador_por_codigo, erro_documentos_gerenciador = consultar_documentos_configurados_gerenciador(
            codigos_bases
        )
        if erro_documentos_gerenciador:
            barra_progresso.escrever_linha(
                f"Aviso: nao foi possivel consultar os documentos configurados no gerenciador: {erro_documentos_gerenciador}"
            )

        for indice_base, caminho_fbk in enumerate(arquivos_fbk, start=1):
            barra_progresso.definir_status(f"Restaurando base {indice_base}/{len(arquivos_fbk)}: {caminho_fbk.name}")
            caminho_fdb = restaurar_fbk(caminho_fbk, barra_progresso=barra_progresso)
            barra_progresso.avancar()
            barra_progresso.definir_status(f"Consultando base {indice_base}/{len(arquivos_fbk)}: {caminho_fdb.name}")

            tabela_fazenda = detectar_tabela_fazenda(caminho_fdb)
            dados_empresa = consultar_dados_empresa(caminho_fdb, tabela_fazenda)
            emails_contador = consultar_emails_contador(caminho_fdb, tabela_fazenda)
            contagem_nfe = consultar_contagem_status_nfe(caminho_fdb, inicio_mes_passado, inicio_mes_atual)
            contagem_nfce = consultar_contagem_status_nfce(caminho_fdb, inicio_mes_passado, inicio_mes_atual)
            valor_total_nfe = consultar_valor_total_nfe(caminho_fdb, inicio_mes_passado, inicio_mes_atual)
            valor_total_nfce = consultar_valor_total_nfce(caminho_fdb, inicio_mes_passado, inicio_mes_atual)
            registros_nfe = consultar_notas_em_digitacao(caminho_fdb, inicio_mes_passado, inicio_mes_atual, tabela_fazenda)
            registros_nfce = consultar_nfce_bloqueios(caminho_fdb, inicio_mes_passado, inicio_mes_atual, tabela_fazenda)
            email_contador = "; ".join(emails_contador)
            possui_email_contador = "SIM" if emails_contador else "NAO"
            quantidade_bloqueios_envio = (
                contagem_nfe["nfe_digitacao"]
                + contagem_nfce["nfce_digitacao"]
                + contagem_nfce["nfce_aguardando"]
            )
            acao_recomendada = definir_acao_recomendada(quantidade_bloqueios_envio, bool(emails_contador))
            barra_progresso.avancar()
            codigo_empresa_resumo = extrair_codigo_backup(caminho_fbk.name) or dados_empresa["codigo_empresa"]
            documentos_configurados = (
                documentos_gerenciador_por_codigo.get(codigo_empresa_resumo)
                or documentos_gerenciador_por_codigo.get(dados_empresa["codigo_empresa"])
                or {}
            )

            resumo.append(
                {
                    "backup": caminho_fbk.name,
                    "banco_restaurado": caminho_fdb.name,
                    "caminho_fdb": str(caminho_fdb),
                    "caminho_fdb_relativo": caminho_relativo_monitor(caminho_fdb),
                    "codigo_empresa": codigo_empresa_resumo,
                    "codigo_empresa_base": dados_empresa["codigo_empresa"],
                    "nome_empresa": dados_empresa["nome_empresa"],
                    "razao_social": dados_empresa["razao_social"],
                    "cnpj_empresa": dados_empresa["cnpj_empresa"],
                    "documentos_configurados": documentos_configurados.get("documentos_configurados", "NFe | NFCe"),
                    "documento_nfe": documentos_configurados.get("documento_nfe", "S"),
                    "documento_nfce": documentos_configurados.get("documento_nfce", "S"),
                    "documento_cte": documentos_configurados.get("documento_cte", "N"),
                    "documento_nf_entrada": documentos_configurados.get("documento_nf_entrada", "N"),
                    "documentos_configurados_origem": documentos_configurados.get(
                        "documentos_configurados_origem",
                        "legado_monitor",
                    ),
                    "nfe_autorizadas": str(contagem_nfe["nfe_autorizadas"]),
                    "nfe_inutilizadas": str(contagem_nfe["nfe_inutilizadas"]),
                    "nfe_canceladas": str(contagem_nfe["nfe_canceladas"]),
                    "nfe_digitacao": str(contagem_nfe["nfe_digitacao"]),
                    "nfe_denegadas": str(contagem_nfe["nfe_denegadas"]),
                    "nfe_valor_total": serializar_valor_monetario(valor_total_nfe),
                    "nfce_autorizadas": str(contagem_nfce["nfce_autorizadas"]),
                    "nfce_inutilizadas": str(contagem_nfce["nfce_inutilizadas"]),
                    "nfce_canceladas": str(contagem_nfce["nfce_canceladas"]),
                    "nfce_digitacao": str(contagem_nfce["nfce_digitacao"]),
                    "nfce_aguardando": str(contagem_nfce["nfce_aguardando"]),
                    "nfce_valor_total": serializar_valor_monetario(valor_total_nfce),
                    "quantidade_bloqueios_envio": str(quantidade_bloqueios_envio),
                    "email_contador": email_contador,
                    "possui_email_contador": possui_email_contador,
                    "acao_recomendada": acao_recomendada,
                }
            )

            resumo_item = resumo[-1]

            barra_progresso.definir_status(f"Registrando resultado da base {indice_base}/{len(arquivos_fbk)}: {caminho_fbk.name}")
            resultados_empresas.append(criar_resultado_empresa(resumo_item))
            barra_progresso.avancar()

            for registro in registros_nfe:
                detalhes.append(
                    {
                        "backup": caminho_fbk.name,
                        "banco_restaurado": caminho_fdb.name,
                        "tipo_documento": "NFe",
                        "numero_documento": registro["numero_nf"],
                        **registro,
                    }
                )

            for registro in registros_nfce:
                detalhes.append(
                    {
                        "backup": caminho_fbk.name,
                        "banco_restaurado": caminho_fdb.name,
                        **registro,
                    }
                )

            atualizar_resumo_geral_monitor(status_monitor, resumo, detalhes, resultados_empresas)

        caminho_relatorio = ARQUIVO_RELATORIO_TXT
        barra_progresso.definir_status("Gerando relatorio TXT consolidado")
        caminho_relatorio_final = gerar_relatorio_txt(
            caminho_relatorio,
            resumo,
            inicio_mes_passado,
            inicio_mes_atual,
        )
        barra_progresso.avancar()
        barra_progresso.definir_status("Gerando planilha XLSX consolidada")
        caminho_relatorio_xlsx_final = gerar_relatorio_xlsx(
            ARQUIVO_RELATORIO_XLSX,
            resumo,
            detalhes,
            inicio_mes_passado,
            inicio_mes_atual,
        )
        barra_progresso.avancar()
        barra_progresso.finalizar("Processamento concluido")

        status_monitor["status_execucao"] = "concluido"
        status_monitor["mensagem"] = "Processamento concluido"
        status_monitor["finalizado_em"] = formatar_data_hora_br(datetime.now())
        arquivos_monitor = status_monitor["arquivos"]  # type: ignore[index]
        assert isinstance(arquivos_monitor, dict)
        arquivos_monitor["relatorio_txt"] = caminho_relativo_monitor(caminho_relatorio_final)
        arquivos_monitor["relatorio_xlsx"] = caminho_relativo_monitor(caminho_relatorio_xlsx_final)
        atualizar_resumo_geral_monitor(status_monitor, resumo, detalhes, resultados_empresas)
        salvar_status_monitor(status_monitor)

        imprimir_resultado(resumo, detalhes, inicio_mes_passado, inicio_mes_atual)

        print("\nArquivo gerado:")
        print(f"- {caminho_relatorio_final.name}")
        print(f"- {caminho_relatorio_xlsx_final.name}")

        total_aptas = sum(1 for item in resumo if empresa_pode_enviar(item))
        total_bloqueadas = len(resumo) - total_aptas
        print(f"\nEmpresas que podem fazer o envio: {total_aptas} de {len(arquivos_fbk)}")
        print(f"Empresas que nao podem fazer o envio: {total_bloqueadas} de {len(arquivos_fbk)}")
    except Exception as erro:
        barra_progresso.finalizar("Erro no processamento")
        status_monitor["status_execucao"] = "erro"
        status_monitor["mensagem"] = str(erro)
        status_monitor["finalizado_em"] = formatar_data_hora_br(datetime.now())
        atualizar_resumo_geral_monitor(status_monitor, resumo, detalhes, resultados_empresas)
        salvar_status_monitor(status_monitor)
        raise


if __name__ == "__main__":
    main()
