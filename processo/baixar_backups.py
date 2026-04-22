import json
import os
import random
import re
import shutil
import sys
import time
from datetime import datetime
from getpass import getpass
from html import escape, unescape
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.error import HTTPError, URLError
from urllib.parse import unquote, urljoin, urlsplit
from urllib.request import Request, urlopen

from selenium import webdriver
from selenium.common.exceptions import (
    NoAlertPresentException,
    TimeoutException,
    UnexpectedAlertPresentException,
    WebDriverException,
)
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from openpyxl import load_workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

try:
    import msvcrt
except ImportError:
    msvcrt = None


BASE_DIR = Path(__file__).resolve().parent
ROOT_DIR = BASE_DIR.parent
PORTAL_URL = os.getenv("PORTAL_URL", "http://192.168.1.11:8078/")
DOWNLOAD_DIR = BASE_DIR / "BasesZip"
PROFILE_ROOT = BASE_DIR / "selenium_profile"
PLANILHA_EMPRESAS_PADRAO = ROOT_DIR / "empresas todos.xlsx"
BACKUP_FILES_BASE_URL = os.getenv("BACKUP_FILES_BASE_URL", "http://192.168.1.150:8088/interface/files/")
PORTAL_LOGIN_ENV = "PORTAL_LOGIN"
PORTAL_PASSWORD_ENV = "PORTAL_PASSWORD"
MONITOR_MANAGED_ENV = "MONITOR_MANAGED"
BACKUP_SELECTED_CODES_ENV = "BACKUP_SELECTED_CODES"
BACKUP_TEST_CODES_ENV = "BACKUP_TEST_CODES"

LOGIN_INPUT_ID = "O24_id-inputEl"
PASSWORD_INPUT_ID = "O20_id-inputEl"
ACCESS_BUTTON_ID = "O34_id_td"
INVALID_CREDENTIALS_MESSAGEBOX_ID = "messagebox-1001"
CADASTRO_BUTTON_ID = "O8C_id"
COD_EMPRESA_INPUT_ID = "O3F2_id-inputEl"
DATA_TAB_ID = "O300_id_tab"
DATA_TAB_BTN_INNER_ID = "O300_id_tab-btnInnerEl"
DATA_CAMPO_ID = "O358_id-inputEl"
DATA_CAMPO_SINAL_CARREGAMENTO_ID = "O340_id-inputEl"
CODIGOS_MES_ATUAL_ARQUIVO = BASE_DIR / "codigos_empresas_mes_atual.txt"
RELATORIOS_PORTAL_DIR = BASE_DIR / "relatorios_portal"
DIAGNOSTICO_DIR = BASE_DIR / "monitor_data" / "backups_debug"
BACKUP_MES_STATUS_ARQUIVO = BASE_DIR / "monitor_data" / "backup_mes_status.json"
DATA_PORTAL_PATTERN = re.compile(r"^\d{2}/\d{2}/\d{4} \d{2}:\d{2}:\d{2}$")
BACKUP_LINK_PATTERN = re.compile(r'href="([^"]+\.zip(?:\?[^"]*)?)"', re.IGNORECASE)
BACKUP_TIMESTAMP_NOME_PATTERN = re.compile(r"_(\d{14})\.zip$", re.IGNORECASE)
TEMPO_ESPERA_CARREGAMENTO = 3
TEMPO_ESPERA_ANTES_CLIQUE_DADOS_ADICIONAIS = 0.1
TEMPO_ESPERA_APOS_SELECIONAR_EMPRESA = 0.2
TEMPO_ESPERA_DOWNLOAD_API_MIN = 2
TEMPO_ESPERA_DOWNLOAD_API_MAX = 5

BRAVE_CANDIDATES = (
    Path(r"C:\Program Files\BraveSoftware\Brave-Browser\Application\brave.exe"),
    Path(r"C:\Program Files (x86)\BraveSoftware\Brave-Browser\Application\brave.exe"),
)


class CredenciaisInvalidasError(RuntimeError):
    pass


class PortalIndisponivelError(RuntimeError):
    pass


class FluxoPortalError(RuntimeError):
    pass


class PlanilhaEmpresasError(RuntimeError):
    pass


class DiretorioDownloadsError(RuntimeError):
    pass


def registrar_log(mensagem: str) -> None:
    print(f"[{datetime.now():%H:%M:%S}] {mensagem}")


def mensagem_credenciais_invalidas_portal(erro: Exception | str) -> str:
    texto = " ".join(str(erro).split())
    if texto:
        return (
            "Login ou senha invalidos no portal. Confira as credenciais informadas no painel e tente novamente."
        )
    return "Nao foi possivel autenticar no portal. Confira as credenciais informadas e tente novamente."


def slug_para_arquivo(texto: str) -> str:
    slug = re.sub(r"[^A-Za-z0-9_-]+", "_", texto.strip())
    return slug.strip("_") or "diagnostico"


def texto_alerta_aberto(driver: webdriver.Chrome) -> str | None:
    try:
        texto = driver.switch_to.alert.text or ""
    except NoAlertPresentException:
        return None
    except WebDriverException:
        return None

    texto_limpo = " ".join(linha.strip() for linha in texto.splitlines() if linha.strip())
    return texto_limpo or "(alerta sem texto)"


def texto_alerta_inesperado(driver: webdriver.Chrome, erro: Exception | None = None) -> str:
    texto = getattr(erro, "alert_text", None)
    if texto:
        texto_limpo = " ".join(linha.strip() for linha in str(texto).splitlines() if linha.strip())
        if texto_limpo:
            return texto_limpo

    texto = texto_alerta_aberto(driver)
    if texto:
        return texto

    if erro is not None:
        return str(erro).strip() or "Alerta inesperado sem texto."

    return "Alerta inesperado sem texto."


def erro_alerta_portal(
    driver: webdriver.Chrome,
    contexto: str,
    erro: Exception | None = None,
) -> FluxoPortalError:
    return FluxoPortalError(
        f"O portal exibiu um alerta durante {contexto}: {texto_alerta_inesperado(driver, erro)}"
    )


def listar_elementos_seguro(
    driver: webdriver.Chrome,
    by: By,
    valor: str,
    contexto: str,
):
    try:
        return driver.find_elements(by, valor)
    except UnexpectedAlertPresentException as erro:
        raise erro_alerta_portal(driver, contexto, erro) from erro


def salvar_diagnostico_portal(
    driver: webdriver.Chrome,
    motivo: str,
    codigo_empresa: str | None = None,
) -> Path | None:
    try:
        DIAGNOSTICO_DIR.mkdir(parents=True, exist_ok=True)
    except OSError:
        return None

    partes = [datetime.now().strftime("%Y%m%d_%H%M%S")]
    if codigo_empresa:
        partes.append(f"empresa_{slug_para_arquivo(codigo_empresa)}")
    partes.append(slug_para_arquivo(motivo)[:60])
    prefixo = "_".join(partes)

    caminho_txt = DIAGNOSTICO_DIR / f"{prefixo}.txt"
    caminho_html = DIAGNOSTICO_DIR / f"{prefixo}.html"
    caminho_png = DIAGNOSTICO_DIR / f"{prefixo}.png"

    url_atual = "<indisponivel>"
    titulo_atual = "<indisponivel>"
    ready_state = "<indisponivel>"
    alerta_aberto = None

    try:
        url_atual = driver.current_url
    except WebDriverException:
        pass

    try:
        titulo_atual = driver.title
    except WebDriverException:
        pass

    try:
        ready_state = str(driver.execute_script("return document.readyState"))
    except WebDriverException:
        pass

    alerta_aberto = texto_alerta_aberto(driver)

    linhas = [
        f"Gerado em: {datetime.now():%d/%m/%Y %H:%M:%S}",
        f"Motivo: {motivo}",
        f"Empresa: {codigo_empresa or '-'}",
        f"URL: {url_atual}",
        f"Titulo: {titulo_atual}",
        f"document.readyState: {ready_state}",
        f"Alerta aberto: {alerta_aberto or 'nao'}",
    ]

    try:
        caminho_txt.write_text("\n".join(linhas) + "\n", encoding="utf-8")
    except OSError:
        return None

    try:
        with caminho_html.open("w", encoding="utf-8", errors="replace") as arquivo_html:
            arquivo_html.write(driver.page_source)
    except (OSError, WebDriverException):
        pass

    try:
        driver.save_screenshot(str(caminho_png))
    except WebDriverException:
        pass

    return caminho_txt


def localizar_brave() -> Path:
    override = os.getenv("BRAVE_PATH", "").strip()
    if override:
        caminho = Path(override)
        if caminho.is_file():
            return caminho
        raise FileNotFoundError(f"BRAVE_PATH informado nao existe: {caminho}")

    for caminho in BRAVE_CANDIDATES:
        if caminho.is_file():
            return caminho

    raise FileNotFoundError("Nao foi possivel localizar o Brave neste computador.")


def ler_senha_mascarada(prompt: str) -> str:
    if msvcrt is None or not sys.stdin.isatty() or not sys.stdout.isatty():
        return getpass(prompt)

    sys.stdout.write(prompt)
    sys.stdout.flush()

    senha: list[str] = []

    while True:
        caractere = msvcrt.getwch()

        if caractere in {"\r", "\n"}:
            sys.stdout.write("\n")
            sys.stdout.flush()
            return "".join(senha)

        if caractere == "\003":
            sys.stdout.write("\n")
            sys.stdout.flush()
            raise KeyboardInterrupt

        if caractere in {"\b", "\x7f"}:
            if senha:
                senha.pop()
                sys.stdout.write("\b \b")
                sys.stdout.flush()
            continue

        if caractere in {"\x00", "\xe0"}:
            msvcrt.getwch()
            continue

        senha.append(caractere)
        sys.stdout.write("*")
        sys.stdout.flush()


def executando_no_monitor() -> bool:
    return os.getenv(MONITOR_MANAGED_ENV, "").strip().lower() in {"1", "true", "yes", "on"}


def existe_credencial_no_ambiente() -> bool:
    return bool(os.getenv(PORTAL_LOGIN_ENV, "").strip() or os.getenv(PORTAL_PASSWORD_ENV, ""))


def obter_credenciais_ambiente() -> tuple[str, str] | None:
    login = os.getenv(PORTAL_LOGIN_ENV, "").strip()
    senha = os.getenv(PORTAL_PASSWORD_ENV, "")

    if not login and not senha:
        return None

    if not login or not senha:
        raise ValueError(
            f"Configure {PORTAL_LOGIN_ENV} e {PORTAL_PASSWORD_ENV} juntos para executar o baixar_backups.py sem interacao."
        )

    return login, senha


def pedir_credenciais() -> tuple[str, str]:
    credenciais_ambiente = obter_credenciais_ambiente()
    if credenciais_ambiente is not None:
        registrar_log("Usando credenciais configuradas no ambiente para acessar o portal.")
        return credenciais_ambiente

    if executando_no_monitor():
        raise ValueError(
            f"Configure {PORTAL_LOGIN_ENV} e {PORTAL_PASSWORD_ENV} no ambiente do monitor para iniciar o baixar_backups.py pela web."
        )

    login = input("Login do portal: ").strip()
    if not login:
        raise ValueError("O login nao pode ficar vazio.")

    senha = ler_senha_mascarada("Senha do portal: ")
    if not senha:
        raise ValueError("A senha nao pode ficar vazia.")

    return login, senha


def pedir_credenciais_validas() -> tuple[str, str]:
    while True:
        try:
            return pedir_credenciais()
        except ValueError as erro:
            print(str(erro))
            if executando_no_monitor() or existe_credencial_no_ambiente():
                raise


def resolver_caminho_planilha_empresas() -> Path:
    caminho_configurado = os.getenv("PLANILHA_EMPRESAS_PATH", "").strip()
    caminho_planilha = Path(caminho_configurado) if caminho_configurado else PLANILHA_EMPRESAS_PADRAO
    if not caminho_planilha.is_absolute():
        caminho_planilha = (ROOT_DIR / caminho_planilha).resolve()

    if not caminho_planilha.is_file():
        raise PlanilhaEmpresasError(f"Planilha de empresas nao encontrada: {caminho_planilha}")

    return caminho_planilha


def normalizar_codigo_empresa(valor_celula) -> str | None:
    if valor_celula is None:
        return None

    texto = str(valor_celula).strip()
    if not texto:
        return None

    texto = re.sub(r"\.0+$", "", texto)
    codigo = re.sub(r"\D", "", texto)
    return codigo or None


def carregar_codigos_empresas_planilha(caminho_planilha: Path) -> list[str]:
    try:
        workbook = load_workbook(caminho_planilha, read_only=True, data_only=True)
    except Exception as erro:
        raise PlanilhaEmpresasError(
            f"Nao foi possivel abrir a planilha de empresas: {caminho_planilha}"
        ) from erro

    codigos: list[str] = []
    vistos: set[str] = set()

    try:
        planilha = workbook.active
        for linha in planilha.iter_rows(values_only=True):
            if not linha:
                continue

            codigo = normalizar_codigo_empresa(linha[0])
            if not codigo or codigo in vistos:
                continue

            vistos.add(codigo)
            codigos.append(codigo)
    finally:
        workbook.close()

    if not codigos:
        raise PlanilhaEmpresasError(
            f"Nenhum codigo de empresa valido foi encontrado na planilha: {caminho_planilha}"
        )

    return codigos


def obter_codigos_empresas_processamento(codigos_planilha: list[str]) -> list[str]:
    codigos_selecionados = carregar_codigos_empresas_selecionados_ambiente()
    if codigos_selecionados:
        return codigos_selecionados
    codigos_teste = carregar_codigos_empresas_teste_ambiente()
    if codigos_teste:
        return codigos_teste
    return list(codigos_planilha)


def carregar_codigos_empresas_selecionados_ambiente() -> list[str]:
    valor = os.getenv(BACKUP_SELECTED_CODES_ENV, "").strip()
    if not valor:
        return []

    codigos: list[str] = []
    vistos: set[str] = set()
    for parte in valor.split(","):
        codigo = normalizar_codigo_empresa(parte)
        if not codigo or codigo in vistos:
            continue
        vistos.add(codigo)
        codigos.append(codigo)

    return codigos


def carregar_codigos_empresas_teste_ambiente() -> list[str]:
    valor = os.getenv(BACKUP_TEST_CODES_ENV, "").strip()
    if not valor:
        return []

    codigos: list[str] = []
    vistos: set[str] = set()
    for parte in valor.split(","):
        codigo = normalizar_codigo_empresa(parte)
        if not codigo or codigo in vistos:
            continue
        vistos.add(codigo)
        codigos.append(codigo)

    return codigos


def limpar_downloads_anteriores(download_dir: Path) -> None:
    download_dir_resolvido = download_dir.resolve()
    base_dir_resolvido = BASE_DIR.resolve()

    if download_dir_resolvido == base_dir_resolvido or base_dir_resolvido not in download_dir_resolvido.parents:
        raise DiretorioDownloadsError(
            f"O diretorio de downloads informado nao e seguro para limpeza: {download_dir_resolvido}"
        )

    removidos = 0
    for item in download_dir_resolvido.iterdir():
        try:
            if item.is_symlink() or item.is_file():
                item.unlink()
            elif item.is_dir():
                shutil.rmtree(item)
            else:
                item.unlink()
            removidos += 1
        except OSError as erro:
            raise DiretorioDownloadsError(
                f"Nao foi possivel limpar o item {item.name} em {download_dir_resolvido}: {erro}"
            ) from erro

    registrar_log(f"Pasta de downloads limpa: {download_dir_resolvido} ({removidos} item(ns) removido(s)).")


def formatar_codigo_empresa_seis_digitos(codigo_empresa: str) -> str:
    codigo_limpo = normalizar_codigo_empresa(codigo_empresa)
    if not codigo_limpo:
        raise FluxoPortalError("Nao foi possivel formatar o codigo da empresa para o download do backup.")
    return codigo_limpo.zfill(6)


def construir_url_listagem_backups(codigo_empresa: str) -> str:
    codigo_formatado = formatar_codigo_empresa_seis_digitos(codigo_empresa)
    return urljoin(BACKUP_FILES_BASE_URL.rstrip("/") + "/", f"{codigo_formatado}/")


def extrair_arquivos_zip_listagem(conteudo_html: str) -> list[str]:
    arquivos: list[str] = []
    vistos: set[str] = set()

    for correspondencia in BACKUP_LINK_PATTERN.findall(conteudo_html):
        href = unquote(unescape(correspondencia.strip()))
        nome_arquivo = Path(urlsplit(href).path).name
        if not nome_arquivo.lower().endswith(".zip"):
            continue
        if nome_arquivo in vistos:
            continue
        vistos.add(nome_arquivo)
        arquivos.append(nome_arquivo)

    return arquivos


def extrair_timestamp_nome_backup(nome_arquivo: str) -> datetime | None:
    correspondencia = BACKUP_TIMESTAMP_NOME_PATTERN.search(nome_arquivo)
    if correspondencia is None:
        return None

    try:
        return datetime.strptime(correspondencia.group(1), "%d%m%Y%H%M%S")
    except ValueError:
        return None


def listar_backups_empresa(codigo_empresa: str) -> list[tuple[datetime, str, str]]:
    url_listagem = construir_url_listagem_backups(codigo_empresa)
    requisicao = Request(
        url_listagem,
        headers={"User-Agent": "Mozilla/5.0"},
        method="GET",
    )

    try:
        with urlopen(requisicao, timeout=20) as resposta:
            conteudo_html = resposta.read().decode("utf-8", errors="replace")
    except HTTPError as erro:
        raise FluxoPortalError(
            f"Nao foi possivel acessar a pasta de backups da empresa {formatar_codigo_empresa_seis_digitos(codigo_empresa)}: HTTP {erro.code}."
        ) from erro
    except URLError as erro:
        motivo = getattr(erro, "reason", erro)
        raise FluxoPortalError(
            f"Nao foi possivel conectar ao servidor de backups da empresa {formatar_codigo_empresa_seis_digitos(codigo_empresa)}: {motivo}"
        ) from erro

    arquivos = extrair_arquivos_zip_listagem(conteudo_html)
    if not arquivos:
        raise FluxoPortalError(
            f"Nao encontrei arquivos ZIP na pasta de backups da empresa {formatar_codigo_empresa_seis_digitos(codigo_empresa)}."
        )

    backups: list[tuple[datetime, str, str]] = []
    for nome_arquivo in arquivos:
        timestamp = extrair_timestamp_nome_backup(nome_arquivo)
        if timestamp is None:
            continue
        backups.append((timestamp, nome_arquivo, urljoin(url_listagem, nome_arquivo)))

    if not backups:
        raise FluxoPortalError(
            f"Nao encontrei arquivos ZIP validos com timestamp na pasta da empresa {formatar_codigo_empresa_seis_digitos(codigo_empresa)}."
        )

    return backups


def selecionar_backup_mais_recente_mes_atual(
    codigo_empresa: str,
    backups: list[tuple[datetime, str, str]],
) -> tuple[datetime, str, str]:
    agora = datetime.now()
    backups_mes_atual = [
        backup
        for backup in backups
        if backup[0].year == agora.year and backup[0].month == agora.month
    ]

    if not backups_mes_atual:
        raise FluxoPortalError(
            f"A empresa {formatar_codigo_empresa_seis_digitos(codigo_empresa)} foi marcada com backup no mes atual no portal, mas nao encontrei ZIPs desse mes no servidor."
        )

    return max(backups_mes_atual, key=lambda item: item[0])


def baixar_arquivo_backup(url_arquivo: str, caminho_destino: Path) -> None:
    caminho_destino.parent.mkdir(parents=True, exist_ok=True)
    caminho_temporario = caminho_destino.with_suffix(caminho_destino.suffix + ".part")
    if caminho_temporario.exists():
        caminho_temporario.unlink()

    requisicao = Request(
        url_arquivo,
        headers={"User-Agent": "Mozilla/5.0"},
        method="GET",
    )

    try:
        with urlopen(requisicao, timeout=120) as resposta, caminho_temporario.open("wb") as arquivo_destino:
            shutil.copyfileobj(resposta, arquivo_destino)
    except (HTTPError, URLError, OSError) as erro:
        try:
            if caminho_temporario.exists():
                caminho_temporario.unlink()
        except OSError:
            pass
        raise FluxoPortalError(f"Nao foi possivel baixar o arquivo {Path(urlsplit(url_arquivo).path).name}: {erro}") from erro

    caminho_temporario.replace(caminho_destino)


def aguardar_antes_download_api(nome_arquivo: str) -> None:
    atraso_segundos = random.randint(TEMPO_ESPERA_DOWNLOAD_API_MIN, TEMPO_ESPERA_DOWNLOAD_API_MAX)
    registrar_log(
        f"Aguardando {atraso_segundos}s antes de iniciar o download pela API: {nome_arquivo}."
    )
    time.sleep(atraso_segundos)


def baixar_backup_mais_recente_empresa(codigo_empresa: str, download_dir: Path) -> Path:
    backups = listar_backups_empresa(codigo_empresa)
    timestamp_backup, nome_arquivo, url_arquivo = selecionar_backup_mais_recente_mes_atual(
        codigo_empresa,
        backups,
    )

    caminho_destino = download_dir / nome_arquivo
    registrar_log(
        f"Baixando o backup mais recente da empresa {formatar_codigo_empresa_seis_digitos(codigo_empresa)}: {nome_arquivo} ({timestamp_backup:%d/%m/%Y %H:%M:%S})."
    )
    aguardar_antes_download_api(nome_arquivo)
    baixar_arquivo_backup(url_arquivo, caminho_destino)
    print(
        f"Backup mais recente da empresa {formatar_codigo_empresa_seis_digitos(codigo_empresa)} baixado em {caminho_destino.name}."
    )
    return caminho_destino


def verificar_portal_disponivel() -> None:
    requisicao = Request(
        PORTAL_URL,
        headers={"User-Agent": "Mozilla/5.0"},
        method="GET",
    )

    try:
        with urlopen(requisicao, timeout=5):
            return
    except HTTPError:
        return
    except URLError as erro:
        motivo = getattr(erro, "reason", erro)
        raise PortalIndisponivelError(
            f"Nao foi possivel conectar ao portal em {PORTAL_URL}: {motivo}"
        ) from erro


def criar_driver(brave_path: Path, profile_dir: Path, download_dir: Path) -> webdriver.Chrome:
    opcoes = Options()
    opcoes.binary_location = str(brave_path)
    opcoes.add_argument("--no-first-run")
    opcoes.add_argument("--disable-default-apps")
    opcoes.add_argument("--disable-popup-blocking")
    opcoes.add_argument("--remote-debugging-port=0")
    opcoes.add_argument(f"--user-data-dir={profile_dir}")

    prefs = {
        "download.default_directory": str(download_dir),
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "profile.default_content_setting_values.automatic_downloads": 1,
        "profile.default_content_setting_values.popups": 0,
        "safebrowsing.enabled": True,
    }
    opcoes.add_experimental_option("prefs", prefs)

    driver = webdriver.Chrome(options=opcoes)
    try:
        driver.execute_cdp_cmd(
            "Page.setDownloadBehavior",
            {
                "behavior": "allow",
                "downloadPath": str(download_dir),
            },
        )
    except WebDriverException:
        pass
    return driver


def clicar_com_fallback(driver: webdriver.Chrome, elemento) -> None:
    try:
        elemento.click()
    except UnexpectedAlertPresentException as erro:
        raise erro_alerta_portal(driver, "clicar em um elemento do portal", erro) from erro
    except WebDriverException:
        try:
            driver.execute_script("arguments[0].click();", elemento)
        except UnexpectedAlertPresentException as erro:
            raise erro_alerta_portal(driver, "clicar em um elemento do portal", erro) from erro


def localizar_messagebox_credenciais(driver: webdriver.Chrome):
    for elemento in listar_elementos_seguro(
        driver,
        By.ID,
        INVALID_CREDENTIALS_MESSAGEBOX_ID,
        "verificar mensagem de credenciais",
    ):
        try:
            if elemento.is_displayed():
                return elemento
        except WebDriverException:
            continue
    return None


def localizar_elemento_visivel(driver: webdriver.Chrome, by: By, valor: str):
    for elemento in listar_elementos_seguro(driver, by, valor, f"localizar o elemento {valor}"):
        try:
            if elemento.is_displayed():
                return elemento
        except WebDriverException:
            continue
    return None


def localizar_elemento_interagivel(driver: webdriver.Chrome, by: By, valor: str):
    for elemento in listar_elementos_seguro(driver, by, valor, f"localizar o elemento interagivel {valor}"):
        try:
            if elemento.is_displayed() and elemento.is_enabled():
                return elemento
        except WebDriverException:
            continue
    return None


def ler_valor_campo_visivel(driver: webdriver.Chrome, campo_id: str) -> str | None:
    campo = localizar_elemento_visivel(driver, By.ID, campo_id)
    if campo is None:
        return None

    valor = (campo.get_attribute("value") or campo.text or "").strip()
    return valor or None


def preencher_campo_empresa(driver: webdriver.Chrome, campo, codigo_empresa: str) -> str:
    campo.click()
    time.sleep(0.1)

    try:
        ActionChains(driver).click(campo).key_down(Keys.CONTROL).send_keys("a").key_up(Keys.CONTROL).send_keys(Keys.DELETE).perform()
    except WebDriverException:
        campo.send_keys(Keys.CONTROL, "a")
        campo.send_keys(Keys.DELETE)

    try:
        driver.execute_script(
            """
            const campo = arguments[0];
            campo.focus();
            campo.value = '';
            campo.dispatchEvent(new Event('input', { bubbles: true }));
            campo.dispatchEvent(new Event('change', { bubbles: true }));
            """,
            campo,
        )
    except UnexpectedAlertPresentException as erro:
        raise erro_alerta_portal(driver, "limpar o campo do codigo da empresa", erro) from erro
    except WebDriverException:
        pass

    campo.clear()
    campo.send_keys(codigo_empresa)
    time.sleep(0.2)
    valor_digitado = (campo.get_attribute("value") or "").strip()
    if valor_digitado != codigo_empresa:
        try:
            driver.execute_script(
                """
                const campo = arguments[0];
                const valor = arguments[1];
                campo.focus();
                campo.value = valor;
                campo.dispatchEvent(new Event('input', { bubbles: true }));
                campo.dispatchEvent(new Event('change', { bubbles: true }));
                """,
                campo,
                codigo_empresa,
            )
        except UnexpectedAlertPresentException as erro:
            raise erro_alerta_portal(driver, "preencher o codigo da empresa", erro) from erro
        valor_digitado = (campo.get_attribute("value") or "").strip()

    return valor_digitado


def enviar_enter_campo_empresa(driver: webdriver.Chrome, campo, codigo_empresa: str) -> None:
    try:
        ActionChains(driver).move_to_element(campo).click(campo).pause(0.1).send_keys(Keys.RETURN).perform()
        return
    except UnexpectedAlertPresentException as erro:
        raise erro_alerta_portal(driver, f"confirmar o codigo da empresa {codigo_empresa}", erro) from erro
    except WebDriverException:
        pass

    try:
        campo.click()
        campo.send_keys(Keys.RETURN)
        return
    except UnexpectedAlertPresentException as erro:
        raise erro_alerta_portal(driver, f"confirmar o codigo da empresa {codigo_empresa}", erro) from erro
    except WebDriverException:
        pass

    try:
        driver.execute_script(
            """
            const campo = arguments[0];
            campo.focus();
            const opcoes = { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true, cancelable: true };
            campo.dispatchEvent(new KeyboardEvent('keydown', opcoes));
            campo.dispatchEvent(new KeyboardEvent('keypress', opcoes));
            campo.dispatchEvent(new KeyboardEvent('keyup', opcoes));
            """,
            campo,
        )
    except UnexpectedAlertPresentException as erro:
        raise erro_alerta_portal(driver, f"confirmar o codigo da empresa {codigo_empresa}", erro) from erro


def portal_ainda_carregando(driver: webdriver.Chrome) -> bool:
    try:
        return bool(
            driver.execute_script(
                """
                const elementos = Array.from(document.querySelectorAll(
                  '.x-mask, .x-mask-msg, .x-mask-msg-default, .x-mask-loading'
                ));
                return elementos.some((elemento) => {
                  const estilo = window.getComputedStyle(elemento);
                  const visivel =
                    estilo.display !== 'none' &&
                    estilo.visibility !== 'hidden' &&
                    Number.parseFloat(estilo.opacity || '1') > 0;
                  return visivel && elemento.offsetParent !== null;
                });
                """
            )
        )
    except UnexpectedAlertPresentException as erro:
        raise erro_alerta_portal(driver, "verificar o carregamento do portal", erro) from erro
    except WebDriverException:
        return True


def carregamento_portal_concluido(driver: webdriver.Chrome, contexto: str) -> bool:
    alerta = texto_alerta_aberto(driver)
    if alerta:
        raise erro_alerta_portal(driver, contexto)
    return not portal_ainda_carregando(driver)


def aguardar_fim_carregamento_portal(
    driver: webdriver.Chrome,
    timeout: int = TEMPO_ESPERA_CARREGAMENTO,
    contexto: str = "carregamento do portal",
) -> None:
    try:
        WebDriverWait(driver, timeout, poll_frequency=0.2).until(
            lambda navegador: carregamento_portal_concluido(navegador, contexto)
        )
    except FluxoPortalError:
        raise
    except TimeoutException as erro:
        raise FluxoPortalError(
            f"O portal continuou carregando por mais de {timeout}s durante {contexto} e nao liberou a tela para a proxima etapa."
        ) from erro


def texto_messagebox(elemento) -> str:
    texto = " ".join(linha.strip() for linha in elemento.text.splitlines() if linha.strip())
    return texto or "Credenciais invalidas."


def portal_logado(driver: webdriver.Chrome) -> bool:
    return localizar_elemento_visivel(driver, By.ID, CADASTRO_BUTTON_ID) is not None


def salvar_codigo_empresa_mes_atual(codigo_empresa: str) -> bool:
    codigo_limpo = codigo_empresa.strip()
    if not codigo_limpo:
        return False

    codigos_existentes: list[str] = []
    if CODIGOS_MES_ATUAL_ARQUIVO.exists():
        codigos_existentes = [
            linha.strip()
            for linha in CODIGOS_MES_ATUAL_ARQUIVO.read_text(encoding="utf-8").splitlines()
            if linha.strip()
        ]

    if codigo_limpo in codigos_existentes:
        return False

    codigos_existentes.append(codigo_limpo)
    conteudo = "\n".join(codigos_existentes) + "\n"
    CODIGOS_MES_ATUAL_ARQUIVO.write_text(conteudo, encoding="utf-8")
    return True


def reiniciar_codigos_empresas_mes_atual() -> None:
    CODIGOS_MES_ATUAL_ARQUIVO.write_text("", encoding="utf-8")


def carregar_codigos_empresas_mes_atual() -> list[str]:
    if not CODIGOS_MES_ATUAL_ARQUIVO.exists():
        return []

    codigos: list[str] = []
    vistos: set[str] = set()

    for linha in CODIGOS_MES_ATUAL_ARQUIVO.read_text(encoding="utf-8").splitlines():
        codigo = normalizar_codigo_empresa(linha)
        if not codigo or codigo in vistos:
            continue
        vistos.add(codigo)
        codigos.append(codigo)

    return codigos


def criar_snapshot_progresso_backup_mes(
    atual: int,
    total: int,
    status: str,
) -> dict[str, object]:
    total_normalizado = max(total, 0)
    atual_normalizado = min(max(atual, 0), total_normalizado) if total_normalizado else 0
    percentual = round((atual_normalizado / total_normalizado) * 100, 1) if total_normalizado else 0.0
    return {
        "atual": atual_normalizado,
        "total": total_normalizado,
        "percentual": percentual,
        "status": status,
    }


def criar_status_backup_mes(caminho_planilha: Path, codigos_empresas: list[str]) -> dict[str, object]:
    return {
        "status_execucao": "aguardando",
        "mensagem": "Aguardando verificacao do portal.",
        "atualizado_em": "",
        "planilha": str(caminho_planilha),
        "total_planilha": len(codigos_empresas),
        "total_com_backup_mes": 0,
        "total_sem_backup_mes": 0,
        "empresas_com_backup_mes": [],
        "empresas_sem_backup_mes": [],
        "falhas": [],
        "progresso": criar_snapshot_progresso_backup_mes(
            atual=0,
            total=len(codigos_empresas),
            status="Aguardando inicio da verificacao.",
        ),
    }


def salvar_status_backup_mes(status_backup_mes: dict[str, object]) -> None:
    BACKUP_MES_STATUS_ARQUIVO.parent.mkdir(parents=True, exist_ok=True)
    status_backup_mes["atualizado_em"] = f"{datetime.now():%d-%m-%Y %H:%M:%S}"
    BACKUP_MES_STATUS_ARQUIVO.write_text(
        json.dumps(status_backup_mes, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def atualizar_status_backup_mes(
    status_backup_mes: dict[str, object],
    codigos_empresas: list[str],
    falhas: list[tuple[str, str]],
    status_execucao: str,
    mensagem: str,
    progresso_atual: int | None = None,
    progresso_status: str | None = None,
) -> None:
    codigos_com_backup = carregar_codigos_empresas_mes_atual()
    codigos_com_backup_set = set(codigos_com_backup)
    progresso_existente = status_backup_mes.get("progresso")
    total_empresas = len(codigos_empresas)
    atual_existente = 0
    status_existente = "Aguardando inicio da verificacao."
    if isinstance(progresso_existente, dict):
        atual_existente = int(progresso_existente.get("atual") or 0)
        status_existente = str(progresso_existente.get("status") or status_existente)

    if progresso_atual is None:
        progresso_atual = atual_existente
    if progresso_status is None:
        if status_execucao == "concluido":
            progresso_status = "Verificacao concluida."
            progresso_atual = total_empresas
        elif status_execucao == "erro":
            progresso_status = status_existente
        else:
            progresso_status = status_existente

    codigos_referencia_sem_backup = (
        codigos_empresas
        if progresso_atual >= total_empresas or status_execucao == "concluido"
        else codigos_empresas[:progresso_atual]
    )
    codigos_sem_backup = [
        codigo
        for codigo in codigos_referencia_sem_backup
        if codigo not in codigos_com_backup_set
    ]

    status_backup_mes["status_execucao"] = status_execucao
    status_backup_mes["mensagem"] = mensagem
    status_backup_mes["total_planilha"] = len(codigos_empresas)
    status_backup_mes["total_com_backup_mes"] = len(codigos_com_backup)
    status_backup_mes["total_sem_backup_mes"] = len(codigos_sem_backup)
    status_backup_mes["empresas_com_backup_mes"] = codigos_com_backup
    status_backup_mes["empresas_sem_backup_mes"] = codigos_sem_backup
    status_backup_mes["falhas"] = [
        {"codigo_empresa": codigo_empresa, "motivo": motivo}
        for codigo_empresa, motivo in falhas
    ]
    status_backup_mes["progresso"] = criar_snapshot_progresso_backup_mes(
        atual=progresso_atual,
        total=total_empresas,
        status=progresso_status,
    )
    salvar_status_backup_mes(status_backup_mes)


def realizar_login(driver: webdriver.Chrome, login: str, senha: str) -> None:
    espera = WebDriverWait(driver, 30)
    try:
        driver.get(PORTAL_URL)
    except WebDriverException as erro:
        mensagem = str(erro)
        if any(
            codigo in mensagem
            for codigo in (
                "ERR_CONNECTION_REFUSED",
                "ERR_NAME_NOT_RESOLVED",
                "ERR_CONNECTION_TIMED_OUT",
                "ERR_ADDRESS_UNREACHABLE",
                "ERR_INTERNET_DISCONNECTED",
            )
        ):
            raise PortalIndisponivelError(
                f"Nao foi possivel abrir o portal em {PORTAL_URL}. Verifique se ele esta online e acessivel na rede."
            ) from erro
        raise

    campo_login = espera.until(EC.visibility_of_element_located((By.ID, LOGIN_INPUT_ID)))
    campo_senha = espera.until(EC.visibility_of_element_located((By.ID, PASSWORD_INPUT_ID)))
    botao_acessar = espera.until(EC.presence_of_element_located((By.ID, ACCESS_BUTTON_ID)))

    campo_login.clear()
    campo_login.send_keys(login)
    campo_senha.clear()
    campo_senha.send_keys(senha)
    clicar_com_fallback(driver, botao_acessar)
    registrar_log("Login enviado. Aguardando a area logada do portal.")


def aguardar_area_logada(driver: webdriver.Chrome) -> None:
    try:
        WebDriverWait(driver, 20, poll_frequency=0.2).until(
            lambda navegador: (
                localizar_messagebox_credenciais(navegador) is not None
                or portal_logado(navegador)
                or (
                    not any(
                        elemento.is_displayed()
                        for elemento in listar_elementos_seguro(
                            navegador,
                            By.ID,
                            LOGIN_INPUT_ID,
                            "verificar a tela de login apos o acesso",
                        )
                    )
                    and not portal_ainda_carregando(navegador)
                )
            )
        )
    except TimeoutException:
        if executando_no_monitor():
            raise FluxoPortalError(
                "Login enviado, mas a area principal do portal nao abriu no tempo esperado durante a execucao pelo monitor."
            ) from None
        print("Login enviado, mas a area principal do portal ainda nao abriu.")
        print("Se houver validacao extra no portal, conclua manualmente no Brave.")
        input("Quando a tela principal estiver pronta, pressione Enter para continuar...")

    messagebox = localizar_messagebox_credenciais(driver)
    if messagebox is not None:
        raise CredenciaisInvalidasError(texto_messagebox(messagebox))

    if not portal_logado(driver):
        raise FluxoPortalError(
            f"Nao encontrei o botao Cadastro ({CADASTRO_BUTTON_ID}) depois de concluir o login."
        )

    registrar_log("Area logada detectada. Prosseguindo para o cadastro de clientes.")
    print("Login concluido com sucesso no portal.")


def abrir_cadastro_clientes(driver: webdriver.Chrome) -> None:
    espera = WebDriverWait(driver, 20, poll_frequency=0.2)

    try:
        botao_cadastro = espera.until(EC.element_to_be_clickable((By.ID, CADASTRO_BUTTON_ID)))
    except TimeoutException as erro:
        raise FluxoPortalError(
            f"Nao encontrei o botao Cadastro ({CADASTRO_BUTTON_ID}) depois do login."
        ) from erro

    registrar_log("Abrindo o cadastro de clientes no portal.")
    driver.execute_script("arguments[0].scrollIntoView({block: 'center', inline: 'center'});", botao_cadastro)
    clicar_com_fallback(driver, botao_cadastro)
    time.sleep(2.5)

    try:
        espera.until(EC.element_to_be_clickable((By.ID, COD_EMPRESA_INPUT_ID)))
    except TimeoutException as erro:
        raise FluxoPortalError(
            f"Nao encontrei o campo de codigo da empresa ({COD_EMPRESA_INPUT_ID}) depois de abrir Cadastro."
        ) from erro

    print("Cadastro de clientes aberto.")


def selecionar_empresa(driver: webdriver.Chrome, codigo_empresa: str) -> None:
    espera = WebDriverWait(driver, 20, poll_frequency=0.2)

    try:
        campo_empresa = espera.until(EC.element_to_be_clickable((By.ID, COD_EMPRESA_INPUT_ID)))
    except TimeoutException as erro:
        raise FluxoPortalError(
            f"Nao encontrei o campo de codigo da empresa ({COD_EMPRESA_INPUT_ID}) depois de abrir Cadastro."
        ) from erro

    registrar_log(f"Selecionando a empresa {codigo_empresa}.")
    campo_empresa.click()
    campo_empresa.send_keys(Keys.CONTROL + "a")
    campo_empresa.send_keys(Keys.BACKSPACE)
    campo_empresa.send_keys(codigo_empresa)
    valor_digitado = (campo_empresa.get_attribute("value") or "").strip()
    registrar_log(f"Campo de empresa preenchido com: {valor_digitado or '<vazio>'}")
    if valor_digitado != codigo_empresa:
        valor_digitado = preencher_campo_empresa(driver, campo_empresa, codigo_empresa)
        registrar_log(f"Campo de empresa refeito com: {valor_digitado or '<vazio>'}")

    enviar_enter_campo_empresa(driver, campo_empresa, codigo_empresa)
    registrar_log(f"Codigo {codigo_empresa} enviado. Aguardando o portal carregar a empresa.")
    time.sleep(TEMPO_ESPERA_APOS_SELECIONAR_EMPRESA)
    print(f"Empresa {codigo_empresa} carregada no cadastro.")


def verificar_data_e_salvar_codigo_empresa(driver: webdriver.Chrome, codigo_empresa: str) -> None:
    espera = WebDriverWait(driver, 20, poll_frequency=0.2)
    registrar_log(f"Validando a data cadastrada para a empresa {codigo_empresa}.")

    try:
        aba_dados = espera.until(EC.element_to_be_clickable((By.ID, DATA_TAB_BTN_INNER_ID)))
    except TimeoutException as erro:
        raise FluxoPortalError(
            f"Nao encontrei a aba de data ({DATA_TAB_BTN_INNER_ID}) depois de selecionar a empresa."
        ) from erro

    registrar_log(f"Abrindo a aba de dados para a empresa {codigo_empresa}.")
    driver.execute_script("arguments[0].scrollIntoView({block: 'center', inline: 'center'});", aba_dados)
    time.sleep(TEMPO_ESPERA_ANTES_CLIQUE_DADOS_ADICIONAIS)
    clicar_com_fallback(driver, aba_dados)
    time.sleep(0.8)
    clicar_com_fallback(driver, aba_dados)

    try:
        WebDriverWait(driver, 15).until(
            EC.any_of(
                EC.presence_of_element_located((By.ID, DATA_CAMPO_ID)),
                EC.presence_of_element_located((By.ID, DATA_CAMPO_SINAL_CARREGAMENTO_ID)),
            )
        )
        time.sleep(1.3)
        registrar_log(f"Lendo a data do campo {DATA_CAMPO_ID} para a empresa {codigo_empresa}.")
        valor_data = espera.until(
            lambda navegador: (
                valor
                if (valor := ler_valor_campo_visivel(navegador, DATA_CAMPO_ID))
                and DATA_PORTAL_PATTERN.fullmatch(valor)
                else None
            )
        )
    except TimeoutException as erro:
        raise FluxoPortalError(
            f"Nao consegui ler uma data valida no campo {DATA_CAMPO_ID} depois de abrir a aba {DATA_TAB_ID}."
        ) from erro

    try:
        data_portal = datetime.strptime(valor_data, "%d/%m/%Y %H:%M:%S")
    except ValueError as erro:
        raise FluxoPortalError(
            f"O valor lido no campo {DATA_CAMPO_ID} nao esta no formato esperado: {valor_data}"
        ) from erro

    agora = datetime.now()
    if data_portal.year == agora.year and data_portal.month == agora.month:
        codigo_salvo = salvar_codigo_empresa_mes_atual(codigo_empresa)
        situacao = "salvo" if codigo_salvo else "ja estava salvo"
        print(
            f"Data lida {valor_data}. Codigo da empresa {codigo_empresa} {situacao} em {CODIGOS_MES_ATUAL_ARQUIVO.name}."
        )
        baixar_backup_mais_recente_empresa(codigo_empresa, DOWNLOAD_DIR)
        return

    print(
        f"Data lida {valor_data}. Codigo da empresa {codigo_empresa} nao foi salvo porque nao pertence ao mes atual."
    )


def processar_empresas(
    driver: webdriver.Chrome,
    codigos_empresas: list[str],
    status_backup_mes: dict[str, object],
) -> list[tuple[str, str]]:
    abrir_cadastro_clientes(driver)

    falhas: list[tuple[str, str]] = []
    total_empresas = len(codigos_empresas)

    atualizar_status_backup_mes(
        status_backup_mes,
        codigos_empresas,
        falhas,
        "executando",
        "Cadastro aberto. Iniciando a verificacao das empresas.",
        progresso_atual=0,
        progresso_status="Cadastro de clientes aberto. Preparando a verificacao.",
    )

    for indice, codigo_empresa in enumerate(codigos_empresas, start=1):
        atualizar_status_backup_mes(
            status_backup_mes,
            codigos_empresas,
            falhas,
            "executando",
            f"Verificando empresa {indice}/{total_empresas}: {codigo_empresa}.",
            progresso_atual=indice - 1,
            progresso_status=f"Empresa atual: {codigo_empresa} ({indice}/{total_empresas}).",
        )
        print(f"Processando empresa {indice}/{len(codigos_empresas)}: {codigo_empresa}")
        try:
            selecionar_empresa(driver, codigo_empresa)
            verificar_data_e_salvar_codigo_empresa(driver, codigo_empresa)
            atualizar_status_backup_mes(
                status_backup_mes,
                codigos_empresas,
                falhas,
                "executando",
                f"Empresa {codigo_empresa} verificada com sucesso.",
                progresso_atual=indice,
                progresso_status=f"{indice}/{total_empresas} empresas verificadas.",
            )
        except FluxoPortalError as erro:
            caminho_diagnostico = salvar_diagnostico_portal(
                driver,
                "falha_processar_empresa",
                codigo_empresa,
            )
            falhas.append((codigo_empresa, str(erro)))
            atualizar_status_backup_mes(
                status_backup_mes,
                codigos_empresas,
                falhas,
                "executando",
                f"Empresa {codigo_empresa} falhou, mas a verificacao continuou.",
                progresso_atual=indice,
                progresso_status=f"{indice}/{total_empresas} empresas verificadas.",
            )
            print(f"Falha ao processar a empresa {codigo_empresa}: {erro}")
            if caminho_diagnostico is not None:
                print(f"Diagnostico salvo em: {caminho_diagnostico}")

    print(f"Empresas processadas: {len(codigos_empresas) - len(falhas)} de {len(codigos_empresas)}")
    if falhas:
        print("Empresas com falha:")
        for codigo_empresa, motivo in falhas:
            print(f"- {codigo_empresa}: {motivo}")

    return falhas


def main() -> int:
    try:
        brave_path = localizar_brave()
    except FileNotFoundError as erro:
        print(str(erro))
        return 1

    try:
        caminho_planilha = resolver_caminho_planilha_empresas()
        codigos_planilha = carregar_codigos_empresas_planilha(caminho_planilha)
    except PlanilhaEmpresasError as erro:
        print(str(erro))
        return 1

    codigos_empresas = obter_codigos_empresas_processamento(codigos_planilha)
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
    PROFILE_ROOT.mkdir(parents=True, exist_ok=True)
    status_backup_mes = criar_status_backup_mes(caminho_planilha, codigos_empresas)
    salvar_status_backup_mes(status_backup_mes)

    try:
        limpar_downloads_anteriores(DOWNLOAD_DIR)
    except DiretorioDownloadsError as erro:
        atualizar_status_backup_mes(
            status_backup_mes,
            codigos_empresas,
            [],
            "erro",
            str(erro),
        )
        print(str(erro))
        return 1

    print(f"Portal: {PORTAL_URL}")
    print(f"Brave: {brave_path}")
    print(f"Downloads: {DOWNLOAD_DIR}")
    print(f"Planilha: {caminho_planilha}")
    print(f"Empresas na planilha: {len(codigos_planilha)}")
    codigos_selecionados = carregar_codigos_empresas_selecionados_ambiente()
    codigos_teste = carregar_codigos_empresas_teste_ambiente()
    if codigos_selecionados:
        print(f"Empresas selecionadas para esta execucao: {len(codigos_empresas)}")
    elif codigos_teste:
        print(f"Modo de teste ativo com {len(codigos_empresas)} empresas: {', '.join(codigos_empresas)}")
    else:
        print(f"Empresas consideradas nesta execucao: {len(codigos_empresas)}")

    while True:
        try:
            login, senha = pedir_credenciais_validas()
        except ValueError as erro:
            atualizar_status_backup_mes(
                status_backup_mes,
                codigos_empresas,
                [],
                "erro",
                str(erro),
            )
            print(str(erro))
            return 1

        credenciais_ambiente_ativas = existe_credencial_no_ambiente()

        try:
            verificar_portal_disponivel()
        except PortalIndisponivelError as erro:
            print(str(erro))
            print("Confirme se o sistema do portal esta aberto na maquina/servidor e se a porta esta correta.")
            return 1

        with TemporaryDirectory(prefix="brave-backups-", dir=PROFILE_ROOT) as profile_dir:
            driver = criar_driver(brave_path, Path(profile_dir), DOWNLOAD_DIR.resolve())
            try:
                realizar_login(driver, login, senha)
                aguardar_area_logada(driver)
                reiniciar_codigos_empresas_mes_atual()
                status_backup_mes["status_execucao"] = "executando"
                status_backup_mes["mensagem"] = "Verificando empresas com backup no mes atual."
                status_backup_mes["progresso"] = criar_snapshot_progresso_backup_mes(
                    atual=0,
                    total=len(codigos_empresas),
                    status="Login concluido. Preparando a verificacao das empresas.",
                )
                salvar_status_backup_mes(status_backup_mes)
                falhas = processar_empresas(driver, codigos_empresas, status_backup_mes)
                atualizar_status_backup_mes(
                    status_backup_mes,
                    codigos_empresas,
                    falhas,
                    "concluido",
                    "Verificacao de backup do mes concluida.",
                    progresso_atual=len(codigos_empresas),
                    progresso_status="Verificacao concluida.",
                )
                if executando_no_monitor():
                    registrar_log("Levantamento concluido no modo monitorado. Encerrando o navegador.")
                else:
                    input("Brave pronto. Pressione Enter depois de terminar os downloads para fechar o navegador...")
                return 0
            except CredenciaisInvalidasError as erro:
                if credenciais_ambiente_ativas or executando_no_monitor():
                    mensagem = mensagem_credenciais_invalidas_portal(erro)
                    atualizar_status_backup_mes(
                        status_backup_mes,
                        codigos_empresas,
                        [],
                        "erro",
                        mensagem,
                    )
                    print(mensagem)
                    return 1
                print(mensagem_credenciais_invalidas_portal(erro))
                print("O navegador sera fechado e as credenciais serao solicitadas novamente.")
            except PortalIndisponivelError as erro:
                atualizar_status_backup_mes(
                    status_backup_mes,
                    codigos_empresas,
                    [],
                    "erro",
                    str(erro),
                )
                print(str(erro))
                return 1
            except UnexpectedAlertPresentException as erro:
                caminho_diagnostico = salvar_diagnostico_portal(driver, "alerta_inesperado_portal")
                erro_formatado = erro_alerta_portal(driver, "interagir com o portal", erro)
                atualizar_status_backup_mes(
                    status_backup_mes,
                    codigos_empresas,
                    [],
                    "erro",
                    str(erro_formatado),
                )
                if caminho_diagnostico is not None:
                    print(f"Diagnostico salvo em: {caminho_diagnostico}")
                print(erro_formatado)
                return 1
            except FluxoPortalError as erro:
                caminho_diagnostico = salvar_diagnostico_portal(driver, "falha_fluxo_portal")
                atualizar_status_backup_mes(
                    status_backup_mes,
                    codigos_empresas,
                    [],
                    "erro",
                    str(erro),
                )
                if caminho_diagnostico is not None:
                    print(f"Diagnostico salvo em: {caminho_diagnostico}")
                print(str(erro))
                return 1
            finally:
                driver.quit()


if __name__ == "__main__":
    sys.exit(main())
