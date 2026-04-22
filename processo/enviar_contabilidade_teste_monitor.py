import json
import os
import sqlite3
import sys
from datetime import date, datetime
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
MONITOR_DATA_DIR = BASE_DIR / "monitor_data"
BANCO_ENVIOS_CONTABILIDADE = MONITOR_DATA_DIR / "envios_contabilidade.db"
ACCOUNTING_SELECTED_BACKUPS_ENV = "ACCOUNTING_SELECTED_BACKUPS_JSON"
ACCOUNTING_OVERRIDE_RECIPIENT_ENV = "ACCOUNTING_OVERRIDE_RECIPIENT"
DESTINO_CONTABILIDADE_LABEL = "Contador de cada empresa"

from controle_envios_xml import (
    ORIGEM_MONITOR_CONTABILIDADE,
    competencia_mes,
    listar_registros_competencia,
    sincronizar_registro_envio,
)
from listar_empresas_backup_monitor import conectar_gerenciador_remoto, consultar_empresas
from registrar_envio_manual_monitor import (
    atualizar_registro_remoto_t003,
    consultar_observacoes_remotas_t005,
    inserir_registro_remoto_t003,
    limpar_observacoes_remotas_t005,
    registro_remoto_existe,
)

from XML import (
    ACAO_PODE_ENVIAR,
    ARQUIVO_STATUS_MONITOR,
    PASTA_TEMP,
    ROOT_DIR,
    extrair_codigo_backup,
    preparar_e_enviar_xmls_teste,
    restaurar_fbk,
    smtp_configurado,
)


def inicializar_banco_envios() -> None:
    MONITOR_DATA_DIR.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(BANCO_ENVIOS_CONTABILIDADE) as conexao:
        conexao.execute(
            """
            create table if not exists envios_contabilidade (
                id integer primary key autoincrement,
                registrado_em text not null,
                mes_envio text not null,
                periodo_inicio text not null,
                periodo_fim_inclusivo text not null,
                backup text not null,
                codigo_empresa text not null,
                nome_empresa text not null,
                email_contador text not null,
                destinatario text not null,
                status_execucao text not null,
                status_envio text not null,
                smtp_configurado text not null,
                quantidade_xml_nfe integer not null,
                quantidade_xml_nfce integer not null,
                quantidade_xml_cte integer not null default 0,
                quantidade_xml_nf_entrada integer not null default 0,
                zip_path text not null,
                pdf_path text not null
            )
            """
        )
        colunas = {
            str(linha[1]).strip().lower()
            for linha in conexao.execute("pragma table_info(envios_contabilidade)").fetchall()
        }
        if "quantidade_xml_cte" not in colunas:
            conexao.execute(
                """
                alter table envios_contabilidade
                add column quantidade_xml_cte integer not null default 0
                """
            )
        if "quantidade_xml_nf_entrada" not in colunas:
            conexao.execute(
                """
                alter table envios_contabilidade
                add column quantidade_xml_nf_entrada integer not null default 0
                """
            )
        conexao.execute(
            """
            create index if not exists idx_envios_contabilidade_mes_envio
            on envios_contabilidade (mes_envio, registrado_em desc)
            """
        )
        conexao.commit()


def registrar_envio_contabilidade(payload: dict[str, str]) -> dict[str, object]:
    inicializar_banco_envios()
    registrado_em = datetime.now()
    mes_envio = registrado_em.strftime("%Y-%m")

    with sqlite3.connect(BANCO_ENVIOS_CONTABILIDADE) as conexao:
        conexao.execute(
            """
            insert into envios_contabilidade (
                registrado_em,
                mes_envio,
                periodo_inicio,
                periodo_fim_inclusivo,
                backup,
                codigo_empresa,
                nome_empresa,
                email_contador,
                destinatario,
                status_execucao,
                status_envio,
                smtp_configurado,
                quantidade_xml_nfe,
                quantidade_xml_nfce,
                quantidade_xml_cte,
                quantidade_xml_nf_entrada,
                zip_path,
                pdf_path
            ) values (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                registrado_em.isoformat(timespec="seconds"),
                mes_envio,
                str(payload.get("periodo_inicio", "")),
                str(payload.get("periodo_fim_inclusivo", "")),
                str(payload.get("backup", "")),
                str(payload.get("codigo_empresa", "")),
                str(payload.get("nome_empresa", "")),
                str(payload.get("email_contador", "")),
                str(payload.get("destinatario", "")),
                str(payload.get("status_execucao", "")),
                str(payload.get("status_envio", "")),
                str(payload.get("smtp_configurado", "")),
                int(str(payload.get("quantidade_xml_nfe", "0")) or "0"),
                int(str(payload.get("quantidade_xml_nfce", "0")) or "0"),
                int(str(payload.get("quantidade_xml_cte", "0")) or "0"),
                int(str(payload.get("quantidade_xml_nf_entrada", "0")) or "0"),
                str(payload.get("zip", "")),
                str(payload.get("pdf", "")),
            ),
        )

        total_envios_mes = int(
            conexao.execute(
                "select count(*) from envios_contabilidade where mes_envio = ?",
                (mes_envio,),
            ).fetchone()[0]
        )
        ultimos_envios = [
            {
                "registrado_em": str(linha[0]),
                "codigo_empresa": str(linha[1]),
                "nome_empresa": str(linha[2]),
                "destinatario": str(linha[3]),
                "status_envio": str(linha[4]),
            }
            for linha in conexao.execute(
                """
                select registrado_em, codigo_empresa, nome_empresa, destinatario, status_envio
                from envios_contabilidade
                where mes_envio = ?
                order by registrado_em desc
                limit 5
                """,
                (mes_envio,),
            ).fetchall()
        ]
        conexao.commit()

    return {
        "banco_registro_envios": str(BANCO_ENVIOS_CONTABILIDADE),
        "mes_envio_atual": mes_envio,
        "total_envios_mes_atual": total_envios_mes,
        "ultimo_envio_registrado_em": registrado_em.strftime("%d-%m-%Y %H:%M:%S"),
        "envios_mes_recentes": ultimos_envios,
    }


def carregar_status_monitor() -> dict[str, object]:
    if not ARQUIVO_STATUS_MONITOR.is_file():
        raise FileNotFoundError(f"Arquivo de status do monitor nao encontrado: {ARQUIVO_STATUS_MONITOR}")

    return json.loads(ARQUIVO_STATUS_MONITOR.read_text(encoding="utf-8"))


def listar_empresas_liberadas(status_monitor: dict[str, object]) -> list[dict[str, str]]:
    bases = status_monitor.get("bases")
    if not isinstance(bases, list):
        return []

    liberadas: list[dict[str, str]] = []
    for item in bases:
        if not isinstance(item, dict):
            continue
        if str(item.get("acao_recomendada", "")) != ACAO_PODE_ENVIAR:
            continue
        liberadas.append({str(chave): "" if valor is None else str(valor) for chave, valor in item.items()})

    return liberadas


def carregar_backups_selecionados() -> list[str]:
    bruto = os.getenv(ACCOUNTING_SELECTED_BACKUPS_ENV, "").strip()
    if not bruto:
        raise ValueError("Nenhuma empresa foi selecionada para o envio da contabilidade.")

    try:
        dados = json.loads(bruto)
    except json.JSONDecodeError as erro:
        raise ValueError("Nao foi possivel interpretar a selecao das empresas para a contabilidade.") from erro

    if not isinstance(dados, list):
        raise ValueError("A selecao das empresas para a contabilidade esta em formato invalido.")

    selecionados: list[str] = []
    vistos: set[str] = set()
    for item in dados:
        backup = str(item or "").strip()
        if not backup or backup in vistos:
            continue
        vistos.add(backup)
        selecionados.append(backup)

    if not selecionados:
        raise ValueError("Nenhuma empresa valida foi selecionada para o envio da contabilidade.")

    return selecionados


def selecionar_empresas_liberadas(
    empresas_liberadas: list[dict[str, str]],
    backups_selecionados: list[str],
) -> list[dict[str, str]]:
    empresas_por_backup = {
        str(item.get("backup", "")).strip(): item
        for item in empresas_liberadas
        if str(item.get("backup", "")).strip()
    }

    selecionadas: list[dict[str, str]] = []
    faltantes: list[str] = []
    for backup in backups_selecionados:
        item = empresas_por_backup.get(backup)
        if item is None:
            faltantes.append(backup)
            continue
        selecionadas.append(item)

    if faltantes:
        raise RuntimeError(
            "As seguintes empresas nao estao mais disponiveis para envio na execucao atual: "
            + ", ".join(faltantes)
        )

    if not selecionadas:
        raise RuntimeError("Nenhuma empresa liberada foi localizada entre as selecionadas.")

    return selecionadas


def obter_periodo_status(status_monitor: dict[str, object]) -> tuple[date, date]:
    periodo = status_monitor.get("periodo")
    if not isinstance(periodo, dict):
        raise ValueError("Periodo do status do monitor nao encontrado.")

    inicio_texto = str(periodo.get("inicio", "")).strip()
    fim_texto = str(periodo.get("fim", "")).strip()
    if not inicio_texto or not fim_texto:
        raise ValueError("Periodo do status do monitor esta incompleto.")

    inicio = datetime.strptime(inicio_texto, "%d-%m-%Y").date()
    fim_inclusivo = datetime.strptime(fim_texto, "%d-%m-%Y").date()
    fim_exclusivo = fim_inclusivo.fromordinal(fim_inclusivo.toordinal() + 1)
    return inicio, fim_exclusivo


def localizar_fdb_empresa(resumo_item: dict[str, str]) -> Path:
    caminho_fdb_salvo = str(resumo_item.get("caminho_fdb", "")).strip()
    if caminho_fdb_salvo:
        candidato_salvo = Path(caminho_fdb_salvo)
        if candidato_salvo.is_file():
            return candidato_salvo

    caminho_fdb_relativo = str(resumo_item.get("caminho_fdb_relativo", "")).strip()
    if caminho_fdb_relativo:
        candidato_relativo = ROOT_DIR / caminho_fdb_relativo
        if candidato_relativo.is_file():
            return candidato_relativo

    backup = str(resumo_item.get("backup", "")).strip()
    banco_restaurado = str(resumo_item.get("banco_restaurado", "")).strip()
    backup_stem = Path(backup).stem if backup else ""

    candidatos_fdb: list[Path] = []
    if backup_stem and banco_restaurado:
        candidatos_fdb.append(PASTA_TEMP / backup_stem / banco_restaurado)
    if banco_restaurado:
        candidatos_fdb.extend(PASTA_TEMP.rglob(banco_restaurado))
    if backup_stem:
        candidatos_fdb.extend(PASTA_TEMP.rglob(f"{backup_stem}.FDB"))

    vistos: set[str] = set()
    for candidato in candidatos_fdb:
        chave = str(candidato.resolve()).lower() if candidato.exists() else str(candidato).lower()
        if chave in vistos:
            continue
        vistos.add(chave)
        if candidato.is_file():
            return candidato

    candidatos_fbk: list[Path] = []
    if backup_stem and backup:
        candidatos_fbk.append(PASTA_TEMP / backup_stem / backup)
    if backup:
        candidatos_fbk.extend(PASTA_TEMP.rglob(backup))
    if backup_stem:
        candidatos_fbk.extend(PASTA_TEMP.rglob(f"{backup_stem}.FBK"))

    vistos.clear()
    for candidato in candidatos_fbk:
        chave = str(candidato.resolve()).lower() if candidato.exists() else str(candidato).lower()
        if chave in vistos:
            continue
        vistos.add(chave)
        if candidato.is_file():
            return restaurar_fbk(candidato)

    raise FileNotFoundError(
        f"Nao foi possivel localizar a base restaurada para a empresa {resumo_item.get('nome_empresa', '-')}: {backup or '<sem backup>'}"
    )


def montar_codigo_empresa(resumo_item: dict[str, str]) -> str:
    codigo = str(resumo_item.get("codigo_empresa", "")).strip()
    if codigo:
        return codigo
    return extrair_codigo_backup(str(resumo_item.get("backup", "")))


def carregar_destinatario_override() -> str:
    return str(os.getenv(ACCOUNTING_OVERRIDE_RECIPIENT_ENV, "")).strip()


def consultar_empresa_gerenciador(conexao, codigo_empresa: str) -> dict[str, int | str]:
    empresas = consultar_empresas(conexao, [codigo_empresa])
    if not empresas:
        raise RuntimeError(
            f"Nao foi possivel localizar a empresa {codigo_empresa} no Gerenciador de XML para registrar o envio."
        )
    return empresas[0]


def registrar_envio_gerenciador(
    conexao,
    resumo_item: dict[str, str],
    payload: dict[str, str],
    registros_competencia: dict[str, dict[str, str | int]],
) -> dict[str, str | int]:
    codigo_empresa = str(payload.get("codigo_empresa", "")).strip()
    if not codigo_empresa:
        raise RuntimeError("Codigo da empresa nao encontrado para registrar o envio no Gerenciador.")

    empresa_gerenciador = consultar_empresa_gerenciador(conexao, codigo_empresa)
    codigo_interno = int(empresa_gerenciador["codigo_interno"])
    nome_empresa = str(payload.get("nome_empresa", "")).strip() or str(empresa_gerenciador.get("empresa", "")).strip()
    competencia = competencia_mes()
    existente = registros_competencia.get(codigo_empresa, {})
    documentos = str(payload.get("documentos_configurados", "")).strip() or str(
        resumo_item.get("documentos_configurados", "")
    ).strip()

    t003_nr_codigo_existente = int(existente.get("t003_nr_codigo", 0) or 0)
    if (
        t003_nr_codigo_existente
        and str(existente.get("origem_registro", "")).strip() == ORIGEM_MONITOR_CONTABILIDADE
        and registro_remoto_existe(conexao, t003_nr_codigo_existente)
    ):
        remoto = atualizar_registro_remoto_t003(
            conexao,
            t003_nr_codigo=t003_nr_codigo_existente,
            codigo_interno=codigo_interno,
            documentos=documentos,
        )
    else:
        remoto = inserir_registro_remoto_t003(
            conexao,
            codigo_interno=codigo_interno,
            documentos=documentos,
        )

    if str(existente.get("origem_registro", "")).strip() == ORIGEM_MONITOR_CONTABILIDADE:
        backup_t005 = {
            "havia_registro": int(existente.get("t005_havia_registro", 0) or 0),
            "observacao_temporaria": str(existente.get("t005_ca_obs_backup", "")),
            "whatsapp_flag": str(existente.get("t005_ch_wt_backup", "")),
        }
    else:
        backup_t005 = consultar_observacoes_remotas_t005(
            conexao,
            codigo_interno=codigo_interno,
        )

    sincronizado = sincronizar_registro_envio(
        competencia=competencia,
        codigo_empresa=codigo_empresa,
        codigo_interno=codigo_interno,
        nome_empresa=nome_empresa,
        origem_registro=ORIGEM_MONITOR_CONTABILIDADE,
        data_envio=str(remoto["data_envio"]),
        hora_envio=str(remoto["hora_envio"]),
        t003_nr_codigo=int(remoto["t003_nr_codigo"]),
        t005_havia_registro=int(backup_t005.get("havia_registro", 0) or 0),
        t005_ca_obs_backup=str(backup_t005.get("observacao_temporaria", "")),
        t005_ch_wt_backup=str(backup_t005.get("whatsapp_flag", "")),
        documentos=documentos,
        backup=str(payload.get("backup", "")),
        email_contador=str(payload.get("email_contador", "")),
        observacao="Envio automatico para a contabilidade registrado pelo monitor e gravado no Gerenciador de XML.",
    )
    registros_competencia[codigo_empresa] = dict(sincronizado)

    limpar_observacoes_remotas_t005(
        conexao,
        codigo_interno=codigo_interno,
    )

    return {
        "codigo_interno": codigo_interno,
        "t003_nr_codigo": int(remoto["t003_nr_codigo"]),
        "data_envio": str(remoto["data_envio"]),
        "hora_envio": str(remoto["hora_envio"]),
        "t005_havia_registro": int(backup_t005.get("havia_registro", 0) or 0),
        "t005_ca_obs_backup": str(backup_t005.get("observacao_temporaria", "")),
        "t005_ch_wt_backup": str(backup_t005.get("whatsapp_flag", "")),
        "resultado_controle": str(sincronizado.get("resultado", "")),
    }


def montar_payload_envio_base(
    resumo_item: dict[str, str],
    inicio: date,
    fim_exclusivo: date,
) -> dict[str, str]:
    return {
        "backup": str(resumo_item.get("backup", "")),
        "codigo_empresa": montar_codigo_empresa(resumo_item),
        "nome_empresa": str(resumo_item.get("nome_empresa", "")),
        "email_contador": str(resumo_item.get("email_contador", "")).strip(),
        "periodo_inicio": inicio.isoformat(),
        "periodo_fim_inclusivo": date.fromordinal(fim_exclusivo.toordinal() - 1).isoformat(),
        "destinatario": str(resumo_item.get("email_contador", "")).strip(),
        "status_execucao": "erro",
        "status_envio": "FALHA",
        "smtp_configurado": "SIM" if smtp_configurado() else "NAO",
        "documentos_configurados": str(resumo_item.get("documentos_configurados", "")).strip(),
        "quantidade_xml_nfe": "0",
        "quantidade_xml_nfce": "0",
        "quantidade_xml_cte": "0",
        "quantidade_xml_nf_entrada": "0",
        "registro_gerenciador": "NAO_INICIADO",
        "codigo_interno_gerenciador": "",
        "t003_nr_codigo": "",
        "zip": "",
        "pdf": "",
        "pasta_pacote": "",
        "pasta_nfe": "",
        "pasta_nfce": "",
        "pasta_cte": "",
        "pasta_nf_entrada": "",
        "mensagem": "",
    }


def processar_envio_empresa(
    conexao_gerenciador,
    resumo_item: dict[str, str],
    inicio: date,
    fim_exclusivo: date,
    registros_competencia: dict[str, dict[str, str | int]],
) -> dict[str, str]:
    payload = montar_payload_envio_base(resumo_item, inicio, fim_exclusivo)
    destinatario_override = carregar_destinatario_override()
    email_contador = payload["email_contador"]
    destinatario_envio = destinatario_override or email_contador
    if not destinatario_envio:
        payload["mensagem"] = "Empresa sem e-mail do contador cadastrado e sem destinatario de teste."
        return payload

    caminho_fdb = localizar_fdb_empresa(resumo_item)
    resultado = preparar_e_enviar_xmls_teste(
        caminho_fdb,
        resumo_item,
        inicio,
        fim_exclusivo,
        destinatario_email=destinatario_envio,
    )

    caminho_pdf = Path(resultado["pdf"])
    pasta_pacote = caminho_pdf.parent
    pasta_nfe = pasta_pacote / "NFe"
    pasta_nfce = pasta_pacote / "NFCe"
    pasta_cte = pasta_pacote / "CTe"
    pasta_nf_entrada = pasta_pacote / "NF Entrada (Inotas)"
    payload.update(
        {
            "destinatario": resultado.get("destinatario", destinatario_envio),
            "status_execucao": "concluido",
            "status_envio": resultado.get("status_envio", ""),
            "documentos_configurados": resultado.get(
                "documentos_configurados",
                str(resumo_item.get("documentos_configurados", "")),
            ),
            "quantidade_xml_nfe": resultado.get("quantidade_xml_nfe", "0"),
            "quantidade_xml_nfce": resultado.get("quantidade_xml_nfce", "0"),
            "quantidade_xml_cte": resultado.get("quantidade_xml_cte", "0"),
            "quantidade_xml_nf_entrada": resultado.get("quantidade_xml_nf_entrada", "0"),
            "zip": resultado.get("zip", ""),
            "pdf": resultado.get("pdf", ""),
            "pasta_pacote": str(pasta_pacote),
            "pasta_nfe": str(pasta_nfe) if pasta_nfe.is_dir() else "",
            "pasta_nfce": str(pasta_nfce) if pasta_nfce.is_dir() else "",
            "pasta_cte": str(pasta_cte) if pasta_cte.is_dir() else "",
            "pasta_nf_entrada": str(pasta_nf_entrada) if pasta_nf_entrada.is_dir() else "",
            "mensagem": (
                f"Pacote enviado para {resultado.get('destinatario', destinatario_envio)}"
                if resultado.get("status_envio") == "ENVIADO"
                else "Pacote gerado sem disparo do e-mail."
            ),
        }
    )

    if payload.get("status_envio") == "ENVIADO":
        try:
            registro_gerenciador = registrar_envio_gerenciador(
                conexao_gerenciador,
                resumo_item,
                payload,
                registros_competencia,
            )
            payload.update(
                {
                    "registro_gerenciador": "SIM",
                    "codigo_interno_gerenciador": str(registro_gerenciador.get("codigo_interno", "")),
                    "t003_nr_codigo": str(registro_gerenciador.get("t003_nr_codigo", "")),
                }
            )
        except Exception as erro:
            payload["registro_gerenciador"] = "FALHA"
            payload["mensagem"] = f"{payload['mensagem']} Falha ao registrar no Gerenciador: {erro}"

    return payload


def main() -> int:
    status_monitor = carregar_status_monitor()
    empresas_liberadas = listar_empresas_liberadas(status_monitor)
    if not empresas_liberadas:
        raise RuntimeError("Nenhuma empresa liberada foi encontrada no status atual do monitor.")

    destinatario_override = carregar_destinatario_override()
    backups_selecionados = carregar_backups_selecionados()
    empresas_selecionadas = selecionar_empresas_liberadas(empresas_liberadas, backups_selecionados)
    inicio, fim_exclusivo = obter_periodo_status(status_monitor)
    envios_lote: list[dict[str, str]] = []
    total_enviados = 0
    total_sem_disparo = 0
    total_falhas = 0
    total_xml_nfe = 0
    total_xml_nfce = 0
    total_xml_cte = 0
    total_xml_nf_entrada = 0
    total_registros_gerenciador = 0
    total_falhas_registro_gerenciador = 0
    ultimo_registro: dict[str, object] = {}
    registros_competencia = listar_registros_competencia(competencia_mes())
    conexao_gerenciador = conectar_gerenciador_remoto()
    try:
        for resumo_item in empresas_selecionadas:
            try:
                item_payload = processar_envio_empresa(
                    conexao_gerenciador,
                    resumo_item,
                    inicio,
                    fim_exclusivo,
                    registros_competencia,
                )
            except Exception as erro:
                item_payload = montar_payload_envio_base(resumo_item, inicio, fim_exclusivo)
                item_payload["mensagem"] = str(erro)

            ultimo_registro = registrar_envio_contabilidade(item_payload)
            envios_lote.append(item_payload)
            total_xml_nfe += int(str(item_payload.get("quantidade_xml_nfe", "0")) or "0")
            total_xml_nfce += int(str(item_payload.get("quantidade_xml_nfce", "0")) or "0")
            total_xml_cte += int(str(item_payload.get("quantidade_xml_cte", "0")) or "0")
            total_xml_nf_entrada += int(str(item_payload.get("quantidade_xml_nf_entrada", "0")) or "0")

            if item_payload.get("registro_gerenciador") == "SIM":
                total_registros_gerenciador += 1
            elif item_payload.get("registro_gerenciador") == "FALHA":
                total_falhas_registro_gerenciador += 1

            if item_payload.get("status_envio") == "ENVIADO":
                total_enviados += 1
            elif item_payload.get("status_envio") == "ARTEFATOS_GERADOS_SEM_ENVIO":
                total_sem_disparo += 1
            else:
                total_falhas += 1
    finally:
        conexao_gerenciador.close()

    if (total_falhas or total_falhas_registro_gerenciador) and not (total_enviados or total_sem_disparo):
        status_execucao = "erro"
        status_envio = "FALHA"
    elif total_falhas or total_falhas_registro_gerenciador or (total_enviados and total_sem_disparo):
        status_execucao = "concluido"
        status_envio = "PARCIAL"
    elif total_sem_disparo:
        status_execucao = "concluido"
        status_envio = "ARTEFATOS_GERADOS_SEM_ENVIO"
    else:
        status_execucao = "concluido"
        status_envio = "ENVIADO"

    payload = {
        "status_execucao": status_execucao,
        "mensagem": (
            f"Empresas selecionadas: {len(empresas_selecionadas)} | "
            f"Enviadas: {total_enviados} | "
            f"Sem disparo: {total_sem_disparo} | "
            f"Falhas: {total_falhas} | "
            f"Registradas no gerenciador: {total_registros_gerenciador} | "
            f"Falhas no gerenciador: {total_falhas_registro_gerenciador}"
        ),
        "destinatario": destinatario_override or DESTINO_CONTABILIDADE_LABEL,
        "smtp_configurado": "SIM" if smtp_configurado() else "NAO",
        "backup": envios_lote[-1]["backup"] if envios_lote else "",
        "codigo_empresa": envios_lote[-1]["codigo_empresa"] if envios_lote else "",
        "nome_empresa": envios_lote[-1]["nome_empresa"] if envios_lote else "",
        "email_contador": envios_lote[-1]["email_contador"] if envios_lote else "",
        "documentos_configurados": envios_lote[-1]["documentos_configurados"] if envios_lote else "",
        "periodo_inicio": inicio.isoformat(),
        "periodo_fim_inclusivo": date.fromordinal(fim_exclusivo.toordinal() - 1).isoformat(),
        "status_envio": status_envio,
        "quantidade_xml_nfe": str(total_xml_nfe),
        "quantidade_xml_nfce": str(total_xml_nfce),
        "quantidade_xml_cte": str(total_xml_cte),
        "quantidade_xml_nf_entrada": str(total_xml_nf_entrada),
        "zip": envios_lote[-1]["zip"] if envios_lote else "",
        "pdf": envios_lote[-1]["pdf"] if envios_lote else "",
        "pasta_pacote": envios_lote[-1]["pasta_pacote"] if envios_lote else "",
        "pasta_nfe": envios_lote[-1]["pasta_nfe"] if envios_lote else "",
        "pasta_nfce": envios_lote[-1]["pasta_nfce"] if envios_lote else "",
        "pasta_cte": envios_lote[-1]["pasta_cte"] if envios_lote else "",
        "pasta_nf_entrada": envios_lote[-1]["pasta_nf_entrada"] if envios_lote else "",
        "total_empresas_selecionadas": len(empresas_selecionadas),
        "total_envios_enviados": total_enviados,
        "total_envios_sem_disparo": total_sem_disparo,
        "total_envios_com_falha": total_falhas,
        "total_registros_gerenciador": total_registros_gerenciador,
        "total_falhas_registro_gerenciador": total_falhas_registro_gerenciador,
        "envios_lote": envios_lote,
    }
    payload.update(ultimo_registro)
    json.dump(payload, sys.stdout, ensure_ascii=False, indent=2)
    sys.stdout.write("\n")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as erro:
        print(str(erro), file=sys.stderr)
        raise
