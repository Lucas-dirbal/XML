from __future__ import annotations

import json
import os
import sys
from datetime import datetime
from pathlib import Path

import fdb

from controle_envios_xml import (
    BANCO_CONTROLE_ENVIOS,
    competencia_mes,
    listar_registros_competencia,
    normalizar_documentos,
    registrar_envio_manual,
    remover_registro_manual,
)
from listar_empresas_backup_monitor import (
    FIREBIRD_CHARSET,
    FIREBIRD_PASSWORD,
    FIREBIRD_USER,
    conectar_gerenciador_remoto,
    consultar_empresas,
    resolver_dsn_gerenciador,
    resolver_caminho_gerenciador,
)


SELECTED_CODES_ENV = "BACKUP_SELECTED_CODES"
MANUAL_ACTION_ENV = "MANUAL_ACTION"
MANUAL_DOCUMENTOS_ENV = "MANUAL_DOCUMENTOS"
MANUAL_RESPONSAVEL_ENV = "MANUAL_RESPONSAVEL"
MANUAL_RESPONSAVEL_HOSTNAME_ENV = "MANUAL_RESPONSAVEL_HOSTNAME"
MANUAL_RESPONSAVEL_IP_ENV = "MANUAL_RESPONSAVEL_IP"
MANUAL_RESPONSAVEL_USER_AGENT_ENV = "MANUAL_RESPONSAVEL_USER_AGENT"
MARCADOR_COMPUTADOR = os.getenv("MONITOR_XML_COMPUTADOR", "MONITOR-WEB")
MARCADOR_USUARIO = os.getenv("MONITOR_XML_USUARIO", "Monitor Web")
MARCADOR_LOGIN = os.getenv("MONITOR_XML_LOGIN", "MONITOR WEB")
MANUAL_ACTION_LOG = BANCO_CONTROLE_ENVIOS.parent / "manual_backup_actions.jsonl"


def carregar_codigos_selecionados() -> list[str]:
    bruto = os.getenv(SELECTED_CODES_ENV, "").strip()
    if not bruto:
        raise ValueError("Nenhuma empresa foi selecionada para o registro manual.")

    codigos: list[str] = []
    vistos: set[str] = set()
    for item in bruto.split(","):
        codigo = "".join(ch for ch in str(item or "") if ch.isdigit()).strip()
        if not codigo or codigo in vistos:
            continue
        vistos.add(codigo)
        codigos.append(codigo)

    if not codigos:
        raise ValueError("Nenhum codigo valido foi recebido para o registro manual.")

    return codigos


def carregar_acao_manual() -> str:
    acao = os.getenv(MANUAL_ACTION_ENV, "register").strip().lower()
    if acao not in {"register", "remove"}:
        raise ValueError("Acao manual invalida. Use 'register' ou 'remove'.")
    return acao


def carregar_documentos_manuais() -> str:
    bruto = os.getenv(MANUAL_DOCUMENTOS_ENV, "").strip()
    if not bruto:
        return ""
    return normalizar_documentos(bruto)


def carregar_responsavel_manual() -> dict[str, str]:
    identificador = os.getenv(MANUAL_RESPONSAVEL_ENV, "").strip()
    nome_maquina = os.getenv(MANUAL_RESPONSAVEL_HOSTNAME_ENV, "").strip()
    ip = os.getenv(MANUAL_RESPONSAVEL_IP_ENV, "").strip()
    user_agent = os.getenv(MANUAL_RESPONSAVEL_USER_AGENT_ENV, "").strip()
    return {
        "identificador": identificador or nome_maquina or ip or "desconhecido",
        "nome_maquina": nome_maquina,
        "ip": ip,
        "user_agent": user_agent,
    }


def registrar_log_acao_manual(
    *,
    acao: str,
    competencia: str,
    codigo_empresa: str,
    codigo_interno: int,
    nome_empresa: str,
    resultado: str,
    documentos: str,
    t003_nr_codigo: int,
    responsavel: dict[str, str],
) -> None:
    MANUAL_ACTION_LOG.parent.mkdir(parents=True, exist_ok=True)
    registro = {
        "registrado_em": datetime.now().isoformat(timespec="seconds"),
        "acao": acao,
        "competencia": competencia,
        "codigo_empresa": codigo_empresa,
        "codigo_interno": codigo_interno,
        "nome_empresa": nome_empresa,
        "resultado": resultado,
        "documentos": documentos,
        "t003_nr_codigo": t003_nr_codigo,
        "responsavel": responsavel.get("identificador", "desconhecido"),
        "nome_maquina": responsavel.get("nome_maquina", ""),
        "ip": responsavel.get("ip", ""),
        "user_agent": responsavel.get("user_agent", ""),
    }
    with MANUAL_ACTION_LOG.open("a", encoding="utf-8") as arquivo:
        arquivo.write(json.dumps(registro, ensure_ascii=False) + "\n")


def flags_documentos(documentos: str) -> dict[str, str]:
    texto = normalizar_documentos(documentos)
    texto_normalizado = f"|{texto.lower().replace(' ', '')}|"
    return {
        "nfe": "S" if "|nfe|" in texto_normalizado else "N",
        "nfce": "S" if "|nfce|" in texto_normalizado else "N",
        "cte": "S" if "|cte|" in texto_normalizado else "N",
        "nf_entrada": "S" if "|nfedeentrada(inotas)|" in texto_normalizado else "N",
    }


def inserir_registro_remoto_t003(
    conexao: fdb.Connection,
    *,
    codigo_interno: int,
    documentos: str,
) -> dict[str, str | int]:
    agora = datetime.now()
    data_envio = agora.date()
    hora_envio = agora.time().replace(microsecond=0)
    flags = flags_documentos(documentos)
    cursor = conexao.cursor()
    cursor.execute(
        """
        insert into t003_registros (
            t003_dt_registro,
            t003_hr_registro,
            t001_nr_codigo,
            t003_ca_computador,
            t003_ca_usuario,
            t004_ca_nome,
            t003_ca_nfe,
            t003_ca_nfce,
            t003_ca_cte,
            t003_ca_nf_entrada
        ) values (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        returning t003_nr_codigo
        """,
        (
            data_envio,
            hora_envio,
            int(codigo_interno),
            MARCADOR_COMPUTADOR,
            MARCADOR_USUARIO,
            MARCADOR_LOGIN,
            flags["nfe"],
            flags["nfce"],
            flags["cte"],
            flags["nf_entrada"],
        ),
    )
    retorno = cursor.fetchone()
    conexao.commit()
    return {
        "t003_nr_codigo": int(retorno[0]),
        "data_envio": data_envio.isoformat(),
        "hora_envio": hora_envio.strftime("%H:%M:%S"),
    }


def registro_remoto_existe(conexao: fdb.Connection, t003_nr_codigo: int) -> bool:
    cursor = conexao.cursor()
    cursor.execute(
        """
        select count(*)
        from t003_registros
        where t003_nr_codigo = ?
        """,
        (int(t003_nr_codigo),),
    )
    return int(cursor.fetchone()[0] or 0) > 0


def atualizar_registro_remoto_t003(
    conexao: fdb.Connection,
    *,
    t003_nr_codigo: int,
    codigo_interno: int,
    documentos: str,
) -> dict[str, str | int]:
    agora = datetime.now()
    data_envio = agora.date()
    hora_envio = agora.time().replace(microsecond=0)
    flags = flags_documentos(documentos)
    cursor = conexao.cursor()
    cursor.execute(
        """
        update t003_registros
        set
            t003_dt_registro = ?,
            t003_hr_registro = ?,
            t001_nr_codigo = ?,
            t003_ca_computador = ?,
            t003_ca_usuario = ?,
            t004_ca_nome = ?,
            t003_ca_nfe = ?,
            t003_ca_nfce = ?,
            t003_ca_cte = ?,
            t003_ca_nf_entrada = ?
        where t003_nr_codigo = ?
        """,
        (
            data_envio,
            hora_envio,
            int(codigo_interno),
            MARCADOR_COMPUTADOR,
            MARCADOR_USUARIO,
            MARCADOR_LOGIN,
            flags["nfe"],
            flags["nfce"],
            flags["cte"],
            flags["nf_entrada"],
            int(t003_nr_codigo),
        ),
    )
    conexao.commit()
    return {
        "t003_nr_codigo": int(t003_nr_codigo),
        "data_envio": data_envio.isoformat(),
        "hora_envio": hora_envio.strftime("%H:%M:%S"),
    }


def remover_registro_remoto_t003(conexao: fdb.Connection, *, t003_nr_codigo: int) -> bool:
    if not t003_nr_codigo:
        return False

    cursor = conexao.cursor()
    cursor.execute(
        """
        delete from t003_registros
        where t003_nr_codigo = ?
          and t003_ca_computador = ?
          and t003_ca_usuario = ?
          and t004_ca_nome = ?
        """,
        (
            int(t003_nr_codigo),
            MARCADOR_COMPUTADOR,
            MARCADOR_USUARIO,
            MARCADOR_LOGIN,
        ),
    )
    conexao.commit()
    return not registro_remoto_existe(conexao, int(t003_nr_codigo))


def limpar_observacoes_remotas_t005(conexao: fdb.Connection, *, codigo_interno: int) -> None:
    cursor = conexao.cursor()
    cursor.execute(
        """
        update t005_observacoes
        set
            t005_ca_obs = ?,
            t005_ch_wt = ?
        where t001_nr_codigo = ?
        """,
        (
            "",
            "N",
            int(codigo_interno),
        ),
    )
    conexao.commit()


def consultar_observacoes_remotas_t005(conexao: fdb.Connection, *, codigo_interno: int) -> dict[str, str | int]:
    cursor = conexao.cursor()
    cursor.execute(
        """
        select first 1
            coalesce(trim(cast(t005_ca_obs as varchar(255))), '') as observacao_temporaria,
            coalesce(trim(t005_ch_wt), '') as whatsapp_flag
        from t005_observacoes
        where t001_nr_codigo = ?
        order by t005_nr_codigo
        """,
        (int(codigo_interno),),
    )
    linha = cursor.fetchone()
    if linha is None:
        return {
            "havia_registro": 0,
            "observacao_temporaria": "",
            "whatsapp_flag": "",
        }

    return {
        "havia_registro": 1,
        "observacao_temporaria": str(linha[0] or "").strip(),
        "whatsapp_flag": str(linha[1] or "").strip(),
    }


def restaurar_observacoes_remotas_t005(
    conexao: fdb.Connection,
    *,
    codigo_interno: int,
    t005_havia_registro: int,
    t005_ca_obs_backup: str,
    t005_ch_wt_backup: str,
) -> None:
    havia_registro = int(t005_havia_registro or 0) > 0
    observacao = str(t005_ca_obs_backup or "").strip()
    whatsapp_flag = str(t005_ch_wt_backup or "").strip()

    if not (havia_registro or observacao or whatsapp_flag):
        return

    cursor = conexao.cursor()
    cursor.execute(
        """
        update or insert into t005_observacoes (
            t001_nr_codigo,
            t005_ca_obs,
            t005_ch_wt
        ) values (?, ?, ?)
        matching (t001_nr_codigo)
        """,
        (
            int(codigo_interno),
            observacao,
            whatsapp_flag,
        ),
    )
    conexao.commit()


def montar_mensagem_resultado(
    acao: str,
    total_registrado: int,
    total_ja_registrado: int,
    total_removido: int,
    total_nao_encontrado: int,
) -> str:
    if acao == "remove":
        partes = [f"Removidos manualmente: {total_removido}"]
        if total_ja_registrado:
            partes.append(f"mantidos por origem automatica: {total_ja_registrado}")
        if total_nao_encontrado:
            partes.append(f"nao encontrados: {total_nao_encontrado}")
        return " | ".join(partes)

    partes = [f"Registrados manualmente: {total_registrado}"]
    if total_ja_registrado:
        partes.append(f"ja registrados: {total_ja_registrado}")
    if total_nao_encontrado:
        partes.append(f"nao encontrados: {total_nao_encontrado}")
    return " | ".join(partes)


def main() -> int:
    codigos = carregar_codigos_selecionados()
    acao = carregar_acao_manual()
    documentos = carregar_documentos_manuais()
    responsavel_manual = carregar_responsavel_manual()
    if acao == "register" and not documentos:
        raise ValueError("Selecione ao menos um documento fiscal para registrar manualmente.")
    competencia = competencia_mes()

    caminho_fdb_origem = resolver_caminho_gerenciador()
    dsn_remoto = resolver_dsn_gerenciador()
    conexao = conectar_gerenciador_remoto()
    try:
        empresas_base = consultar_empresas(conexao, codigos)
        registros_existentes = listar_registros_competencia(competencia)
        empresas_por_codigo = {
            str(item["codigo"]).strip(): item
            for item in empresas_base
        }

        resultados: list[dict[str, object]] = []
        total_registrado = 0
        total_ja_registrado = 0
        total_removido = 0
        total_nao_encontrado = 0

        for codigo in codigos:
            item = empresas_por_codigo.get(codigo)
            if item is None:
                resultados.append(
                    {
                        "codigo_empresa": codigo,
                        "nome_empresa": "",
                        "resultado": "nao_encontrado",
                    }
                )
                total_nao_encontrado += 1
                continue

            existente = registros_existentes.get(str(item["codigo"]), {})
            codigo_empresa = str(item["codigo"])
            codigo_interno = int(item["codigo_interno"])
            nome_empresa = str(item["empresa"])

            if acao == "remove":
                if str(existente.get("origem_registro", "")) != "manual":
                    resultado = (
                        {**existente, "resultado": "nao_e_manual"}
                        if existente
                        else {
                            "resultado": "nao_encontrado",
                            "competencia": competencia,
                            "codigo_empresa": codigo_empresa,
                        }
                    )
                    total_ja_registrado += 1
                else:
                    t003_nr_codigo = int(existente.get("t003_nr_codigo", 0) or 0)
                    if t003_nr_codigo:
                        remover_registro_remoto_t003(conexao, t003_nr_codigo=t003_nr_codigo)
                    restaurar_observacoes_remotas_t005(
                        conexao,
                        codigo_interno=codigo_interno,
                        t005_havia_registro=int(existente.get("t005_havia_registro", 0) or 0),
                        t005_ca_obs_backup=str(existente.get("t005_ca_obs_backup", "")),
                        t005_ch_wt_backup=str(existente.get("t005_ch_wt_backup", "")),
                    )
                    resultado = remover_registro_manual(
                        competencia=competencia,
                        codigo_empresa=codigo_empresa,
                    )
                    if resultado["resultado"] == "removido":
                        total_removido += 1
                    else:
                        total_ja_registrado += 1
            else:
                if existente and str(existente.get("origem_registro", "")) != "manual":
                    resultado = {
                        **existente,
                        "resultado": "ja_registrado",
                    }
                    total_ja_registrado += 1
                else:
                    t003_nr_codigo_existente = int(existente.get("t003_nr_codigo", 0) or 0)
                    if t003_nr_codigo_existente and registro_remoto_existe(conexao, t003_nr_codigo_existente):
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

                    if existente and str(existente.get("origem_registro", "")) == "manual":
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

                    resultado = registrar_envio_manual(
                        competencia=competencia,
                        codigo_empresa=codigo_empresa,
                        codigo_interno=codigo_interno,
                        nome_empresa=nome_empresa,
                        t003_nr_codigo=int(remoto["t003_nr_codigo"]),
                        t005_havia_registro=int(backup_t005.get("havia_registro", 0) or 0),
                        t005_ca_obs_backup=str(backup_t005.get("observacao_temporaria", "")),
                        t005_ch_wt_backup=str(backup_t005.get("whatsapp_flag", "")),
                        data_envio=str(remoto["data_envio"]),
                        hora_envio=str(remoto["hora_envio"]),
                        documentos=documentos,
                        observacao=(
                            f"Registro manual gravado no T003_REGISTROS pelo monitor web. "
                            f"Documentos: {documentos}."
                        ),
                    )
                    if resultado["resultado"] in {"inserido", "atualizado"}:
                        limpar_observacoes_remotas_t005(
                            conexao,
                            codigo_interno=codigo_interno,
                        )
                        total_registrado += 1
                    else:
                        total_ja_registrado += 1

            resultados.append(
                {
                    "codigo_empresa": codigo_empresa,
                    "nome_empresa": nome_empresa,
                    "resultado": str(resultado["resultado"]),
                    "origem_registro": str(resultado.get("origem_registro", "")),
                    "origem_registro_label": str(resultado.get("origem_registro_label", "")),
                    "data_envio": str(resultado.get("data_envio", "")),
                    "hora_envio": str(resultado.get("hora_envio", "")),
                    "documentos": str(resultado.get("documentos", "")),
                    "t003_nr_codigo": int(resultado.get("t003_nr_codigo", 0) or 0),
                }
            )
            registrar_log_acao_manual(
                acao=acao,
                competencia=competencia,
                codigo_empresa=codigo_empresa,
                codigo_interno=codigo_interno,
                nome_empresa=nome_empresa,
                resultado=str(resultado["resultado"]),
                documentos=str(resultado.get("documentos", documentos if acao == "register" else "")),
                t003_nr_codigo=int(resultado.get("t003_nr_codigo", 0) or 0),
                responsavel=responsavel_manual,
            )
    finally:
        conexao.close()

    payload = {
        "ok": True,
        "action": acao,
        "competencia": competencia,
        "database_path": str(BANCO_CONTROLE_ENVIOS),
        "database_snapshot_path": dsn_remoto,
        "database_origem_path": str(caminho_fdb_origem),
        "total_solicitado": len(codigos),
        "total_registrado": total_registrado,
        "total_ja_registrado": total_ja_registrado,
        "total_removido": total_removido,
        "total_nao_encontrado": total_nao_encontrado,
        "mensagem": montar_mensagem_resultado(
            acao,
            total_registrado,
            total_ja_registrado,
            total_removido,
            total_nao_encontrado,
        ),
        "itens": resultados,
    }
    json.dump(payload, sys.stdout, ensure_ascii=False, indent=2)
    sys.stdout.write("\n")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as erro:
        print(str(erro), file=sys.stderr)
        raise
