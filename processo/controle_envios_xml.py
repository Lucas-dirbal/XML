from __future__ import annotations

import sqlite3
from datetime import date, datetime
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent
MONITOR_DATA_DIR = BASE_DIR / "monitor_data"
BANCO_CONTROLE_ENVIOS = MONITOR_DATA_DIR / "controle_envios_xml.db"

ORIGEM_MANUAL = "manual"
ORIGEM_GERENCIADOR = "gerenciador"
ORIGEM_MONITOR_CONTABILIDADE = "monitor_contabilidade"

ORIGEM_LABELS = {
    ORIGEM_MANUAL: "Manual",
    ORIGEM_GERENCIADOR: "Gerenciador",
    ORIGEM_MONITOR_CONTABILIDADE: "Monitor",
}

ORIGEM_PRIORIDADES = {
    ORIGEM_MANUAL: 1,
    ORIGEM_MONITOR_CONTABILIDADE: 2,
    ORIGEM_GERENCIADOR: 3,
}

DOCUMENTO_LABELS = {
    "nfe": "NFe",
    "nfce": "NFCe",
    "cte": "CTe",
    "nf_entrada": "NFe de Entrada (Inotas)",
    "sem_movimentacao": "Sem Movimentacao",
}

DOCUMENTO_ALIASES = {
    "nfe": "nfe",
    "nfce": "nfce",
    "cte": "cte",
    "nf_entrada": "nf_entrada",
    "nf entrada": "nf_entrada",
    "nf entrada (inotas)": "nf_entrada",
    "nfe de entrada": "nf_entrada",
    "nfe de entrada (inotas)": "nf_entrada",
    "sem movimentacao": "sem_movimentacao",
    "sem-movimentacao": "sem_movimentacao",
    "sem_movimentacao": "sem_movimentacao",
    "sem_movimento": "sem_movimentacao",
}


def competencia_mes(referencia: date | None = None) -> str:
    referencia = referencia or date.today()
    return referencia.strftime("%Y-%m")


def descrever_origem_registro(origem_registro: str) -> str:
    return ORIGEM_LABELS.get(origem_registro, origem_registro.replace("_", " ").title())


def normalizar_documentos(documentos: object) -> str:
    if isinstance(documentos, str):
        origem = [
            parte.strip()
            for parte in documentos.replace(";", ",").replace("|", ",").split(",")
        ]
    elif isinstance(documentos, (list, tuple, set)):
        origem = [str(parte or "").strip() for parte in documentos]
    else:
        origem = []

    vistos: set[str] = set()
    itens: list[str] = []
    for documento in origem:
        chave = DOCUMENTO_ALIASES.get(str(documento or "").strip().lower(), "")
        if not chave:
            continue
        if chave not in DOCUMENTO_LABELS or chave in vistos:
            continue
        vistos.add(chave)
        itens.append(chave)

    if "sem_movimentacao" in vistos:
        return DOCUMENTO_LABELS["sem_movimentacao"]

    return " | ".join(DOCUMENTO_LABELS[chave] for chave in itens)


def inicializar_banco_controle_envios() -> None:
    MONITOR_DATA_DIR.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(BANCO_CONTROLE_ENVIOS) as conexao:
        conexao.execute(
            """
            create table if not exists controle_envios_xml_mes (
                competencia text not null,
                codigo_empresa text not null,
                codigo_interno integer,
                nome_empresa text not null,
                backup text not null default '',
                origem_registro text not null,
                data_envio text not null,
                hora_envio text not null,
                t003_nr_codigo integer,
                t005_havia_registro integer not null default 0,
                t005_ca_obs_backup text not null default '',
                t005_ch_wt_backup text not null default '',
                documentos text not null default '',
                quantidade_envios_mes integer not null default 1,
                email_contador text not null default '',
                observacao text not null default '',
                registrado_em text not null,
                atualizado_em text not null,
                primary key (competencia, codigo_empresa)
            )
            """
        )
        colunas = {
            str(linha[1]).strip().lower()
            for linha in conexao.execute("pragma table_info(controle_envios_xml_mes)").fetchall()
        }
        if "documentos" not in colunas:
            conexao.execute(
                """
                alter table controle_envios_xml_mes
                add column documentos text not null default ''
                """
            )
        if "t003_nr_codigo" not in colunas:
            conexao.execute(
                """
                alter table controle_envios_xml_mes
                add column t003_nr_codigo integer
                """
            )
        if "t005_havia_registro" not in colunas:
            conexao.execute(
                """
                alter table controle_envios_xml_mes
                add column t005_havia_registro integer not null default 0
                """
            )
        if "t005_ca_obs_backup" not in colunas:
            conexao.execute(
                """
                alter table controle_envios_xml_mes
                add column t005_ca_obs_backup text not null default ''
                """
            )
        if "t005_ch_wt_backup" not in colunas:
            conexao.execute(
                """
                alter table controle_envios_xml_mes
                add column t005_ch_wt_backup text not null default ''
                """
            )
        conexao.execute(
            """
            create index if not exists idx_controle_envios_xml_mes_origem
            on controle_envios_xml_mes (competencia, origem_registro)
            """
        )
        conexao.commit()


def _abrir_conexao() -> sqlite3.Connection:
    inicializar_banco_controle_envios()
    conexao = sqlite3.connect(BANCO_CONTROLE_ENVIOS)
    conexao.row_factory = sqlite3.Row
    return conexao


def _texto_limpo(valor: object) -> str:
    return str(valor or "").strip()


def _quantidade_envios(valor: object) -> int:
    try:
        return max(1, int(str(valor or "1")))
    except (TypeError, ValueError):
        return 1


def _buscar_registro(
    conexao: sqlite3.Connection,
    competencia: str,
    codigo_empresa: str,
) -> dict[str, str | int] | None:
    linha = conexao.execute(
        """
        select
            competencia,
            codigo_empresa,
            codigo_interno,
            nome_empresa,
            backup,
            origem_registro,
            data_envio,
            hora_envio,
            t003_nr_codigo,
            t005_havia_registro,
            t005_ca_obs_backup,
            t005_ch_wt_backup,
            documentos,
            quantidade_envios_mes,
            email_contador,
            observacao,
            registrado_em,
            atualizado_em
        from controle_envios_xml_mes
        where competencia = ?
          and codigo_empresa = ?
        """,
        (competencia, codigo_empresa),
    ).fetchone()

    if linha is None:
        return None

    return {
        "competencia": _texto_limpo(linha["competencia"]),
        "codigo_empresa": _texto_limpo(linha["codigo_empresa"]),
        "codigo_interno": int(linha["codigo_interno"]) if linha["codigo_interno"] is not None else 0,
        "nome_empresa": _texto_limpo(linha["nome_empresa"]),
        "backup": _texto_limpo(linha["backup"]),
        "origem_registro": _texto_limpo(linha["origem_registro"]),
        "origem_registro_label": descrever_origem_registro(_texto_limpo(linha["origem_registro"])),
        "data_envio": _texto_limpo(linha["data_envio"]),
        "hora_envio": _texto_limpo(linha["hora_envio"]),
        "t003_nr_codigo": int(linha["t003_nr_codigo"]) if linha["t003_nr_codigo"] is not None else 0,
        "t005_havia_registro": int(linha["t005_havia_registro"] or 0),
        "t005_ca_obs_backup": _texto_limpo(linha["t005_ca_obs_backup"]),
        "t005_ch_wt_backup": _texto_limpo(linha["t005_ch_wt_backup"]),
        "documentos": _texto_limpo(linha["documentos"]),
        "quantidade_envios_mes": int(linha["quantidade_envios_mes"] or 1),
        "email_contador": _texto_limpo(linha["email_contador"]),
        "observacao": _texto_limpo(linha["observacao"]),
        "registrado_em": _texto_limpo(linha["registrado_em"]),
        "atualizado_em": _texto_limpo(linha["atualizado_em"]),
    }


def listar_registros_competencia(competencia: str) -> dict[str, dict[str, str | int]]:
    with _abrir_conexao() as conexao:
        linhas = conexao.execute(
            """
            select
                competencia,
                codigo_empresa,
                codigo_interno,
                nome_empresa,
                backup,
                origem_registro,
                data_envio,
                hora_envio,
                t003_nr_codigo,
                t005_havia_registro,
                t005_ca_obs_backup,
                t005_ch_wt_backup,
                documentos,
                quantidade_envios_mes,
                email_contador,
                observacao,
                registrado_em,
                atualizado_em
            from controle_envios_xml_mes
            where competencia = ?
            order by codigo_empresa
            """,
            (competencia,),
        ).fetchall()

    registros: dict[str, dict[str, str | int]] = {}
    for linha in linhas:
        codigo_empresa = _texto_limpo(linha["codigo_empresa"])
        registros[codigo_empresa] = {
            "competencia": _texto_limpo(linha["competencia"]),
            "codigo_empresa": codigo_empresa,
            "codigo_interno": int(linha["codigo_interno"]) if linha["codigo_interno"] is not None else 0,
            "nome_empresa": _texto_limpo(linha["nome_empresa"]),
            "backup": _texto_limpo(linha["backup"]),
            "origem_registro": _texto_limpo(linha["origem_registro"]),
            "origem_registro_label": descrever_origem_registro(_texto_limpo(linha["origem_registro"])),
            "data_envio": _texto_limpo(linha["data_envio"]),
            "hora_envio": _texto_limpo(linha["hora_envio"]),
            "t003_nr_codigo": int(linha["t003_nr_codigo"]) if linha["t003_nr_codigo"] is not None else 0,
            "t005_havia_registro": int(linha["t005_havia_registro"] or 0),
            "t005_ca_obs_backup": _texto_limpo(linha["t005_ca_obs_backup"]),
            "t005_ch_wt_backup": _texto_limpo(linha["t005_ch_wt_backup"]),
            "documentos": _texto_limpo(linha["documentos"]),
            "quantidade_envios_mes": int(linha["quantidade_envios_mes"] or 1),
            "email_contador": _texto_limpo(linha["email_contador"]),
            "observacao": _texto_limpo(linha["observacao"]),
            "registrado_em": _texto_limpo(linha["registrado_em"]),
            "atualizado_em": _texto_limpo(linha["atualizado_em"]),
        }

    return registros


def remover_registros_origem_competencia(
    *,
    competencia: str,
    origem_registro: str,
    codigos_escopo: list[str] | tuple[str, ...] | set[str],
    codigos_manter: list[str] | tuple[str, ...] | set[str] | None = None,
) -> int:
    codigos_escopo_normalizados = sorted(
        {
            _texto_limpo(codigo)
            for codigo in codigos_escopo
            if _texto_limpo(codigo)
        }
    )
    if not codigos_escopo_normalizados:
        return 0

    codigos_manter_normalizados = sorted(
        {
            _texto_limpo(codigo)
            for codigo in (codigos_manter or [])
            if _texto_limpo(codigo)
        }
    )

    placeholders_escopo = ",".join("?" for _ in codigos_escopo_normalizados)
    sql = f"""
        delete from controle_envios_xml_mes
        where competencia = ?
          and origem_registro = ?
          and codigo_empresa in ({placeholders_escopo})
    """
    parametros: list[object] = [
        competencia,
        origem_registro,
        *codigos_escopo_normalizados,
    ]

    if codigos_manter_normalizados:
        placeholders_manter = ",".join("?" for _ in codigos_manter_normalizados)
        sql += f"\n  and codigo_empresa not in ({placeholders_manter})"
        parametros.extend(codigos_manter_normalizados)

    with _abrir_conexao() as conexao:
        cursor = conexao.execute(sql, parametros)
        conexao.commit()
        return int(cursor.rowcount or 0)


def sincronizar_registro_envio(
    *,
    competencia: str,
    codigo_empresa: str,
    codigo_interno: int | None = None,
    nome_empresa: str = "",
    origem_registro: str,
    data_envio: str = "",
    hora_envio: str = "",
    t003_nr_codigo: int | None = None,
    t005_havia_registro: int = 0,
    t005_ca_obs_backup: str = "",
    t005_ch_wt_backup: str = "",
    documentos: str = "",
    quantidade_envios_mes: int = 1,
    backup: str = "",
    email_contador: str = "",
    observacao: str = "",
) -> dict[str, str | int]:
    codigo_empresa = _texto_limpo(codigo_empresa)
    if not codigo_empresa:
        raise ValueError("Codigo da empresa nao informado para sincronizar o envio.")

    agora = datetime.now()
    data_envio = _texto_limpo(data_envio) or agora.strftime("%Y-%m-%d")
    hora_envio = _texto_limpo(hora_envio) or agora.strftime("%H:%M:%S")
    documentos = normalizar_documentos(documentos)
    quantidade_envios_mes = _quantidade_envios(quantidade_envios_mes)
    nome_empresa = _texto_limpo(nome_empresa)
    backup = _texto_limpo(backup)
    email_contador = _texto_limpo(email_contador)
    observacao = _texto_limpo(observacao)
    t005_ca_obs_backup = _texto_limpo(t005_ca_obs_backup)
    t005_ch_wt_backup = _texto_limpo(t005_ch_wt_backup)
    prioridade_nova = ORIGEM_PRIORIDADES.get(origem_registro, 0)

    with _abrir_conexao() as conexao:
        existente = _buscar_registro(conexao, competencia, codigo_empresa)

        if existente is None:
            conexao.execute(
                """
                insert into controle_envios_xml_mes (
                    competencia,
                    codigo_empresa,
                    codigo_interno,
                    nome_empresa,
                    backup,
                    origem_registro,
                    data_envio,
                    hora_envio,
                    t003_nr_codigo,
                    t005_havia_registro,
                    t005_ca_obs_backup,
                    t005_ch_wt_backup,
                    documentos,
                    quantidade_envios_mes,
                    email_contador,
                    observacao,
                    registrado_em,
                    atualizado_em
                ) values (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    competencia,
                    codigo_empresa,
                    codigo_interno,
                    nome_empresa,
                    backup,
                    origem_registro,
                    data_envio,
                    hora_envio,
                    t003_nr_codigo,
                    t005_havia_registro,
                    t005_ca_obs_backup,
                    t005_ch_wt_backup,
                    documentos,
                    quantidade_envios_mes,
                    email_contador,
                    observacao,
                    agora.isoformat(timespec="seconds"),
                    agora.isoformat(timespec="seconds"),
                ),
            )
            conexao.commit()
            return {
                "resultado": "inserido",
                "competencia": competencia,
                "codigo_empresa": codigo_empresa,
                "nome_empresa": nome_empresa,
                "origem_registro": origem_registro,
                "origem_registro_label": descrever_origem_registro(origem_registro),
                "data_envio": data_envio,
                "hora_envio": hora_envio,
                "t003_nr_codigo": int(t003_nr_codigo or 0),
                "t005_havia_registro": int(t005_havia_registro or 0),
                "t005_ca_obs_backup": t005_ca_obs_backup,
                "t005_ch_wt_backup": t005_ch_wt_backup,
                "documentos": documentos,
                "quantidade_envios_mes": quantidade_envios_mes,
            }

        prioridade_existente = ORIGEM_PRIORIDADES.get(str(existente["origem_registro"]), 0)
        if (
            str(existente["origem_registro"]) == ORIGEM_MANUAL
            and int(existente.get("t003_nr_codigo", 0) or 0) > 0
            and origem_registro != ORIGEM_MANUAL
        ):
            return {
                **existente,
                "resultado": "mantido",
            }

        if prioridade_nova > prioridade_existente:
            return {
                **existente,
                "resultado": "mantido",
            }

        conexao.execute(
            """
            update controle_envios_xml_mes
            set
                codigo_interno = ?,
                nome_empresa = ?,
                backup = ?,
                origem_registro = ?,
                data_envio = ?,
                hora_envio = ?,
                t003_nr_codigo = ?,
                t005_havia_registro = ?,
                t005_ca_obs_backup = ?,
                t005_ch_wt_backup = ?,
                documentos = ?,
                quantidade_envios_mes = ?,
                email_contador = ?,
                observacao = ?,
                atualizado_em = ?
            where competencia = ?
              and codigo_empresa = ?
            """,
            (
                codigo_interno if codigo_interno is not None else existente["codigo_interno"],
                nome_empresa or existente["nome_empresa"],
                backup or existente["backup"],
                origem_registro,
                data_envio,
                hora_envio,
                t003_nr_codigo if t003_nr_codigo is not None else existente["t003_nr_codigo"],
                int(t005_havia_registro or existente["t005_havia_registro"] or 0),
                t005_ca_obs_backup or existente["t005_ca_obs_backup"],
                t005_ch_wt_backup or existente["t005_ch_wt_backup"],
                documentos or existente["documentos"],
                quantidade_envios_mes,
                email_contador or existente["email_contador"],
                observacao or existente["observacao"],
                agora.isoformat(timespec="seconds"),
                competencia,
                codigo_empresa,
            ),
        )
        conexao.commit()
        return {
            "resultado": "atualizado",
            "competencia": competencia,
            "codigo_empresa": codigo_empresa,
            "nome_empresa": nome_empresa or str(existente["nome_empresa"]),
            "origem_registro": origem_registro,
            "origem_registro_label": descrever_origem_registro(origem_registro),
            "data_envio": data_envio,
            "hora_envio": hora_envio,
            "t003_nr_codigo": (
                int(t003_nr_codigo)
                if t003_nr_codigo is not None
                else int(existente.get("t003_nr_codigo", 0) or 0)
            ),
            "t005_havia_registro": int(t005_havia_registro or existente.get("t005_havia_registro", 0) or 0),
            "t005_ca_obs_backup": t005_ca_obs_backup or str(existente["t005_ca_obs_backup"]),
            "t005_ch_wt_backup": t005_ch_wt_backup or str(existente["t005_ch_wt_backup"]),
            "documentos": documentos or str(existente["documentos"]),
            "quantidade_envios_mes": quantidade_envios_mes,
        }


def registrar_envio_manual(
    *,
    competencia: str,
    codigo_empresa: str,
    codigo_interno: int | None = None,
    nome_empresa: str = "",
    backup: str = "",
    email_contador: str = "",
    t003_nr_codigo: int | None = None,
    t005_havia_registro: int | None = None,
    t005_ca_obs_backup: str | None = None,
    t005_ch_wt_backup: str | None = None,
    data_envio: str = "",
    hora_envio: str = "",
    documentos: str = "",
    observacao: str = "",
) -> dict[str, str | int]:
    codigo_empresa = _texto_limpo(codigo_empresa)
    if not codigo_empresa:
        raise ValueError("Codigo da empresa nao informado para o registro manual.")

    agora = datetime.now()
    data_envio = _texto_limpo(data_envio) or agora.strftime("%Y-%m-%d")
    hora_envio = _texto_limpo(hora_envio) or agora.strftime("%H:%M:%S")
    documentos = normalizar_documentos(documentos)
    t005_havia_registro_normalizado = (
        None
        if t005_havia_registro is None
        else int(1 if int(t005_havia_registro or 0) > 0 else 0)
    )
    t005_ca_obs_backup_normalizado = (
        None if t005_ca_obs_backup is None else _texto_limpo(t005_ca_obs_backup)
    )
    t005_ch_wt_backup_normalizado = (
        None if t005_ch_wt_backup is None else _texto_limpo(t005_ch_wt_backup)
    )

    with _abrir_conexao() as conexao:
        existente = _buscar_registro(conexao, competencia, codigo_empresa)

        if existente is None:
            conexao.execute(
                """
                insert into controle_envios_xml_mes (
                    competencia,
                    codigo_empresa,
                    codigo_interno,
                    nome_empresa,
                    backup,
                    origem_registro,
                    data_envio,
                    hora_envio,
                    t003_nr_codigo,
                    t005_havia_registro,
                    t005_ca_obs_backup,
                    t005_ch_wt_backup,
                    documentos,
                    quantidade_envios_mes,
                    email_contador,
                    observacao,
                    registrado_em,
                    atualizado_em
                ) values (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    competencia,
                    codigo_empresa,
                    codigo_interno,
                    _texto_limpo(nome_empresa),
                    _texto_limpo(backup),
                    ORIGEM_MANUAL,
                    data_envio,
                    hora_envio,
                    t003_nr_codigo,
                    int(t005_havia_registro_normalizado or 0),
                    t005_ca_obs_backup_normalizado or "",
                    t005_ch_wt_backup_normalizado or "",
                    documentos,
                    1,
                    _texto_limpo(email_contador),
                    _texto_limpo(observacao),
                    agora.isoformat(timespec="seconds"),
                    agora.isoformat(timespec="seconds"),
                ),
            )
            conexao.commit()
            return {
                "resultado": "inserido",
                "competencia": competencia,
                "codigo_empresa": codigo_empresa,
                "nome_empresa": _texto_limpo(nome_empresa),
                "origem_registro": ORIGEM_MANUAL,
                "origem_registro_label": descrever_origem_registro(ORIGEM_MANUAL),
                "data_envio": data_envio,
                "hora_envio": hora_envio,
                "t003_nr_codigo": int(t003_nr_codigo or 0),
                "t005_havia_registro": int(t005_havia_registro_normalizado or 0),
                "t005_ca_obs_backup": t005_ca_obs_backup_normalizado or "",
                "t005_ch_wt_backup": t005_ch_wt_backup_normalizado or "",
                "documentos": documentos,
                "quantidade_envios_mes": 1,
            }

        if str(existente["origem_registro"]) != ORIGEM_MANUAL:
            return {
                **existente,
                "resultado": "ja_registrado",
            }

        conexao.execute(
            """
            update controle_envios_xml_mes
            set
                codigo_interno = ?,
                nome_empresa = ?,
                backup = ?,
                data_envio = ?,
                hora_envio = ?,
                t003_nr_codigo = ?,
                t005_havia_registro = ?,
                t005_ca_obs_backup = ?,
                t005_ch_wt_backup = ?,
                documentos = ?,
                quantidade_envios_mes = 1,
                email_contador = ?,
                observacao = ?,
                atualizado_em = ?
            where competencia = ?
              and codigo_empresa = ?
            """,
            (
                codigo_interno if codigo_interno is not None else existente["codigo_interno"],
                _texto_limpo(nome_empresa) or existente["nome_empresa"],
                _texto_limpo(backup) or existente["backup"],
                data_envio,
                hora_envio,
                t003_nr_codigo if t003_nr_codigo is not None else existente["t003_nr_codigo"],
                (
                    int(existente.get("t005_havia_registro", 0) or 0)
                    if t005_havia_registro_normalizado is None
                    else int(t005_havia_registro_normalizado)
                ),
                (
                    str(existente.get("t005_ca_obs_backup", ""))
                    if t005_ca_obs_backup_normalizado is None
                    else t005_ca_obs_backup_normalizado
                ),
                (
                    str(existente.get("t005_ch_wt_backup", ""))
                    if t005_ch_wt_backup_normalizado is None
                    else t005_ch_wt_backup_normalizado
                ),
                documentos or existente["documentos"],
                _texto_limpo(email_contador) or existente["email_contador"],
                _texto_limpo(observacao) or existente["observacao"],
                agora.isoformat(timespec="seconds"),
                competencia,
                codigo_empresa,
            ),
        )
        conexao.commit()
        return {
            "resultado": "atualizado",
            "competencia": competencia,
            "codigo_empresa": codigo_empresa,
            "nome_empresa": _texto_limpo(nome_empresa) or str(existente["nome_empresa"]),
            "origem_registro": ORIGEM_MANUAL,
            "origem_registro_label": descrever_origem_registro(ORIGEM_MANUAL),
            "data_envio": data_envio,
            "hora_envio": hora_envio,
            "t003_nr_codigo": (
                int(t003_nr_codigo)
                if t003_nr_codigo is not None
                else int(existente.get("t003_nr_codigo", 0) or 0)
            ),
            "t005_havia_registro": (
                int(existente.get("t005_havia_registro", 0) or 0)
                if t005_havia_registro_normalizado is None
                else int(t005_havia_registro_normalizado)
            ),
            "t005_ca_obs_backup": (
                str(existente.get("t005_ca_obs_backup", ""))
                if t005_ca_obs_backup_normalizado is None
                else t005_ca_obs_backup_normalizado
            ),
            "t005_ch_wt_backup": (
                str(existente.get("t005_ch_wt_backup", ""))
                if t005_ch_wt_backup_normalizado is None
                else t005_ch_wt_backup_normalizado
            ),
            "documentos": documentos or str(existente["documentos"]),
            "quantidade_envios_mes": 1,
        }


def remover_registro_manual(
    *,
    competencia: str,
    codigo_empresa: str,
) -> dict[str, str | int]:
    codigo_empresa = _texto_limpo(codigo_empresa)
    if not codigo_empresa:
        raise ValueError("Codigo da empresa nao informado para remover o registro manual.")

    with _abrir_conexao() as conexao:
        existente = _buscar_registro(conexao, competencia, codigo_empresa)
        if existente is None:
            return {
                "resultado": "nao_encontrado",
                "competencia": competencia,
                "codigo_empresa": codigo_empresa,
            }

        if str(existente["origem_registro"]) != ORIGEM_MANUAL:
            return {
                **existente,
                "resultado": "nao_e_manual",
            }

        conexao.execute(
            """
            delete from controle_envios_xml_mes
            where competencia = ?
              and codigo_empresa = ?
            """,
            (competencia, codigo_empresa),
        )
        conexao.commit()
        return {
            **existente,
            "resultado": "removido",
        }
