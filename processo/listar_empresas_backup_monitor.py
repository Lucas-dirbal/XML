import json
import os
import sys
from datetime import date
from pathlib import Path
from shutil import copy2

import fdb
from controle_envios_xml import (
    BANCO_CONTROLE_ENVIOS,
    ORIGEM_GERENCIADOR,
    competencia_mes,
    listar_registros_competencia,
    remover_registros_origem_competencia,
    sincronizar_registro_envio,
)

from baixar_backups import (
    carregar_codigos_empresas_planilha,
    obter_codigos_empresas_processamento,
    resolver_caminho_planilha_empresas,
)


BASE_DIR = Path(__file__).resolve().parent
TEMP_BD_DIR = BASE_DIR / "tempBD"
GERENCIADOR_SNAPSHOT_PATH = TEMP_BD_DIR / "BD_GERENCIADOR__monitor_snapshot.FDB"
GERENCIADOR_FDB_PADRAO = Path(r"\\suporte7\Gerenciador de XML\Bd\BD_GERENCIADOR.FDB")
GERENCIADOR_FDB_ENV = "GERENCIADOR_FDB_PATH"
GERENCIADOR_FIREBIRD_DSN_PADRAO = r"suporte7:C:\Gerenciador de XML\Bd\BD_GERENCIADOR.FDB"
GERENCIADOR_FIREBIRD_DSN_ENV = "GERENCIADOR_FIREBIRD_DSN"
FIREBIRD_USER = os.getenv("FIREBIRD_USER", "SYSDBA")
FIREBIRD_PASSWORD = os.getenv("FIREBIRD_PASSWORD", "masterkey")
FIREBIRD_CHARSET = os.getenv("FIREBIRD_CHARSET", "WIN1252")


def obter_periodo_mes_atual(referencia: date | None = None) -> tuple[date, date]:
    referencia = referencia or date.today()
    inicio_mes = referencia.replace(day=1)
    if inicio_mes.month == 12:
        inicio_proximo_mes = inicio_mes.replace(year=inicio_mes.year + 1, month=1)
    else:
        inicio_proximo_mes = inicio_mes.replace(month=inicio_mes.month + 1)
    return inicio_mes, inicio_proximo_mes


def resolver_caminho_gerenciador() -> Path:
    caminho_configurado = os.getenv(GERENCIADOR_FDB_ENV, "").strip()
    caminho = Path(caminho_configurado) if caminho_configurado else GERENCIADOR_FDB_PADRAO
    if not caminho.is_absolute():
        caminho = caminho.resolve()
    if not caminho.is_file():
        raise FileNotFoundError(f"Banco do gerenciador nao encontrado: {caminho}")
    return caminho


def resolver_dsn_gerenciador() -> str:
    dsn_configurado = os.getenv(GERENCIADOR_FIREBIRD_DSN_ENV, "").strip()
    if dsn_configurado:
        return dsn_configurado

    caminho_configurado = os.getenv(GERENCIADOR_FDB_ENV, "").strip()
    if caminho_configurado:
        texto = caminho_configurado.strip()
        if texto.startswith("\\\\"):
            partes = texto.lstrip("\\").split("\\")
            if len(partes) >= 4:
                servidor = partes[0]
                caminho_local = "C:\\" + "\\".join(partes[1:])
                return f"{servidor}:{caminho_local}"
        if ":" in texto and not (len(texto) >= 2 and texto[1] == ":"):
            return texto

    return GERENCIADOR_FIREBIRD_DSN_PADRAO


def conectar_gerenciador_remoto() -> fdb.Connection:
    return fdb.connect(
        dsn=resolver_dsn_gerenciador(),
        user=FIREBIRD_USER,
        password=FIREBIRD_PASSWORD,
        charset=FIREBIRD_CHARSET,
    )


def preparar_snapshot_local_banco(caminho_origem: Path) -> Path:
    TEMP_BD_DIR.mkdir(parents=True, exist_ok=True)
    if caminho_origem.resolve() == GERENCIADOR_SNAPSHOT_PATH.resolve():
        return GERENCIADOR_SNAPSHOT_PATH
    copy2(caminho_origem, GERENCIADOR_SNAPSHOT_PATH)
    return GERENCIADOR_SNAPSHOT_PATH


def consultar_empresas(
    conexao: fdb.Connection,
    codigos: list[str],
) -> list[dict[str, int | str]]:
    if not codigos:
        return []

    placeholders = ",".join("?" for _ in codigos)
    sql = f"""
        select
            t001_nr_codigo as codigo_interno,
            cast(t001_nr_codigo_cliente as varchar(20)) as codigo_cliente,
            coalesce(trim(t001_ca_nome), '') as nome_empresa,
            coalesce(trim(t001_ch_status), '') as status_empresa
        from t001_clientes
        where cast(t001_nr_codigo_cliente as varchar(20)) in ({placeholders})
        order by t001_nr_codigo_cliente
    """

    cursor = conexao.cursor()
    cursor.execute(sql, codigos)
    return [
        {
            "codigo_interno": int(codigo_interno),
            "codigo": str(codigo or "").strip(),
            "empresa": str(nome or "").strip(),
            "status": str(status or "").strip(),
        }
        for codigo_interno, codigo, nome, status in cursor.fetchall()
    ]


def consultar_registros_envio_mes(
    conexao: fdb.Connection,
    codigos_internos: list[int],
    inicio_mes: date,
    inicio_proximo_mes: date,
) -> dict[int, dict[str, int | str]]:
    if not codigos_internos:
        return {}

    placeholders = ",".join("?" for _ in codigos_internos)
    sql = f"""
        select
            t001_nr_codigo,
            t003_dt_registro,
            t003_hr_registro
        from t003_registros
        where t001_nr_codigo in ({placeholders})
          and t003_dt_registro >= ?
          and t003_dt_registro < ?
        order by
            t001_nr_codigo,
            t003_dt_registro desc,
            t003_hr_registro desc,
            t003_nr_codigo desc
    """

    cursor = conexao.cursor()
    cursor.execute(sql, [*codigos_internos, inicio_mes, inicio_proximo_mes])

    registros_por_empresa: dict[int, dict[str, int | str]] = {}
    for codigo_interno, data_registro, hora_registro in cursor.fetchall():
        registro = registros_por_empresa.setdefault(
            int(codigo_interno),
            {
                "quantidade_envios_mes": 0,
                "ultima_data_envio_mes": "",
                "ultima_hora_envio_mes": "",
            },
        )
        registro["quantidade_envios_mes"] = int(registro["quantidade_envios_mes"]) + 1
        if not registro["ultima_data_envio_mes"]:
            registro["ultima_data_envio_mes"] = data_registro.isoformat() if data_registro else ""
            registro["ultima_hora_envio_mes"] = str(hora_registro or "").strip()

    return registros_por_empresa


def main() -> int:
    caminho_fdb_origem = resolver_caminho_gerenciador()
    caminho_fdb = preparar_snapshot_local_banco(caminho_fdb_origem)
    caminho_planilha = resolver_caminho_planilha_empresas()
    codigos_planilha = carregar_codigos_empresas_planilha(caminho_planilha)
    codigos_processamento = obter_codigos_empresas_processamento(codigos_planilha)
    inicio_mes, inicio_proximo_mes = obter_periodo_mes_atual()
    competencia = competencia_mes(inicio_mes)

    conexao = fdb.connect(
        dsn=str(caminho_fdb),
        user=FIREBIRD_USER,
        password=FIREBIRD_PASSWORD,
        charset=FIREBIRD_CHARSET,
    )
    try:
        empresas_base = consultar_empresas(conexao, codigos_processamento)
        registros_envio_mes = consultar_registros_envio_mes(
            conexao,
            [int(item["codigo_interno"]) for item in empresas_base],
            inicio_mes,
            inicio_proximo_mes,
        )
    finally:
        conexao.close()

    for item in empresas_base:
        codigo_interno = int(item["codigo_interno"])
        registro_mes = registros_envio_mes.get(codigo_interno)
        if not registro_mes:
            continue

        sincronizar_registro_envio(
            competencia=competencia,
            codigo_empresa=str(item["codigo"]),
            codigo_interno=codigo_interno,
            nome_empresa=str(item["empresa"]),
            origem_registro=ORIGEM_GERENCIADOR,
            data_envio=str(registro_mes.get("ultima_data_envio_mes", "")),
            hora_envio=str(registro_mes.get("ultima_hora_envio_mes", "")),
            quantidade_envios_mes=int(registro_mes.get("quantidade_envios_mes", 1)),
            observacao="Sincronizado do T003_REGISTROS do gerenciador.",
        )

    codigos_com_registro_mes = {
        str(item["codigo"])
        for item in empresas_base
        if int(item["codigo_interno"]) in registros_envio_mes
    }
    remover_registros_origem_competencia(
        competencia=competencia,
        origem_registro=ORIGEM_GERENCIADOR,
        codigos_escopo=codigos_processamento,
        codigos_manter=codigos_com_registro_mes,
    )

    registros_envio_interno_mes = listar_registros_competencia(competencia)
    empresas = []
    for item in empresas_base:
        status = str(item["status"])
        registro_mes = registros_envio_interno_mes.get(str(item["codigo"]), {})
        ativo = status == "A"
        empresas.append(
            {
                "codigo": str(item["codigo"]),
                "empresa": str(item["empresa"]),
                "status": status,
                "ativo": "SIM" if ativo else "NAO",
                "ja_enviado_mes": "SIM" if registro_mes else "NAO",
                "selecionada_inicialmente": "SIM" if ativo and not registro_mes else "NAO",
                "quantidade_envios_mes": int(registro_mes.get("quantidade_envios_mes", 0)),
                "ultima_data_envio_mes": str(registro_mes.get("data_envio", "")),
                "ultima_hora_envio_mes": str(registro_mes.get("hora_envio", "")),
                "origem_registro_mes": str(registro_mes.get("origem_registro_label", "")),
                "origem_registro_mes_codigo": str(registro_mes.get("origem_registro", "")),
            }
        )

    encontrados = {item["codigo"] for item in empresas}
    codigos_nao_encontrados = [codigo for codigo in codigos_processamento if codigo not in encontrados]
    total_empresas_ativas = sum(1 for item in empresas if item["ativo"] == "SIM")
    total_empresas_inativas = sum(1 for item in empresas if item["ativo"] != "SIM")
    total_ja_enviado_mes = sum(
        1 for item in empresas if item["ativo"] == "SIM" and item["ja_enviado_mes"] == "SIM"
    )
    total_pendentes_mes = sum(
        1 for item in empresas if item["ativo"] == "SIM" and item["ja_enviado_mes"] != "SIM"
    )
    total_registros_manuais_mes = sum(
        1
        for item in registros_envio_interno_mes.values()
        if item.get("origem_registro") == "manual"
    )
    total_registros_monitor_mes = sum(
        1
        for item in registros_envio_interno_mes.values()
        if item.get("origem_registro") == "monitor_contabilidade"
    )
    total_registros_gerenciador_mes = sum(
        1
        for item in registros_envio_interno_mes.values()
        if item.get("origem_registro") == "gerenciador"
    )

    payload = {
        "database_path": str(caminho_fdb_origem),
        "database_snapshot_path": str(caminho_fdb),
        "registro_envios_database_path": str(BANCO_CONTROLE_ENVIOS),
        "registro_envios_competencia": competencia,
        "planilha_path": str(caminho_planilha),
        "total_planilha": len(codigos_planilha),
        "total_processamento": len(codigos_processamento),
        "total_empresas_ativas": total_empresas_ativas,
        "total_empresas_inativas": total_empresas_inativas,
        "periodo_envios_inicio": inicio_mes.isoformat(),
        "periodo_envios_fim_inclusivo": date.fromordinal(inicio_proximo_mes.toordinal() - 1).isoformat(),
        "periodo_envios_fim_exclusivo": inicio_proximo_mes.isoformat(),
        "total_ja_enviado_mes": total_ja_enviado_mes,
        "total_pendentes_mes": total_pendentes_mes,
        "total_registros_manuais_mes": total_registros_manuais_mes,
        "total_registros_monitor_mes": total_registros_monitor_mes,
        "total_registros_gerenciador_mes": total_registros_gerenciador_mes,
        "empresas": empresas,
        "codigos_processamento": codigos_processamento,
        "codigos_nao_encontrados": codigos_nao_encontrados,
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
