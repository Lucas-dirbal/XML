from __future__ import annotations

import json
import sys
from datetime import date, datetime

import fdb

from controle_envios_xml import (
    ORIGEM_GERENCIADOR,
    competencia_mes,
    listar_registros_competencia,
    remover_registros_origem_competencia,
    sincronizar_registro_envio,
)
from listar_empresas_backup_monitor import (
    FIREBIRD_CHARSET,
    FIREBIRD_PASSWORD,
    FIREBIRD_USER,
    preparar_snapshot_local_banco,
    resolver_caminho_gerenciador,
)


def limpar_texto(valor: object) -> str:
    return str(valor or "").strip()


def formatar_hora_iso(valor: object) -> str:
    texto = limpar_texto(valor)
    if not texto:
        return ""
    return texto.split(".")[0]


def montar_docs(nfe: str, nfce: str, cte: str, nf_entrada: str) -> str:
    docs: list[str] = []
    if limpar_texto(nfe) == "S":
        docs.append("NFe")
    if limpar_texto(nfce) == "S":
        docs.append("NFCe")
    if limpar_texto(cte) == "S":
        docs.append("CTe")
    if limpar_texto(nf_entrada) == "S":
        docs.append("NF")
    return " ".join(docs)


def obter_periodo_competencia(referencia: date | None = None) -> tuple[date, date]:
    referencia = referencia or date.today()
    inicio_mes = referencia.replace(day=1)
    if inicio_mes.month == 12:
        inicio_proximo_mes = inicio_mes.replace(year=inicio_mes.year + 1, month=1)
    else:
        inicio_proximo_mes = inicio_mes.replace(month=inicio_mes.month + 1)
    return inicio_mes, inicio_proximo_mes


def consultar_empresas(conexao: fdb.Connection) -> list[dict[str, object]]:
    cursor = conexao.cursor()
    cursor.execute(
        """
        select
            t001.t001_nr_codigo,
            cast(t001.t001_nr_codigo_cliente as varchar(20)) as codigo_cliente,
            coalesce(trim(t001.t001_ca_nome), '') as nome_empresa,
            coalesce(trim(t001.t001_ca_contato), '') as contato,
            coalesce(trim(t001.t001_ca_email_contabilidade), '') as email_contabilidade,
            coalesce(trim(cast(t001.t001_ca_obs as varchar(255))), '') as observacao_cliente,
            coalesce(trim(t001.t001_ch_status), '') as status_empresa,
            coalesce(trim(t002.t002_ca_nome), '') as cidade_nome,
            coalesce(trim(t002.t002_ca_uf), '') as cidade_uf
        from t001_clientes t001
        left join t002_cidades t002
            on t002.t002_nr_codigo = t001.t002_nr_codigo
        order by
            case when t001.t001_ch_status = 'A' then 0 else 1 end,
            t001.t001_nr_codigo_cliente,
            t001.t001_nr_codigo
        """
    )

    empresas: list[dict[str, object]] = []
    for (
        codigo_interno,
        codigo_cliente,
        nome_empresa,
        contato,
        email_contabilidade,
        observacao_cliente,
        status_empresa,
        cidade_nome,
        cidade_uf,
    ) in cursor.fetchall():
        cidade = limpar_texto(cidade_nome)
        uf = limpar_texto(cidade_uf)
        empresas.append(
            {
                "codigo_interno": int(codigo_interno),
                "codigo_cliente": limpar_texto(codigo_cliente),
                "nome_empresa": limpar_texto(nome_empresa),
                "contato": limpar_texto(contato),
                "email_contabilidade": limpar_texto(email_contabilidade),
                "observacao_cliente": limpar_texto(observacao_cliente),
                "status_empresa": limpar_texto(status_empresa),
                "cidade": f"{cidade} - {uf}" if cidade and uf else cidade or uf,
            }
        )
    return empresas


def consultar_observacoes_temporarias(conexao: fdb.Connection) -> dict[int, dict[str, str]]:
    cursor = conexao.cursor()
    cursor.execute(
        """
        select
            t001_nr_codigo,
            coalesce(trim(cast(t005_ca_obs as varchar(255))), '') as observacao_temporaria,
            coalesce(trim(t005_ch_wt), '') as whatsapp_flag
        from t005_observacoes
        """
    )

    observacoes: dict[int, dict[str, str]] = {}
    for codigo_interno, observacao_temporaria, whatsapp_flag in cursor.fetchall():
        observacoes[int(codigo_interno)] = {
            "observacao_temporaria": limpar_texto(observacao_temporaria),
            "whatsapp_flag": limpar_texto(whatsapp_flag),
        }
    return observacoes


def consultar_ultimos_registros(conexao: fdb.Connection) -> dict[int, dict[str, str]]:
    cursor = conexao.cursor()
    cursor.execute(
        """
        select
            t001_nr_codigo,
            t003_dt_registro,
            t003_hr_registro,
            coalesce(trim(t004_ca_nome), '') as login_envio,
            coalesce(trim(t003_ca_nfe), '') as nfe,
            coalesce(trim(t003_ca_nfce), '') as nfce,
            coalesce(trim(t003_ca_cte), '') as cte,
            coalesce(trim(t003_ca_nf_entrada), '') as nf_entrada
        from t003_registros
        order by
            t001_nr_codigo,
            t003_dt_registro desc,
            t003_hr_registro desc,
            t003_nr_codigo desc
        """
    )

    registros: dict[int, dict[str, str]] = {}
    for (
        codigo_interno,
        data_registro,
        hora_registro,
        login_envio,
        nfe,
        nfce,
        cte,
        nf_entrada,
    ) in cursor.fetchall():
        codigo = int(codigo_interno)
        if codigo in registros:
            continue
        registros[codigo] = {
            "data_registro": data_registro.isoformat() if data_registro else "",
            "hora_registro": formatar_hora_iso(hora_registro),
            "login_envio": limpar_texto(login_envio),
            "docs": montar_docs(nfe, nfce, cte, nf_entrada),
        }
    return registros


def consultar_registros_mes_atual(
    conexao: fdb.Connection,
    inicio_competencia: date,
    fim_competencia_exclusivo: date,
) -> dict[int, dict[str, int | str]]:
    cursor = conexao.cursor()
    cursor.execute(
        """
        select
            t001_nr_codigo,
            t003_dt_registro,
            t003_hr_registro
        from t003_registros
        where t003_dt_registro >= ?
          and t003_dt_registro < ?
        order by
            t001_nr_codigo,
            t003_dt_registro desc,
            t003_hr_registro desc,
            t003_nr_codigo desc
        """,
        (inicio_competencia, fim_competencia_exclusivo),
    )

    registros: dict[int, dict[str, int | str]] = {}
    for codigo_interno, data_registro, hora_registro in cursor.fetchall():
        codigo = int(codigo_interno)
        registro = registros.setdefault(
            codigo,
            {
                "data_envio": "",
                "hora_envio": "",
                "quantidade_envios_mes": 0,
            },
        )
        registro["quantidade_envios_mes"] = int(registro["quantidade_envios_mes"]) + 1
        if not registro["data_envio"]:
            registro["data_envio"] = data_registro.isoformat() if data_registro else ""
            registro["hora_envio"] = formatar_hora_iso(hora_registro)

    return registros


def main() -> int:
    caminho_fdb_origem = resolver_caminho_gerenciador()
    caminho_fdb = preparar_snapshot_local_banco(caminho_fdb_origem)
    inicio_competencia, fim_competencia_exclusivo = obter_periodo_competencia()
    competencia = competencia_mes(inicio_competencia)

    conexao = fdb.connect(
        dsn=str(caminho_fdb),
        user=FIREBIRD_USER,
        password=FIREBIRD_PASSWORD,
        charset=FIREBIRD_CHARSET,
    )
    try:
        empresas = consultar_empresas(conexao)
        observacoes_temporarias = consultar_observacoes_temporarias(conexao)
        ultimos_registros = consultar_ultimos_registros(conexao)
        registros_mes_gerenciador = consultar_registros_mes_atual(
            conexao,
            inicio_competencia,
            fim_competencia_exclusivo,
        )
    finally:
        conexao.close()

    empresas_por_codigo_interno = {
        int(empresa["codigo_interno"]): empresa for empresa in empresas
    }
    for codigo_interno, registro in registros_mes_gerenciador.items():
        empresa = empresas_por_codigo_interno.get(int(codigo_interno))
        if not empresa:
            continue

        codigo_cliente = limpar_texto(empresa["codigo_cliente"])
        if not codigo_cliente:
            continue

        sincronizar_registro_envio(
            competencia=competencia,
            codigo_empresa=codigo_cliente,
            codigo_interno=int(codigo_interno),
            nome_empresa=limpar_texto(empresa["nome_empresa"]),
            origem_registro=ORIGEM_GERENCIADOR,
            data_envio=limpar_texto(registro.get("data_envio", "")),
            hora_envio=limpar_texto(registro.get("hora_envio", "")),
            quantidade_envios_mes=int(registro.get("quantidade_envios_mes", 1) or 1),
            email_contador=limpar_texto(empresa["email_contabilidade"]),
            observacao="Sincronizado do T003_REGISTROS na grade de controle.",
        )

    codigos_cliente_escopo = [
        limpar_texto(empresa["codigo_cliente"])
        for empresa in empresas
        if limpar_texto(empresa["codigo_cliente"])
    ]
    codigos_cliente_com_registro_mes = {
        limpar_texto(empresas_por_codigo_interno[int(codigo_interno)]["codigo_cliente"])
        for codigo_interno in registros_mes_gerenciador
        if int(codigo_interno) in empresas_por_codigo_interno
        and limpar_texto(empresas_por_codigo_interno[int(codigo_interno)]["codigo_cliente"])
    }
    remover_registros_origem_competencia(
        competencia=competencia,
        origem_registro=ORIGEM_GERENCIADOR,
        codigos_escopo=codigos_cliente_escopo,
        codigos_manter=codigos_cliente_com_registro_mes,
    )

    registros_mes = listar_registros_competencia(competencia)

    itens: list[dict[str, object]] = []
    total_ativos = 0
    total_enviados_mes = 0
    total_pendentes = 0
    total_manual = 0
    total_monitor = 0
    total_gerenciador = 0

    for empresa in empresas:
        codigo_interno = int(empresa["codigo_interno"])
        codigo_cliente = limpar_texto(empresa["codigo_cliente"])
        status_empresa = limpar_texto(empresa["status_empresa"])
        ativo = status_empresa == "A"
        if ativo:
            total_ativos += 1

        observacao_temp = observacoes_temporarias.get(codigo_interno, {})
        ultimo_registro = ultimos_registros.get(codigo_interno, {})
        registro_mes = registros_mes.get(codigo_cliente, {})

        enviado_mes = bool(registro_mes)
        if ativo and enviado_mes:
            total_enviados_mes += 1
        if ativo and not enviado_mes:
            total_pendentes += 1

        origem_registro = limpar_texto(registro_mes.get("origem_registro", ""))
        if origem_registro == "manual":
            total_manual += 1
        elif origem_registro == "monitor_contabilidade":
            total_monitor += 1
        elif origem_registro == "gerenciador":
            total_gerenciador += 1

        ultima_data = limpar_texto(registro_mes.get("data_envio", "")) or limpar_texto(
            ultimo_registro.get("data_registro", "")
        )
        ultima_hora = limpar_texto(registro_mes.get("hora_envio", "")) or limpar_texto(
            ultimo_registro.get("hora_registro", "")
        )
        docs = limpar_texto(registro_mes.get("documentos", "")) or limpar_texto(
            ultimo_registro.get("docs", "")
        )
        observacao_cliente = limpar_texto(empresa["observacao_cliente"])
        observacao_temporaria = limpar_texto(observacao_temp.get("observacao_temporaria", ""))
        whatsapp_flag = limpar_texto(observacao_temp.get("whatsapp_flag", ""))
        if origem_registro == "manual":
            observacao_temporaria = ""
            whatsapp_flag = ""
        observacao_exibicao = observacao_temporaria or observacao_cliente

        itens.append(
            {
                "codigo_interno": codigo_interno,
                "codigo_cliente": codigo_cliente,
                "nome_empresa": limpar_texto(empresa["nome_empresa"]),
                "status_empresa": status_empresa,
                "ativo": "SIM" if ativo else "NAO",
                "enviado_mes": "SIM" if enviado_mes else "NAO",
                "origem_registro": origem_registro,
                "origem_registro_label": limpar_texto(registro_mes.get("origem_registro_label", "")),
                "quantidade_envios_mes": int(registro_mes.get("quantidade_envios_mes", 0) or 0),
                "ultimo_envio_data": ultima_data,
                "ultimo_envio_hora": ultima_hora,
                "ultimo_envio_historico_data": limpar_texto(ultimo_registro.get("data_registro", "")),
                "ultimo_envio_historico_hora": limpar_texto(ultimo_registro.get("hora_registro", "")),
                "docs": docs,
                "login_envio": limpar_texto(ultimo_registro.get("login_envio", "")),
                "cidade": limpar_texto(empresa["cidade"]),
                "contato": limpar_texto(empresa["contato"]),
                "email_contabilidade": limpar_texto(empresa["email_contabilidade"]),
                "observacao_cliente": observacao_cliente,
                "observacao_temporaria": observacao_temporaria,
                "observacao_exibicao": observacao_exibicao,
                "observacao_detalhe": " | ".join(
                    parte for parte in [observacao_temporaria, observacao_cliente] if parte
                ),
                "whatsapp_flag": whatsapp_flag,
            }
        )

    payload = {
        "database_path": str(caminho_fdb_origem),
        "database_snapshot_path": str(caminho_fdb),
        "competencia_atual": competencia,
        "atualizado_em": datetime.now().isoformat(timespec="seconds"),
        "totais": {
            "empresas": len(itens),
            "ativas": total_ativos,
            "enviadas_mes": total_enviados_mes,
            "pendentes_mes": total_pendentes,
            "manual": total_manual,
            "monitor": total_monitor,
            "gerenciador": total_gerenciador,
        },
        "itens": itens,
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
