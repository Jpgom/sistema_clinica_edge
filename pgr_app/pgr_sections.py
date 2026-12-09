"""Composição dos tópicos do PGR a partir do cadastro e da avaliação técnica."""

from collections.abc import Mapping
import unicodedata


PGR_CONTEXT_FIELDS = {
    "pgr_nome_fantasia": "Nome fantasia",
    "pgr_controles_verificados": "Controles verificados e evidências",
    "pgr_avaliacao_psicossocial": "Avaliação dos fatores psicossociais",
    "pgr_avaliacao_ergonomica": "Avaliação ergonômica",
    "pgr_avaliacoes_exposicao": "Avaliações de exposição ocupacional",
    "pgr_integracao_pcmso": "Integração com o PCMSO",
    "pgr_epis_verificados": "Seleção, CAs e registros de EPI",
    "pgr_procedimentos_emergencia": "Procedimentos e recursos de emergência",
    "pgr_registros_acompanhamento": "Acompanhamento, responsáveis e evidências",
}


def _text(value):
    return " ".join(str(value if value is not None else "").split())


def _distinct(values):
    return list(dict.fromkeys(value for value in values if value))


def _type_key(risk):
    value = unicodedata.normalize("NFKD", _text(risk.get("tipo_risco")).casefold())
    return "".join(char for char in value if not unicodedata.combining(char))


def _worker_count(sector):
    counts = [_text(cargo.get("n_func")) for cargo in sector.get("cargos") or []]
    if counts and all(count.isdecimal() for count in counts):
        count = sum(map(int, counts))
        return f"{count} trabalhador" if count == 1 else f"{count} trabalhadores"
    return "quantitativo por função a completar"


def _sector_risks(groups, risk_types=()):
    lines = []
    for group in groups:
        sector = group["sector"]["setor"]
        names = _distinct(
            _text(risk.get("risco")) or _text(risk.get("tipo_risco"))
            for risk in group["risks"]
            if not risk_types or any(kind in _type_key(risk) for kind in risk_types)
        )
        if names:
            lines.append(f"{sector} ({', '.join(names)})")
    return "\n".join(lines)


def _sector_ppe(groups):
    lines = []
    for group in groups:
        sector = group["sector"]["setor"]
        equipment = _distinct(_text(risk.get("epis") or risk.get("epi")) for risk in group["risks"])
        if equipment:
            lines.append(f"{sector} ({', '.join(equipment)})")
    return "\n".join(lines)


def _evidence(value, label, pending):
    return f"{label}. {value}" if value else f"Pendência. {pending}"


def pgr_section_replacements(
    company: Mapping, groups: list[Mapping], data: Mapping | None = None
) -> dict[str, str]:
    data = data or {}
    context = {key: str(data.get(key) or "").strip() for key in PGR_CONTEXT_FIELDS}
    company_name = _text(company.get("empresa"))
    activity = _text(company.get("descricao_atividade"))
    workers = _text(company.get("funcionarios"))
    sector_coverage = ", ".join(
        f"{group['sector']['setor']} ({_worker_count(group['sector'])})" for group in groups
    )
    risks_count = sum(len(group["risks"]) for group in groups)

    scope = [
        f"O PGR de {company_name} abrange os Grupos de Exposição Similar (GES) selecionados para esta emissão.",
        f"Atividade cadastrada. {activity}." if activity else "Atividade principal a completar no cadastro.",
        f"Efetivo informado no cadastro da empresa. {workers}." if workers else "",
        f"Distribuição por GES. {sector_coverage}.",
        f"O inventário contém {risks_count} "
        + ("registro de perigo ou fator de risco." if risks_count == 1 else "registros de perigos ou fatores de risco."),
    ]

    psychosocial = _sector_risks(groups, ("psicossocial", "psicossociais"))
    ergonomics = _sector_risks(groups, ("ergonomic",))
    exposures = _sector_risks(groups, ("fisic", "quimic", "biologic"))
    sector_risks = _sector_risks(groups)
    sector_ppe = _sector_ppe(groups)
    pgr_notes = _evidence(
        context["pgr_registros_acompanhamento"],
        "Registros de acompanhamento informados",
        "Definir responsáveis e registrar a execução, os resultados dos indicadores e as evidências de eficácia.",
    )

    return {
        "{{PGR_ESCOPO}}": " ".join(filter(None, scope)),
        "{{PGR_CONTROLES}}": _evidence(
            context["pgr_controles_verificados"], "Controles verificados e evidências",
            "Registrar os controles constatados em cada GES e as evidências de implantação e eficácia.",
        ),
        "{{PGR_PLANO}}": (
            "Aplicar os prazos, responsáveis e indicadores do plano de ação deste PGR. "
            "Registrar a data de implantação e o resultado da verificação de eficácia para cada medida."
        ),
        "{{PGR_PSICOSSOCIAL}}": (
            "Fatores de risco psicossociais relacionados ao trabalho (NR-01 e NR-17).\n"
            + (f"Registros selecionados no inventário por GES.\n{psychosocial}\n" if psychosocial else "")
            + _evidence(
                context["pgr_avaliacao_psicossocial"], "Avaliação informada",
                "Consolidar a avaliação de todos os GES, com método, resultados, medidas e referência ao registro técnico.",
            )
        ),
        "{{PGR_ERGONOMIA}}": (
            "Integrar ao PGR a Avaliação Ergonômica Preliminar (AEP), conforme a NR-17, "
            "e realizar a Análise Ergonômica do Trabalho (AET) nas hipóteses previstas na norma.\n"
            + (f"Registros ergonômicos selecionados por GES.\n{ergonomics}\n" if ergonomics else "")
            + _evidence(
                context["pgr_avaliacao_ergonomica"], "Avaliação informada",
                "Registrar as condições avaliadas, a participação dos trabalhadores e a necessidade de aprofundamento.",
            )
        ),
        "{{PGR_EXPOSICOES}}": (
            "Avaliar as exposições a agentes físicos, químicos e biológicos conforme a NR-09 "
            "e definir a necessidade de avaliação quantitativa para cada agente.\n"
            + (f"Agentes selecionados por GES.\n{exposures}\n" if exposures else "")
            + _evidence(
                context["pgr_avaliacoes_exposicao"], "Avaliações informadas",
                "Integrar os registros de avaliação pertinentes, seus resultados e as medidas de prevenção.",
            )
        ),
        "{{PGR_VERIFICACAO_GES}}": (
            "Verificação por GES. Usar os registros abaixo para conferir atividades, circunstâncias "
            "de exposição e medidas implantadas com participação dos trabalhadores."
            + (f"\n{sector_risks}" if sector_risks else "")
        ),
        "{{PGR_PCMSO}}": (
            "Integração com o PCMSO (NR-07). Encaminhar ao médico responsável o inventário e suas atualizações "
            "para que o PCMSO considere os riscos ocupacionais e a vigilância da saúde pertinente. "
            "Usar os resultados coletivos do acompanhamento de saúde, preservado o sigilo, na revisão dos controles.\n"
            + _evidence(
                context["pgr_integracao_pcmso"], "Integração informada",
                "Registrar a referência ao PCMSO aplicável e a articulação com o inventário deste PGR.",
            )
        ),
        "{{PGR_EPIS_INVENTARIO}}": (
            f"EPIs indicados nas fichas de risco por GES.\n{sector_ppe}"
            if sector_ppe else
            "Verificar, por exposição, a necessidade de EPI além das medidas coletivas e administrativas."
        ),
        "{{PGR_EPIS_VERIFICADOS}}": _evidence(
            context["pgr_epis_verificados"], "Seleção, CAs e registros informados",
            "Validar a seleção, o escopo de proteção e os CAs no CAEPI do MTE. Registrar entrega, orientação e substituição.",
        ),
        "{{PGR_EMERGENCIAS}}": (
            "A organização deve manter procedimentos de resposta a emergências compatíveis "
            "com os riscos e as características das atividades, observadas a NR-01 e a NR-23. "
            "Prever meios de resposta, responsáveis, contatos, primeiros socorros e abandono seguro.\n"
            + _evidence(
                context["pgr_procedimentos_emergencia"], "Procedimentos e recursos informados",
                "Definir cenários, recursos, responsáveis, rotas de saída, ponto de encontro e exercícios simulados.",
            )
        ),
        "{{PGR_ACOMPANHAMENTO}}": pgr_notes,
        "{{PGR_QUADRO_ACOES}}": "Conferir as ações para os GES relacionados na seção de escopo",
        "{{PGR_QUADRO_PRAZO}}": "Conforme prazos do plano de ação",
        "{{PGR_QUADRO_PSICOSSOCIAL}}": (
            "Vincular avaliação informada e evidências" if context["pgr_avaliacao_psicossocial"]
            else "Pendência de registro da avaliação e das providências"
        ),
    }
