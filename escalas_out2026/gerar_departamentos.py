"""Gera a página "Escalas por departamento" (HTML dinâmico) para a diretoria validar a escala de cada setor.

python gerar_departamentos.py  ->  Escalas_por_Departamento_OUT2026.html  (abre direto no navegador)
                                   build/artifact_departamentos.html       (mesma página, para publicar)
Começa pela oficina (102.xxx). Só números por departamento: nomes e matrículas ficam no oficina.json.
"""
import json
from pathlib import Path

import analise
import oficina
from formatos import cargo

AQUI = Path(__file__).parent
TEMPLATE = AQUI / "departamentos_template.html"
LOCAL = AQUI / "Escalas_por_Departamento_OUT2026.html"
ARTIFACT = AQUI / "build" / "artifact_departamentos.html"

NOTA_OF = {
    "5x2": "Mesmos 3 turnos de 8 h e mesmos horários. Na noite (23:00–07:20) a hora noturna reduzida faz as 7h20 "
           "contarem cerca de 8h23: terminar às 07:00 ou ter norma coletiva com hora de 60 min.",
    "4x2": "Mesmos 3 turnos de 8 h, 4 dias de trabalho e 2 de folga. Mais descanso, mais gente.",
    "12x36": "Dia 07:00–19:00 e noite 19:00–07:00, 1 h de intervalo. CLT art. 59-A com norma coletiva; dispensa a "
             "licença do MTE em atividade insalubre. Na noite a hora reduzida continua valendo e gera pagamento a mais.",
    "3x3": "Mesmo quadro da 12x36, com 3 plantões seguidos e 3 dias de folga. Depende de compensação em norma coletiva "
           "e, em atividade insalubre, de licença do MTE ou cláusula coletiva.",
    "4x2_12": "Risco alto: oficina e frota são CLT urbano e, com a hora noturna reduzida, a noite de 12 h passa de 10 h "
              "contadas (8 h + 2 h extras é o teto). Só vale com norma coletiva que troque a hora reduzida por adicional maior, "
              "com a prorrogação de 2 h e a licença em atividade insalubre. No intervalo de 2 h de cada turno não há folguista: a frota fica parada.",
    "2x1_12": "Risco alto: 2 plantões de 12 h e 1 folga, com 10 h de trabalho e 2 h de intervalo por turno (8 h + 2 h extras, no teto da CLT art. 59): 46h40 por semana (37h20 + 9h20 extras). No intervalo não há folguista: a frota fica parada as 2 h, como na 4x2 de 12 h. Mesmo quadro da 4x2 de 12 h: 3 pessoas por posto 24 h. Só vale com norma coletiva (prorrogação de 2 h, hora noturna e licença em atividade insalubre).",
    "6x2": "Fora da lei: 6 dias de trabalho e 2 de folga dão 1,75 folga por semana, e a EC 141 pede 2 a partir de "
           "15/12/2026; na semana com 6 dias são 47 h, e a média de 41h08 passa das 40 h de dez/2027. Mesmos 3 turnos e "
           "horários de hoje, 4 turmas por turno: 4 pessoas por posto 24 h. Fica só para comparar e nunca entra na sugerida.",
    "4x3_12": "Risco alto, como a 4x2 de 12 h: 4 plantões com 10 h de trabalho e 2 h de intervalo e 3 folgas sempre nos "
              "mesmos dias. São 40 h por semana: as 2 h acima de 8 por plantão ficam compensadas na semana, com norma "
              "coletiva (CLT art. 59, até 10 h por dia); na noite, com a hora reduzida, passa de 10 h contadas. B e D nunca "
              "folgam no domingo: as turmas têm de trocar de tempos em tempos. Na quinta as 2 turmas do turno trabalham; "
              "com 4 postos, 7 turmas cobrem sem sobra (3,5 por posto 24 h). No intervalo a frota fica parada.",
}
ROTULOS_GRADE = {
    "5x2": [f"Turma {x}" for x in "ABCDEFG"], "4x2": [f"Turma {x}" for x in "ABC"],
    "12x36": ["A · dia", "B · dia", "C · noite", "D · noite"], "3x3": ["A · dia", "B · dia", "C · noite", "D · noite"],
    "4x2_12": ["A · dia", "B · dia", "C · dia", "D · noite", "E · noite", "F · noite"],
    "2x1_12": ["A · dia", "B · dia", "C · dia", "D · noite", "E · noite", "F · noite"],
    "6x2": [f"Turma {x}" for x in "ABCD"], "4x3_12": ["A · dia", "B · dia", "C · noite", "D · noite"],
}
# domingos de folga em texto quando a conta da grade engana: na 4x3 as folgas são fixas
DOM_TXT = {"4x3_12": "A e C todos; B e D nenhum"}
NOMES = {  # nomes como a diretoria lê (a planilha vem sem acento)
    "102.001.001": "Gerência da Oficina", "102.001.011": "Planejamento e Controle de Manutenção",
    "102.001.012": "Laboratório de Óleo", "102.001.013": "Serviços Gerais", "102.002.002": "Borracharia",
    "102.002.003": "Elétrica Automotiva", "102.002.004": "Caldeiraria / Soldagem", "102.002.005": "Lanternagem / Pintura",
    "102.002.006": "Lavagem de Veículos", "102.002.007": "Lubrificação Rampa", "102.002.009": "Hidráulica",
    "102.002.012": "Torno", "102.003.001": "Máquinas Pesadas", "102.004.001": "Colhedoras de Cana",
    "102.005.001": "Caminhões / Veículos", "102.005.003": "Veículos Leves", "102.006.001": "Bombas / Irrigação",
    "102.006.002": "Implementos Agrícolas", "102.006.003": "Reboques",
}
SUB = {"102.001.011": "Ferramentaria"}
# frentes atendidas por departamento: garantir por turno = frentes x pessoas por frente (nas 24 h)
FRENTES_DEP = {"102.004.001": (5, 2)}   # colhedoras: 5 frentes de colheita, pelo menos 2 pessoas por turno em cada  # o grupo em azul do PCM

# Frota operacional que roda 24 h (hoje em 5x1), do "Detalhamento da frota" enviado pela operação em 22/10/2026:
# equipamento, frente, quantidade. Cada equipamento leva 1 operador por turno (editável na página).
FROTA = [
    ("Trator (preparo)", "Preparo e plantio", 14), ("Caminhão canavieiro", "Colheita (CCT)", 13),
    ("Plantadora", "Preparo e plantio", 12), ("Transbordo", "Colheita (CCT)", 10), ("Bombeiro", "Apoio", 6),
    ("Colhedora", "Colheita (CCT)", 5), ("Caçamba", "Estradas e terraplanagem", 5), ("Prancha", "Apoio", 3),
    ("Pá carregadeira", "Estradas e terraplanagem", 3), ("Carregadeira (trator apoio)", "Apoio", 2), ("IMAVE", "Apoio", 2),
    ("Motoniveladora", "Estradas e terraplanagem", 2), ("Trator eletroímã", "Apoio", 2),
    ("Bombeiro controle de praga", "Apoio", 1), ("Trator de apoio (pátio)", "Apoio", 1),
    ("Escavadeira", "Estradas e terraplanagem", 1), ("Rolo compactador", "Estradas e terraplanagem", 1),
    ("Caminhão molhar trajeto", "Estradas e terraplanagem", 1),
    # atividades de tratos culturais (pedido de 23/10/2026), com os turnos ("1", "2", "3" ou "adm", que é segunda a
    # sexta, de dia, em 5x2) e o folguista anotados; os de cima rodam 24 h com folguista
    ("Trator cata mato", "Atividades de tratos", 12, "1", False),
    ("Trator adubação", "Atividades de tratos", 3, "3", True),
    ("Caminhão", "Atividades de tratos", 1, "1", False),
    ("Retroescavadeira", "Atividades de tratos", 1, "1", False),
    ("Trator manutenção irrigação", "Atividades de tratos", 3, "adm", False),
    ("Uniport", "Atividades de tratos", 1, "1", False),
    ("Bombeiro", "Atividades de tratos", 5, "2", True),
    ("Quadriciclo", "Atividades de tratos", 2, "adm", False),
    ("Trator formiga", "Atividades de tratos", 2, "adm", False),
]
FRENTES = {"Colheita (CCT)": "#2F6FD0", "Preparo e plantio": "#E06A3A", "Apoio": "#1FA37A",
           "Estradas e terraplanagem": "#E0A21A", "Atividades de tratos": "#8E5BB5"}


def clt_operacao():
    """Operadores de máquinas e motoristas por tipo de contrato (C = CLT urbano, R = rural), da aba Planilha1."""
    import collections
    import openpyxl
    wb = openpyxl.load_workbook(oficina.ARQ, read_only=True, data_only=True)
    linhas = list(wb["Planilha1"].iter_rows(values_only=True))
    idx = {c: i for i, c in enumerate(linhas[0])}
    cont = collections.Counter()
    for r in linhas[1:]:
        f = (r[idx["desc_funcao"]] or "").strip()
        fam = "op" if f.startswith("OP. DE MAQUINAS AGRICOLAS") else "mot" if f.startswith("MOTORISTA") else None
        if fam:
            cont[f"{fam}_{r[idx['clt_rural']]}"] += 1
    return dict(cont)
def resumo_grade(g):
    chk, _ = analise.checar_grade(g)
    return {"grade": g, "dom": max(x["domingos_folga"] for x in chk), "sem": chk[0]["semanas"],
            "seq": max(x["max_seguidos"] for x in chk)}


REGRA_TXT = {"24h": "Roda 24 h", "azul": "os 4 em azul rodam 24 h", "1turno": "1 por turno nas 24 h, o resto no horário ADM",
             "2turnos": "Turno A e B (sem noite)", "5x2": "5x2", "nao": "Não precisa simular",
             "sem_nota": "Sem anotação (ficou 5x2)"}


def dados():
    o = oficina.main()
    A = json.loads((AQUI / "analise.json").read_text(encoding="utf-8"))
    cen = {c["id"]: c for c in A["cenarios"]}
    escalas = []
    for cid in oficina.SUGS:
        c = cen.get(cid) or analise.CEN_DEP[cid]   # a 2x1, a 6x2 e a 4x3 não estão no analise.json
        g = A["modelo_" + cid]["grade"] if "modelo_" + cid in A else analise.MODELOS_DEP[cid]()
        e = {"id": cid, "nome": c["nome"], "curto": c["curto"], "turnos": c["turnos"], "trab": c["trab"],
             "ciclo": c["ciclo"], "h_sem": c["h_sem"], "he_sem": c["he_sem"], "folgas_sem": c["folgas_sem"],
             "horario": c["horario"], "risco": oficina.RISCO_OF[cid], "nota": NOTA_OF[cid], "rotulos": ROTULOS_GRADE[cid]}
        if cid in DOM_TXT:
            e["domTxt"] = DOM_TXT[cid]
        if cid == "5x2":  # folga separada na página; a junta fica para comparar (a quantidade de gente é a mesma)
            e["folgas"] = {"separada": resumo_grade(analise.modelo_5x2_desenc()), "junta": resumo_grade(g)}
            g = e["folgas"]["separada"]["grade"]
        escalas.append({**e, **resumo_grade(g)})
    deps, dia = [], []
    for d in o["departamentos"]:
        ps = [p for p in o["pessoas"] if p["dep"] == d["dep"]]
        tipos = d["tipos"]
        base = {"dep": d["dep"], "nome": NOMES.get(d["dep"]) or cargo(d["nome"].replace("MANUTENCAO - ", "")),
                "sub": SUB.get(d["dep"]),
                "regra": d["regra"], "regra_txt": REGRA_TXT[d["regra"]], "nota": " · ".join(d["notas"]), "n": d["n"]}
        if d["postos"] is None:
            base["vai"] = ("Fica como está (não simula)" if d["regra"] == "nao" else "Segunda a sexta, 8 h por dia (40 h)")
            base["lideres"] = tipos.get("Sem registro", 0)
            base["adm_hoje"] = tipos.get("ADM", 0)
            dia.append(base)
            continue
        hoje = {t: sum(1 for p in ps if p.get("turno") == t and (d["regra"] != "azul" or p["azul"])) for t in oficina.TURNOS}
        pres = {t: round(sum(p.get("pres", 0) for p in ps if p.get("turno") == t and (d["regra"] != "azul" or p["azul"])), 2)
                for t in oficina.TURNOS}
        if d["dep"] == "102.001.012":
            base["hoje_txt"] = "2 em 12x36 só de dia"
        base.update(equipe=d["equipe"], adm=d["adm_usavel"], adm_hoje=tipos.get("ADM", 0), hoje=hoje, pres=pres,
                    postos=d["postos"],
                    sugerida=d["sugerida"], lideres=tipos.get("Sem registro", 0), afastados=tipos.get("Afastado", 0),
                    sem_origem=sum(1 for p in ps if p["tipo"] == "Sem escala de origem" and (d["regra"] != "azul" or p["azul"])),
                    resto_5x2=(d["n"] - d["equipe"] - tipos.get("Sem registro", 0) - tipos.get("Afastado", 0)
                               if d["regra"] in ("azul",) else 0))
        if d["dep"] in FRENTES_DEP:
            nf, pf = FRENTES_DEP[d["dep"]]
            base["frentes"] = {"n": nf, "p": pf}
            base["postos"] = {t: nf * pf for t in oficina.TURNOS}
        deps.append(base)
    # o resto do PCM (fora dos 4 em azul) também vai para 5x2 de dia
    for b in deps:
        if b["regra"] == "azul":
            dia.insert(0, {"dep": b["dep"], "nome": b["nome"], "sub": "fora a Ferramentaria", "regra": "5x2", "parte": True,
                           "regra_txt": "5x2", "nota": b["nota"], "n": b["resto_5x2"],
                           "vai": "Segunda a sexta, 8 h por dia (40 h)", "lideres": 0})
    tot = {"n": len(o["pessoas"]), "lideres": sum(1 for p in o["pessoas"] if p["tipo"] == "Sem registro"),
           "afastados": sum(1 for p in o["pessoas"] if p["tipo"] == "Afastado"),
           "clt_urbano": o["clt_rural"].get("C", 0), "sem_clt": o["clt_rural"].get(None, 0),
           "rural": o["clt_rural"].get("R", 0)}
    frota = []
    for n, f, q, *reg in FROTA:
        e = {"nome": n, "frente": f, "qtd": q}
        if reg:   # turnos e folguista anotados
            e["reg"], e["folg"] = reg
        frota.append(e)
    frentes = FRENTES
    # a frota da escala do Transporte de dezembro (fat.py, 09/11/2026), para a necessidade bater com a aba FAT
    fe = AQUI / "frota_escala.json"
    if fe.exists():
        x = json.loads(fe.read_text(encoding="utf-8"))
        frota, frentes = x["frota"], x["frentes"]
    adm = AQUI / "adm.json"   # ADM da área agrícola, só contagens (python adm.py)
    rural = AQUI / "rural.json"   # escala rural, só contagens (python rural.py)
    pessoal = AQUI / "pessoal_frota.json"   # motoristas e operadores ativos, só contagens (python pessoal_frota.py)
    fat = AQUI / "fat.json"   # fila de quem tem direito ao FAT, sem nomes (python fat.py)
    return {"area": "Oficina, Operacional, ADM e Rural", "base": "20/10/2026", "escalas": escalas, "deps": deps, "dia": dia,
            "tot": tot, "frota": frota, "frentes": frentes, "clt_op": clt_operacao(),
            "adm": json.loads(adm.read_text(encoding="utf-8")) if adm.exists() else None,
            "rural": json.loads(rural.read_text(encoding="utf-8")) if rural.exists() else None,
            "pessoal": json.loads(pessoal.read_text(encoding="utf-8")) if pessoal.exists() else None,
            "fat": json.loads(fat.read_text(encoding="utf-8")) if fat.exists() else None}


def gerar():
    js = json.dumps(dados(), ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    logo = (AQUI / "logo_crv_branco_datauri.txt").read_text(encoding="ascii").strip()   # símbolo da CRV em branco, sobre o fundo azul
    pagina = TEMPLATE.read_text(encoding="utf-8").replace("/*DADOS*/null", js).replace("/*LOGO*/", logo)
    ARTIFACT.parent.mkdir(exist_ok=True)
    ARTIFACT.write_text(pagina, encoding="utf-8")
    corte = pagina.index("</style>") + len("</style>")
    LOCAL.write_text("<!doctype html>\n<html lang=\"pt-BR\" translate=\"no\" class=\"notranslate\"><head><meta charset=\"utf-8\">\n"
                     "<meta name=\"google\" content=\"notranslate\">\n"
                     "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\">\n"
                     + pagina[:corte] + "\n</head><body>\n" + pagina[corte:] + "\n</body></html>\n", encoding="utf-8")
    return LOCAL


if __name__ == "__main__":
    print(gerar())
