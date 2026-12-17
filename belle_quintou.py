"""Placar do Quintou (quinta-feira comercial) a partir da API Belle Software.

Uso:
  python3 belle_quintou.py [dd/mm/aaaa] [--corte ID] [--teto ID] [--crm ganhos.json] > quintou.json   (padrão: hoje)
  python3 belle_quintou.py --corte-agora     maior idAgendamento existente agora (rodar antes do expediente)

Para cada colaboradora do comercial, no dia informado:
  - agendamentos que ela incluiu no Belle no dia (um por cliente e data, sem desmarcados/cancelados);
  - quantos desses foram marcados para o próprio dia (encaixe no mesmo dia);
  - vendas do dia de clientes agendadas por ela, com o percentual já pago (regra dos 70%).

A API não expõe a data de inclusão do agendamento, mas o idAgendamento é sequencial: o que foi incluído
no dia tem id entre o último agendamento existente antes do expediente (corte) e o primeiro do dia seguinte
(teto). O corte exato vem de --corte-agora rodado antes do expediente, e o teto do idMaximo da última
rodada do dia. Sem eles, os dois são estimados pelo maior id dos agendamentos com data anterior (ou igual)
ao dia, tolerando alguns lançamentos retroativos. A estimativa erra quando a recepção lança atendimentos
passados durante o expediente, por isso o corte do dia deve ser medido antes de começar.
Quem vendeu vem do CRM (ClickMassa): cada negócio ganho no dia (Convertidos ou Reativados com venda) é casado
com a venda do Belle pelo telefone da cliente, e a vendedora é a responsável do negócio. O ClickMassa só é lido
pelo conector do Claude, então os negócios ganhos chegam ao script num arquivo JSON (--crm), uma lista de
{"id", "numero", "cliente", "funil", "valor" (em reais), "responsavel" (nome completo no ClickMassa), "telefone"}. Sem card casado, a
venda fica sugerida para quem agendou a cliente (o agendamento do próprio dia ou, se não houver, o mais
recente dela no período consultado), para a líder confirmar no painel.
"""
import argparse
import datetime as dt
import json
import os
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from zoneinfo import ZoneInfo

BASE = "https://app.bellesoftware.com.br/api/release/controller/IntegracaoExterna/v1.0/"
TOKEN = os.environ.get("BELLE_TOKEN", "")
UNIDADES = {1: "Petrópolis", 2: "Lagoa Nova", 3: "Capim Macio", 6: "Zona Norte", 4: "Laser"}
# Nome no Belle -> nome no placar
EQUIPE = {
    "Juliane Hemilly Salvador Rodrigues": "Juliane",
    "Bruna Letícia do Nascimento Silva": "Bruna",
    "Samilly Rohany Câmara Silva": "Samilly",
    "Anna Maria Baptista da Silva": "Anna",
    "Graziely Oliveira Da Silva": "Graziely",
}
# Primeiro nome do responsável no CRM -> nome no placar
EQUIPE_CRM = {"juliane": "Juliane", "julliane": "Juliane", "bruna": "Bruna", "samilly": "Samilly", "anna": "Anna", "graziely": "Graziely"}
CRM = "ClickMassa"
FORA = ("desmarc", "cancel")
FUSO = ZoneInfo("America/Fortaleza")
JANELA_ANTES, JANELA_DEPOIS = 60, 92  # dias consultados antes e depois do dia (a API aceita até 3 meses)
RETROATIVOS = 5  # lançamentos retroativos tolerados acima do corte estimado
VENDA_ANTERIOR = 15  # dias antes do Quintou em que se procura a venda de um negócio ganho no dia


def api(path, **q):
    req = urllib.request.Request(BASE + path + "?" + urllib.parse.urlencode(q), headers={"Authorization": TOKEN})
    for tentativa in range(4):
        try:
            data = json.loads(urllib.request.urlopen(req, timeout=300).read())
            break
        except urllib.error.HTTPError as e:
            if tentativa == 3 or (400 <= e.code < 500 and e.code != 429):
                raise
            time.sleep(20)
        except Exception:
            if tentativa == 3:
                raise
            time.sleep(20)
    time.sleep(1.7)
    if isinstance(data, dict) and ("erro" in data or "error" in data):
        raise RuntimeError(f"{path} {q}: {data}")
    return data


def telefone(s):
    """Últimos 8 dígitos: casam celulares com e sem o 9 extra, DDD e código do país."""
    d = "".join(c for c in str(s or "") if c.isdigit())
    return d[-8:] if len(d) >= 8 else None


def palavras(s):
    import unicodedata
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().lower()
    return [p for p in "".join(c if c.isalnum() else " " for c in s).split() if len(p) > 2 or p.isdigit()]


def mesmo_nome(crm, belle):
    """Nome do contato no CRM contido no nome da cliente no Belle (todas as palavras, a primeira como primeiro nome)."""
    a, b = palavras(crm), palavras(belle)
    return bool(a) and bool(b) and a[0] == b[0] and len(a) >= 2 and set(a) <= set(b)


def cards_vendidos(arquivo):
    """Negócios ganhos no dia, lidos do ClickMassa pelo conector e gravados em arquivo (ver docstring)."""
    if not arquivo:
        return []
    out = []
    for d in json.load(open(arquivo)):
        resp = d.get("responsavel") or ""
        out.append(dict(card=d["id"], key=f"#{d.get('numero', '')}", titulo=d.get("cliente") or "", funil=d.get("funil") or "",
                        fase="Convertidos", valor=float(d.get("valor") or 0), responsavelLever=resp,
                        responsavel=EQUIPE_CRM.get((resp.split() or [""])[0].lower()),
                        fones=sorted({f for f in [telefone(d.get("telefone"))] if f})))
    return out


def br(v):
    if v in (None, ""):
        return 0.0
    s = str(v)
    return float(s.replace(".", "").replace(",", ".")) if "," in s else float(s)


def data_br(s):
    return dt.datetime.strptime(s, "%d/%m/%Y").date()


def fmt(d):
    return d.strftime("%d/%m/%Y")


def primeiro_nome(s):
    return " ".join(str(s or "").split()[:1]).title()


def dona(a):
    return EQUIPE.get(" ".join(str(a.get("nomeUsuarioInclusao") or "").split()))


def agenda(ini, fim):
    out = []
    for e in UNIDADES:
        out += [dict(a, unidade=UNIDADES[e]) for a in api("relatorios/relatorio_atendimentos", dtInicio=fmt(ini), dtFim=fmt(fim), codEstab=str(e))]
    return out


def estimar_corte(ids):
    """Maior id tolerando alguns lançamentos retroativos acima dele. Só uma aproximação: a recepção lança
    atendimentos passados ao longo do dia, e cada um deles empurra o maior id para dentro do expediente."""
    ids = sorted(ids, reverse=True)
    return ids[min(RETROATIVOS, len(ids) - 1)] if ids else 0


def corte_agora(hoje):
    antes = agenda(hoje - dt.timedelta(days=JANELA_ANTES), hoje - dt.timedelta(days=1))
    depois = agenda(hoje, hoje + dt.timedelta(days=JANELA_DEPOIS))
    return max(a["idAgendamento"] for a in antes + depois)


def montar(dia, corte=None, teto=None, hoje=None, crm=None):
    hoje = hoje or dt.datetime.now(FUSO).date()
    antes = agenda(dia - dt.timedelta(days=JANELA_ANTES), dia - dt.timedelta(days=1))
    depois = agenda(dia, dia + dt.timedelta(days=JANELA_DEPOIS))
    vendas = []
    for e in UNIDADES:
        vendas += [dict(v, unidade=UNIDADES[e]) for v in api("vendas_detalhado", estab=str(e), dtInicio=fmt(dia), dtFim=fmt(dia))]

    corte_estimado = corte is None
    if corte is None:
        corte = estimar_corte([a["idAgendamento"] for a in antes])
    if teto is None and hoje > dia:
        teto = estimar_corte([a["idAgendamento"] for a in antes + depois if data_br(a["dataAgendamento"]) <= dia])

    placar = {nome: dict(agendamentos=[], vendas=[]) for nome in EQUIPE.values()}
    vistos = set()
    for a in sorted(depois, key=lambda x: x["idAgendamento"]):
        nome = dona(a)
        if not nome or a["idAgendamento"] <= corte or (teto and a["idAgendamento"] > teto):
            continue
        if any(x in str(a["statusAgendamento"]).lower() for x in FORA):
            continue
        chave = (nome, a["codigoCliente"], a["dataAgendamento"])
        if chave in vistos:  # AV + serviço avulso da mesma cliente no mesmo dia contam uma vez
            continue
        vistos.add(chave)
        placar[nome]["agendamentos"].append(dict(
            id=a["idAgendamento"], cliente=primeiro_nome(a["nomeCliente"]), data=data_br(a["dataAgendamento"]).isoformat(),
            hora=a["horarioAgendamento"], tipo=a["tipoAgendamento"], servico=(a["nomeServico"] or "").strip(),
            unidade=a["unidade"], status=a["statusAgendamento"], mesmoDia=data_br(a["dataAgendamento"]) == dia))

    # quem agendou cada cliente: prioridade ao agendamento do próprio dia, senão o mais recente.
    # Desmarcados e cancelados não contam: uma série recorrente cancelada não diz quem trouxe a cliente.
    dono_cliente = {}
    for a in sorted(antes + depois, key=lambda x: (data_br(x["dataAgendamento"]) == dia, x["idAgendamento"])):
        if dona(a) and not any(x in str(a["statusAgendamento"]).lower() for x in FORA):
            dono_cliente[str(a["codigoCliente"])] = dona(a)
    for v in vendas:
        nome = dono_cliente.get(str(v["cod_cliente"]))
        valor = br(v["valor_venda"])
        if not nome or valor <= 0:
            continue
        pago = sum(br(p["valorBruto"]) for p in v.get("parcelas") or [] if p.get("confirmado") == "Sim")
        placar[nome]["vendas"].append(dict(
            id=v["id_venda"], cliente=primeiro_nome((v.get("dados_cliente") or {}).get("nome")), valor=round(valor, 2),
            pago=round(pago, 2), pctPago=round(min(pago / valor, 1), 4), unidade=v["unidade"],
            itens=", ".join(sorted({i["desc_item"] for i in v.get("itens_venda") or []}))))

    # todas as vendas do dia com dona sugerida (quem agendou) e, quando houver, o negócio do CRM casado pelo telefone
    cards = cards_vendidos(crm)
    por_fone = {}
    for c in cards:
        for f in c["fones"]:
            por_fone.setdefault(f, []).append(c)
    todas, casados = [], set()
    for v in vendas:
        valor = br(v["valor_venda"])
        if valor <= 0:
            continue
        cli = v.get("dados_cliente") or {}
        achados = {c["card"]: c for f in {telefone(cli.get(k)) for k in ("celular", "celular2", "telefone")} if f for c in por_fone.get(f, [])}
        if not achados:  # contato sem telefone no CRM (Instagram): casa pelo nome
            achados = {c["card"]: c for c in cards if not c["fones"] and c["card"] not in casados and mesmo_nome(c["titulo"], cli.get("nome"))}
        card = max(achados.values(), key=lambda c: (c["responsavel"] is not None, c["valor"]), default=None)
        agendou = dono_cliente.get(str(v["cod_cliente"]))
        if not agendou and not (card and card["responsavel"]):
            continue
        if card:
            casados.add(card["card"])
        pago = sum(br(p["valorBruto"]) for p in v.get("parcelas") or [] if p.get("confirmado") == "Sim")
        todas.append(dict(
            id=v["id_venda"], cliente=primeiro_nome(cli.get("nome")), valor=round(valor, 2), pago=round(pago, 2),
            pctPago=round(min(pago / valor, 1), 4), unidade=v["unidade"], agendou=agendou,
            itens=", ".join(sorted({i["desc_item"] for i in v.get("itens_venda") or []})),
            lever=card and {k: card[k] for k in ("key", "funil", "fase", "valor", "responsavel", "responsavelLever")}))
    # negócio ganho no dia sem venda do Belle no dia: se a venda foi feita antes (o card só foi movido depois),
    # ele não conta para o Quintou e sai da lista de "convertidas sem venda no Belle".
    pendentes = [c for c in cards if c["card"] not in casados and c["responsavel"]]
    anteriores = {}
    if pendentes:
        for e in UNIDADES:
            for v in api("vendas_detalhado", estab=str(e), dtInicio=fmt(dia - dt.timedelta(days=VENDA_ANTERIOR)), dtFim=fmt(dia - dt.timedelta(days=1))):
                cli = v.get("dados_cliente") or {}
                if br(v["valor_venda"]) <= 0:
                    continue
                for c in pendentes:
                    fones = {telefone(cli.get(k)) for k in ("celular", "celular2", "telefone")} - {None}
                    if (fones & set(c["fones"])) or (not c["fones"] and mesmo_nome(c["titulo"], cli.get("nome"))):
                        anteriores.setdefault(c["card"], []).append(dict(id=v["id_venda"], data=v["data_venda"][:10], valor=round(br(v["valor_venda"]), 2)))
    campos = ("key", "funil", "fase", "valor", "responsavel", "responsavelLever")
    sem_belle = [{k: c[k] for k in campos} | {"cliente": primeiro_nome(c["titulo"])} for c in pendentes if c["card"] not in anteriores]
    venda_anterior = [{k: c[k] for k in campos} | {"cliente": primeiro_nome(c["titulo"]), "vendasBelle": anteriores[c["card"]]}
                      for c in pendentes if c["card"] in anteriores]

    for p in placar.values():
        p["agendamentos"].sort(key=lambda x: x["id"])
        p["vendas"].sort(key=lambda x: x["id"])
    return dict(dia=dia.isoformat(), atualizadoEm=dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"),
                fonte="Belle", fonteCrm=CRM, corteId=corte, corteEstimado=corte_estimado, tetoId=teto,
                idMaximo=max((a["idAgendamento"] for a in antes + depois), default=0), equipe=placar,
                vendas=sorted(todas, key=lambda x: x["id"]), leverSemBelle=sem_belle, crmVendaAnterior=venda_anterior)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("dia", nargs="?", help="dd/mm/aaaa (padrão: hoje)")
    ap.add_argument("--corte", type=int, help="maior idAgendamento existente antes do expediente")
    ap.add_argument("--teto", type=int, help="maior idAgendamento incluído até o fim do dia")
    ap.add_argument("--crm", help="JSON com os negócios ganhos no dia no ClickMassa")
    ap.add_argument("--corte-agora", action="store_true", help="imprime o maior idAgendamento existente agora")
    args = ap.parse_args()
    hoje = dt.datetime.now(FUSO).date()
    if args.corte_agora:
        print(corte_agora(hoje))
    else:
        dia = data_br(args.dia) if args.dia else hoje
        json.dump(montar(dia, args.corte, args.teto, hoje, args.crm), sys.stdout, ensure_ascii=False, indent=1)
