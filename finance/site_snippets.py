"""Writes the charter and finance summaries into the two websites from model-values.json.

Run after build_model.py:  python site_snippets.py
Blocks are replaced between marker comments, so the script can be re-run.
"""
import html, json, os, re
import inkind

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
COLETIVO = os.path.join(os.path.dirname(ROOT), "coletivo")
REPO = "https://github.com/PatBall1/tapereba/blob/main/"
V = json.load(open(os.path.join(HERE, "model-values.json")))
B = V["2"]
CATS = ["A. Community-controlled", "B. Co-creation programme", "C. Core team", "D. Organisation"]
CAT_PT = ["Controlado pela comunidade", "Programa de co-criação", "Equipe", "Organização"]
CAT_EN = ["Community-controlled", "Co-creation programme", "Core team", "Organisation"]
OTHER_PT, OTHER_EN = "Taxa da anfitriã, contingência e reserva", "Host fee, contingency and reserve"
SCEN_PT = ["Enxuto", "Base", "Crescimento"]
SCEN_EN = ["Lean", "Base", "Growth"]


def mil_pt(x):
    return f"{x/1000:,.0f}".replace(",", ".")


def mil_en(x):
    return f"{x/1000:,.0f}"


def mi_pt(x):
    return f"R$ {x/1e6:.1f}".replace(".", ",") + " milhões"


def mi_en(x):
    return f"R$ {x/1e6:.1f} million"


def pct(x):
    return f"{round(x*100)}%"


def put(path, start, end, block, before):
    s = open(path, encoding="utf-8").read()
    block = f"{start}\n{block}\n{end}\n"
    if start in s:
        s = re.sub(re.escape(start) + r".*?" + re.escape(end) + r"\n", lambda m: block, s, flags=re.S)
    else:
        assert before in s, before
        s = s.replace(before, block + "\n" + before, 1)
    open(path, "w", encoding="utf-8").write(s)


rows = [B["cat"][c] for c in CATS] + [B["other"]]
tot = B["total"]
WSUM = sum(B["weighted"])
LEAN = V["1"]["total"][3]
shares = [r[3] / tot[3] for r in rows]

# ------------------------------------------------------------------ tapereba site
GOV_PT = [
    ("Convite antes de tudo", "O trabalho só começa com convite ou aceite da comunidade. A primeira fase é de escuta, tem orçamento próprio e pode terminar em “não”."),
    ("Conselho das Comunidades", "Cada comunidade parceira indica seus representantes. O conselho tem veto sobre o que acontece no território, aprova o orçamento e decide quais financiadores são aceitos."),
    ("Dados da comunidade", "Os dados são da comunidade. A primeira cópia fica em armazenamento controlado por ela, e o Osibar só guarda cópia com licença que a comunidade pode encerrar."),
    ("A pergunta antes da tecnologia", "Nenhum produto ou fornecedor sai na frente. Quem tem interesse em um aparelho declara e não participa da decisão."),
    ("Roda de escuta", "Duas pessoas independentes recebem reclamações em qualquer língua, inclusive por mensagem de voz, e podem suspender uma atividade."),
    ("Prazo final", "Se nenhuma comunidade convidar e ratificar a carta em dezoito meses, o Osibar se encerra, publica o que aprendeu e devolve o que não gastou."),
]
GOV_EN = [
    ("Invitation before anything", "Work starts only with the community's invitation or agreement. The first phase is listening, has its own budget and can end in “no”."),
    ("Council of Communities", "Each partner community appoints its representatives. The council has a veto over what happens in the territory, approves the budget and decides which funders are accepted."),
    ("The community's data", "The data belong to the community. The first copy sits on storage it controls, and Osibar holds a copy only under a licence the community can end."),
    ("The question before the technology", "No product or supplier has a head start. Anyone with an interest in a device declares it and takes no part in the decision."),
    ("Listening circle", "Two independent people receive complaints in any language, including by voice message, and can suspend an activity."),
    ("Sunset", "If no community invites Osibar and ratifies the charter within eighteen months, Osibar closes, publishes what it learned and returns what it has not spent."),
]
RULES_PT = [
    "No mínimo 40% do gasto de cada ano é controlado pelas comunidades ou pago diretamente a elas.",
    "O fundo de sustentação é separado antes da compra do equipamento e entregue junto com ele.",
    "Custos indiretos de até 15%; o maior salário não passa de três vezes o menor.",
    "Contas publicadas todo ano e apresentadas em cada comunidade, na língua dela.",
    "Nenhum financiador obtém direitos sobre dados, acesso a território ou voz nas decisões da comunidade.",
]
RULES_EN = [
    "At least 40% of each year's spending is controlled by communities or paid directly to them.",
    "The sustainment fund is set aside before equipment is bought and handed over with it.",
    "Indirect costs at or below 15%; the highest salary is no more than three times the lowest.",
    "Accounts published every year and presented in each community, in its language.",
    "No funder obtains rights over data, access to a territory or a say in a community's decisions.",
]


def tapereba(lang):
    pt = lang == "pt"
    gov, rules = (GOV_PT, RULES_PT) if pt else (GOV_EN, RULES_EN)
    cats = (CAT_PT if pt else CAT_EN) + [OTHER_PT if pt else OTHER_EN]
    mil = mil_pt if pt else mil_en
    cards = "\n".join(f'    <div class="card"><span class="num">{i}</span><h3>{t}</h3><p>{d}</p></div>' for i, (t, d) in enumerate(gov, 1))
    trs = "\n".join(
        f'      <tr><td>{c}</td>' + "".join(f"<td>{mil(x)}</td>" for x in r) + f"<td>{pct(sh)}</td></tr>"
        for c, r, sh in zip(cats, rows, shares))
    bar = "".join(f'<span class="seg s{i}" style="flex:{sh:.4f}" title="{c}: {pct(sh)}"></span>' for i, (c, sh) in enumerate(zip(cats, shares)))
    legend = "".join(f'<li><i class="s{i}"></i>{c} · {pct(sh)}</li>' for i, (c, sh) in enumerate(zip(cats, shares)))
    scen = "\n".join(
        f'    <div class="card"><h3>{(SCEN_PT if pt else SCEN_EN)[i]}</h3><p class="big">{(mi_pt if pt else mi_en)(V[str(i+1)]["total"][3])}</p><p>{d}</p></div>'
        for i, d in enumerate([
            "Dentro de uma organização anfitriã, equipe em tempo parcial, uma parceria.",
            "Uma parceria em co-criação no ano 2 e duas no ano 3; registro como associação no ano 2.",
            "Organização independente desde o início, equipe maior, duas parcerias em co-criação e duas em escuta no ano 3.",
        ] if pt else [
            "Inside a host organisation, part-time team, one partnership.",
            "One partnership in co-creation in year 2 and two in year 3; registration as an association in year 2.",
            "Independent from the start, larger team, two partnerships in co-creation and two in listening by year 3.",
        ]))
    lis = "\n".join(f"    <li>{r}</li>" for r in rules)
    if pt:
        return f'''<section id="carta"><div class="wrap">
  <h2>Carta de fundação</h2>
  <p class="sub">Rascunho 0.1, para discussão no grupo. Não é estatuto nem parecer jurídico, e só passa a valer quando a primeira comunidade que convidar o Osibar tiver alterado e ratificado o texto.</p>
  <div class="grid">
{cards}
  </div>
  <p class="more">Texto completo: <a href="{REPO}charter/charter.pt.md">carta em português</a> · <a href="{REPO}charter/charter.md">charter in English</a>. O Anexo A liga cada um dos 15 princípios a uma cláusula e a uma linha do orçamento.</p>
</div></section>

<section id="financas"><div class="wrap">
  <h2>Modelo financeiro</h2>
  <p class="sub">Rascunho 0.1. Não é um orçamento financiado: os valores são hipóteses do grupo, em reais, para três anos. Os custos seguem o número de parcerias com comunidades, não o número de aparelhos.</p>
  <h3 class="h3">Comece aqui: um ano de escuta com uma comunidade</h3>
  <p class="lead-figure">R$ {mil_pt(V["pilot"]["total"])} mil</p>
  <p>Doze meses dentro de uma organização que já existe, sem compra de equipamento: {pct(V["pilot"]["share"])} controlado pela comunidade ou pago diretamente a ela, custos indiretos de {pct(V["pilot"]["indirect"])}. No fim, a comunidade diz sim ou não, e os dois contam como resultado. Hoje não há convite, anfitriã nem financiamento: os pedidos de primeiro ano identificados somariam R$ {mil_pt(V["pilot"]["asks"])} mil se todos dessem certo, e nenhum foi feito. Os próximos passos estão na <a href="{REPO}proposal/concept-note.pt.md">nota conceitual</a>.</p>
  <p>Como pagar por isso: o dinheiro entra pela associação da comunidade, por uma organização anfitriã ou por uma universidade, e tempo cedido por instituições do grupo poderia baixar o valor a captar para cerca de R$ {mil_pt(inkind.OUT["cash"])} mil. Veja a <a href="{REPO}proposal/resource-partnerships.pt.md">estratégia de recursos e parcerias</a>.</p>
  <h3 class="h3">Se o trabalho continuar: três cenários para três anos</h3>
  <div class="grid three">
{scen}
  </div>
  <p><strong>Recomendação: começar pelo cenário enxuto.</strong> As fontes de financiamento identificadas, ponderadas pela chance de sucesso, cobrem cerca de {pct(WSUM/V["1"]["total"][3])} do cenário enxuto e {pct(WSUM/tot[3])} do cenário base. O cenário base só faz sentido depois de assinado um financiamento âncora.</p>
  <h3 class="h3">Como o dinheiro se divide (cenário base, três anos: {mi_pt(tot[3])})</h3>
  <div class="bar" role="img" aria-label="Distribuição do orçamento por categoria">{bar}</div>
  <ul class="legend">{legend}</ul>
  <div class="tablewrap"><table class="money">
    <thead><tr><th>R$ mil</th><th>Ano 1</th><th>Ano 2</th><th>Ano 3</th><th>Total</th><th>%</th></tr></thead>
    <tbody>
{trs}
      <tr class="total"><td>Total</td>{"".join(f"<td>{mil(x)}</td>" for x in tot)}<td>100%</td></tr>
    </tbody>
  </table></div>
  <p>O ano 1 é só escuta: se a comunidade disser não, o gasto para ali. A primeira versão do modelo, com uma equipe convencional, deixava a parcela comunitária entre 9% e 37%; por isso a pessoa de ligação passou a ser contratada pela associação da própria comunidade e a equipe só se completa depois do “sim”.</p>
  <ul class="rules">
{lis}
  </ul>
  <p class="more">Planilha com fórmulas e hipóteses: <a href="{REPO}finance/financial-model.xlsx">financial-model.xlsx</a> · explicação: <a href="{REPO}finance/financial-model.md">financial-model.md</a> (em inglês).</p>
</div></section>'''
    return f'''<section id="charter"><div class="wrap">
  <h2>Founding charter</h2>
  <p class="sub">Draft 0.1, for discussion in the group. It is not a legal statute or legal advice, and it takes effect only when the first community that invites Osibar has changed and ratified it.</p>
  <div class="grid">
{cards}
  </div>
  <p class="more">Full text: <a href="{REPO}charter/charter.md">charter in English</a> · <a href="{REPO}charter/charter.pt.md">carta em português</a>. Annex A links each of the 15 principles to a clause and a budget line.</p>
</div></section>

<section id="finance"><div class="wrap">
  <h2>Financial model</h2>
  <p class="sub">Draft 0.1. This is not a funded budget: the figures are the group's assumptions, in Brazilian reais, over three years. Costs follow the number of community partnerships, not the number of devices.</p>
  <h3 class="h3">Start here: one listening year with one community</h3>
  <p class="lead-figure">R$ {mil_en(V["pilot"]["total"])} thousand</p>
  <p>Twelve months inside an existing organisation, with no equipment bought: {pct(V["pilot"]["share"])} controlled by the community or paid directly to it, indirect costs of {pct(V["pilot"]["indirect"])}. At the end the community says yes or no, and both count as a result. Today there is no invitation, host or funding: the first-year applications identified would add up to R$ {mil_en(V["pilot"]["asks"])} thousand if all succeeded, and none has been made. Next steps are in the <a href="{REPO}proposal/concept-note.md">concept note</a>.</p>
  <p>How to pay for it: money comes in through the community's association, a host organisation or a university, and time contributed by member institutions could bring the cash to raise down to about R$ {mil_en(inkind.OUT["cash"])} thousand. See the <a href="{REPO}proposal/resource-partnerships.md">resource and partnerships strategy</a>.</p>
  <h3 class="h3">If the work continues: three scenarios for three years</h3>
  <div class="grid three">
{scen}
  </div>
  <p><strong>Recommendation: start with the lean scenario.</strong> The funding sources identified, weighted by chance of success, cover about {pct(WSUM/V["1"]["total"][3])} of the lean scenario and {pct(WSUM/tot[3])} of the base case. The base case makes sense only once an anchor grant is signed.</p>
  <h3 class="h3">How the money divides (base case, three years: {mi_en(tot[3])})</h3>
  <div class="bar" role="img" aria-label="Budget split by category">{bar}</div>
  <ul class="legend">{legend}</ul>
  <div class="tablewrap"><table class="money">
    <thead><tr><th>R$ thousand</th><th>Year 1</th><th>Year 2</th><th>Year 3</th><th>Total</th><th>%</th></tr></thead>
    <tbody>
{trs}
      <tr class="total"><td>Total</td>{"".join(f"<td>{mil(x)}</td>" for x in tot)}<td>100%</td></tr>
    </tbody>
  </table></div>
  <p>Year 1 is listening only: if the community says no, spending stops there. The first version of the model, with a conventional team, left the community-controlled share between 9% and 37%; so the liaison is now employed by the community's own association and the team is completed only after a “yes”.</p>
  <ul class="rules">
{lis}
  </ul>
  <p class="more">Workbook with formulas and assumptions: <a href="{REPO}finance/financial-model.xlsx">financial-model.xlsx</a> · explanation: <a href="{REPO}finance/financial-model.md">financial-model.md</a>.</p>
</div></section>'''


put(os.path.join(ROOT, "docs/index.html"), "<!-- GOV:START -->", "<!-- GOV:END -->", tapereba("pt"), '<section id="perguntas">')
put(os.path.join(ROOT, "docs/en/index.html"), "<!-- GOV:START -->", "<!-- GOV:END -->", tapereba("en"), '<section id="questions">')

# ------------------------------------------------------------------ coletivo branch
# Pages written here: the governance and pilot block of index.html (in place), carta.html and modelo.html.
# CROSS_LINK is the one switch for linking the front end to the knowledge-base site; it stays off until the
# group decides whether the two sites should point at each other.
CROSS_LINK = None  # e.g. "https://patball1.github.io/tapereba/"
e = lambda t: html.escape(t, quote=True)
PL = V["pilot"]
import inkind
IK = inkind.OUT
PILOT_PT = {
    "A. Community-controlled": "Controlado pela comunidade",
    "B. Co-creation programme": "Programa de co-criação",
    "C. Core team": "Equipe",
    "D. Organisation": "Organização",
    "Council of Communities: paid time": "Conselho das Comunidades: tempo remunerado",
    "Community assemblies": "Assembleias da comunidade",
    "Community decision fund": "Fundo de decisão da comunidade",
    "Interpretation and translation": "Interpretação e tradução",
    "Community liaison (employed through the community's association)": "Pessoa de ligação (contratada pela associação da comunidade)",
    "Field visits": "Visitas de campo",
    "Ethics, authorisation and legal": "Ética, autorizações e jurídico",
    "Listening circle": "Roda de escuta",
    "Coordinator": "Coordenação",
    "Technologist": "Tecnologia",
    "Insurance": "Seguro",
    "Website, hosting, software": "Site, hospedagem e programas",
    "International travel": "Viagem internacional",
    "Report-back and open accounts": "Devolutiva e contas abertas",
}
PILOT_GROUPS = [
    ("A. Community-controlled", ["Council of Communities: paid time", "Community assemblies", "Community decision fund", "Interpretation and translation", "Community liaison (employed through the community's association)"]),
    ("B. Co-creation programme", ["Field visits", "Ethics, authorisation and legal", "Listening circle"]),
    ("C. Core team", ["Coordinator", "Technologist"]),
    ("D. Organisation", ["Insurance", "Website, hosting, software", "International travel", "Report-back and open accounts"]),
]
assert set(PL["lines"]) == {l for _, ls in PILOT_GROUPS for l in ls}, "pilot lines changed in build_model.py"
P_TOTAL = PL["total"]
PILOT_RATIO = 11500 / 6000  # coordinator and community liaison monthly salaries in build_model.py INPUTS
P_OTHER = PL["host"] + PL["cont"]
p_rows = [(CAT_PT[i], CAT_EN[i], PL["cat"][c]) for i, c in enumerate(CATS)] + [("Taxa da anfitriã e contingência", "Host fee and contingency", P_OTHER)]
reais = lambda x: f"{x:,.0f}".replace(",", ".")
reais_en = lambda x: f"{x:,.0f}"

cards = "".join(f"""
          <article class="principle-card">
            <span class="principle-num">{i:02d}</span>
            <div>
              <h3 data-en="{e(en[0])}">{e(pt[0])}</h3>
              <p data-en="{e(en[1])}">{e(pt[1])}</p>
            </div>
          </article>""" for i, (pt, en) in enumerate(zip(GOV_PT, GOV_EN), 1))
bars = "".join(f"""
          <div class="budget-row">
            <span class="budget-label" data-en="{e(en)}">{e(pt)}</span>
            <span class="budget-track"><span class="budget-fill b{min(i, 2)}" style="width:{x/P_TOTAL*100:.1f}%"></span></span>
            <span class="budget-val" data-en="{pct(x/P_TOTAL)} · R$ {mil_en(x)} thousand">{pct(x/P_TOTAL)} · R$ {mil_pt(x)} mil</span>
          </div>""" for i, (pt, en, x) in enumerate(p_rows))
rules = "".join(f'\n            <li data-en="{e(en)}">{e(pt)}</li>' for pt, en in zip(RULES_PT, RULES_EN))
WAYS = [
    ("Comunidades", "Communities", "Convide o Osibar", "Invite Osibar",
     "Sua comunidade decide se, quando e como. A conversa acontece no tempo de vocês, na língua de vocês, e pode terminar em não.",
     "Your community decides whether, when and how. The conversation happens at your pace, in your language, and it can end in no.",
     "Fale com a gente", "Talk to us", "Convite de uma comunidade"),
    ("Financiadores e doadores", "Funders and donors", "Financie o ano de escuta", "Fund the listening year",
     f"R$ {mil_pt(P_TOTAL)} mil pagam um ano inteiro com uma comunidade. Registramos o seu compromisso agora e só recebemos recursos quando houver uma organização anfitriã para guardá-los.",
     f"R$ {mil_en(P_TOTAL)} thousand pays for a whole year with one community. We record your pledge now and take money only once a host organisation is in place to hold it.",
     "Registrar um compromisso de apoio", "Pledge your support", "Compromisso de apoio"),
    ("Organizações", "Organisations", "Seja nossa anfitriã", "Host us",
     "Procuramos uma organização com história na Amazônia para abrigar o primeiro ano: receber recursos, contratar pessoas e prestar contas junto com a gente. A escolha final é feita com a primeira comunidade.",
     "We are looking for an organisation with a history in the Amazon to house the first year: hold the funds, employ people and account for them alongside us. The final choice is made with the first community.",
     "Conversar sobre a acolhida", "Talk about hosting", "Organização anfitriã"),
    ("Pessoas com um ofício", "People with a skill", "Ofereça o que você sabe", "Offer what you know",
     "Direito, contabilidade, tradução, eletrônica, redes, comunicação. O trabalho começa à distância: ninguém entra em um território sem convite.",
     "Law, accounting, translation, electronics, networks, communications. The work starts remotely: no one enters a territory without an invitation.",
     "Oferecer um ofício", "Offer a skill", "Oferta de conhecimento"),
]
ways = "".join(f"""
          <article class="way-card">
            <span class="way-who" data-en="{e(wen)}">{e(w)}</span>
            <h3 data-en="{e(ten)}">{e(t)}</h3>
            <p data-en="{e(den)}">{e(d)}</p>
            <a class="btn btn-ochre js-contact" href="#contato" data-subject="{e(subj)}" data-en="{e(cen)}">{e(c)}</a>
          </article>""" for w, wen, t, ten, d, den, c, cen, subj in WAYS)
MONEY_PT = ["Recebido por uma organização anfitriã, nunca por pessoas", "No mínimo 40% controlado pelas comunidades", "Contas publicadas e apresentadas em cada comunidade", "O Conselho das Comunidades pode recusar qualquer fonte"]
MONEY_EN = ["Held by a host organisation, never by individuals", "At least 40% controlled by communities", "Accounts published and presented in each community", "The Council of Communities can refuse any source"]
money = "".join(f'\n            <li data-en="{e(en)}">{e(pt)}</li>' for pt, en in zip(MONEY_PT, MONEY_EN))
GOV_NODES = [
    ("Comunidades parceiras", "Partner communities",
     "Decidem do seu jeito, pelas suas próprias formas de decisão, e indicam quem as representa.",
     "They decide in their own way, through their own forms of decision, and appoint those who represent them.", ""),
    ("Conselho das Comunidades", "Council of Communities",
     "Tem veto sobre o que acontece no território, aprova o orçamento e decide quais financiadores são aceitos.",
     "Holds a veto over what happens in the territory, approves the budget and decides which funders are accepted.", " is-core"),
    ("Coordenação executiva", "Executive coordination",
     "No mínimo três pessoas, ao menos uma indígena ou de comunidade tradicional. Conduz o trabalho e presta contas.",
     "At least three people, at least one Indigenous or from a traditional community. Runs the work and answers for it.", ""),
]
GOV_CHECKS = [
    ("Roda de escuta", "Listening circle",
     "Duas pessoas independentes recebem reclamações em qualquer língua, inclusive por voz, e podem suspender uma atividade.",
     "Two independent people receive complaints in any language, including by voice, and can suspend an activity."),
    ("Conselho fiscal", "Fiscal council",
     "Examina as contas todo ano; a partir do segundo ano, há também auditoria externa.",
     "Examines the accounts every year; from the second year there is also an external audit."),
    ("Assembleia geral", "General assembly",
     "Aprova as contas e elege a coordenação. Não muda as regras centrais sem o Conselho das Comunidades.",
     "Approves the accounts and elects the coordination. It cannot change the core rules without the Council of Communities."),
]
gov_nodes = "".join(f"""
            <li class="gov-node{cls}">
              <h3 data-en="{e(ten)}">{e(t)}</h3>
              <p data-en="{e(den)}">{e(d)}</p>
            </li>""" for t, ten, d, den, cls in GOV_NODES)
gov_checks = "".join(f"""
            <li>
              <h3 data-en="{e(ten)}">{e(t)}</h3>
              <p data-en="{e(den)}">{e(d)}</p>
            </li>""" for t, ten, d, den in GOV_CHECKS)
gov_rules = "".join(f"""
          <li>
            <span class="ed-num">{i:02d}</span>
            <div>
              <h3 data-en="{e(en[0])}">{e(pt[0])}</h3>
              <p data-en="{e(en[1])}">{e(pt[1])}</p>
            </div>
          </li>""" for i, (pt, en) in enumerate(zip(GOV_PT, GOV_EN), 1))
segs = "".join(f'<span class="seg seg{i}" style="flex:{x/P_TOTAL:.4f}"></span>' for i, (pt, en, x) in enumerate(p_rows))
legend = "".join(f"""
            <li><i class="seg{i}"></i><span data-en="{e(en)}">{e(pt)}</span><b data-en="{pct(x/P_TOTAL)} · R$ {mil_en(x)}k">{pct(x/P_TOTAL)} · R$ {mil_pt(x)} mil</b></li>""" for i, (pt, en, x) in enumerate(p_rows))
side_ways = "".join(f"""
            <li>
              <span class="way-who" data-en="{e(wen)}">{e(w)}</span>
              <h3 data-en="{e(ten)}">{e(t)}</h3>
              <p data-en="{e(den)}">{e(d)}</p>
              <a class="text-link on-dark js-contact" href="#contato" data-subject="{e(subj)}" data-en="{e(cen)} →">{e(c)} →</a>
            </li>""" for k, (w, wen, t, ten, d, den, c, cen, subj) in enumerate(WAYS) if k != 1)
DW = WAYS[1]
block = f"""    <section class="section gov-section" id="governanca">
      <div class="container">
        <div class="lede lede-split">
          <div>
            <span class="eyebrow" data-en="Who decides">Quem decide</span>
            <h2 class="display" data-en-html="Those who live in the territory <em>decide</em>">Quem vive no território <em>decide</em></h2>
            <p data-en="Our founding charter puts communities in charge, from the veto to the budget.">
              Nossa carta de fundação coloca as comunidades no comando, do veto ao orçamento.</p>
          </div>
          <a class="btn btn-ghost-dark" href="carta.html" data-en="Read the full charter →">Ler a carta completa →</a>
        </div>

        <div class="gov-diagram">
          <ol class="gov-chain">{gov_nodes}
          </ol>
          <div class="gov-side">
            <span class="eyebrow" data-en="Who keeps watch">Quem vigia</span>
            <ul class="gov-checks">{gov_checks}
            </ul>
          </div>
        </div>

        <h3 class="sub-display" data-en="Six rules that hold it together">Seis regras que sustentam tudo</h3>
        <ol class="ed-list ed-list-3">{gov_rules}
        </ol>
      </div>
    </section>

    <section class="section pilot-section" id="piloto">
      <div class="container">
        <div class="pilot-head">
          <div>
            <span class="eyebrow" data-en="The first step · one listening year">O primeiro passo · um ano de escuta</span>
            <p class="pilot-figure" data-en="R$ {mil_en(P_TOTAL)}k">R$ {mil_pt(P_TOTAL)} mil</p>
          </div>
          <p class="pilot-copy" data-en="That is what a year of listening with one community costs: twelve months, no equipment bought, and more than half of the budget in the community's hands. At the end the community says yes or no, and both count as a result.">
            É o que custa um ano de escuta com uma comunidade: doze meses, sem compra de equipamento, e mais da metade
            do orçamento nas mãos da comunidade. No fim, ela diz sim ou não, e os dois contam como resultado.</p>
        </div>
        <div class="bigbar" role="img" aria-label="Divisão do orçamento do ano de escuta">{segs}</div>
        <ul class="bigbar-legend">{legend}
        </ul>
        <div class="pilot-foot">
          <ul class="pillar-bullets">{rules}
          </ul>
          <div>
            <p class="fine" data-en="After a yes, three years of co-creation cost between {mi_en(LEAN)} and {mi_en(tot[3])}, depending on how many communities take part.">
              Depois do sim, três anos de co-criação custam entre {mi_pt(LEAN)} e {mi_pt(tot[3])}, conforme o número de comunidades.</p>
            <p><a class="btn btn-forest" href="modelo.html" data-en="See the budget line by line →">Ver o orçamento linha por linha →</a></p>
          </div>
        </div>
      </div>
    </section>

    <section class="section support-section" id="apoie">
      <div class="container">
        <div class="lede">
          <span class="eyebrow on-dark" data-en="Take part">Faça parte</span>
          <h2 class="display" data-en-html="Four ways to <em>begin with us</em>">Quatro jeitos de <em>começar com a gente</em></h2>
          <p data-en="Osibar begins with an invitation and with people willing to back a year of listening. Choose your way in.">
            O Osibar começa com um convite e com gente disposta a sustentar um ano de escuta. Escolha o seu caminho.</p>
        </div>
        <div class="support-grid">
          <article class="support-main">
            <span class="way-who" data-en="{e(DW[1])}">{e(DW[0])}</span>
            <h3 data-en="{e(DW[3])}">{e(DW[2])}</h3>
            <p data-en="{e(DW[5])}">{e(DW[4])}</p>
            <a class="btn btn-forest btn-lg js-contact" href="#contato" data-subject="{e(DW[8])}" data-en="{e(DW[7])}">{e(DW[6])}</a>
            <div class="money-care">
              <strong data-en="How we look after money">Como cuidamos do dinheiro</strong>
              <ul>{money}
              </ul>
            </div>
          </article>
          <ul class="support-side">{side_ways}
          </ul>
        </div>
      </div>
    </section>
"""


def shell(index_html, title_pt, active):
    a, b = index_html.index("<main>") + len("<main>"), index_html.index("</main>")
    fix = lambda t: re.sub(r'href="#(?!topo)([^"]+)"', r'href="index.html#\1"', t)
    top, bot = fix(index_html[:a]), fix(index_html[b:])
    top = re.sub(r"<title>.*?</title>", f"<title>Osibar · {title_pt}</title>", top, count=1, flags=re.S)
    top = top.replace(f'<a href="{active}" data-en', f'<a href="{active}" class="is-active" data-en', 1)
    top = top.replace('class="logo-lockup" href="#topo"', 'class="logo-lockup" href="index.html"')
    return top, bot


def md_html(path):
    import markdown
    t = open(path, encoding="utf-8").read()
    t = re.sub(r"\]\(charter(\.pt)?\.md\)", "](carta.html)", t)
    t = t.replace("](../finance/financial-model.md)", "](modelo.html)")
    t = re.sub(r"\[([^\]]+)\]\(\.\./literature/[^)]+\)", (lambda m: f"[{m.group(1)}]({CROSS_LINK})") if CROSS_LINK else r"\1", t)
    h = markdown.markdown(t, extensions=["tables", "sane_lists"])
    return h.replace("<table>", '<div class="tablewrap"><table>').replace("</table>", "</table></div>")


def pilot_table():
    out = []
    for cat, lines in PILOT_GROUPS:
        out.append(f'<tr class="group"><td data-en="{e(CAT_EN[CATS.index(cat)])}">{e(PILOT_PT[cat])}</td><td data-en="{reais_en(PL["cat"][cat])}">{reais(PL["cat"][cat])}</td></tr>')
        for l in lines:
            out.append(f'<tr><td data-en="{e(l)}">{e(PILOT_PT[l])}</td><td data-en="{reais_en(PL["lines"][l])}">{reais(PL["lines"][l])}</td></tr>')
    out.append(f'<tr><td data-en="Host organisation fee">Taxa da organização anfitriã</td><td data-en="{reais_en(PL["host"])}">{reais(PL["host"])}</td></tr>')
    out.append(f'<tr><td data-en="Contingency">Contingência</td><td data-en="{reais_en(PL["cont"])}">{reais(PL["cont"])}</td></tr>')
    out.append(f'<tr class="total"><td>Total</td><td data-en="{reais_en(P_TOTAL)}">{reais(P_TOTAL)}</td></tr>')
    return "\n            ".join(out)


SCEN_DESC = [
    ("Dentro de uma organização anfitriã, equipe em tempo parcial, uma parceria.", "Inside a host organisation, part-time team, one partnership."),
    ("Uma parceria em co-criação no ano 2 e duas no ano 3; registro como associação no ano 2.", "One partnership in co-creation in year 2 and two in year 3; registration as an association in year 2."),
    ("Organização independente desde o início, equipe maior, quatro parcerias no ano 3.", "Independent from the start, larger team, four partnerships by year 3."),
]


def modelo_main():
    scen = "".join(f"""
          <article class="territory-card">
            <div class="territory-badge-row"><span class="territory-povo" data-en="{SCEN_EN[i]}">{SCEN_PT[i]}</span>
              <span class="territory-status" data-en="{pct(V[str(i+1)]['share'][3])} community">{pct(V[str(i+1)]['share'][3])} comunidade</span></div>
            <h3 data-en="{mi_en(V[str(i+1)]['total'][3])}">{mi_pt(V[str(i+1)]['total'][3])}</h3>
            <p data-en="{e(en)}">{e(pt)}</p>
          </article>""" for i, (pt, en) in enumerate(SCEN_DESC))
    trs = "\n            ".join(
        f'<tr><td data-en="{e(en)}">{e(pt)}</td>' + "".join(f'<td data-en="{mil_en(x)}">{mil_pt(x)}</td>' for x in r) + f"<td>{pct(sh)}</td></tr>"
        for pt, en, r, sh in zip(CAT_PT + [OTHER_PT], CAT_EN + [OTHER_EN], rows, shares))
    rl = "".join(f'\n          <li data-en="{e(en)}">{e(pt)}</li>' for pt, en in zip(RULES_PT, RULES_EN))
    return f"""
    <section class="section page-intro">
      <div class="container doc">
        <span class="pill-tag" data-en="Open budget">Orçamento aberto</span>
        <h1 class="section-title" data-en-html="The listening year, <span>line by line</span>">O ano de escuta, <span>linha por linha</span></h1>
        <p class="section-lead" data-en="We publish our numbers before we raise a single real. These are estimates in Brazilian reais at December 2026 prices; they are not yet funded, and each partner community will revise them with us.">
          Publicamos nossos números antes de captar um único real. São estimativas em reais, a preços de dezembro
          de 2026; ainda não estão financiadas, e cada comunidade parceira vai revisá-las com a gente.</p>

        <h2 data-en="One listening year with one community">Um ano de escuta com uma comunidade</h2>
        <p data-en="Twelve months inside an existing organisation, with no equipment bought. {pct(PL['share'])} is controlled by the community or paid directly to it; indirect costs are {pct(PL['indirect'])}; the coordinator's full-time salary is {PILOT_RATIO:.1f} times the community liaison's, inside the charter's limit of three.">
          Doze meses dentro de uma organização que já existe, sem compra de equipamento. {pct(PL['share'])} é controlado
          pela comunidade ou pago diretamente a ela; os custos indiretos são {pct(PL['indirect'])}; o salário integral da
          coordenação é {f"{PILOT_RATIO:.1f}".replace(".", ",")} vezes o da pessoa de ligação, dentro do limite de três da carta.</p>
        <div class="tablewrap"><table class="money">
          <thead><tr><th data-en="Pilot year">Ano do piloto</th><th>R$</th></tr></thead>
          <tbody>
            {pilot_table()}
          </tbody>
        </table></div>
        <p data-en-html="<strong>Is it covered? Not yet.</strong> The first-year applications we have identified add up to R$ {reais_en(PL['asks'])} if all of them succeed, and R$ {reais_en(PL['weighted'])} when weighted by their chance of success. The pilot needs R$ {reais_en(P_TOTAL)}. None of these applications has been made.">
          <strong>Está coberto? Ainda não.</strong> Os pedidos de primeiro ano que identificamos somam R$ {reais(PL['asks'])} se
          todos derem certo, e R$ {reais(PL['weighted'])} quando ponderados pela chance de sucesso. O piloto precisa de
          R$ {reais(P_TOTAL)}. Nenhum desses pedidos foi feito.</p>

        <h2 data-en="How the year can be paid for">Como o ano pode ser pago</h2>
        <p data-en="Money reaches the work through three doors, and at the start Osibar is none of them.">
          O dinheiro chega ao trabalho por três portas, e no começo nenhuma delas é o próprio Osibar.</p>
        <div class="network-territories-grid">
          <article class="territory-card">
            <div class="territory-badge-row"><span class="territory-povo" data-en="Door 1">Porta 1</span></div>
            <h3 data-en="The community's association">A associação da comunidade</h3>
            <p data-en="Applies in its own name to community funds and keeps all of it. We help write the application; we never apply in its place.">Pede em nome próprio a fundos comunitários e fica com tudo. Ajudamos a escrever o pedido; nunca pedimos no lugar dela.</p>
          </article>
          <article class="territory-card">
            <div class="territory-badge-row"><span class="territory-povo" data-en="Door 2">Porta 2</span></div>
            <h3 data-en="A host organisation">Uma organização anfitriã</h3>
            <p data-en="An established organisation receives pledges, donations and philanthropic grants for the year and accounts for them with us.">Uma organização já estabelecida recebe compromissos de apoio, doações e filantropia para o ano e presta contas com a gente.</p>
          </article>
          <article class="territory-card">
            <div class="territory-badge-row"><span class="territory-povo" data-en="Door 3">Porta 3</span></div>
            <h3 data-en="A university">Uma universidade</h3>
            <p data-en="Leads research and partnership grants with the community on the team. We publish the community's share of the whole grant.">Lidera editais de pesquisa e de parceria com a comunidade na equipe. Publicamos a parcela da comunidade no projeto inteiro.</p>
          </article>
        </div>
        <p data-en-html="<strong>Time counts too.</strong> If member institutions contribute coordination, technical advice, ethics review and software, worth about R$ {mil_en(IK['inkind'])} thousand, the cash to raise falls to about R$ {mil_en(IK['cash'])} thousand. No institution has committed to this yet. Everything paid to the community stays in cash.">
          <strong>Tempo também conta.</strong> Se as instituições do grupo cederem coordenação, orientação técnica,
          avaliação ética e programas, no valor de cerca de R$ {mil_pt(IK['inkind'])} mil, o dinheiro a captar cai para cerca de
          R$ {mil_pt(IK['cash'])} mil. Nenhuma instituição se comprometeu com isso ainda. Tudo o que é pago à comunidade continua
          em dinheiro.</p>

        <h2 data-en="If the work continues: three scenarios for three years">Se o trabalho continuar: três cenários para três anos</h2>
        <p data-en="Costs follow the number of community partnerships, not the number of devices. We recommend starting lean; the base scenario only makes sense once an anchor funder has signed.">
          Os custos seguem o número de parcerias com comunidades, não o número de aparelhos. Recomendamos começar
          pelo enxuto; o cenário base só faz sentido depois de assinado um financiamento âncora.</p>
        <div class="network-territories-grid">{scen}
        </div>
        <h3 data-en="Base scenario by category (R$ thousand)">Cenário base por categoria (R$ mil)</h3>
        <div class="tablewrap"><table class="money">
          <thead><tr><th></th><th data-en="Year 1">Ano 1</th><th data-en="Year 2">Ano 2</th><th data-en="Year 3">Ano 3</th><th>Total</th><th>%</th></tr></thead>
          <tbody>
            {trs}
            <tr class="total"><td>Total</td>{"".join(f'<td data-en="{mil_en(x)}">{mil_pt(x)}</td>' for x in tot)}<td>100%</td></tr>
          </tbody>
        </table></div>

        <h2 data-en="Rules the budget has to obey">Regras que o orçamento precisa obedecer</h2>
        <ul class="pillar-bullets rules-list">{rl}
        </ul>
        <p class="doc-actions">
          <a class="btn btn-ochre" href="index.html#apoie" data-en="Support the listening year">Apoie o ano de escuta</a>
          <a class="btn btn-forest" href="assets/docs/osibar-financial-model.xlsx" data-en="Download the workbook (.xlsx)">Baixar a planilha (.xlsx)</a>
          <a class="btn btn-ghost-dark" href="carta.html" data-en="Read the charter">Ler a carta</a>
          <a class="btn btn-ghost-dark" href="index.html#piloto" data-en="← Back">← Voltar</a>
        </p>
        <p class="principles-note" data-en="The workbook holds every assumption with its source or the word “assumption”. Its formulas show values once opened in a spreadsheet program.">
          A planilha traz cada hipótese com a fonte ou a palavra “assumption”, em inglês. As fórmulas mostram os
          valores depois de aberta em um programa de planilhas.</p>
      </div>
    </section>
"""


def carta_main():
    pt = md_html(os.path.join(ROOT, "charter", "charter.pt.md"))
    en = md_html(os.path.join(ROOT, "charter", "charter.md"))
    return f"""
    <section class="section page-intro">
      <div class="container doc">
        <p class="doc-actions">
          <a class="btn btn-ghost-dark" href="index.html#governanca" data-en="← Back">← Voltar</a>
          <a class="btn btn-ghost-dark" href="modelo.html" data-en="See the budget">Ver o orçamento</a>
        </p>
        <div class="only-pt" lang="pt-BR">
{pt}
        </div>
        <div class="only-en" lang="en">
{en}
        </div>
      </div>
    </section>
"""


if os.path.isdir(COLETIVO):
    import shutil
    ix = os.path.join(COLETIVO, "index.html")
    put(ix, "    <!-- OSIBAR-GOV:START -->", "    <!-- OSIBAR-GOV:END -->", block, "    <!-- ================= QUEM SOMOS NÓS")
    index_html = open(ix, encoding="utf-8").read()
    for name, title, main in (("carta.html", "Carta de fundação (rascunho)", carta_main()), ("modelo.html", "Orçamento do piloto e cenários", modelo_main())):
        top, bot = shell(index_html, title, name)
        open(os.path.join(COLETIVO, name), "w", encoding="utf-8").write(top + main + "  " + bot)
    # Pages whose <main> is written by hand in the front-end repo: only the shell (head, nav, footer) is renewed.
    for name, title in (("materiais.html", "Materiais de exemplo"), ("rede.html", "Rede de pesquisadores indígenas (proposta)"), ("ensaio.html", "Inovação, tecnologia e ancestralidade")):
        mp = os.path.join(COLETIVO, name)
        if os.path.exists(mp):
            m = open(mp, encoding="utf-8").read()
            body = m[m.index("<main>") + len("<main>"):m.index("</main>")]
            top, bot = shell(index_html, title, name)
            open(mp, "w", encoding="utf-8").write(top + body + bot)
    os.makedirs(os.path.join(COLETIVO, "assets", "docs"), exist_ok=True)
    shutil.copyfile(os.path.join(HERE, "financial-model.xlsx"), os.path.join(COLETIVO, "assets", "docs", "osibar-financial-model.xlsx"))
print("snippets written; pilot", round(P_TOTAL), "base total", round(tot[3]))
