"""
Gera a base fictícia da "Distribuidora Modelo".

A mesma base alimenta:
  1. o relatório de Power BI (dados/*.csv e dados/base-distribuidora-modelo.xlsx)
  2. a demonstração interativa do site da Infolytics (dados/demo-vendas.js)

Assim os números do site e do Power BI batem.

Uso:  python gerar_dados.py
      O Excel só sai se o pacote openpyxl estiver instalado (pip install openpyxl).

Tudo aqui é inventado: clientes, vendedores, produtos e valores.
"""
import csv
import json
import math
import os
import random
from datetime import date, timedelta

random.seed(20261130)
ROOT = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(ROOT, "dados")
JS_OUT = os.path.join(ROOT, "dados", "demo-vendas.js")  # mesma base agregada usada na demonstração do site
XLSX_OUT = os.path.join(ROOT, "dados", "base-distribuidora-modelo.xlsx")

# ---------------------------------------------------------------- calendário
INICIO = date(2024, 12, 1)
N_MESES = 24  # dez/2024 a nov/2026
MESES_ABREV = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]


def mes_ini(k):
    y, m = INICIO.year + (INICIO.month - 1 + k) // 12, (INICIO.month - 1 + k) % 12 + 1
    return date(y, m, 1)


def dias_do_mes(d):
    nxt = date(d.year + (d.month // 12), d.month % 12 + 1, 1)
    return (nxt - d).days


SAZ = {1: 0.92, 2: 0.88, 3: 1.00, 4: 0.97, 5: 1.02, 6: 1.00, 7: 1.03, 8: 1.01, 9: 0.99, 10: 1.04, 11: 1.08, 12: 1.21}

# ---------------------------------------------------------------- dimensões
REGIOES = ["Sudeste", "Sul", "Nordeste", "Centro-Oeste", "Norte"]
CIDADES = {
    "Sudeste": [("São Paulo", "SP"), ("Campinas", "SP"), ("Rio de Janeiro", "RJ"), ("Belo Horizonte", "MG"), ("Vitória", "ES")],
    "Sul": [("Curitiba", "PR"), ("Porto Alegre", "RS"), ("Florianópolis", "SC"), ("Londrina", "PR")],
    "Nordeste": [("Salvador", "BA"), ("Recife", "PE"), ("Fortaleza", "CE"), ("São Luís", "MA")],
    "Centro-Oeste": [("Goiânia", "GO"), ("Brasília", "DF"), ("Campo Grande", "MS"), ("Cuiabá", "MT")],
    "Norte": [("Manaus", "AM"), ("Belém", "PA"), ("Palmas", "TO")],
}
PESO_REGIAO = {"Sudeste": 0.37, "Sul": 0.21, "Nordeste": 0.2, "Centro-Oeste": 0.14, "Norte": 0.08}

CATEGORIAS = ["Bebidas", "Mercearia", "Limpeza", "Higiene", "Frios"]
MARGEM_CAT = {"Bebidas": 0.27, "Mercearia": 0.17, "Limpeza": 0.33, "Higiene": 0.30, "Frios": 0.22}
# (nome, categoria, preço de tabela)
PRODUTOS = [
    ("Refrigerante 2 L", "Bebidas", 8.90), ("Água mineral 1,5 L", "Bebidas", 3.20), ("Suco integral 1 L", "Bebidas", 11.50), ("Energético 473 ml", "Bebidas", 9.90),
    ("Arroz tipo 1 5 kg", "Mercearia", 27.90), ("Feijão carioca 1 kg", "Mercearia", 8.40), ("Café torrado 500 g", "Mercearia", 19.90), ("Azeite extravirgem 500 ml", "Mercearia", 39.90),
    ("Detergente 500 ml", "Limpeza", 2.60), ("Sabão em pó 1,6 kg", "Limpeza", 21.90), ("Desinfetante 2 L", "Limpeza", 9.80), ("Amaciante 2 L", "Limpeza", 16.50),
    ("Sabonete 85 g", "Higiene", 2.90), ("Shampoo 350 ml", "Higiene", 17.90), ("Creme dental 90 g", "Higiene", 5.40), ("Papel higiênico 12 un", "Higiene", 21.50),
    ("Queijo muçarela kg", "Frios", 42.90), ("Presunto cozido kg", "Frios", 34.90), ("Iogurte natural 1 kg", "Frios", 12.90), ("Manteiga 200 g", "Frios", 14.90),
]
# peso de cada produto dentro da categoria e ajuste fino de margem
PESO_PROD = [1.4, 0.9, 0.8, 0.7, 1.5, 1.0, 1.1, 0.6, 0.9, 1.3, 0.8, 0.9, 0.8, 1.0, 1.0, 1.4, 1.5, 1.0, 0.8, 0.8]
AJ_MARGEM = [0.02, 0.04, -0.01, 0.05, -0.03, 0.0, 0.02, 0.04, 0.05, -0.02, 0.01, 0.0, 0.03, 0.02, 0.0, -0.03, -0.02, 0.0, 0.03, 0.01]

SEGMENTOS = [("Mercado", 0.5), ("Padaria", 0.22), ("Restaurante", 0.18), ("Conveniência", 0.10)]
MIX_SEG = {  # peso por categoria
    "Mercado": [1.0, 1.0, 1.0, 1.0, 0.9],
    "Padaria": [1.1, 0.6, 0.4, 0.3, 1.6],
    "Restaurante": [0.9, 1.6, 0.6, 0.2, 1.3],
    "Conveniência": [1.8, 0.5, 0.5, 0.8, 0.6],
}
VENDEDORES = [("Ana", "Sudeste"), ("Bruno", "Sudeste"), ("Carla", "Sudeste"), ("Diego", "Sudeste"), ("Elisa", "Sul"), ("Fábio", "Sul"),
              ("Gabriela", "Nordeste"), ("Hugo", "Nordeste"), ("Íris", "Centro-Oeste"), ("João", "Centro-Oeste"), ("Karen", "Norte"), ("Leandro", "Sul")]


def escolher(pesos):
    t = sum(pesos)
    r = random.random() * t
    for i, p in enumerate(pesos):
        r -= p
        if r <= 0:
            return i
    return len(pesos) - 1


# clientes
clientes = []
cont_seg = {s: 0 for s, _ in SEGMENTOS}
for cid in range(1, 181):
    reg = REGIOES[escolher([PESO_REGIAO[r] for r in REGIOES])]
    cidade, uf = random.choice(CIDADES[reg])
    seg = SEGMENTOS[escolher([p for _, p in SEGMENTOS])][0]
    cont_seg[seg] += 1
    vend = random.choice([i for i, v in enumerate(VENDEDORES) if v[1] == reg])
    porte = random.lognormvariate(0, 0.55)  # tamanho do cliente
    inicio = 0 if random.random() < 0.86 else random.randint(3, 20)  # alguns clientes entram depois
    clientes.append({
        "id": cid, "nome": f"{seg} {cont_seg[seg]:03d}", "segmento": seg, "cidade": cidade, "uf": uf, "regiao": reg,
        "vendedor": vend, "porte": porte, "inicio": inicio, "churn": random.random() < 0.05,
    })

# ---------------------------------------------------------------- vendas
linhas = []
pedido_id = 100000
for k in range(N_MESES):
    d0 = mes_ini(k)
    saz = SAZ[d0.month]
    cresc = 1 + 0.05 * (k / 12)
    for c in clientes:
        if k < c["inicio"] or (c["churn"] and k > 17):
            continue
        freq = 2.4 * c["porte"] * cresc * saz
        n_ped = max(0, int(random.gauss(freq, 0.9) + 0.5))
        for _ in range(n_ped):
            pedido_id += 1
            dia = d0 + timedelta(days=random.randrange(dias_do_mes(d0)))
            if dia.weekday() == 6:  # domingo vira sábado, mas o dia 1º vira segunda (não pode sair do mês)
                dia += timedelta(days=1) if dia.day == 1 else timedelta(days=-1)
            mix = MIX_SEG[c["segmento"]]
            prods = set()
            n_itens = random.randint(3, 7)
            while len(prods) < n_itens:
                cat = escolher(mix)
                cands = [i for i, p in enumerate(PRODUTOS) if p[1] == CATEGORIAS[cat]]
                prods.add(cands[escolher([PESO_PROD[i] for i in cands])])
            for pi in sorted(prods):
                nome, cat, preco = PRODUTOS[pi]
                # sazonalidade por categoria: bebida no verão, frios no inverno
                sz = 1.0
                if cat == "Bebidas" and d0.month in (12, 1, 2):
                    sz = 1.18
                if cat == "Frios" and d0.month in (6, 7):
                    sz = 1.12
                alvo = random.lognormvariate(math.log(780 * c["porte"] ** 0.35 * sz), 0.45)
                qtd = max(6, int(round(alvo / preco / 6)) * 6)
                desc = random.choice([0, 0, 0, 0.02, 0.03, 0.05, 0.08])
                receita = round(qtd * preco * (1 - desc), 2)
                margem = MARGEM_CAT[cat] + AJ_MARGEM[pi] + random.uniform(-0.015, 0.015)
                custo = round(qtd * preco * (1 - margem), 2)
                linhas.append({
                    "pedido": pedido_id, "data": dia, "k": k, "cliente": c["id"], "vendedor": c["vendedor"] + 1,
                    "produto": pi + 1, "qtd": qtd, "preco": preco, "desconto": desc, "receita": receita, "custo": custo,
                    "regiao": REGIOES.index(c["regiao"]), "cat": CATEGORIAS.index(cat),
                })

print(f"{len(linhas):,} linhas de venda, {pedido_id - 100000:,} pedidos")

# ---------------------------------------------------------------- metas (mês x região x categoria)
real = {}
for ln in linhas:
    key = (ln["k"], ln["regiao"], ln["cat"])
    real[key] = real.get(key, 0) + ln["receita"]
metas = {}
for k in range(N_MESES):
    for r in range(5):
        for c in range(5):
            if k >= 12:
                base = real.get((k - 12, r, c), 0) * random.uniform(1.07, 1.12)
            else:
                base = real.get((k, r, c), 0) * random.uniform(0.96, 1.07)
            metas[(k, r, c)] = round(base / 1000) * 1000

# ---------------------------------------------------------------- CSV para Power BI / Qlik
os.makedirs(OUT_DIR, exist_ok=True)


def salvar(nome, cab, rows):
    with open(os.path.join(OUT_DIR, nome), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(cab)
        w.writerows(rows)


salvar("fVendas.csv", ["IdPedido", "Data", "IdCliente", "IdVendedor", "IdProduto", "Quantidade", "PrecoTabela", "Desconto", "Receita", "Custo"],
       [[l["pedido"], l["data"].isoformat(), l["cliente"], l["vendedor"], l["produto"], l["qtd"], f'{l["preco"]:.2f}', f'{l["desconto"]:.2f}', f'{l["receita"]:.2f}', f'{l["custo"]:.2f}'] for l in linhas])
salvar("dProduto.csv", ["IdProduto", "Produto", "Categoria", "PrecoTabela"], [[i + 1, p[0], p[1], f"{p[2]:.2f}"] for i, p in enumerate(PRODUTOS)])
salvar("dCliente.csv", ["IdCliente", "Cliente", "Segmento", "Cidade", "UF", "Regiao"], [[c["id"], c["nome"], c["segmento"], c["cidade"], c["uf"], c["regiao"]] for c in clientes])
salvar("dVendedor.csv", ["IdVendedor", "Vendedor", "RegiaoVendedor"], [[i + 1, v[0], v[1]] for i, v in enumerate(VENDEDORES)])
salvar("fMetas.csv", ["Mes", "Regiao", "Categoria", "Meta"],
       [[mes_ini(k).isoformat(), REGIOES[r], CATEGORIAS[c], metas[(k, r, c)]] for k in range(N_MESES) for r in range(5) for c in range(5)])

# ---------------------------------------------------------------- Excel (mesmas tabelas, tipos certos)
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.worksheet.table import Table, TableStyleInfo

    wb = Workbook()
    wb.remove(wb.active)

    def aba(nome, cab, rows, fmts=None):
        ws = wb.create_sheet(nome)
        ws.append(cab)
        for r in rows:
            ws.append(r)
        for i, _ in enumerate(cab):
            ws.cell(1, i + 1).font = Font(bold=True, color="FFFFFF")
            ws.cell(1, i + 1).fill = PatternFill("solid", fgColor="004358")
            ws.column_dimensions[chr(65 + i)].width = 18
        if fmts:
            for col, fmt in fmts.items():
                for cell in ws[col][1:]:
                    cell.number_format = fmt
        ref = f"A1:{chr(64 + len(cab))}{len(rows) + 1}"
        t = Table(displayName=nome, ref=ref)
        t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(t)

    aba("fVendas", ["IdPedido", "Data", "IdCliente", "IdVendedor", "IdProduto", "Quantidade", "PrecoTabela", "Desconto", "Receita", "Custo"],
        [[l["pedido"], l["data"], l["cliente"], l["vendedor"], l["produto"], l["qtd"], l["preco"], l["desconto"], l["receita"], l["custo"]] for l in linhas],
        {"B": "dd/mm/yyyy", "G": "#,##0.00", "H": "0%", "I": "#,##0.00", "J": "#,##0.00"})
    aba("dProduto", ["IdProduto", "Produto", "Categoria", "PrecoTabela"], [[i + 1, p[0], p[1], p[2]] for i, p in enumerate(PRODUTOS)], {"D": "#,##0.00"})
    aba("dCliente", ["IdCliente", "Cliente", "Segmento", "Cidade", "UF", "Regiao"], [[c["id"], c["nome"], c["segmento"], c["cidade"], c["uf"], c["regiao"]] for c in clientes])
    aba("dVendedor", ["IdVendedor", "Vendedor", "RegiaoVendedor"], [[i + 1, v[0], v[1]] for i, v in enumerate(VENDEDORES)])
    aba("fMetas", ["Mes", "Regiao", "Categoria", "Meta"],
        [[mes_ini(k), REGIOES[r], CATEGORIAS[c], metas[(k, r, c)]] for k in range(N_MESES) for r in range(5) for c in range(5)],
        {"A": "mm/yyyy", "D": "#,##0"})
    wb.save(XLSX_OUT)
    print("Excel:", os.path.relpath(XLSX_OUT, ROOT))
except ImportError:
    print("openpyxl não instalado: Excel não gerado (os CSV bastam).")

# ---------------------------------------------------------------- dados do site (agregado mês x região x produto)
fat = [0.0] * (N_MESES * 5 * 20)
cus = [0.0] * (N_MESES * 5 * 20)
qtd = [0] * (N_MESES * 5 * 20)
for l in linhas:
    i = (l["k"] * 5 + l["regiao"]) * 20 + (l["produto"] - 1)
    fat[i] += l["receita"]
    cus[i] += l["custo"]
    qtd[i] += l["qtd"]
meses = [f"{MESES_ABREV[mes_ini(k).month - 1]}/{str(mes_ini(k).year)[2:]}" for k in range(N_MESES)]
data = {
    "empresa": "Distribuidora Modelo",
    "aviso": "Dados fictícios gerados por docs/powerbi/gerar_dados.py",
    "meses": meses,
    "regioes": REGIOES,
    "categorias": CATEGORIAS,
    "produtos": [[p[0], CATEGORIAS.index(p[1])] for p in PRODUTOS],
    "fat": [round(v) for v in fat],
    "custo": [round(v) for v in cus],
    "qtd": qtd,
    "meta": [metas[(k, r, c)] for k in range(N_MESES) for r in range(5) for c in range(5)],
}
os.makedirs(os.path.dirname(JS_OUT), exist_ok=True)
with open(JS_OUT, "w", encoding="utf-8") as f:
    f.write("/* Base fictícia da demonstração (gerada por docs/powerbi/gerar_dados.py). Índice: ((mês*5)+região)*20+produto; meta: ((mês*5)+região)*5+categoria */\n")
    f.write("window.DEMO_VENDAS=" + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";\n")
print("Site:", os.path.relpath(JS_OUT, ROOT), f"{os.path.getsize(JS_OUT) / 1024:.0f} KB")

# resumo para conferência
for ano_ini in (0, 12):
    tot = sum(fat[(k * 5 + r) * 20 + p] for k in range(ano_ini, ano_ini + 12) for r in range(5) for p in range(20))
    c = sum(cus[(k * 5 + r) * 20 + p] for k in range(ano_ini, ano_ini + 12) for r in range(5) for p in range(20))
    m = sum(metas[(k, r, cc)] for k in range(ano_ini, ano_ini + 12) for r in range(5) for cc in range(5))
    print(f"{meses[ano_ini]} a {meses[ano_ini + 11]}: faturamento R$ {tot:,.0f} | margem {100 * (1 - c / tot):.1f}% | meta {100 * tot / m:.1f}%")
