"""
Script para coleta de instituições EAD do e-MEC
Exporta os dados para planilha Excel (.xlsx)

Dependências:
    pip install requests beautifulsoup4 openpyxl lxml

Uso:
    python coletar_ead_emec.py

O arquivo 'instituicoes_ead_emec.xlsx' será gerado na mesma pasta.
"""

import requests
import time
import re
import json
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE_URL = "https://emec.mec.gov.br"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "application/json, text/javascript, */*; q=0.01",
    "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
    "X-Requested-With": "XMLHttpRequest",
    "Referer": "https://emec.mec.gov.br/emec/nova",
}

SESSION = requests.Session()
SESSION.headers.update(HEADERS)


def buscar_pagina_ies(pagina=1, qtd=50):
    """Busca lista de IES EAD com paginação."""
    params = {
        "siglaIes": "",
        "nomeIes": "",
        "codigoMunicipioIbge": "",
        "siglaUfIes": "",
        "codigoSituacaoIes": "1",           # Ativas
        "codigoOrganizacaoAcademica": "",
        "codigoModalidadeEnsino": "2",       # 2 = EAD
        "qtd": str(qtd),
        "pagina": str(pagina),
    }
    url = f"{BASE_URL}/emec/consulta-ies/listar-ies-ajax"
    try:
        resp = SESSION.get(url, params=params, timeout=30)
        resp.raise_for_status()
        return resp.json()
    except Exception as e:
        print(f"  [ERRO] Página {pagina}: {e}")
        return None


def buscar_detalhes_ies(codigo_ies):
    """Busca página de detalhes de uma IES para extrair CNPJ, tel, email, proprietário."""
    url = f"{BASE_URL}/emec/consulta-ies/index/d96957f455f6405d14c6542552b0f6eb/{codigo_ies}"
    dados = {"cnpj": "", "telefone": "", "email": "", "proprietario": ""}
    try:
        resp = SESSION.get(url, timeout=30)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "lxml")

        # Extrai todos os pares label → valor da página de detalhes
        for linha in soup.select("tr"):
            colunas = linha.find_all("td")
            if len(colunas) >= 2:
                label = colunas[0].get_text(strip=True).lower()
                valor = colunas[1].get_text(strip=True)

                if "cnpj" in label:
                    dados["cnpj"] = formatar_cnpj(re.sub(r"\D", "", valor))
                elif "telefone" in label or "fone" in label:
                    if not dados["telefone"]:
                        dados["telefone"] = valor
                elif "e-mail" in label or "email" in label:
                    if not dados["email"]:
                        dados["email"] = valor
                elif any(x in label for x in ["mantenedor", "proprietário", "responsável", "dirigente"]):
                    if not dados["proprietario"]:
                        dados["proprietario"] = valor

        # Fallback via texto da página
        if not dados["cnpj"]:
            match = re.search(r"\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}", resp.text)
            if match:
                dados["cnpj"] = match.group()

        if not dados["email"]:
            match = re.search(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}", resp.text)
            if match:
                dados["email"] = match.group()

    except Exception as e:
        print(f"    [AVISO] Detalhes IES {codigo_ies}: {e}")

    return dados


def formatar_cnpj(cnpj_numeros):
    """Formata string numérica de CNPJ."""
    if len(cnpj_numeros) == 14:
        return f"{cnpj_numeros[:2]}.{cnpj_numeros[2:5]}.{cnpj_numeros[5:8]}/{cnpj_numeros[8:12]}-{cnpj_numeros[12:]}"
    return cnpj_numeros


def coletar_todas_ies(qtd_por_pagina=50, delay=1.0, max_paginas=None):
    """Coleta todas as IES EAD ativas paginando a API."""
    print("Iniciando coleta de instituições EAD no e-MEC...")
    todas = []
    pagina = 1

    while True:
        print(f"  Buscando página {pagina}...", end=" ")
        dados = buscar_pagina_ies(pagina=pagina, qtd=qtd_por_pagina)

        if not dados:
            print("sem resposta, encerrando.")
            break

        # A API pode retornar lista direto ou dentro de chave
        lista = dados if isinstance(dados, list) else dados.get("list", dados.get("data", []))

        if not lista:
            print("vazia, fim da paginação.")
            break

        print(f"{len(lista)} instituições encontradas.")
        todas.extend(lista)

        if len(lista) < qtd_por_pagina:
            break

        if max_paginas and pagina >= max_paginas:
            print(f"  Limite de {max_paginas} páginas atingido.")
            break

        pagina += 1
        time.sleep(delay)

    print(f"\nTotal de IES EAD encontradas: {len(todas)}")
    return todas


def enriquecer_dados(lista_ies, delay=1.5):
    """Para cada IES, busca detalhes individuais (CNPJ, tel, email, proprietário)."""
    print("\nBuscando detalhes de cada instituição...")
    resultado = []

    for i, ies in enumerate(lista_ies, 1):
        # Campos base que a listagem já traz (nomes podem variar)
        codigo = (
            ies.get("co_ies") or ies.get("codigo") or ies.get("id") or
            ies.get("codigoIes") or ""
        )
        nome = (
            ies.get("no_ies") or ies.get("nome") or ies.get("nomeIes") or
            ies.get("name") or "N/D"
        )

        print(f"  [{i}/{len(lista_ies)}] {nome[:60]}...")

        detalhes = {}
        if codigo:
            detalhes = buscar_detalhes_ies(str(codigo))
            time.sleep(delay)

        resultado.append({
            "Nome da Instituição": nome,
            "CNPJ": detalhes.get("cnpj", ""),
            "Telefone": detalhes.get("telefone", ""),
            "E-mail": detalhes.get("email", ""),
            "Nome do Proprietário": detalhes.get("proprietario", ""),
            "Código e-MEC": str(codigo),
        })

    return resultado


def exportar_xlsx(dados, caminho="instituicoes_ead_emec.xlsx"):
    """Exporta os dados coletados para planilha Excel formatada."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Instituições EAD"

    # Estilos
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", start_color="1F4E79")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    cell_font = Font(name="Arial", size=10)
    alt_fill = PatternFill("solid", start_color="D6E4F0")
    border = Border(
        left=Side(style="thin", color="BFBFBF"),
        right=Side(style="thin", color="BFBFBF"),
        top=Side(style="thin", color="BFBFBF"),
        bottom=Side(style="thin", color="BFBFBF"),
    )

    colunas = ["Nome da Instituição", "CNPJ", "Telefone", "E-mail", "Nome do Proprietário", "Código e-MEC"]
    larguras = [55, 22, 20, 40, 45, 14]

    # Cabeçalho
    for col_idx, (col_nome, largura) in enumerate(zip(colunas, larguras), 1):
        cell = ws.cell(row=1, column=col_idx, value=col_nome)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = border
        ws.column_dimensions[get_column_letter(col_idx)].width = largura

    ws.row_dimensions[1].height = 30

    # Dados
    for row_idx, registro in enumerate(dados, 2):
        fill = alt_fill if row_idx % 2 == 0 else PatternFill("solid", start_color="FFFFFF")
        for col_idx, col_nome in enumerate(colunas, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=registro.get(col_nome, ""))
            cell.font = cell_font
            cell.fill = fill
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=False)

    # Freeze + filtro
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(colunas))}{len(dados) + 1}"

    # Aba de instruções
    ws_info = wb.create_sheet("Instruções")
    ws_info["A1"] = "Fonte de dados: Sistema e-MEC (https://emec.mec.gov.br)"
    ws_info["A2"] = "Modalidade filtrada: EAD (Educação a Distância)"
    ws_info["A3"] = "Situação: Ativas"
    ws_info["A4"] = "AVISO: Campos como Telefone, E-mail e Proprietário dependem do preenchimento pela IES no e-MEC."
    ws_info["A5"] = "Campos em branco indicam que a instituição não preencheu essa informação no sistema."
    for cell in ["A1", "A2", "A3", "A4", "A5"]:
        ws_info[cell].font = Font(name="Arial", size=11)
    ws_info["A4"].font = Font(name="Arial", size=11, bold=True, color="C00000")
    ws_info.column_dimensions["A"].width = 90

    wb.save(caminho)
    print(f"\nPlanilha salva em: {caminho}")
    return caminho


def main():
    # Coleta paginada (remova max_paginas para buscar tudo — pode demorar bastante)
    lista_bruta = coletar_todas_ies(qtd_por_pagina=50, delay=1.0, max_paginas=None)

    if not lista_bruta:
        print("\n[AVISO] Nenhuma IES retornada. Possíveis causas:")
        print("  - Site e-MEC fora do ar ou bloqueando requisições")
        print("  - Estrutura da API foi alterada pelo MEC")
        print("  - Verifique sua conexão e tente novamente mais tarde")
        return

    # Enriquece com detalhes individuais
    dados_completos = enriquecer_dados(lista_bruta, delay=1.5)

    # Exporta
    exportar_xlsx(dados_completos, "instituicoes_ead_emec.xlsx")

    total = len(dados_completos)
    com_cnpj = sum(1 for d in dados_completos if d["CNPJ"])
    com_tel = sum(1 for d in dados_completos if d["Telefone"])
    com_email = sum(1 for d in dados_completos if d["E-mail"])

    print(f"\n=== Resumo ===")
    print(f"Total de instituições: {total}")
    print(f"Com CNPJ:    {com_cnpj} ({com_cnpj/total*100:.1f}%)")
    print(f"Com Telefone:{com_tel} ({com_tel/total*100:.1f}%)")
    print(f"Com E-mail:  {com_email} ({com_email/total*100:.1f}%)")


if __name__ == "__main__":
    main()