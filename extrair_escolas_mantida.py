import os
import re
import time
import pandas as pd
from playwright.sync_api import sync_playwright
from bs4 import BeautifulSoup

# ==============================================================================
# CONFIGURAÇÕES DO NOVO PROJETO - EXTRAÇÃO DE UNIDADE, MUNICÍPIO E E-MAIL
# ==============================================================================
ARQUIVO_CODIGOS = "CÓDIGOS QUE IMPORTAM.txt"
ARQUIVO_SAIDA = "Escolas_Unidades_Emails.xlsx"


def carregar_codigos(caminho_arquivo):
    """Lê todos os códigos numéricos do arquivo CÓDIGOS QUE IMPORTAM.txt, mantendo a ordem e sem duplicar."""
    if not os.path.exists(caminho_arquivo):
        raise FileNotFoundError(
            f"Arquivo '{caminho_arquivo}' não encontrado na raiz do repositório."
        )

    with open(caminho_arquivo, "r", encoding="utf-8", errors="ignore") as f:
        conteudo = f.read()

    encontrados = re.findall(r"\b\d+\b", conteudo)
    codigos_unicos = []
    vistos = set()
    for c in encontrados:
        if c not in vistos:
            vistos.add(c)
            codigos_unicos.append(c)

    return codigos_unicos


def extrair_dados_pagina(html, codigo):
    """Extrai Unidade Escolar, Município e E-mail da Mantida da tela de Consulta Externa."""
    soup = BeautifulSoup(html, "html.parser")
    texto = soup.get_text(separator=" ", strip=True)
    texto = re.sub(r"\s+", " ", texto).strip()

    # 1. UNIDADE ESCOLAR (remove código numérico e ícones antes do nome)
    unidade_escolar = ""
    m_unid = re.search(
        r"UNIDADE\s+ESCOLAR\s*:\s*\d*\s*(.*?)(?=MUNIC[ÍI]PIO\s*:)",
        texto,
        flags=re.IGNORECASE,
    )
    if m_unid:
        bruto = m_unid.group(1).strip()
        bruto = re.sub(r"^[\W_]+", "", bruto).strip()
        unidade_escolar = bruto

    # 2. MUNICÍPIO (primeiro bloco do topo, remove código IBGE antes do nome)
    municipio = ""
    m_mun = re.search(
        r"MUNIC[ÍI]PIO\s*:\s*\d*\s*(.*?)(?=CONSULTAR|VOLTAR|INFORMA[ÇC][ÕO]ES\s+DA\s+INSTITUI[ÇC][ÃA]O|$)",
        texto,
        flags=re.IGNORECASE,
    )
    if m_mun:
        bruto_mun = m_mun.group(1).strip()
        bruto_mun = re.sub(r"^[\W_]+", "", bruto_mun).strip()
        municipio = bruto_mun

    # 3. E-MAIL DA MANTIDA (somente dentro da seção MANTIDA (INSTITUIÇÃO DE ENSINO))
    email_mantida = ""
    m_sec_mantida = re.search(
        r"MANTIDA\s*\(INSTITUI[ÇC][ÃA]O\s+DE\s+ENSINO\)(.*)",
        texto,
        flags=re.IGNORECASE,
    )
    if m_sec_mantida:
        bloco_mantida = m_sec_mantida.group(1)
        m_campo_email = re.search(
            r"E-MAIL\s*:\s*(.*?)(?=DIRETOR|FONE|FAX|$)",
            bloco_mantida,
            flags=re.IGNORECASE,
        )
        if m_campo_email:
            emails = re.findall(
                r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}",
                m_campo_email.group(1),
            )
            if emails:
                email_mantida = ", ".join(dict.fromkeys(emails))

    return {
        "Código": codigo,
        "Unidade Escolar": unidade_escolar,
        "Município": municipio,
        "E-mail da Mantida": email_mantida,
    }


def salvar_excel_formatado(registros, caminho_saida):
    """Grava os dados em Excel (.xlsx) com largura de colunas ajustada."""
    colunas = ["Código", "Unidade Escolar", "Município", "E-mail da Mantida"]
    df = pd.DataFrame(registros, columns=colunas)

    with pd.ExcelWriter(caminho_saida, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Escolas")
        ws = writer.sheets["Escolas"]

        for col_idx, col_nome in enumerate(colunas, start=1):
            max_len = max(
                [len(str(col_nome))]
                + [len(str(val)) for val in df[col_nome].fillna("")]
            )
            letra_col = ws.cell(row=1, column=col_idx).column_letter
            ws.column_dimensions[letra_col].width = min(max_len + 4, 70)


def main():
    codigos = carregar_codigos(ARQUIVO_CODIGOS)
    print(f"Total de códigos carregados de '{ARQUIVO_CODIGOS}': {len(codigos)}\n")

    resultados = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()

        for i, cod in enumerate(codigos, start=1):
            url = f"http://sigeduca.seduc.mt.gov.br/cee/wmceeinfinstensino.aspx?{cod}"
            print(f"[{i}/{len(codigos)}] Consultando código {cod}...")

            try:
                page.goto(url, timeout=35000)
                page.wait_for_load_state("domcontentloaded")
                time.sleep(2)

                dados = extrair_dados_pagina(page.content(), cod)
                resultados.append(dados)

                print(
                    f"   ✓ Unidade: {dados['Unidade Escolar'] or '(vazio)'} | "
                    f"Município: {dados['Município'] or '(vazio)'} | "
                    f"E-mail: {dados['E-mail da Mantida'] or '(vazio)'}"
                )
            except Exception as e:
                print(f"   ✗ Erro no código {cod}: {e}")
                resultados.append(
                    {
                        "Código": cod,
                        "Unidade Escolar": "ERRO NA CONSULTA",
                        "Município": "",
                        "E-mail da Mantida": "",
                    }
                )

        browser.close()

    salvar_excel_formatado(resultados, ARQUIVO_SAIDA)
    print(f"\nPlanilha Excel gerada com sucesso: {ARQUIVO_SAIDA} ({len(resultados)} linhas)")


if __name__ == "__main__":
    main()
