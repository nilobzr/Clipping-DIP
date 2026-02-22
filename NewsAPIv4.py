import os
import sys
import logging
import tkinter as tk
from tkinter import messagebox, ttk
from datetime import datetime, timedelta
from openpyxl import Workbook, load_workbook
from newsapi.newsapi_client import NewsApiClient
from docx import Document
from docx.shared import RGBColor, Inches
from docx.oxml.shared import OxmlElement
from docx.oxml.ns import qn
from docx.opc import constants

# Configuração de logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# Inicializar o cliente NewsAPI
API_KEY = 'dbd3d457a7014177b858908797790aa8'
newsapi = NewsApiClient(api_key=API_KEY)

# Função para caminho relativo (compatível com PyInstaller)
def resource_path(relative_path):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.abspath("."), relative_path)

# Categorias e termos por idioma
categorias = {
    "Aço": {
        "en": "(\"green steel\" OR \"low-carbon steel\" OR \"sustainable steel\" OR \"decarbonized steel\")",
        "fr": "(\"acier vert\" OR \"acier bas carbone\" OR \"acier durable\" OR \"acier décarboné\")",
        "es": "(\"acero verde\" OR \"acero bajo en carbono\" OR \"acero sostenible\" OR \"acero descarbonizado\")",
        "pt": "(\"aço verde\" OR \"aço baixo em carbono\" OR \"aço sustentável\" OR \"aço descarbonizado\")"
    },
    "Carne": {
        "en": "(meat OR livestock OR cattle) AND (sustainable OR low-carbon OR emissions)",
        "fr": "(viande OR élevage) AND (durable OR \"bas carbone\" OR émissions)",
        "es": "(carne OR ganadería) AND (sostenible OR \"baja en carbono\" OR emisiones)",
        "pt": "(carne OR pecuária) AND (sustentável OR \"baixo em carbono\" OR emissões)"
    },
    "CBAM": {
        "en": "CBAM OR (Carbon AND Border AND Adjustment AND Mechanism)",
        "fr": "CBAM OR (Mécanisme AND d'ajustement AND carbone AND frontières)",
        "es": "CBAM OR (Mecanismo AND Ajuste AND Frontera AND Carbono)",
        "pt": "CBAM OR (Mecanismo AND ajuste AND fronteiras AND carbono)"
    },
    "Cimento": {
        "en": "(\"green cement\" OR \"low-carbon cement\" OR \"sustainable cement\" OR \"decarbonized cement\" OR \"green concrete\" OR \"low-carbon concrete\")",
        "fr": "(\"ciment vert\" OR \"ciment bas carbone\" OR \"ciment durable\" OR \"ciment décarboné\" OR \"béton vert\" OR \"béton bas carbone\")",
        "es": "(\"cemento verde\" OR \"cemento bajo en carbono\" OR \"cemento sostenible\" OR \"cemento descarbonizado\" OR \"hormigón verde\" OR \"hormigón bajo en carbono\")",
        "pt": "(\"cimento verde\" OR \"cimento baixo em carbono\" OR \"cimento sustentável\" OR \"cimento descarbonizado\" OR \"concreto verde\" OR \"concreto baixo em carbono\")"
    },
    "Contas Públicas": {
        "en": "(public AND budget AND policy) AND (green OR environmental OR climate)",
        "fr": "(public AND budget AND politique) AND (vert OR environnemental OR climatique)",
        "es": "(presupuesto OR cuentas AND política) AND (verde OR ambiental OR climático)",
        "pt": "(orçamento OR contas AND política) AND (verde OR ambiental OR climático)"
    },
    "Mercado de Carbono": {
        "en": "carbon AND (\"carbon market\" OR trading OR credits)",
        "fr": "carbone AND (\"marché du carbone\" OR \"échange de carbone\" OR crédits)",
        "es": "carbono AND (\"mercado de carbono\" OR \"comercio de carbono\" OR créditos)",
        "pt": "carbono AND (\"mercado de carbono\" OR \"comércio de carbono\" OR créditos)"
    },
    "Veículos Elétricos": {
        "en": "(\"electric vehicle\" OR EV OR (car AND electric)) AND (green OR sustainable OR environmental OR climate)",
        "fr": "(\"véhicule électrique\" OR (voiture AND électrique)) AND (vert OR durable OR environnemental OR climatique)",
        "es": "(\"vehículo eléctrico\" OR (coche AND eléctrico)) AND (verde OR sostenible OR ambiental OR climático)",
        "pt": "(\"veículo elétrico\" OR (carro AND elétrico)) AND (verde OR sustentável OR ambiental OR climático)"
    },
    "Indústria Naval": {
        "en": "(shipbuilding OR shipping OR maritime OR shipyard OR \"naval industry\" OR vessels OR ships) AND (green OR clean OR sustainable OR decarbonization OR \"low carbon\" OR \"zero emission\" OR electric OR hydrogen OR LNG OR \"alternative fuel\" OR investment OR expansion)",

        "fr": "(maritime OR naval OR \"construction navale\" OR \"chantier naval\" OR navires OR bateaux) AND (vert OR propre OR durable OR décarbonation OR \"bas carbone\" OR électrique OR hydrogène OR GNL OR \"carburant alternatif\" OR investissement OR expansion)",

        "es": "(marítimo OR naval OR \"industria naval\" OR astillero OR buques OR barcos) AND (verde OR limpio OR sostenible OR descarbonización OR \"bajo carbono\" OR eléctrico OR hidrógeno OR GNL OR \"combustible alternativo\" OR inversión OR expansión)",

        "pt": "(marítimo OR naval OR \"indústria naval\" OR estaleiro OR navios OR embarcações) AND (verde OR limpo OR sustentável OR descarbonização OR \"baixo carbono\" OR elétrico OR hidrogênio OR GNL OR \"combustível alternativo\" OR investimento OR expansão)"
    },
    "GIC-IE": {
        "en": "(Group AND Industry AND Competitiveness AND UFRJ) OR (GIC AND UFRJ)",
        "fr": "(Groupe AND Industrie AND Compétitivité AND UFRJ) OR (GIC AND UFRJ)",
        "es": "(Grupo AND Industria AND Competitividad AND UFRJ) OR (GIC AND UFRJ)",
        "pt": "(Grupo AND Indústria AND Competitividade AND UFRJ) OR (GIC AND UFRJ)"
    }
}


def obter_periodo_pesquisa():
    hoje = datetime.today().weekday()
    if hoje == 0:
        data_inicio = datetime.today() - timedelta(days=3)
        data_fim = datetime.today()
    elif hoje == 4:
        data_inicio = datetime.today() - timedelta(days=4)
        data_fim = datetime.today()
    else:
        messagebox.showwarning("Aviso", "A pesquisa só pode ser realizada às segundas e sextas-feiras.")
        return None, None
    return data_inicio.strftime('%Y-%m-%d'), data_fim.strftime('%Y-%m-%d')


def buscar_manchetes_newsapi(termo, idioma, data_inicio, data_fim):
    try:
        noticias = newsapi.get_everything(q=termo, sort_by='relevancy', language=idioma, page_size=2,
                                          from_param=data_inicio, to=data_fim)
        return noticias.get('articles', [])
    except Exception as e:
        logging.error(f"Erro ao buscar manchetes da NewsAPI: {e}")
        return []


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)

    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')

    c = OxmlElement('w:color')
    c.set(qn('w:val'), '0000FF')
    rPr.append(c)

    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)

    new_run.append(rPr)
    t = OxmlElement('w:t')
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)

    paragraph._p.append(hyperlink)
    return hyperlink


def formatar_data(data_str):
    try:
        data = datetime.strptime(data_str.split('T')[0], '%Y-%m-%d')
        return data.strftime('%d/%m/%Y')
    except:
        return data_str


def gerar_documento_word(dados):
    doc = Document()
    doc.add_picture(resource_path("logo_dip.png"), width=Inches(2.5))
    header = doc.add_heading("Clipping DIP-BR", level=1)
    run = header.runs[0]
    run.font.color.rgb = RGBColor(0, 51, 102)
    doc.add_paragraph(datetime.today().strftime('%d/%m/%Y'))

    for categoria, artigos in dados.items():
        doc.add_heading(categoria, level=2)
        for artigo in artigos:
            p = doc.add_paragraph()
            add_hyperlink(p, artigo['title'], artigo['url'])
            data_formatada = formatar_data(artigo['publishedAt'])
            p = doc.add_paragraph()
            p.add_run(f"Fonte: {artigo['source']['name']}, ").italic = True
            if artigo['author']:
                p.add_run(f"Autor(a): {artigo['author']}, ").italic = True
            p.add_run(f"Data: {data_formatada}").italic = True
            doc.add_paragraph("\n")

    doc.save("Clipping_DIP_BR.docx")
    logging.info("Documento Word gerado com sucesso.")


def executar_pesquisa():
    data_inicio, data_fim = obter_periodo_pesquisa()
    if not data_inicio:
        return

    resultados = {}
    for categoria in categorias.keys():
        if var_categorias[categoria].get():
            artigos = []
            for idioma, termo in categorias[categoria].items():
                artigos.extend(buscar_manchetes_newsapi(termo, idioma, data_inicio, data_fim))
            resultados[categoria] = artigos

    gerar_documento_word(resultados)
    messagebox.showinfo("Pesquisa Concluída", "O documento Clipping_DIP_BR.docx foi gerado com sucesso!")


def criar_interface():
    global var_categorias
    janela = tk.Tk()
    janela.title("Pesquisa de Notícias DIP-BR")
    janela.geometry("450x600")

    header = tk.Label(janela, text="Pesquisa de Notícias DIP-BR", font=("Arial", 18, "bold"), fg="white", bg="#00008B",
                      padx=20, pady=10)
    header.pack(fill="x")

    frame_check = tk.Frame(janela)
    frame_check.pack(pady=10)

    var_categorias = {}
    for categoria in categorias.keys():
        var_categorias[categoria] = tk.BooleanVar()
        chk = tk.Checkbutton(frame_check, text=categoria, variable=var_categorias[categoria], font=("Arial", 12))
        chk.pack(anchor="w")

    tk.Button(janela, text="Iniciar Pesquisa (Seg/Sex)", font=("Arial", 14), command=executar_pesquisa).pack(pady=20)

    frame_alt = tk.Frame(janela)
    frame_alt.pack(pady=10)

    tk.Label(frame_alt, text="Pesquisa Livre (últimos 30 dias):", font=("Arial", 12)).pack(anchor="w")
    entry_keywords = tk.Entry(frame_alt, width=40, font=("Arial", 12))
    entry_keywords.pack(pady=5)

    def pesquisa_alternativa():
        termo = entry_keywords.get().strip()
        if not termo:
            messagebox.showwarning("Aviso", "Por favor, insira palavras-chave.")
            return

        data_fim = datetime.today()
        data_inicio = data_fim - timedelta(days=30)

        artigos = []
        for idioma in ['en', 'fr', 'es', 'pt']:
            artigos.extend(
                buscar_manchetes_newsapi(
                    termo,
                    idioma,
                    data_inicio.strftime('%Y-%m-%d'),
                    data_fim.strftime('%Y-%m-%d')
                )
            )

        if not artigos:
            messagebox.showinfo("Sem Resultados", "Nenhuma notícia encontrada.")
            return

        gerar_documento_word({"Pesquisa Livre": artigos})
        messagebox.showinfo(
            "Pesquisa Concluída",
            "O documento Clipping_DIP_BR.docx foi gerado com sucesso!"
        )

    tk.Button(frame_alt, text="Pesquisar por Palavras-chave", font=("Arial", 12), command=pesquisa_alternativa).pack(pady=10)

    janela.mainloop()


if __name__ == "__main__":
    criar_interface()
