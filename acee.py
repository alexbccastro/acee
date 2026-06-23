import tkinter as tk
import ttkbootstrap as tb
from PIL import Image, ImageTk
from tkinter import filedialog, messagebox
from openpyxl import Workbook
import webbrowser
from datetime import datetime
from ttkbootstrap.widgets import DateEntry
from docx import Document
from docx2pdf import convert
import os
import json
import sys
import traceback
import zipfile
import zlib
import tempfile
import shutil


AUTORES = ("Alexandre Augusto Bezerra da Cunha Castro; Sheila Rodrigues de Albuquerque; Bivar Pereira da Silva Neto; "
           "Iara Silva Lopes")

AUTORES_SIMPL = ("Alexandre Castro; Sheila Albuquerque; Bivar Silva Neto; Iara Lopes")

# Dicionário de valores dos indicadores
valores_indicadores = {
    "Largura da Calçada": {
        'Maior de 1,90m': 1,
        'Entre 1,20m e 1,90m': 0.5,
        'Menor de 1,20m': 0
    },
    "Comprimento de Calçada": {
        'Menor de 110m': 1,
        'Entre 110m e 190m': 0.5,
        'Maior que 190m': 0
    },
    "Inclinação Longitudinal": {
        'Menor que 5%': 1,
        'Entre 5% e 8,33%': 0.5,
        'Maior que 8,33%': 0
    },
    "Inclinação Transversal": {
        'Menor que 3%': 1,
        'Maior que 3%': 0
    },
    "Pavimentação": {
        'Adequada': 1,
        'Inadequada': 0
    },
    "Desnível do Piso": {
        'Menor que 5mm': 1,
        'Entre 5mm e 15mm': 0.5,
        'Maior de 15mm': 0
    },
    "Guia Rebaixada": {
        'Adequado': 1,
        'Inadequado': 0
    },
    "Grelha Pluvial": {
        'Não': 1,
        'Sim, fora do passeio': 0.5,
        'Sim, no passeio': 0
    },
    "Sinalização (Escolar)": {
        'Sim': 1,
        'Não': 0
    },
    "Sinalização (Deficiência Visual)": {
        'Adequada': 1,
        'Inadequada / Inexistente': 0
    },
    "Rampas (Deficiência Física)": {
        'Adequada': 1,
        'Inadequada/ Inexistente': 0
    },
    "Lixeiras": {
        'Sim': 1,
        'Não': 0
    },
    "Arborização": {
        'Maior que 100 árvores/km': 1,
        'Entre 100 e 50 árvores/km': 0.5,
        'Menor que 50 árvores/km': 0
    },
    "Altura Livre": {
        'Acima de 2,10m': 1,
        'Abaixo de 2,10m': 0
    },
    "Iluminação Noturna": {
        'Maior que 20 lux': 1,
        'Entre 20 e 10 lux': 0.5,
        'Menor que 10 lux': 0
    },
    "Pontos de Ônibus": {
        'Sim, com coberta e assento': 1,
        'Sim, com coberta ou assento': 0.5,
        'Não': 0
    },
    "Buracos": {
        '0 buracos/ 100m': 1,
        'Até 10 buracos/ 100m': 0.5,
        'Mais de 10 buracos/ 100m': 0
    },
    "Obstrução da Calçada": {
        'Sem obstrução': 1,
        'Com obstrução': 0
    },
    "Estacionamento na Calçada": {
        'Não': 1,
        'Sim': 0
    },
    "Velocidade da Via": {
        'Menor que 30km/h': 1,
        'Maior que 30km/h': 0
    },
    "Travessias": {
        'Adequadas': 1,
        'Inadequadas': 0
    },
    "Tempo de Travessia": {
        'Maior que 10 segundos': 1,
        'Menor que 10 segundos': 0
    },
    "Moderação de Tráfego": {
        'Sim': 1,
        'Não': 0
    },
    "Distância aos Pontos de Ônibus": {
        'Menor que 500m': 1,
        'Entre 500m e 1000m': 0.5,
        'Maior que 1000m': 0
    }
}

nomes_indicadores = [
    "Largura de Calçada",
    "Comprimento de Calçada",
    "Inclinação (Longitudinal)",
    "Inclinação (Transversal)",
    "Pavimentação",
    "Desnível do Piso",
    "Guia Rebaixada",
    "Grelha Pluvial",
    "Sinalização (Escolar)",
    "Sinalização (Deficiência Visual)",
    "Rampas (Deficiência Física)",
    "Lixeiras",
    "Arborização",
    "Altura Livre",
    "Iluminação Noturna",
    "Pontos de Ônibus",
    "Buracos",
    "Obstrução da Calçada",
    "Estacionamento na Calçada",
    "Velocidade da Via",
    "Travessias",
    "Tempo de Travessia",
    "Moderação de Tráfego",
    "Distância aos Pontos de Ônibus"
]

resultados = []

RECOMENDACOES = {
    "larg": "Aumentar largura da calçada para dimensão igual ou superior a 1,90m",
    "long": "Reduzir inclinação longitudinal da calçada para valor igual ou inferior a 5%",
    "transv": "Reduzir inclinação transversal para valor igual ou inferior a 3%",
    "piso": "Implantar pavimentação adequada",
    "desn": "Eliminar desníveis ou reduzi-los para ≤ 5mm",
    "guia": "Garantir faixa livre com inclinação ≤ 5%",
    "grelha": "Remover grelhas do passeio",
    "sin": "Implantar sinalização escolar",
    "def": "Implantar sinalização tátil",
    "pcd": "Implantar ou adequar rampas acessíveis",
    "limp": "Instalar lixeiras",
    "arb": "Aumentar arborização",
    "alt": "Aumentar altura livre ≥ 2,10m",
    "lux": "Aumentar iluminação ≥ 20 lux",
    "onibus": "Implantar pontos de ônibus adequado",
    "bur": "Eliminar buracos",
    "obs": "Remover obstruções",
    "vel": "Reduzir velocidade para ≤ 30 km/h",
    "trav": "Implantar travessias seguras",
    "tempo": "Aumentar tempo de travessia",
    "mod": "Implantar medidas moderadoras",
    "dist": "Garantir pontos de ônibus a menos de 500m de distância"
}


def abrir_guia():
    url = "https://github.com/seu_usuario/seu_repositorio"
    webbrowser.open(url)


def abrir_tutorial():
    janela = tk.Toplevel()
    janela.title("Tutorial")
    janela.geometry("600x520")
    janela.minsize(520, 450)
    janela.resizable(False, False)

    frame = tb.Frame(janela)
    frame.pack(fill="both", expand=True, padx=10, pady=10)

    # 🔹 Título
    titulo = tb.Label(
        frame,
        text="Tutorial de Uso do ACEE",
        font=("Segoe UI", 13, "bold")
    )
    titulo.pack(anchor="w", pady=(0, 10))

    # 🔹 Área de texto com scroll
    text_widget = tk.Text(
        frame,
        wrap="word",
        font=("Segoe UI", 10),
        relief="flat"
    )
    text_widget.pack(fill="both", expand=True, side="left")

    scroll = tb.Scrollbar(frame, command=text_widget.yview)
    scroll.pack(side="right", fill="y")
    text_widget.configure(yscrollcommand=scroll.set)

    # 🔹 Conteúdo
    conteudo = [
        ("Introdução\n", "titulo"),
        ("Este tutorial apresenta um guia rápido para utilização do ACEE.\n\n", "normal"),

        ("1. Identificação\n", "secao"),
        ("Preencha os dados de responsável técnico, instituição, cidade/estado, código da calçada e data.\n\n", "normal"),

        ("2. Indicadores\n", "secao"),
        ("Selecione as opções conforme os dados coletados em campo.\n\n", "normal"),

        ("3. Cálculo\n", "secao"),
        ("Clique em “Calcular Índice” para gerar o resultado.\n", "normal"),
        ("Nota: o cálculo só ocorre com todos os campos preenchidos.\n\n", "dica"),

        ("4. Visualização\n", "secao"),
        ("Use “Visualizar Relatório” para ver um resumo dos resultados.\n\n", "normal"),

        ("5. Exportação\n", "secao"),
        ("• “Salvar Relatório” → TXT, DOCX ou PDF\n", "normal"),
        ("• “Exportar Planilha” → Excel\n\n", "normal"),

        ("6. Limpeza\n", "secao"),
        ("Use “Limpar Dados” para iniciar um novo cálculo.\n\n", "normal"),

        ("7. JSON (Salvar/Carregar)\n", "secao"),
        ("• Exportar atual → salva uma calçada\n", "normal"),
        ("• Exportar todas → salva conjunto completo\n", "normal"),
        ("• Importar → carrega dados automaticamente\n\n", "normal"),

        ("Dica Final\n", "titulo"),
        ("Use o JSON para continuar análises posteriormente sem perder dados.\n", "dica"),
    ]

    for texto, estilo in conteudo:
        text_widget.insert("end", texto, estilo)

    # 🔹 Estilos
    text_widget.tag_config("titulo", font=("Segoe UI", 12, "bold"))
    text_widget.tag_config("secao", font=("Segoe UI", 10, "bold"))
    text_widget.tag_config("normal", font=("Segoe UI", 10))
    text_widget.tag_config("dica", font=("Segoe UI", 10, "italic"), foreground="#6c757d")

    text_widget.config(state="disabled")

    # 🔹 Atalho para fechar (ESC)
    janela.bind("<Escape>", lambda e: janela.destroy())


def alternar_modo_escuro():
    if darkmode_var.get():
        mainwindow.style.theme_use("darkly")

        logo_label.config(image=logo_dark)
        logo_label.image = logo_dark

        for btn in botoes:
            btn.config(bootstyle='dark')

    else:
        mainwindow.style.theme_use("flatly")

        logo_label.config(image=logo_light)
        logo_label.image = logo_light

        for btn in botoes:
            btn.config(bootstyle='light')

    mainwindow.update_idletasks()


def ativar_funcoes():
    button_rel.config(state='normal')
    button_save.config(state='normal')
    button_export.config(state='normal')

    menu_ferramentas.entryconfig("Exibir Relatório", state="normal")
    menu_ferramentas.entryconfig("Salvar Relatório", state="normal")
    menu_ferramentas.entryconfig("Exportar Planilha", state="normal")


def caminho_template_relatorio():
    if getattr(sys, "frozen", False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_dir, "gui", "template_relatorio_acee.docx")




def caminho_log_erro():
    """Retorna um caminho gravável para registrar erros do executável."""
    try:
        if getattr(sys, "frozen", False):
            base_dir = os.path.dirname(sys.executable)
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base_dir, "erro_acee.log")
    except Exception:
        return os.path.join(os.getcwd(), "erro_acee.log")


def registrar_erro_exportacao(erro):
    """Salva o traceback completo em erro_acee.log para facilitar diagnóstico."""
    caminho_log = caminho_log_erro()
    try:
        with open(caminho_log, "w", encoding="utf-8") as log:
            log.write("Erro ao salvar relatório ACEE\n")
            log.write("=" * 60 + "\n\n")
            log.write(f"Data/Hora: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n")
            log.write(f"Erro: {repr(erro)}\n\n")
            log.write(traceback.format_exc())
    except Exception:
        pass
    return caminho_log


def calcular():
    responsavel = resp_entry_var.get().strip()
    nome_ies = ies_entry_var.get().strip()
    cidade = cidade_entry_var.get().strip()
    codigo = calcada_nome_entry_var.get().strip()

    if not responsavel:
        messagebox.showwarning("Atenção", "Informe o responsável técnico.")
        return

    if not nome_ies:
        messagebox.showwarning("Atenção", "Informe o nome da instituição.")
        return

    if not cidade:
        messagebox.showwarning("Atenção", "Informe a cidade/estado.")
        return

    if not codigo:
        messagebox.showwarning("Atenção", "Informe o código da calçada.")
        return

    if any(ind["var"].get() == "" for ind in indicadores_config):
        messagebox.showwarning("Atenção", "Preencha todos os indicadores.")
        return

    data_coleta = obter_data_coleta()

    valores = []
    respostas = {}

    for ind in indicadores_config:
        nome_exibicao = ind["nome"]
        var = ind["var"]
        chave = ind["chave"]

        valor_escolhido = var.get()
        nome_original = ind["original"]

        valores.append(valores_indicadores[nome_original][valor_escolhido])
        respostas[chave] = valor_escolhido

    media = sum(valores) / len(valores)
    percentual = converter_para_percentual(media)
    conceito = classificar_indice(percentual)

    novo_resultado = {
        "codigo": codigo,
        "responsavel_tecnico": responsavel,
        "instituicao": nome_ies,
        "cidade": cidade,
        "data": data_coleta,
        "respostas": respostas,
        "valores": {
            ind["nome"]: valor
            for ind, valor in zip(indicadores_config, valores)
        },
        "media": media,
        "percentual": percentual,
        "conceito": conceito
    }

    for i, r in enumerate(resultados):
        if r["codigo"] == codigo:
            resultados[i] = novo_resultado
            break
    else:
        resultados.append(novo_resultado)

    selecionar_combobox['values'] = [r["codigo"] for r in resultados]
    selecionar_var.set(codigo)

    ativar_funcoes()

    resposta = messagebox.askyesno(
        "Cálculo concluído",
        "Cálculo realizado com sucesso!\n\nDeseja calcular uma nova calçada?"
    )

    if resposta:
        limpar_para_novo_calculo()


def carregar_calculo(event=None):
    codigo = selecionar_var.get().strip()
    if not codigo:
        return

    for r in resultados:
        if r["codigo"] == codigo:
            resp = r["respostas"]

            resp_entry_var.set(r.get("responsavel_tecnico", ""))
            ies_entry_var.set(r.get("instituicao", ""))
            cidade_entry_var.set(r.get("cidade", ""))

            for ind in indicadores_config:
                chave = ind["chave"]
                var = ind["var"]
                var.set(resp.get(chave, ""))

            try:
                definir_data_coleta(datetime.strptime(r["data"], "%d/%m/%Y"))
            except:
                definir_data_coleta(datetime.now())

            calcada_nome_entry_var.set(r["codigo"])

            verificar_campos()
            break


def classificar_indice(percentual):
    if percentual >= 81:
        return "Muito bom"
    elif percentual >= 61:
        return "Bom"
    elif percentual >= 41:
        return "Regular"
    elif percentual >= 21:
        return "Ruim"
    else:
        return "Muito Ruim"


def converter_para_percentual(valor):
    return valor * 100


def definir_data_coleta(data):
    data_entry.entry.config(state="normal")
    data_entry.entry.delete(0, "end")

    if isinstance(data, datetime):
        data_entry.entry.insert(0, data.strftime("%d/%m/%Y"))
    else:
        data_entry.entry.insert(0, str(data))

    data_entry.entry.bind("<Key>", lambda e: "break")


def exibir_relatorio():
    if not resultados:
        messagebox.showwarning("Atenção", "Não há dados para exibir.")
        return

    janela = tk.Toplevel()
    janela.title("Relatório Simplificado")
    janela.geometry("600x520")
    janela.minsize(520, 450)
    janela.resizable(False, False)

    frame = tb.Frame(janela)
    frame.pack(fill="both", expand=True, padx=10, pady=10)

    titulo = tb.Label(
        frame,
        text="Relatório Simplificado do ACEE",
        font=("Segoe UI", 13, "bold")
    )
    titulo.pack(anchor="w", pady=(0, 10))

    text_widget = tk.Text(
        frame,
        wrap="word",
        font=("Segoe UI", 10),
        relief="flat"
    )
    text_widget.pack(fill="both", expand=True, side="left")

    scroll = tb.Scrollbar(frame, command=text_widget.yview)
    scroll.pack(side="right", fill="y")
    text_widget.configure(yscrollcommand=scroll.set)

    text_widget.tag_config("titulo", font=("Segoe UI", 12, "bold"))
    text_widget.tag_config("secao", font=("Segoe UI", 10, "bold"))
    text_widget.tag_config("normal", font=("Segoe UI", 10))
    text_widget.tag_config("destaque", font=("Segoe UI", 10, "bold"))
    text_widget.tag_config("dica", font=("Segoe UI", 10, "italic"), foreground="#6c757d")

    nome_ies = ies_entry_var.get()
    cidade = cidade_entry_var.get()

    medias = []

    conteudo = [
        ("ACEE: Índice de Acessibilidade e Caminhabilidade em Entornos Escolares\n", "titulo"),
        (f"Desenvolvido por: {AUTORES_SIMPL}\n\n", "normal"),

        ("Dados da Avaliação\n", "secao"),
        (f"Responsável Técnico: {resp_entry_var.get()}\n", "normal"),
        (f"Instituição: {nome_ies}\n", "normal"),
        (f"Cidade/Estado: {cidade}\n\n", "normal"),

        ("Resultados por Calçada\n", "secao"),
    ]

    for texto, estilo in conteudo:
        text_widget.insert("end", texto, estilo)

    for r in resultados:
        text_widget.insert("end", f"{r['codigo']}: ", "destaque")
        text_widget.insert(
            "end",
            f"{r['percentual']:.1f}% ({r['conceito']})\n",
            "normal"
        )
        medias.append(r["media"])

    if medias:
        media_geral = sum(medias) / len(medias)
        percentual_geral = converter_para_percentual(media_geral)
        conceito_geral = classificar_indice(percentual_geral)

        text_widget.insert("end", "\nSíntese Geral\n", "secao")
        text_widget.insert("end", "Média Geral: ", "destaque")
        text_widget.insert("end", f"{percentual_geral:.1f}%\n", "normal")
        text_widget.insert("end", "Classificação Geral: ", "destaque")
        text_widget.insert("end", f"{conceito_geral}\n", "normal")

    text_widget.insert(
        "end",
        "\nDica: use “Salvar Relatório” para gerar a versão detalhada em TXT, DOCX ou PDF.",
        "dica"
    )

    text_widget.config(state="disabled")
    janela.bind("<Escape>", lambda e: janela.destroy())


def exportar_calculo_individual():
    if not resultados:
        messagebox.showwarning("Atenção", "Não há dados para exportar.")
        return

    codigo = calcada_nome_entry_var.get().strip()

    if not codigo:
        messagebox.showwarning("Atenção", "Informe o código da calçada.")
        return

    resultado = None
    for r in resultados:
        if r["codigo"] == codigo:
            resultado = r
            break

    if not resultado:
        messagebox.showwarning("Atenção", "Calçada não encontrada.")
        return

    arquivo = filedialog.asksaveasfilename(
        defaultextension=".json",
        initialfile=f"calcada_{codigo}.json",
        filetypes=[("Arquivo JSON", "*.json")],
        title="Exportar calçada"
    )

    if not arquivo:
        return

    dados = {
        "responsavel_tecnico": resp_entry_var.get(),
        "instituicao": ies_entry_var.get(),
        "cidade": cidade_entry_var.get(),
        "codigo": resultado["codigo"],
        "data": resultado["data"],
        "calculo": resultado
    }

    try:
        with open(arquivo, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=4)

        messagebox.showinfo("Sucesso", "Calçada exportada com sucesso!")

    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao exportar:\n{e}")


def exportar_excel():
    nome_ies = ies_entry_var.get().strip()
    responsavel = resp_entry_var.get().strip()
    cidade = cidade_entry_var.get().strip()

    if not resultados:
        messagebox.showwarning("Atenção", "Não há dados para exportar.")
        return

    arquivo = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        initialfile=f"dados_acee_{nome_ies}",
        filetypes=[("Excel", "*.xlsx")]
    )

    if not arquivo:
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "ACEE"

    # =========================
    # CABEÇALHO
    # =========================
    ws.merge_cells("A1:E1")
    ws["A1"] = "ACEE: Índice de Acessibilidade e Caminhabilidade em Entornos Escolares"

    ws.merge_cells("A2:E2")
    ws["A2"] = "Planilha de Resultados"

    ws["A4"] = "Responsável Técnico:"
    ws["B4"] = responsavel

    ws["A5"] = "Instituição:"
    ws["B5"] = nome_ies

    ws["A6"] = "Cidade/Estado:"
    ws["B6"] = cidade

    ws["A7"] = "Data de exportação:"
    ws["B7"] = datetime.now().strftime("%d/%m/%Y")

    # =========================
    # TABELA
    # =========================
    linha_inicio = 9

    ws.cell(row=linha_inicio, column=1, value="Indicadores")

    # Cabeçalho das calçadas
    for col, r in enumerate(resultados, start=2):
        ws.cell(row=linha_inicio, column=col, value=r["codigo"])

    # Indicadores
    for row, ind in enumerate(indicadores_config, start=linha_inicio + 1):
        nome = ind["nome"]
        ws.cell(row=row, column=1, value=nome)

        for col, r in enumerate(resultados, start=2):
            ws.cell(row=row, column=col, value=r["valores"].get(nome, ""))

    # =========================
    # ÍNDICE E CLASSIFICAÇÃO
    # =========================
    linha_base = linha_inicio + len(indicadores_config) + 2

    ws.cell(row=linha_base, column=1, value="Índice (%)")
    ws.cell(row=linha_base + 1, column=1, value="Classificação")

    medias = []

    for col, r in enumerate(resultados, start=2):
        ws.cell(row=linha_base, column=col, value=round(r["percentual"], 1))
        ws.cell(row=linha_base + 1, column=col, value=r["conceito"])
        medias.append(r["media"])

    # =========================
    # MÉDIA GERAL
    # =========================
    if medias:
        media_geral = sum(medias) / len(medias)
        percentual_geral = converter_para_percentual(media_geral)
        conceito_geral = classificar_indice(percentual_geral)

        ws.cell(row=linha_base + 3, column=1, value="MÉDIA GERAL (%)")
        ws.cell(row=linha_base + 4, column=1, value="CLASSIFICAÇÃO GERAL")

        ws.cell(row=linha_base + 3, column=2, value=round(percentual_geral, 1))
        ws.cell(row=linha_base + 4, column=2, value=conceito_geral)

    # =========================
    # FORMATAÇÃO
    # =========================
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    azul = "1F4E78"
    azul_claro = "D9EAF7"
    cinza = "F2F2F2"
    branco = "FFFFFF"

    borda_fina = Side(style="thin", color="BFBFBF")
    borda = Border(left=borda_fina, right=borda_fina, top=borda_fina, bottom=borda_fina)

    # Título
    ws["A1"].font = Font(bold=True, size=14, color=branco)
    ws["A1"].fill = PatternFill("solid", fgColor=azul)
    ws["A1"].alignment = Alignment(horizontal="center")

    ws["A2"].font = Font(bold=True, size=12)
    ws["A2"].alignment = Alignment(horizontal="center")

    # Dados institucionais
    for row in range(4, 8):
        ws.cell(row=row, column=1).font = Font(bold=True)
        ws.cell(row=row, column=1).fill = PatternFill("solid", fgColor=cinza)
        ws.cell(row=row, column=1).border = borda
        ws.cell(row=row, column=2).border = borda

    # Cabeçalho da tabela
    max_col = len(resultados) + 1

    for col in range(1, max_col + 1):
        cell = ws.cell(row=linha_inicio, column=col)
        cell.font = Font(bold=True, color=branco)
        cell.fill = PatternFill("solid", fgColor=azul)
        cell.alignment = Alignment(horizontal="center")
        cell.border = borda

    # Corpo
    for row in range(linha_inicio + 1, linha_inicio + len(indicadores_config) + 1):
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.border = borda
            cell.alignment = Alignment(horizontal="center")

            if col == 1:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="left")
                cell.fill = PatternFill("solid", fgColor=cinza)

    # Índice e classificação
    for row in [linha_base, linha_base + 1, linha_base + 3, linha_base + 4]:
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.border = borda
            cell.alignment = Alignment(horizontal="center")

            if col == 1:
                cell.font = Font(bold=True)
                cell.fill = PatternFill("solid", fgColor=azul_claro)

    # Largura das colunas
    ws.column_dimensions["A"].width = 38
    for col in range(2, max_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = 18

    wb.save(arquivo)

    messagebox.showinfo("Sucesso", f"Arquivo salvo em:\n{arquivo}")


def exportar_docx(calcadas, caminho_arquivo):
    """Gera o relatório em DOCX usando o template do ACEE.

    O template deve estar em:
        gui/template_relatorio_acee.docx

    Marcadores usados no template:
        {{RESPONSAVEL}}, {{INSTITUICAO}}, {{CIDADE}},
        {{CODIGO}}, {{MEDIA_GERAL}}, {{CLASSIFICACAO_GERAL}}
    """
    template = caminho_template_relatorio()

    if not os.path.exists(template):
        raise FileNotFoundError(
            f"Template do relatório não encontrado:\n{template}\n\n"
            "Verifique se o arquivo template_relatorio_acee.docx está dentro da pasta gui."
        )

    document = Document(template)

    medias = [c.get("media", 0) for c in calcadas]

    if medias:
        media_geral = sum(medias) / len(medias)
        percentual_geral = converter_para_percentual(media_geral)
        conceito_geral = classificar_indice(percentual_geral)
    else:
        percentual_geral = 0
        conceito_geral = ""

    # Substitui os marcadores gerais preservando o layout do template
    substituir_texto_docx(document, "{{RESPONSAVEL}}", resp_entry_var.get())
    substituir_texto_docx(document, "{{INSTITUICAO}}", ies_entry_var.get())
    substituir_texto_docx(document, "{{CIDADE}}", cidade_entry_var.get())
    substituir_texto_docx(document, "{{MEDIA_GERAL}}", f"{percentual_geral:.1f}")
    substituir_texto_docx(document, "{{CLASSIFICACAO_GERAL}}", conceito_geral)

    # Localiza o parágrafo "Calçada: {{CODIGO}}", que será usado como ponto de inserção
    marcador = None
    for p in document.paragraphs:
        if "{{CODIGO}}" in p.text:
            marcador = p
            break

    if marcador is None:
        raise ValueError(
            "O template não possui o marcador {{CODIGO}}.\n\n"
            "Inclua no template uma linha como: Calçada: {{CODIGO}}"
        )

    def substituir_marcador_no_paragrafo(paragrafo, marcador_texto, valor):
        """Substitui marcador em um parágrafo, preservando a formatação do primeiro run."""
        texto_final = paragrafo.text.replace(marcador_texto, str(valor))

        for run in paragrafo.runs:
            run.text = ""

        if paragrafo.runs:
            paragrafo.runs[0].text = texto_final
        else:
            paragrafo.add_run(texto_final)

    def inserir_paragrafo_depois(elemento_anterior, texto="", negrito=False):
        """Cria um parágrafo no fim do documento e move para depois do elemento indicado."""
        p = document.add_paragraph()
        if texto:
            run = p.add_run(str(texto))
            run.bold = negrito

        elemento_anterior.addnext(p._element)
        return p

    def inserir_tabela_depois(elemento_anterior, calcada):
        """Cria e insere a tabela de indicadores após o elemento indicado."""
        tabela = document.add_table(rows=1, cols=3)
        tabela.style = "Table Grid"

        cab = tabela.rows[0].cells
        cab[0].text = "Indicador"
        cab[1].text = "Resposta"
        cab[2].text = "Pontuação"

        for ind in indicadores_config:
            nome = ind["nome"]
            chave = ind["chave"]

            resposta = calcada.get("respostas", {}).get(chave, "")
            valor = calcada.get("valores", {}).get(nome, "")

            row = tabela.add_row().cells
            row[0].text = str(nome)
            row[1].text = str(resposta)
            row[2].text = str(formatar_pontuacao(valor))

        elemento_anterior.addnext(tabela._element)
        return tabela

    elemento_atual = marcador._element

    for i, calcada in enumerate(calcadas):
        if i == 0:
            substituir_marcador_no_paragrafo(marcador, "{{CODIGO}}", calcada.get("codigo", ""))
            elemento_atual = marcador._element
        else:
            p_calcada = inserir_paragrafo_depois(
                elemento_atual,
                f"Calçada: {calcada.get('codigo', '')}",
                negrito=True
            )
            elemento_atual = p_calcada._element

        p_data = inserir_paragrafo_depois(
            elemento_atual,
            f"Data da Coleta: {calcada.get('data', '')}"
        )
        elemento_atual = p_data._element

        tabela = inserir_tabela_depois(elemento_atual, calcada)
        elemento_atual = tabela._element

        p_indice = inserir_paragrafo_depois(
            elemento_atual,
            f"Índice: {calcada.get('percentual', 0):.1f}%"
        )
        elemento_atual = p_indice._element

        p_class = inserir_paragrafo_depois(
            elemento_atual,
            f"Classificação: {calcada.get('conceito', '')}"
        )
        elemento_atual = p_class._element

        p_rec_titulo = inserir_paragrafo_depois(
            elemento_atual,
            "Recomendações:",
            negrito=True
        )
        elemento_atual = p_rec_titulo._element

        recs = gerar_recomendacoes(calcada)
        if recs:
            for rec in recs:
                p_rec = inserir_paragrafo_depois(elemento_atual, rec)
                elemento_atual = p_rec._element
        else:
            p_rec = inserir_paragrafo_depois(elemento_atual, "Nenhuma recomendação necessária.")
            elemento_atual = p_rec._element

        p_espaco = inserir_paragrafo_depois(elemento_atual, "")
        elemento_atual = p_espaco._element

    document.save(str(caminho_arquivo))

def exportar_pdf(calcadas, caminho_arquivo):
    """Gera PDF a partir do DOCX usando docx2pdf.

    Ajuste importante para executáveis com base='gui':
    o docx2pdf usa tqdm, que tenta escrever no console. Como aplicativos GUI
    não possuem console, redirecionamos temporariamente stdout/stderr.
    """
    import tempfile

    caminho_docx_temp = os.path.join(
        tempfile.gettempdir(),
        "acee_relatorio_temp.docx"
    )

    exportar_docx(calcadas, caminho_docx_temp)

    old_stdout = sys.stdout
    old_stderr = sys.stderr

    try:
        with open(os.devnull, "w") as devnull:
            if sys.stdout is None:
                sys.stdout = devnull
            if sys.stderr is None:
                sys.stderr = devnull

            convert(caminho_docx_temp, caminho_arquivo)

    finally:
        sys.stdout = old_stdout
        sys.stderr = old_stderr

        if os.path.exists(caminho_docx_temp):
            try:
                os.remove(caminho_docx_temp)
            except Exception:
                pass

def exportar_todas_calcadas():
    if not resultados:
        messagebox.showwarning("Atenção", "Não há dados para exportar.")
        return False

    arquivo = filedialog.asksaveasfilename(
        defaultextension=".json",
        initialfile="todas_calcadas_acee.json",
        filetypes=[("Arquivo JSON", "*.json")],
        title="Exportar todas as calçadas"
    )

    if not arquivo:
        return False

    dados = {
        "responsavel_tecnico": resp_entry_var.get(),
        "instituicao": ies_entry_var.get(),
        "cidade": cidade_entry_var.get(),
        "data_exportacao": datetime.now().strftime("%d/%m/%Y"),
        "quantidade": len(resultados),
        "calcadas": resultados
    }

    try:
        with open(arquivo, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False, indent=4)

        messagebox.showinfo(
            "Sucesso",
            f"{len(resultados)} calçada(s) exportada(s) com sucesso!"
        )
        return True

    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao exportar:\n{e}")
        return False


def formatar_pontuacao(valor):
    if valor == 1:
        return "1 ponto"
    elif valor == 0.5:
        return "0,5 ponto"
    else:
        return "0 pontos"


def gerar_recomendacoes(calcada):
    recomendacoes = []

    for ind in indicadores_config:
        nome = ind["nome"]
        chave = ind["chave"]

        pontuacao = calcada["valores"].get(nome, 1)

        if pontuacao < 1:

            if chave in RECOMENDACOES:

                prioridade = "ALTA" if pontuacao == 0 else "MÉDIA"

                texto = f"[{prioridade}] {RECOMENDACOES[chave]}"
                recomendacoes.append(texto)

    return recomendacoes


def importar_calculo_individual():
    arquivos = filedialog.askopenfilenames(
        filetypes=[("Arquivo JSON", "*.json")],
        title="Importar cálculos"
    )

    if not arquivos:
        return

    importados = 0
    substituidos = 0
    erros = 0

    ultimo_responsavel = ""
    ultima_instituicao = ""
    ultima_cidade = ""

    def obter_primeiro_valor(dados, chaves):
        for chave in chaves:
            valor = dados.get(chave, "")
            if isinstance(valor, str) and valor.strip():
                return valor.strip()
        return ""

    for arquivo in arquivos:
        try:
            with open(arquivo, "r", encoding="utf-8") as f:
                dados = json.load(f)

            # Aceita nomes antigos e novos das chaves
            responsavel = obter_primeiro_valor(
                dados,
                ["responsavel_tecnico", "responsavel", "responsável", "tecnico", "técnico"]
            )

            instituicao = obter_primeiro_valor(
                dados,
                ["instituicao", "instituição", "nome_ies", "ies", "nome_instituicao", "nome_instituição"]
            )

            cidade = obter_primeiro_valor(
                dados,
                ["cidade", "cidade_estado", "cidade/estado", "local", "localidade"]
            )

            if responsavel:
                ultimo_responsavel = responsavel

            if instituicao:
                ultima_instituicao = instituicao

            if cidade:
                ultima_cidade = cidade

            if "calcadas" in dados:
                lista_resultados = dados["calcadas"]
            elif "calculo" in dados:
                lista_resultados = [dados["calculo"]]
            else:
                erros += 1
                continue

            for resultado in lista_resultados:
                codigo = resultado.get("codigo")

                if not codigo:
                    erros += 1
                    continue

                resultado.setdefault("respostas", {})
                resultado.setdefault("valores", {})
                resultado.setdefault("media", 0)
                resultado.setdefault("percentual", 0)
                resultado.setdefault("conceito", "")
                resultado.setdefault("data", "")

                for i, r in enumerate(resultados):
                    if r["codigo"] == codigo:
                        resultados[i] = resultado
                        substituidos += 1
                        break
                else:
                    resultados.append(resultado)
                    importados += 1

        except Exception as e:
            print(f"Erro ao importar {arquivo}: {e}")
            erros += 1

    # Preenche os dados gerais depois da importação
    resp_entry_var.set(ultimo_responsavel)
    ies_entry_var.set(ultima_instituicao)
    cidade_entry_var.set(ultima_cidade)

    selecionar_combobox['values'] = [r["codigo"] for r in resultados]

    if resultados:
        ultimo = resultados[-1]["codigo"]
        selecionar_var.set(ultimo)
        selecionar_combobox.set(ultimo)
        carregar_calculo()
        ativar_funcoes()

    verificar_campos()

    mensagem = (
        f"Importação concluída!\n\n"
        f"Novos: {importados}\n"
        f"Substituídos: {substituidos}\n"
        f"Erros: {erros}"
    )

    messagebox.showinfo("Resultado da Importação", mensagem)


def inserir_paragrafo_apos(paragrafo, texto="", negrito=False):
    novo_p = paragrafo.insert_paragraph_before(texto)

    # move para depois
    paragrafo._element.addnext(novo_p._element)

    if negrito and novo_p.runs:
        novo_p.runs[0].bold = True

    return novo_p


def limpar():
    resposta = messagebox.askyesnocancel(
        "Limpar dados",
        "Deseja manter os dados das calçadas já calculadas?"
    )

    if resposta is None:
        return

    for ind in indicadores_config:
        ind["var"].set("")

    selecionar_var.set("")
    calcada_nome_entry_var.set("")

    # Sempre limpar os dados gerais
    resp_entry_var.set("")
    ies_entry_var.set("")
    cidade_entry_var.set("")
    definir_data_coleta(datetime.now())

    if resposta:
        # Mantém resultados calculados
        selecionar_combobox['values'] = [r["codigo"] for r in resultados]

        if resultados:
            ativar_funcoes()
        else:
            button_rel.config(state='disabled')
            button_save.config(state='disabled')
            button_export.config(state='disabled')
            menu_ferramentas.entryconfig("Exibir Relatório", state="disabled")
            menu_ferramentas.entryconfig("Salvar Relatório", state="disabled")
            menu_ferramentas.entryconfig("Exportar Planilha", state="disabled")

    else:
        resultados.clear()
        selecionar_combobox['values'] = []

        button_rel.config(state='disabled')
        button_save.config(state='disabled')
        button_export.config(state='disabled')

        menu_ferramentas.entryconfig("Exibir Relatório", state="disabled")
        menu_ferramentas.entryconfig("Salvar Relatório", state="disabled")
        menu_ferramentas.entryconfig("Exportar Planilha", state="disabled")

    button_calc.config(state='disabled')
    menu_ferramentas.entryconfig("Calcular Calçada", state="disabled")

    verificar_campos()


def limpar_para_novo_calculo():
    # 🔹 limpar indicadores
    for ind in indicadores_config:
        ind["var"].set("")

    # 🔹 limpar código
    calcada_nome_entry_var.set("")

    # 🔹 atualizar estado
    button_calc.config(state='disabled')
    menu_ferramentas.entryconfig("Calcular Calçada", state="disabled")

    verificar_campos()


def obter_data_coleta():
    return data_entry.entry.get().strip()


def remover_paragrafo(paragrafo):
    elemento = paragrafo._element
    elemento.getparent().remove(elemento)


def sair():
    if resultados:
        resposta = messagebox.askyesnocancel(
            "Sair",
            "Deseja salvar todas as calçadas antes de sair?"
        )

        if resposta is True:
            if exportar_todas_calcadas():  # ✔ agora funciona corretamente
                mainwindow.destroy()

        elif resposta is False:
            mainwindow.destroy()

    else:
        mainwindow.destroy()


def salvar_relatorio():
    nome_ies = ies_entry_var.get()
    cidade = cidade_entry_var.get()

    if not resultados:
        messagebox.showwarning("Atenção", "Não há dados para gerar relatório.")
        return

    arquivo = filedialog.asksaveasfilename(
        defaultextension=".txt",
        initialfile=f"relatorio_acee_{nome_ies}",
        filetypes=[
            ("Arquivo de texto", "*.txt"),
            ("Documento Word", "*.docx"),
            ("PDF", "*.pdf")
        ]
    )

    if not arquivo:
        return

    ext = os.path.splitext(arquivo)[1].lower()

    texto = []
    medias = []

    texto.append("ACEE: Índice de Acessibilidade e Caminhabilidade em Entornos Escolares\n")
    texto.append(f"Desenvolvido por: {AUTORES}\n\n")
    texto.append("Relatório de Avaliação de Calçadas\n\n")

    texto.append(f"Responsável Técnico: {resp_entry_var.get()}\n")
    texto.append(f"Instituição: {nome_ies}\n")
    texto.append(f"Cidade/Estado: {cidade}\n\n")
    texto.append("-" * 50 + "\n\n")

    for r in resultados:
        texto.append(f"Calçada: {r['codigo']}\n")
        texto.append(f"Data da Coleta: {r['data']}\n\n")

        for ind in indicadores_config:
            nome = ind["nome"]
            chave = ind["chave"]

            valor = r["valores"].get(nome, "")
            opcao = r["respostas"].get(chave, "")

            texto.append(f"{nome}: {opcao} ({valor} ponto{'s' if valor != 1 else ''})\n")

        texto.append(f"\nÍndice: {r['percentual']:.1f}%\n")
        texto.append(f"Classificação: {r['conceito']}\n")

        texto.append("\nRecomendações:\n")
        recs = gerar_recomendacoes(r)

        if recs:
            for rec in recs:
                texto.append(f"{rec}\n")
        else:
            texto.append("Nenhuma recomendação necessária.\n")

        texto.append("\n\n")
        medias.append(r["media"])

    if medias:
        media_geral = sum(medias) / len(medias)
        percentual_geral = converter_para_percentual(media_geral)
        conceito_geral = classificar_indice(percentual_geral)

        texto.append("\n" + "=" * 50 + "\n")
        texto.append(f"MÉDIA GERAL: {percentual_geral:.1f}%\n")
        texto.append(f"CLASSIFICAÇÃO GERAL: {conceito_geral}\n")

    texto_str = "".join(texto)

    try:
        if ext == ".txt":
            with open(arquivo, "w", encoding="utf-8") as f:
                f.write(texto_str)

        elif ext == ".docx":
            exportar_docx(resultados, arquivo)

        elif ext == ".pdf":
            exportar_pdf(resultados, arquivo)

        else:
            messagebox.showerror("Erro", "Formato não suportado.")
            return

        messagebox.showinfo("Sucesso", f"Relatório salvo em:\n{arquivo}")

    except PermissionError:
        messagebox.showerror(
            "Erro",
            "Não foi possível salvar o arquivo.\n\n"
            "Feche o arquivo caso ele esteja aberto e tente novamente."
        )


    except Exception as e:
        caminho_log = registrar_erro_exportacao(e)
        messagebox.showerror(
            "Erro",
            f"Não foi possível salvar o arquivo.\n\n"
            f"Detalhes:\n{e}\n\n"
            f"Um log com o erro completo foi salvo em:\n{caminho_log}"
        )


def sobre_acee():
    janela = tk.Toplevel()
    janela.title("Sobre o ACEE")
    janela.geometry("500x500")

    frame = tk.Frame(janela)
    frame.grid(row=0, column=0, padx=15, pady=15, sticky="nsew")

    # 🔹 faz o conteúdo ocupar toda a largura
    janela.columnconfigure(0, weight=1)
    janela.rowconfigure(0, weight=1)
    frame.columnconfigure(0, weight=1)

    row = 0

    # Título
    tk.Label(
        frame,
        text="ACEE - Índice de Acessibilidade e Caminhabilidade em Entornos Escolares",
        font=("Segoe UI", 10, "bold"),
        wraplength=460,
        justify="left",
        anchor="w"
    ).grid(row=row, column=0, sticky="w", pady=(0,10))
    row += 1

    tk.Label(
        frame,
        text="Versão: 1.0.0",
        anchor="w",
        justify="left"
    ).grid(row=row, column=0, sticky="w")
    row += 1

    # Seção
    tk.Label(
        frame,
        text="Créditos Técnicos do ACEE",
        font=("Segoe UI", 10, "bold"),
        anchor="w"
    ).grid(row=row, column=0, sticky="w", pady=(10,5))
    row += 1

    tk.Label(
        frame,
        text="Concepção Metodológica e Autoria",
        font=("Segoe UI", 9, "bold"),
        anchor="w"
    ).grid(row=row, column=0, sticky="w")
    row += 1

    tk.Label(
        frame,
        text=
        "Alexandre Augusto Bezerra da Cunha Castro\n"
        "Sheila Rodrigues de Albuquerque\n"
        "Bivar Pereira da Silva Neto\n"
        "Iara Silva Lopes",
        justify="left",
        anchor="w"
    ).grid(row=row, column=0, sticky="w")
    row += 1

    tk.Label(
        frame,
        text="Arquitetura do Sistema e Desenvolvimento",
        font=("Segoe UI", 9, "bold"),
        anchor="w"
    ).grid(row=row, column=0, sticky="w", pady=(5,0))
    row += 1

    tk.Label(
        frame,
        text="Alexandre Augusto Bezerra da Cunha Castro",
        justify="left",
        anchor="w"
    ).grid(row=row, column=0, sticky="w")
    row += 1

    tk.Label(
        frame,
        text="Design de Interação e Experiência do Usuário",
        font=("Segoe UI", 9, "bold"),
        anchor="w"
    ).grid(row=row, column=0, sticky="w", pady=(5,0))
    row += 1

    tk.Label(
        frame,
        text=
        "Alexandre Augusto Bezerra da Cunha Castro\n"
        "Sheila Rodrigues de Albuquerque",
        justify="left",
        anchor="w"
    ).grid(row=row, column=0, sticky="w")
    row += 1

    tk.Label(
        frame,
        text="Protocolos de Teste e Validação Operacional",
        font=("Segoe UI", 9, "bold"),
        anchor="w"
    ).grid(row=row, column=0, sticky="w", pady=(5,0))
    row += 1

    tk.Label(
        frame,
        text=
        "Sheila Rodrigues de Albuquerque\n"
        "Bivar Pereira da Silva Neto\n"
        "Iara Silva Lopes",
        justify="left",
        anchor="w"
    ).grid(row=row, column=0, sticky="w")


def substituir_texto_docx(document, marcador, valor):
    valor = str(valor)

    def substituir_em_paragrafo(paragrafo):
        if marcador in paragrafo.text:
            texto_final = paragrafo.text.replace(marcador, valor)

            for run in paragrafo.runs:
                run.text = ""

            if paragrafo.runs:
                paragrafo.runs[0].text = texto_final
            else:
                paragrafo.add_run(texto_final)

    for p in document.paragraphs:
        substituir_em_paragrafo(p)

    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    substituir_em_paragrafo(p)


def validar_data(data):
    try:
        datetime.strptime(data, "%d/%m/%Y")
        return True
    except ValueError:
        return False


def verificar_campos(*args):
    combobox_preenchido = all(ind["var"].get().strip() for ind in indicadores_config)

    entries_preenchidos = (
        resp_entry_var.get().strip() != "" and
        ies_entry_var.get().strip() != "" and
        cidade_entry_var.get().strip() != "" and
        calcada_nome_entry_var.get().strip() != ""
    )

    if combobox_preenchido and entries_preenchidos:
        button_calc.config(state='normal')
        menu_ferramentas.entryconfig("Calcular Calçada", state="normal")
    else:
        button_calc.config(state='disabled')
        menu_ferramentas.entryconfig("Calcular Calçada", state="disabled")

#----------------------------------------------------- ToolTip --------------------------------------------------------#


class ToolTip:
    def __init__(self, widget, text):
        self.widget = widget
        self.text = text
        self.tooltip_window = None

        widget.bind("<Enter>", self.show_tooltip)
        widget.bind("<Leave>", self.hide_tooltip)

    def show_tooltip(self, event=None):
        if self.tooltip_window or not self.text:
            return

        x = self.widget.winfo_rootx() + 20
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 5

        self.tooltip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)  # remove borda
        tw.wm_geometry(f"+{x}+{y}")

        label = tk.Label(
            tw,
            text=self.text,
            background="#ffffe0",
            relief="solid",
            borderwidth=1,
            font=("Segoe UI", 9)
        )
        label.pack(ipadx=5, ipady=2)

    def hide_tooltip(self, event=None):
        if self.tooltip_window:
            self.tooltip_window.destroy()
            self.tooltip_window = None


#----------------------------------------------------- Interface ------------------------------------------------------#

# Janela principal
mainwindow = tb.Window(themename="flatly")
mainwindow.title("ACEE: Índice de Acessibilidade e Caminhabilidade em Entornos Escolares, v. 1.0.0")
mainwindow.resizable(False, False)
try:
    mainwindow.iconbitmap("gui/icon.ico")
except:
    pass

#--------------------------------------------------- Barra de Menu ----------------------------------------------------#

# Criar barra de menu
menu_bar = tk.Menu(mainwindow)
mainwindow.config(menu=menu_bar)

# Menu Arquivo
menu_arquivo = tk.Menu(menu_bar, tearoff=0)
menu_arquivo.add_command(label="Importar Dados das Calçadas", command=importar_calculo_individual)
menu_arquivo.add_command(label="Exportar Dados da Calçada Atual", command=exportar_calculo_individual)
menu_arquivo.add_command(label="Exportar Dados de Todas as Calçadas", command=exportar_todas_calcadas)
menu_arquivo.add_separator()
menu_arquivo.add_command(label="Sair", command=sair)

menu_bar.add_cascade(label="Arquivo", menu=menu_arquivo)

# Menu Ferramentas
menu_ferramentas = tk.Menu(menu_bar, tearoff=0)
menu_ferramentas.add_command(label="Calcular Calçada", command=calcular, state='disabled')
menu_ferramentas.add_command(label="Exibir Relatório", command=exibir_relatorio, state='disabled')
menu_ferramentas.add_command(label="Salvar Relatório", command=salvar_relatorio, state='disabled')
menu_ferramentas.add_command(label="Exportar Planilha", command=exportar_excel, state='disabled')
menu_ferramentas.add_command(label="Limpar", command=limpar)

menu_bar.add_cascade(label="Ferramentas", menu=menu_ferramentas)

# Menu Ajuda
menu_ajuda = tk.Menu(menu_bar, tearoff=0)
menu_ajuda.add_command(label="Sobre o ACEE", command=sobre_acee)
menu_ajuda.add_command(label="ACEE no GitHub", command=abrir_guia)
menu_ajuda.add_command(label="Tutorial", command=abrir_tutorial)

menu_bar.add_cascade(label="Ajuda", menu=menu_ajuda)

#------------------------------------------------- Widgets dos Botões -------------------------------------------------#

# Importar imagens dos botões
import_img = Image.open("gui/import_icon.png").resize((30, 30))
import_icon = ImageTk.PhotoImage(import_img)
export_img = Image.open("gui/export_icon.png").resize((30, 30))
export_icon = ImageTk.PhotoImage(export_img)
exportall_img = Image.open("gui/export_all_icon.png").resize((30, 30))
exportall_icon = ImageTk.PhotoImage(exportall_img)
calc_img = Image.open("gui/calc_icon.png").resize((30, 30))
calc_icon = ImageTk.PhotoImage(calc_img)
rel_img = Image.open("gui/preview_icon.png").resize((30, 30))
rel_icon = ImageTk.PhotoImage(rel_img)
savedoc_img = Image.open("gui/savedoc_icon.png").resize((30, 30))
savedoc_icon = ImageTk.PhotoImage(savedoc_img)
xl_img = Image.open("gui/xl_icon.png").resize((30, 30))
xl_icon = ImageTk.PhotoImage(xl_img)
delete_img = Image.open("gui/delete_icon.png").resize((30, 30))
delete_icon = ImageTk.PhotoImage(delete_img)

# Frame dos botões
btn_frame = tb.Frame(mainwindow)
btn_frame.grid(row=0, column=0, padx=10, sticky='ew')
btn_frame.columnconfigure(8, weight=1)

# Botão Importar JSON
import_json = tb.Button(btn_frame, image=import_icon, command=importar_calculo_individual, bootstyle='light', padding=0)
import_json.grid(row=0, column=0, padx=(0,5), pady=5)

# Botão Exportar 1 Calçada
export_json = tb.Button(btn_frame, image=export_icon, command=exportar_calculo_individual, bootstyle='light', padding=0)
export_json.grid(row=0, column=1, padx=(0,5), pady=5)

# Exportar todas as calçadas
exportall_json = tb.Button(btn_frame, image=exportall_icon, command=exportar_todas_calcadas, bootstyle='light',
                           padding=0)
exportall_json.grid(row=0, column=2, padx=(0,5), pady=5)

# Botão de calcular
button_calc = tb.Button(btn_frame, command=calcular, image=calc_icon, bootstyle='light', padding=0)
button_calc.grid(row=0, column=3, padx=(0,5), pady=5)
button_calc.config(state='disabled')

# Botão de Exibir relatório
button_rel = tb.Button(btn_frame, command=exibir_relatorio, image=rel_icon, bootstyle='light', padding=0)
button_rel.grid(row=0, column=4, padx=(0,5), pady=5)
button_rel.config(state='disabled')

# Botão de Salvar relatório
button_save = tb.Button(btn_frame, image=savedoc_icon, command=salvar_relatorio, bootstyle='light', padding=0)
button_save.grid(row=0, column=5, padx=(0,5), pady=5)
button_save.config(state='disabled')

# Botão exportar planilha
button_export = tb.Button(btn_frame, image=xl_icon, command=exportar_excel, bootstyle='light', padding=0)
button_export.grid(row=0, column=6, padx=(0,5), pady=5)
button_export.config(state='disabled')

# Botão de Limpar registro
button_clear = tb.Button(btn_frame, image=delete_icon, command=limpar, bootstyle='light', padding=0)
button_clear.grid(row=0, column=7, pady=5)

# Botão do modo escuro
darkmode_var = tk.BooleanVar(value=False)
button_darkmode = tb.Checkbutton(btn_frame, text="Modo escuro", variable=darkmode_var, command=alternar_modo_escuro,
                                 bootstyle="info-round-toggle")
button_darkmode.grid(row=0, column=8, padx=10, pady=5, sticky= 'e')

botoes = [import_json, export_json, exportall_json, button_calc, button_rel, button_save, button_export, button_clear]

ToolTip(import_json, "Importar Dados das Calçadas")
ToolTip(export_json, "Exportar Dados da Calçada Atual")
ToolTip(exportall_json, "Exportar Dados de Todas as Calçadas")
ToolTip(button_calc, "Calcular Índice")
ToolTip(button_rel, "Visualizar Relatório Simplificado")
ToolTip(button_save, "Salvar Relatório")
ToolTip(button_export, "Exportar Planilha")
ToolTip(button_clear, "Limpar Dados")

#----------------------------------------------------- Separador ------------------------------------------------------#

#  Separador
separator = tb.Separator(mainwindow, orient='horizontal')
separator.grid(row=1, column=0, columnspan=7, sticky='ew', padx=10)

#------------------------------------------------- Widgets do Aviso ---------------------------------------------------#

aviso_frame = tb.Frame(mainwindow)
aviso_frame.grid(row=2, column=0, padx=(10,0), sticky="ew")
aviso_label = tb.Label(aviso_frame, text="Preencha todos os campos para calcular o índice", justify="left")
aviso_label.grid(row=0, column=0, sticky="w")

#-------------------------------------------------- Frame superior ----------------------------------------------------#

# Frame superior
top_frame = tb.Frame(mainwindow)
top_frame.grid(row=3, column=0, sticky="ew", padx=(10,0))
top_frame.columnconfigure(1, weight=1)

# Banner
logo_img_light = Image.open('gui/banner.png')
logo_light = ImageTk.PhotoImage(logo_img_light)
logo_img_dark = Image.open('gui/banner2.png')
logo_dark = ImageTk.PhotoImage(logo_img_dark)

logo_label = tb.Label(top_frame, image=logo_light)
logo_label.image = logo_light
logo_label.grid(row=0, column=0, padx=(10,0), sticky='ew')

# frame dos dados do local
local_labelframe = tb.Frame(top_frame)
local_labelframe.grid(row=0, column=1, padx=(30,0), sticky="ew")

# Responsável técnico
resp_label = tb.Label(local_labelframe, text="Responsável Técnico:", justify="right")
resp_label.grid(row=0, column=0, padx=(0,5), sticky='e')
resp_entry_var = tb.StringVar()
resp_entry = tb.Entry(local_labelframe, textvariable=resp_entry_var)
resp_entry.grid(row=0, column=1, padx=(0,10), columnspan=3, sticky='ew')

# Nome da IES
ies_label = tb.Label(local_labelframe, text="Nome da Instituição:", justify="right")
ies_label.grid(row=1, column=0, padx=(0, 5), pady=10, sticky="e")
ies_entry_var = tk.StringVar()
ies_entry = tb.Entry(local_labelframe, textvariable=ies_entry_var)
ies_entry.grid(row=1, column=1, padx=(0,10), columnspan=3, pady=10, sticky="ew")

# Cidade
cidade_label = tb.Label(local_labelframe, text="Cidade/ Estado:", justify="right")
cidade_label.grid(row=2, column=0, padx=(0, 5), pady=(0,10), sticky="e")
cidade_entry_var = tk.StringVar()
cidade_entry = tb.Entry(local_labelframe, textvariable=cidade_entry_var)
cidade_entry.grid(row=2, column=1, padx=(0,10), columnspan=3, pady=(0,10), sticky='ew')

# Código da calçada
calcada_nome_label = tb.Label(local_labelframe, text='Código da Calçada:', justify="right")
calcada_nome_label.grid(row=3, column=0, padx=(0,5), pady=(0,10), sticky="e")
calcada_nome_entry_var = tk.StringVar()
calcada_nome_entry = tb.Entry(local_labelframe, textvariable=calcada_nome_entry_var)
calcada_nome_entry.grid(row=3, column=1, padx=(0,10), pady=(0,10), sticky='ew')

data_label = tb.Label(local_labelframe, text="Data da Coleta de Dados:", justify="right")
data_label.grid(row=3, column=2, padx=(10,5), pady=(0,10), sticky="e")
data_entry = DateEntry(local_labelframe, dateformat="%d/%m/%Y", bootstyle="info")
data_entry.grid(row=3, column=3, padx=(0,10), pady=(0,10), sticky="ew")
# Impede digitação manual, mas permite alterar pelo calendário
data_entry.entry.bind("<Key>", lambda e: "break")

resp_entry_var.trace_add("write", verificar_campos)
ies_entry_var.trace_add("write", verificar_campos)
cidade_entry_var.trace_add("write", verificar_campos)
calcada_nome_entry_var.trace_add("write", verificar_campos)

#---------------------------------------------- Widgets dos indicadores -----------------------------------------------#

# Labelframe dos indicadores
ind_labelframe = tb.Labelframe(mainwindow, text='Indicadores')
ind_labelframe.grid(row=4, column=0, columnspan=6, padx=10, pady=(0,10), sticky="nsew")
ind_labelframe.columnconfigure(0, weight=1)
ind_labelframe.columnconfigure(1, weight=100)
ind_labelframe.columnconfigure(2, weight=1)
ind_labelframe.columnconfigure(3, weight=100)
ind_labelframe.columnconfigure(4, weight=1)
ind_labelframe.columnconfigure(5, weight=100)

# Largura de calçada
larg_label = tb.Label(ind_labelframe, text='Largura\nda Calçada:', justify='right')
larg_label.grid(row=0,column=0, padx=(10,0), pady=(0,10), sticky='e')
larg_combobox_var = tk.StringVar()
larg_combobox = tb.Combobox(ind_labelframe, values=['','Maior de 1,90m', 'Entre 1,20m e 1,90m', 'Menor de 1,20m'],
                            textvariable=larg_combobox_var, state='readonly', width=20)
larg_combobox.grid(row=0, column=1, padx=(5,25), pady=(5,10), sticky='ew')

# Comprimento de calçada
compr_label = tb.Label(ind_labelframe, text='Comprimento\nda Calçada:', justify='right')
compr_label.grid(row=1, column=0, padx=(10,0), pady=(0,10), sticky='e')
compr_combobox_var = tk.StringVar()
compr_combobox = tb.Combobox(ind_labelframe, values=['', 'Menor de 110m', 'Entre 110m e 190m', 'Maior que 190m'],
                             textvariable=compr_combobox_var, state='readonly', width=20)
compr_combobox.grid(row=1, column=1, padx=(5,25), pady=(0,10), sticky='ew')

# Inclinação longitudinal
long_incl_label = tb.Label(ind_labelframe, text='Inclinação\n(Longitudinal):', justify='right')
long_incl_label.grid(row=2, column=0, padx=(10,0), pady=(0,10), sticky='e')
long_incl_combobox_var = tk.StringVar()
long_incl_combobox = tb.Combobox(ind_labelframe, values=['', 'Menor que 5%', 'Entre 5% e 8,33%', 'Maior que 8,33%'],
                            textvariable=long_incl_combobox_var,state='readonly', width=20)
long_incl_combobox.grid(row=2, column=1, padx=(5,25), pady=(0,10), sticky='ew')

# Inclinação transversal
transv_incl_label = tb.Label(ind_labelframe, text='Inclinação\n(Transversal):',justify='right')
transv_incl_label.grid(row=3, column=0, padx=(10,0), pady=(0,10), sticky='e')
transv_incl_combobox_var = tk.StringVar()
transv_incl_combobox = tb.Combobox(ind_labelframe, values=['', 'Menor que 3%', 'Maior que 3%'],
                                   textvariable=transv_incl_combobox_var, state='readonly', width=20)
transv_incl_combobox.grid(row=3, column=1, padx=(5,25), pady=(0,10), sticky='ew')

#Tipo de Piso
piso_label = tb.Label(ind_labelframe, text='Pavimentação:', justify='right')
piso_label.grid(row=4, column=0, padx=(10,0), pady=(0,10), sticky='e')
piso_combobox_var = tk.StringVar()
piso_combobox = tb.Combobox(ind_labelframe, values=['', 'Adequada', 'Inadequada'], textvariable=piso_combobox_var,
                            state='readonly', width=20)
piso_combobox.grid(row=4, column=1, padx=(5,25), pady=(0,10), sticky='ew')

# Desnível do Piso
desn_label = tb.Label(ind_labelframe,text='Desnível do Piso:', justify='right')
desn_label.grid(row=5, column=0, padx=(10,0), pady=(0,10), sticky='e')
desn_combobox_var = tk.StringVar()
desn_combobox = tb.Combobox(ind_labelframe, values=['', 'Menor que 5mm', 'Entre 5mm e 15mm', 'Maior de 15mm'],
                           textvariable=desn_combobox_var, state='readonly', width=20)
desn_combobox.grid(row=5, column=1, padx=(5,25), pady=(0,10), sticky='ew')

# Rebaixamento de guia
guia_label = tb.Label(ind_labelframe, text='Guia Rebaixada:', justify='right')
guia_label.grid(row=6, column=0, padx=(10,0), pady=(0,10), sticky='e')
guia_combobox_var = tk.StringVar()
guia_combobox = tb.Combobox(ind_labelframe, values=['', 'Adequado', 'Inadequado'], textvariable=guia_combobox_var,
                            state='readonly', width=20)
guia_combobox.grid(row=6, column=1, padx=(5,25), pady=(0,10), sticky='ew')

# Grelha e escoamento de águas pluviais
grelha_label = tb.Label(ind_labelframe, text='Grelha Pluvial:', justify='right')
grelha_label.grid(row=7, column=0, padx=(10,0), pady=(0,10), sticky='e')
grelha_combobox_var = tk.StringVar()
grelha_combobox = tb.Combobox(ind_labelframe, values=['', 'Não', 'Sim, fora do passeio', 'Sim, no passeio'],
                              textvariable=grelha_combobox_var, state='readonly', width=20)
grelha_combobox.grid(row=7, column=1, padx=(5,25), pady=(0,10), sticky='ew')

# Sinalização Escolar
sin_label = tb.Label(ind_labelframe, text='Sinalização\n(Escolar):', justify='right')
sin_label.grid(row=0, column=2, padx=(10,0), pady=(0,10), sticky='e')
sin_combobox_var = tk.StringVar()
sin_combobox = tb.Combobox(ind_labelframe, values=['', 'Sim', 'Não'], textvariable=sin_combobox_var, state='readonly',
                           width=20)
sin_combobox.grid(row=0, column=3, padx=(5,25), pady=(0,10), sticky='ew')

# Sinalização Tátil
def_label = tb.Label(ind_labelframe, text='Sinalização\n(Deficiência Visual):', justify='right')
def_label.grid(row=1, column=2, padx=(10,0), pady=(0,10), sticky='e')
def_combobox_var = tk.StringVar()
def_combobox = tb.Combobox(ind_labelframe, values=['', 'Adequada', 'Inadequada / Inexistente'],
                           textvariable=def_combobox_var, state='readonly', width=20)
def_combobox.grid(row=1, column=3, padx=(5,25), pady=(5,10), sticky='ew')

# Rampas (Deficiência Física)
pcd_label = tb.Label(ind_labelframe, text='Rampas\n(Deficiência Física):', justify='right')
pcd_label.grid(row=2, column=2, padx=(10,0), pady=(0,10), sticky='e')
pcd_combobox_var = tk.StringVar()
pcd_combobox = tb.Combobox(ind_labelframe, values=['', 'Adequada', 'Inadequada/ Inexistente'],
    textvariable=pcd_combobox_var, state='readonly', width=20)
pcd_combobox.grid(row=2, column=3, padx=(5,25), pady=(0,10), sticky='ew')

# Limpeza
limp_label = tb.Label(ind_labelframe, text='Lixeiras:', justify='right')
limp_label.grid(row=3, column=2, padx=(10,0), pady=(0,10), sticky='e')
limp_combobox_var = tk.StringVar()
limp_combobox = tb.Combobox(ind_labelframe, values=['', 'Sim', 'Não'], textvariable=limp_combobox_var, state='readonly',
                            width=20)
limp_combobox.grid(row=3, column=3, padx=(5,25), pady=(0,10), sticky='ew')

# Arborização
arb_label = tb.Label(ind_labelframe, text='Arborização:', justify='right')
arb_label.grid(row=4, column=2, padx=(10,0), pady=(0,10), sticky='e')
arb_combobox_var = tk.StringVar()
arb_combobox = tb.Combobox(ind_labelframe, values=['', 'Maior que 100 árvores/km', 'Entre 100 e 50 árvores/km',
                           'Menor que 50 árvores/km'], textvariable=arb_combobox_var, state='readonly', width=20)
arb_combobox.grid(row=4, column=3, padx=(5,25), pady=(0,10), sticky='ew')

# Altura livre
alt_label = tb.Label(ind_labelframe, text='Altura Livre:', justify='right')
alt_label.grid(row=5, column=2, padx=(10,0), pady=(0,10), sticky='e')
alt_combobox_var = tk.StringVar()
alt_combobox = tb.Combobox(ind_labelframe, values=['', 'Acima de 2,10m', 'Abaixo de 2,10m'],
                           textvariable=alt_combobox_var, state='readonly', width=20)
alt_combobox.grid(row=5, column=3, padx=(5,25), pady=(0,10), sticky='ew')

# Iluminação noturna
lux_label = tb.Label(ind_labelframe, text='Iluminação\nNoturna:', justify='right')
lux_label.grid(row=6, column=2, padx=(10, 0), pady=(0, 10), sticky='e')
lux_combobox_var = tk.StringVar()
lux_combobox = tb.Combobox(ind_labelframe, values=['', 'Maior que 20 lux', 'Entre 20 e 10 lux', 'Menor que 10 lux'],
                           textvariable=lux_combobox_var, state='readonly', width=20)
lux_combobox.grid(row=6, column=3, padx=(5, 25), pady=(0, 10), sticky='ew')

# Ponto de ônibus
onibus_label = tb.Label(ind_labelframe, text='Pontos de Ônibus:', justify='right')
onibus_label.grid(row=7, column=2, padx=(10,0), pady=(0,10), sticky='e')
onibus_combobox_var = tk.StringVar()
onibus_combobox = tb.Combobox(ind_labelframe, values=['', 'Sim, com coberta e assento', 'Sim, com coberta ou assento',
                              'Não'], textvariable=onibus_combobox_var, state='readonly', width=20)
onibus_combobox.grid(row=7, column=3, padx=(5,25), pady=(0,10), sticky='ew')

# Buracos
pav_label = tb.Label(ind_labelframe, text='Buracos:', justify='right')
pav_label.grid(row=0, column=4, padx=(10,0), pady=(0,10), sticky='e')
pav_combobox_var = tk.StringVar()
pav_combobox = tb.Combobox(ind_labelframe, values=['', '0 buracos/ 100m', 'Até 10 buracos/ 100m',
                           'Mais de 10 buracos/ 100m'], textvariable=pav_combobox_var, state='readonly', width=20)
pav_combobox.grid(row=0, column=5, padx=(5,10), pady=(5,10), sticky='ew')

# Obstrução
obs_label = tb.Label(ind_labelframe, text='Obstrução\nda Calçada:', justify='right')
obs_label.grid(row=1, column=4, padx=(10,0), pady=(0,10), sticky='e')
obs_combobox_var = tk.StringVar()
obs_combobox = tb.Combobox(ind_labelframe, values=['', 'Sem obstrução', 'Com obstrução'], textvariable=obs_combobox_var,
                           state='readonly', width=20)
obs_combobox.grid(row=1, column=5, padx=(5,10), pady=(0,10), sticky='ew')

# Estacionamento em guia rebaixada
estac_label = tb.Label(ind_labelframe, text='Estacionamento\nna Calçada:', justify='right')
estac_label.grid(row=2, column=4, padx=(10,0), pady=(0,10), sticky='e')
estac_combobox_var = tk.StringVar()
estac_combobox = tb.Combobox(ind_labelframe, values=['', 'Não', 'Sim'], textvariable=estac_combobox_var,
                             state='readonly', width=20)
estac_combobox.grid(row=2, column=5, padx=(5,10), pady=(0,10), sticky='ew')

# Velocidade da via
vel_label = tb.Label(ind_labelframe, text='Velocidade da Via:', justify='right')
vel_label.grid(row=3, column=4, padx=(10,0), pady=(0,10), sticky='e')
vel_combobox_var = tk.StringVar()
vel_combobox = tb.Combobox(ind_labelframe, values=['', 'Menor que 30km/h', 'Maior que 30km/h'],
                           textvariable=vel_combobox_var, state='readonly', width=20)
vel_combobox.grid(row=3, column=5, padx=(5,10), pady=(0,10), sticky='ew')

# Travessias
trav_label = tb.Label(ind_labelframe, text='Travessias:', justify='right')
trav_label.grid(row=4, column=4, padx=(10,0), pady=(0,10), sticky='e')
trav_combobox_var = tk.StringVar()
trav_combobox = tb.Combobox(ind_labelframe, values=['', 'Adequadas', 'Inadequadas'], textvariable=trav_combobox_var,
                            state='readonly', width=20)
trav_combobox.grid(row=4, column=5, padx=(5,10), pady=(0,10), sticky='ew')

# Tempo de Travessia
tempo_label = tb.Label(ind_labelframe, text='Tempo de\nTravessia:', justify='right')
tempo_label.grid(row=5, column=4, padx=(10,0), pady=(0,10), sticky='e')
tempo_combobox_var = tk.StringVar()
tempo_combobox = tb.Combobox(ind_labelframe, values=['', 'Maior que 10 segundos', 'Menor que 10 segundos'],
                             textvariable=tempo_combobox_var, state='readonly', width=20)
tempo_combobox.grid(row=5, column=5, padx=(5,10), pady=(0,10), sticky='ew')

# Medidas moderadoras de tráfego
mod_label = tb.Label(ind_labelframe,text='Moderação\nde Tráfego:', justify='right')
mod_label.grid(row=6, column=4, padx=(10,0), pady=(0,10), sticky='e')
mod_combobox_var = tk.StringVar()
mod_combobox = tb.Combobox(ind_labelframe, values=['', 'Sim', 'Não'], textvariable=mod_combobox_var, state='readonly',
                           width=20)
mod_combobox.grid(row=6, column=5, padx=(5,10), pady=(0,10), sticky='ew')

# Distância a pé ao terminal de transporte público
dist_label = tb.Label(ind_labelframe, text='Distância aos Pontos\nde Ônibus:', justify='right')
dist_label.grid(row=7, column=4, padx=(10,0), pady=(0,10), sticky='e')
dist_combobox_var = tk.StringVar()
dist_combobox = tb.Combobox(ind_labelframe, values=['', 'Menor que 500m', 'Entre 500m e 1000m', 'Maior que 1000m'],
                            textvariable=dist_combobox_var, state='readonly', width=20)
dist_combobox.grid(row=7, column=5, padx=(5,10), pady=(0,10), sticky='ew')

comboboxes = [
    larg_combobox_var,
    compr_combobox_var,
    long_incl_combobox_var,
    transv_incl_combobox_var,
    piso_combobox_var,
    desn_combobox_var,
    guia_combobox_var,
    grelha_combobox_var,

    sin_combobox_var,
    def_combobox_var,
    pcd_combobox_var,
    limp_combobox_var,
    arb_combobox_var,
    alt_combobox_var,
    lux_combobox_var,
    onibus_combobox_var,

    pav_combobox_var,
    obs_combobox_var,
    estac_combobox_var,
    vel_combobox_var,
    trav_combobox_var,
    tempo_combobox_var,
    mod_combobox_var,
    dist_combobox_var
]

indicadores_config = [
    {"nome": "Largura de Calçada", "var": larg_combobox_var, "chave": "larg", "original": "Largura da Calçada"},
    {"nome": "Comprimento de Calçada", "var": compr_combobox_var, "chave": "compr", "original": "Comprimento de Calçada"},
    {"nome": "Inclinação (Longitudinal)", "var": long_incl_combobox_var, "chave": "long", "original": "Inclinação Longitudinal"},
    {"nome": "Inclinação (Transversal)", "var": transv_incl_combobox_var, "chave": "transv", "original": "Inclinação Transversal"},
    {"nome": "Pavimentação", "var": piso_combobox_var, "chave": "piso", "original": "Pavimentação"},
    {"nome": "Desnível do Piso", "var": desn_combobox_var, "chave": "desn", "original": "Desnível do Piso"},
    {"nome": "Guia Rebaixada", "var": guia_combobox_var, "chave": "guia", "original": "Guia Rebaixada"},
    {"nome": "Grelha Pluvial", "var": grelha_combobox_var, "chave": "grelha", "original": "Grelha Pluvial"},

    {"nome": "Sinalização (Escolar)", "var": sin_combobox_var, "chave": "sin", "original": "Sinalização (Escolar)"},
    {"nome": "Sinalização (Deficiência Visual)", "var": def_combobox_var, "chave": "def", "original": "Sinalização (Deficiência Visual)"},
    {"nome": "Rampas (Deficiência Física)", "var": pcd_combobox_var, "chave": "pcd", "original": "Rampas (Deficiência Física)"},
    {"nome": "Lixeiras", "var": limp_combobox_var, "chave": "limp", "original": "Lixeiras"},
    {"nome": "Arborização", "var": arb_combobox_var, "chave": "arb", "original": "Arborização"},
    {"nome": "Altura Livre", "var": alt_combobox_var, "chave": "alt", "original": "Altura Livre"},
    {"nome": "Iluminação Noturna", "var": lux_combobox_var, "chave": "lux", "original": "Iluminação Noturna"},
    {"nome": "Pontos de Ônibus", "var": onibus_combobox_var, "chave": "onibus", "original": "Pontos de Ônibus"},

    {"nome": "Buracos", "var": pav_combobox_var, "chave": "bur", "original": "Buracos"},
    {"nome": "Obstrução da Calçada", "var": obs_combobox_var, "chave": "obs", "original": "Obstrução da Calçada"},
    {"nome": "Estacionamento na Calçada", "var": estac_combobox_var, "chave": "estac", "original": "Estacionamento na Calçada"},
    {"nome": "Velocidade da Via", "var": vel_combobox_var, "chave": "vel", "original": "Velocidade da Via"},
    {"nome": "Travessias", "var": trav_combobox_var, "chave": "trav", "original": "Travessias"},
    {"nome": "Tempo de Travessia", "var": tempo_combobox_var, "chave": "tempo", "original": "Tempo de Travessia"},
    {"nome": "Moderação de Tráfego", "var": mod_combobox_var, "chave": "mod", "original": "Moderação de Tráfego"},
    {"nome": "Distância aos Pontos de Ônibus", "var": dist_combobox_var, "chave": "dist", "original": "Distância aos Pontos de Ônibus"},
]

combobox_widgets = [
    larg_combobox,
    compr_combobox,
    long_incl_combobox,
    transv_incl_combobox,
    piso_combobox,
    desn_combobox,
    guia_combobox,
    grelha_combobox,

    sin_combobox,
    def_combobox,
    pcd_combobox,
    limp_combobox,
    arb_combobox,
    alt_combobox,
    lux_combobox,
    onibus_combobox,

    pav_combobox,
    obs_combobox,
    estac_combobox,
    vel_combobox,
    trav_combobox,
    tempo_combobox,
    mod_combobox,
    dist_combobox
]

for cb in combobox_widgets:
    cb.bind("<<ComboboxSelected>>", verificar_campos)

#---------------------------------------------- Widgets das Calçadas --------------------------------------------------#

# Label
end_label = tb.Frame(mainwindow)
end_label.grid(row=5, column=0, columnspan=3, sticky='ew')

#Exibir segmentos calculados
segm_text_label = tb.Label(end_label, text='Segmentos Calculados: ', justify='left')
segm_text_label.grid(row=0, column=0, padx=10, pady=(0,10), sticky="w")
selecionar_var = tk.StringVar()
selecionar_combobox = tb.Combobox(end_label, textvariable=selecionar_var, state="readonly", width=30)
selecionar_combobox.grid(row=0, column=1, padx=(0,10), pady=(0,10), sticky="ew")
selecionar_combobox.bind("<<ComboboxSelected>>", carregar_calculo)

#------------------------------------------------------- Loop ---------------------------------------------------------#

# Loop
mainwindow.protocol("WM_DELETE_WINDOW", sair)
mainwindow.mainloop()
