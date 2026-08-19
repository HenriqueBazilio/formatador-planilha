import math
import os
import queue
import re
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from xml.etree import ElementTree as ET

NS = {"ss": "urn:schemas-microsoft-com:office:spreadsheet"}
SUBCOLUNAS_PADRAO = ("Produzido", "Custo", "Comprado", "Desvio")
TITULO_JANELA = "Formatador de Planilha"
SUFIXO_SAIDA = " - Formatada.xlsx"


def normalizar_texto(texto):
    if texto is None:
        return ""
    return re.sub(r"\s+", " ", str(texto)).strip()


def caminho_saida_padrao(caminho_entrada):
    base, _ = os.path.splitext(caminho_entrada)
    return f"{base}{SUFIXO_SAIDA}"


def carregar_linhas(caminho_xls, status_callback=None):
    if status_callback:
        status_callback("Lendo arquivo")

    tree = ET.parse(caminho_xls)
    root = tree.getroot()

    worksheet = root.find("ss:Worksheet", NS)
    if worksheet is None:
        raise ValueError("Não encontrei a planilha no arquivo informado.")

    table = worksheet.find("ss:Table", NS)
    if table is None:
        raise ValueError("Não encontrei a tabela SpreadsheetML no arquivo informado.")

    idx_attr = f"{{{NS['ss']}}}Index"

    linhas = []
    for row in table.findall("ss:Row", NS):
        celulas_por_indice = {}
        indice_atual = 0
        for cell in row.findall("ss:Cell", NS):
            indice_declarado = cell.get(idx_attr)
            if indice_declarado is not None:
                indice_atual = int(indice_declarado)
            else:
                indice_atual += 1

            data = cell.find("ss:Data", NS)
            texto = normalizar_texto(data.text if data is not None else "")
            if texto:
                celulas_por_indice[indice_atual] = texto

        linhas.append(celulas_por_indice)

    return linhas


def numero(valor):
    if valor is None:
        return 0.0
    v = normalizar_texto(valor)
    if v == "" or v.upper() == "NAN":
        return 0.0

    # A maioria das células vem como ss:Type="Number" no padrão "2283428.01"
    # (ponto decimal, sem separador de milhar) e pode ser convertida direto.
    # Mas algumas colunas (ex.: "ACUMULADO PERÍODO") vêm como ss:Type="String"
    # já formatadas no padrão brasileiro "2.283.428,01" (ponto de milhar +
    # vírgula decimal). Sem tratar isso, "2.283.428,01" virava "2.283.428.01"
    # ao só trocar vírgula por ponto, o float() falhava e o valor virava 0.
    if "," in v and "." in v:
        v = v.replace(".", "").replace(",", ".")
    elif "," in v:
        v = v.replace(",", ".")

    try:
        return float(v)
    except ValueError:
        return 0.0


def interpretar_relatorio(linhas, status_callback=None):
    if status_callback:
        status_callback("Organizando dados")

    info_cabecalho = []

    idx_header1 = None
    idx_descricao = None
    for i, celulas in enumerate(linhas):
        if not celulas:
            continue
        achou = False
        for col, texto in celulas.items():
            if "Serviço" in texto and "Descri" in texto:
                idx_header1 = i
                idx_descricao = col
                achou = True
                break
        if achou:
            break
        textos = [v for _, v in sorted(celulas.items())]
        info_cabecalho.append(" ".join(textos))

    if idx_header1 is None:
        raise ValueError(
            "Não encontrei a linha de cabeçalho 'Serviço - Descrição'. O layout do relatório pode ter mudado."
        )

    # Períodos: qualquer célula do cabeçalho 1 que não seja a própria coluna de descrição,
    # identificada pela COLUNA REAL (não pela posição na lista).
    periodos_por_col = {
        col: texto for col, texto in linhas[idx_header1].items() if col != idx_descricao
    }
    colunas_periodo_ordenadas = sorted(periodos_por_col.keys())
    periodos = [periodos_por_col[c] for c in colunas_periodo_ordenadas]

    idx_header2 = idx_header1 + 1
    while idx_header2 < len(linhas) and not linhas[idx_header2]:
        idx_header2 += 1
    if idx_header2 >= len(linhas):
        raise ValueError("Não encontrei a linha de sub-colunas do relatório.")

    subcolunas_por_col = linhas[idx_header2]
    colunas_valores_ordenadas = sorted(subcolunas_por_col.keys())
    largura_dados = len(colunas_valores_ordenadas)
    if largura_dados == 0 or largura_dados % len(SUBCOLUNAS_PADRAO) != 0:
        raise ValueError(f"Não consegui interpretar as sub-colunas (encontrei {largura_dados}).")

    n_grupos = largura_dados // len(SUBCOLUNAS_PADRAO)
    # Agrupa as colunas reais de valores em blocos de 4 (Produzido, Custo, Comprado, Desvio)
    # por período, na ordem em que aparecem na planilha (a distância entre colunas pode
    # variar por causa de colunas espaçadoras mescladas, então não dá pra assumir passo fixo).
    grupos_colunas_valores = [
        colunas_valores_ordenadas[k : k + len(SUBCOLUNAS_PADRAO)]
        for k in range(0, largura_dados, len(SUBCOLUNAS_PADRAO))
    ]

    if len(periodos) != n_grupos:
        periodos = periodos[:n_grupos] + [f"Período {k + 1}" for k in range(len(periodos), n_grupos)]

    linhas_dados_brutas = linhas[idx_header2 + 1 :]

    # Descobre em quais colunas reais ficam "Seção" e "Código", observando onde os dados
    # de fato aparecem nas linhas (a célula de Seção some do XML quando está vazia, então
    # não dá pra confiar em contar quantas colunas sobraram antes da Descrição).
    contagem_rotulos = {}
    for celulas in linhas_dados_brutas:
        for col in celulas:
            if col < idx_descricao:
                contagem_rotulos[col] = contagem_rotulos.get(col, 0) + 1

    idx_codigo = None
    idx_secao = None
    if contagem_rotulos:
        idx_codigo = max(contagem_rotulos, key=lambda c: (contagem_rotulos[c], c))
        candidatos_secao = [c for c in contagem_rotulos if c < idx_codigo]
        if candidatos_secao:
            idx_secao = min(candidatos_secao)

    return info_cabecalho, periodos, idx_secao, idx_codigo, idx_descricao, grupos_colunas_valores, linhas_dados_brutas


def montar_linhas_de_dados(
    linhas_brutas, idx_secao, idx_codigo, idx_descricao, grupos_colunas_valores, status_callback=None
):
    if status_callback:
        status_callback("Organizando dados")

    registros = []
    for celulas in linhas_brutas:
        if not celulas:
            continue

        secao = celulas.get(idx_secao, "") if idx_secao is not None else ""
        codigo = celulas.get(idx_codigo, "") if idx_codigo is not None else ""
        descricao = celulas.get(idx_descricao, "")

        valores_num = [
            numero(celulas.get(col, "")) for grupo in grupos_colunas_valores for col in grupo
        ]

        if not secao and not codigo and not descricao and not any(valores_num):
            continue

        registros.append((normalizar_texto(secao), normalizar_texto(codigo), normalizar_texto(descricao), valores_num))

    return registros


def estimar_altura_linha(valor_texto, largura_coluna, minimo=15, maximo=90):
    if not valor_texto:
        return minimo
    texto = str(valor_texto)
    linhas = texto.splitlines() or [texto]
    maior = max(len(linha) for linha in linhas)
    largura_util = max(8, largura_coluna)
    estimativa = max(len(linhas), math.ceil(maior / max(1, largura_util - 2)))
    return min(maximo, max(minimo, estimativa * 15))


def aplicar_dimensoes(ws, n_colunas_totais, linha_inicial_dados, linha_final_dados):
    from openpyxl.utils import get_column_letter

    larguras = {1: 10, 2: 14, 3: 52}
    for c in range(4, n_colunas_totais + 1):
        larguras[c] = 13

    for row in ws.iter_rows(min_row=1, max_row=linha_final_dados, max_col=n_colunas_totais):
        for cell in row:
            if cell.value in (None, ""):
                continue
            texto = str(cell.value)
            linhas_texto = texto.splitlines() or [texto]
            maior_linha = max(len(linha) for linha in linhas_texto)
            largura_sugerida = maior_linha + 2
            coluna = cell.column
            if coluna == 3:
                largura_sugerida = min(max(larguras[coluna], largura_sugerida), 60)
            elif coluna >= 4:
                largura_sugerida = min(max(larguras[coluna], largura_sugerida), 15)
            else:
                largura_sugerida = min(max(larguras[coluna], largura_sugerida), 20)
            larguras[coluna] = max(larguras[coluna], largura_sugerida)

    for coluna, largura in larguras.items():
        ws.column_dimensions[get_column_letter(coluna)].width = largura

    for linha in range(linha_inicial_dados, linha_final_dados + 1):
        maior_altura = 15
        for coluna in range(1, n_colunas_totais + 1):
            valor = ws.cell(row=linha, column=coluna).value
            if valor in (None, ""):
                continue
            largura = larguras.get(coluna, 12)
            if coluna >= 4:
                largura = 13
            altura = estimar_altura_linha(valor, largura, minimo=15, maximo=90)
            maior_altura = max(maior_altura, altura)
        ws.row_dimensions[linha].height = maior_altura


def escrever_xlsx(caminho_saida, info_cabecalho, periodos, registros, status_callback=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    if status_callback:
        status_callback("Aplicando formatação")

    wb = Workbook()
    ws = wb.active
    ws.title = "Produção x Custo"

    FONTE = "Arial"
    fonte_titulo = Font(name=FONTE, size=12, bold=True)
    fonte_info = Font(name=FONTE, size=9)
    fonte_cab = Font(name=FONTE, size=9, bold=True, color="FFFFFF")
    fonte_secao = Font(name=FONTE, size=9, bold=True)
    fonte_normal = Font(name=FONTE, size=9)

    preenchimento_cab = PatternFill("solid", fgColor="1F4E78")
    preenchimento_secao = PatternFill("solid", fgColor="D9EAF7")

    centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    esquerda = Alignment(horizontal="left", vertical="center", wrap_text=True)

    fina = Side(style="thin", color="9E9E9E")
    borda = Border(left=fina, right=fina, top=fina, bottom=fina)

    n_colunas_totais = 3 + len(periodos) * len(SUBCOLUNAS_PADRAO)

    linha_atual = 1
    for texto in info_cabecalho:
        cel = ws.cell(row=linha_atual, column=1, value=texto)
        cel.font = fonte_titulo if linha_atual == 1 or "CONSTRUTORA" in texto.upper() else fonte_info
        cel.alignment = centro
        ws.merge_cells(start_row=linha_atual, start_column=1, end_row=linha_atual, end_column=n_colunas_totais)
        for col in range(1, n_colunas_totais + 1):
            ws.cell(row=linha_atual, column=col).border = borda
        linha_atual += 1

    linha_atual += 1

    linha_header1 = linha_atual
    linha_header2 = linha_atual + 1

    ws.cell(row=linha_header1, column=1, value="Seção")
    ws.merge_cells(start_row=linha_header1, start_column=1, end_row=linha_header2, end_column=1)
    ws.cell(row=linha_header1, column=2, value="Código")
    ws.merge_cells(start_row=linha_header1, start_column=2, end_row=linha_header2, end_column=2)
    ws.cell(row=linha_header1, column=3, value="Serviço - Descrição")
    ws.merge_cells(start_row=linha_header1, start_column=3, end_row=linha_header2, end_column=3)

    col = 4
    for periodo in periodos:
        ws.cell(row=linha_header1, column=col, value=periodo)
        ws.merge_cells(start_row=linha_header1, start_column=col, end_row=linha_header1, end_column=col + 3)
        for j, sub in enumerate(SUBCOLUNAS_PADRAO):
            ws.cell(row=linha_header2, column=col + j, value=sub)
        col += 4

    for r in (linha_header1, linha_header2):
        for c in range(1, n_colunas_totais + 1):
            cel = ws.cell(row=r, column=c)
            if cel.value is not None:
                cel.font = fonte_cab
                cel.fill = preenchimento_cab
                cel.alignment = centro
                cel.border = borda

    linha_atual = linha_header2 + 1

    for secao, codigo, descricao, valores in registros:
        eh_secao = bool(secao) or (codigo == "" and descricao and not any(valores))
        descricao_longa = len(descricao) > 45 or "\n" in descricao

        cel_secao = ws.cell(row=linha_atual, column=1, value=secao or None)
        cel_secao.alignment = centro
        cel_codigo = ws.cell(row=linha_atual, column=2, value=codigo or None)
        cel_codigo.alignment = centro
        cel_desc = ws.cell(row=linha_atual, column=3, value=descricao or None)
        cel_desc.alignment = esquerda if descricao_longa else centro

        for j, val in enumerate(valores):
            cel = ws.cell(row=linha_atual, column=4 + j, value=val)
            cel.number_format = '#,##0.00;[RED]-#,##0.00;"-"'
            cel.alignment = centro

        fonte_linha = fonte_secao if eh_secao else fonte_normal
        preench_linha = preenchimento_secao if eh_secao else None
        for c in range(1, n_colunas_totais + 1):
            cel = ws.cell(row=linha_atual, column=c)
            cel.font = fonte_linha
            cel.border = borda
            if preench_linha:
                cel.fill = preench_linha

        linha_atual += 1

    linha_final_dados = max(linha_header2, linha_atual - 1)
    aplicar_dimensoes(ws, n_colunas_totais, linha_header2 + 1, linha_final_dados)

    ws.freeze_panes = ws.cell(row=linha_header2 + 1, column=4)
    ws.sheet_view.showGridLines = False

    if status_callback:
        status_callback("Salvando arquivo")
    wb.save(caminho_saida)


def processar_planilha(caminho_entrada, status_callback=None, progress_callback=None):
    status_callback = status_callback or (lambda texto: None)
    progress_callback = progress_callback or (lambda valor: None)

    progress_callback(5)
    linhas = carregar_linhas(caminho_entrada, status_callback=status_callback)
    progress_callback(30)

    info_cabecalho, periodos, idx_secao, idx_codigo, idx_descricao, grupos_colunas_valores, linhas_brutas = (
        interpretar_relatorio(linhas, status_callback=status_callback)
    )
    registros = montar_linhas_de_dados(
        linhas_brutas, idx_secao, idx_codigo, idx_descricao, grupos_colunas_valores, status_callback=status_callback
    )
    progress_callback(65)

    caminho_saida = caminho_saida_padrao(caminho_entrada)
    escrever_xlsx(caminho_saida, info_cabecalho, periodos, registros, status_callback=status_callback)
    progress_callback(100)
    return caminho_saida


def abrir_arquivo(caminho_arquivo):
    if not caminho_arquivo or not os.path.exists(caminho_arquivo):
        raise FileNotFoundError("Arquivo formatado não encontrado.")
    os.startfile(caminho_arquivo)


class AplicativoFormatacao:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title(TITULO_JANELA)
        self.root.minsize(860, 430)
        self.root.configure(bg="#EEF3F8")

        self.arquivo_var = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="Selecione uma planilha .xls para começar.")
        self.progresso_var = tk.DoubleVar(value=0)
        self.arquivo_formatado = None
        self.processando = False
        self.fila_eventos = queue.Queue()

        self._configurar_estilo()
        self._montar_interface()
        self.root.after(100, self._processar_eventos)

    def _configurar_estilo(self):
        estilo = ttk.Style(self.root)
        try:
            estilo.theme_use("clam")
        except tk.TclError:
            pass

        estilo.configure("App.TFrame", background="#EEF3F8")
        estilo.configure("Card.TFrame", background="#FFFFFF")
        estilo.configure("Header.TFrame", background="#123B63")
        estilo.configure("HeaderTitle.TLabel", background="#123B63", foreground="#FFFFFF", font=("Segoe UI", 18, "bold"))
        estilo.configure("HeaderSub.TLabel", background="#123B63", foreground="#D8E6F2", font=("Segoe UI", 10))
        estilo.configure("SectionTitle.TLabel", background="#FFFFFF", foreground="#123B63", font=("Segoe UI", 10, "bold"))
        estilo.configure("Body.TLabel", background="#FFFFFF", foreground="#243447", font=("Segoe UI", 10))
        estilo.configure("Path.TEntry", fieldbackground="#F8FAFC", foreground="#243447", padding=8)
        estilo.configure("Primary.TButton", font=("Segoe UI", 10, "bold"), padding=(16, 10))
        estilo.configure("Secondary.TButton", font=("Segoe UI", 10), padding=(14, 10))
        estilo.configure("Status.TLabel", background="#EEF3F8", foreground="#243447", font=("Segoe UI", 10))
        estilo.configure("TProgressbar", thickness=18)
        estilo.map(
            "Primary.TButton",
            foreground=[("disabled", "#A5B6C7"), ("!disabled", "#FFFFFF")],
            background=[("disabled", "#CAD5E2"), ("!disabled", "#1F5C99")],
        )
        estilo.map(
            "Secondary.TButton",
            foreground=[("disabled", "#A5B6C7"), ("!disabled", "#17324D")],
            background=[("disabled", "#E2E8F0"), ("!disabled", "#EAF1F7")],
        )

    def _montar_interface(self):
        painel_principal = ttk.Frame(self.root, style="App.TFrame", padding=18)
        painel_principal.pack(fill="both", expand=True)

        cabecalho = ttk.Frame(painel_principal, style="Header.TFrame", padding=(20, 18))
        cabecalho.pack(fill="x")
        ttk.Label(cabecalho, text="Formatador de Planilha", style="HeaderTitle.TLabel").pack(anchor="w")
        ttk.Label(
            cabecalho,
            text="Selecione um arquivo SpreadsheetML .xls, processe e abra o resultado formatado.",
            style="HeaderSub.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        card = ttk.Frame(painel_principal, style="Card.TFrame", padding=18)
        card.pack(fill="both", expand=True, pady=(16, 0))

        ttk.Label(card, text="Arquivo de entrada", style="SectionTitle.TLabel").pack(anchor="w")
        ttk.Label(card, text="Escolha a planilha exportada pelo sistema da empresa.", style="Body.TLabel").pack(anchor="w", pady=(2, 12))

        linha_arquivo = ttk.Frame(card, style="Card.TFrame")
        linha_arquivo.pack(fill="x")
        self.entrada_arquivo = ttk.Entry(linha_arquivo, textvariable=self.arquivo_var, style="Path.TEntry", state="readonly")
        self.entrada_arquivo.pack(side="left", fill="x", expand=True)
        ttk.Button(linha_arquivo, text="Selecionar Planilha", command=self.selecionar_arquivo, style="Primary.TButton").pack(side="left", padx=(10, 0))

        self.botao_formatar = ttk.Button(card, text="Formatar Planilha", command=self.iniciar_processamento, style="Primary.TButton")
        self.botao_formatar.pack(anchor="w", pady=(16, 0))

        progresso_area = ttk.Frame(card, style="Card.TFrame")
        progresso_area.pack(fill="x", pady=(22, 0))
        self.barra_progresso = ttk.Progressbar(progresso_area, variable=self.progresso_var, maximum=100, mode="determinate")
        self.barra_progresso.pack(fill="x")
        self.label_status = ttk.Label(progresso_area, textvariable=self.status_var, style="Status.TLabel")
        self.label_status.pack(anchor="w", pady=(8, 0))

        rodape = ttk.Frame(card, style="Card.TFrame")
        rodape.pack(fill="x", pady=(18, 0))
        self.botao_abrir = ttk.Button(rodape, text="Abrir Arquivo Formatado", command=self.abrir_resultado, style="Secondary.TButton", state="disabled")
        self.botao_abrir.pack(side="left")

        self.label_observacao = ttk.Label(
            rodape,
            text="O arquivo será salvo automaticamente na mesma pasta do original.",
            style="Body.TLabel",
        )
        self.label_observacao.pack(side="left", padx=(14, 0))

        self._atualizar_estados()

    def _atualizar_estados(self):
        arquivo_selecionado = bool(self.arquivo_var.get().strip())
        if self.processando:
            self.botao_formatar.configure(state="disabled")
            self.botao_abrir.configure(state="disabled")
        else:
            self.botao_formatar.configure(state="normal" if arquivo_selecionado else "disabled")
            self.botao_abrir.configure(state="normal" if self.arquivo_formatado and os.path.exists(self.arquivo_formatado) else "disabled")

    def selecionar_arquivo(self):
        caminho = filedialog.askopenfilename(
            parent=self.root,
            title="Selecionar planilha",
            filetypes=[("Planilhas SpreadsheetML", "*.xls"), ("Todos os arquivos", "*.*")],
        )
        if not caminho:
            return
        self.arquivo_var.set(caminho)
        self.arquivo_formatado = None
        self.progresso_var.set(0)
        self.status_var.set("Arquivo selecionado. Pronto para formatar.")
        self._atualizar_estados()

    def iniciar_processamento(self):
        caminho = self.arquivo_var.get().strip()
        if not caminho:
            messagebox.showwarning(TITULO_JANELA, "Selecione um arquivo .xls antes de formatar.", parent=self.root)
            return
        if not os.path.exists(caminho):
            messagebox.showerror(TITULO_JANELA, "O arquivo selecionado não foi encontrado.", parent=self.root)
            return

        self.processando = True
        self.arquivo_formatado = None
        self.progresso_var.set(0)
        self.status_var.set("Iniciando processamento...")
        self._atualizar_estados()

        thread = threading.Thread(target=self._executar_processamento, args=(caminho,), daemon=True)
        thread.start()

    def _executar_processamento(self, caminho):
        def status_callback(texto):
            self.fila_eventos.put(("status", texto))

        def progresso_callback(valor):
            self.fila_eventos.put(("progresso", valor))

        try:
            caminho_saida = processar_planilha(caminho, status_callback=status_callback, progress_callback=progresso_callback)
            self.fila_eventos.put(("sucesso", caminho_saida))
        except Exception as exc:
            self.fila_eventos.put(("erro", str(exc)))

    def _processar_eventos(self):
        try:
            while True:
                tipo, valor = self.fila_eventos.get_nowait()
                if tipo == "status":
                    self.status_var.set(valor)
                elif tipo == "progresso":
                    self.progresso_var.set(float(valor))
                elif tipo == "sucesso":
                    self.processando = False
                    self.arquivo_formatado = valor
                    self.progresso_var.set(100)
                    self.status_var.set("Concluído com sucesso.")
                    self._atualizar_estados()
                    messagebox.showinfo(TITULO_JANELA, f"Arquivo gerado com sucesso:\n{valor}", parent=self.root)
                elif tipo == "erro":
                    self.processando = False
                    self.progresso_var.set(0)
                    self.status_var.set("Falha no processamento.")
                    self._atualizar_estados()
                    messagebox.showerror(TITULO_JANELA, valor, parent=self.root)
        except queue.Empty:
            pass
        self.root.after(100, self._processar_eventos)

    def abrir_resultado(self):
        try:
            abrir_arquivo(self.arquivo_formatado)
        except Exception as exc:
            messagebox.showerror(TITULO_JANELA, str(exc), parent=self.root)

    def executar(self):
        self.root.mainloop()


def executar_modo_console(caminho_entrada):
    def status_callback(texto):
        print(texto)

    def progresso_callback(valor):
        print(f"Progresso: {valor:.0f}%")

    caminho_saida = processar_planilha(caminho_entrada, status_callback=status_callback, progress_callback=progresso_callback)
    print(f"Arquivo gerado: {caminho_saida}")


def main():
    if len(sys.argv) > 1:
        executar_modo_console(sys.argv[1])
        return
    AplicativoFormatacao().executar()


if __name__ == "__main__":
    main()