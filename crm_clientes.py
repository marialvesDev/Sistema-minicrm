import customtkinter as ctk
from tkinter import ttk, messagebox
import openpyxl
import os
import subprocess
import platform

# ================= CONFIG ================= #

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("dark-blue")

FILE_NAME = "clientes.xlsx"

CAMPOS = [
    "Nome",
    "Marca",
    "Categoria",
    "Telefone",
    "Cidade",
    "Estado",
    "Status"
]

# ================= EXCEL ================= #

def criar_arquivo():
    if not os.path.exists(FILE_NAME):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(CAMPOS)
        wb.save(FILE_NAME)

def ler_dados():
    wb = openpyxl.load_workbook(FILE_NAME)
    ws = wb.active
    return list(ws.iter_rows(values_only=True))[1:]

def salvar_tudo(dados):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(CAMPOS)
    for d in dados:
        ws.append(d)
    wb.save(FILE_NAME)

# ================= FUNÇÕES ================= #

cliente_editando = None

def atualizar_tabela(lista=None):
    for item in tree.get_children():
        tree.delete(item)

    dados = lista if lista else ler_dados()

    for row in dados:
        tree.insert("", "end", values=row)

def salvar_cliente():
    global cliente_editando

    nome = entry_nome.get()
    telefone = entry_telefone.get()

    if not nome or not telefone:
        messagebox.showwarning("Atenção", "Nome e Telefone são obrigatórios!")
        return

    novo = (
        nome,
        entry_marca.get(),
        combo_categoria.get(),
        telefone,
        entry_cidade.get(),
        entry_estado.get(),
        combo_status.get()
    )

    dados = ler_dados()

    if cliente_editando is not None:
        dados[cliente_editando] = novo
        cliente_editando = None
    else:
        dados.append(novo)

    salvar_tudo(dados)
    atualizar_tabela()
    limpar_campos()

    messagebox.showinfo("Sucesso", "Cliente salvo!")

def selecionar_cliente(event):
    global cliente_editando

    item = tree.selection()
    if not item:
        return

    cliente_editando = tree.index(item)

    valores = tree.item(item, "values")

    limpar_campos()

    entry_nome.insert(0, valores[0])
    entry_marca.insert(0, valores[1])
    combo_categoria.set(valores[2])
    entry_telefone.insert(0, valores[3])
    entry_cidade.insert(0, valores[4])
    entry_estado.insert(0, valores[5])
    combo_status.set(valores[6])

def deletar_cliente():
    item = tree.selection()
    if not item:
        messagebox.showwarning("Atenção", "Selecione um cliente!")
        return

    index = tree.index(item)

    dados = ler_dados()
    del dados[index]

    salvar_tudo(dados)
    atualizar_tabela()

def limpar_campos():
    global cliente_editando
    cliente_editando = None

    entry_nome.delete(0, "end")
    entry_marca.delete(0, "end")
    entry_telefone.delete(0, "end")
    entry_cidade.delete(0, "end")
    entry_estado.delete(0, "end")
    combo_categoria.set("")
    combo_status.set("")

def buscar():
    termo = entry_busca.get().lower()
    dados = ler_dados()

    filtrado = [d for d in dados if termo in d[0].lower()]
    atualizar_tabela(filtrado)

def filtrar():
    status = combo_filtro.get()
    dados = ler_dados()

    filtrado = [d for d in dados if d[6] == status]
    atualizar_tabela(filtrado)

def abrir_planilha():
    caminho = os.path.abspath(FILE_NAME)

    try:
        if platform.system() == "Windows":
            os.startfile(caminho)
        elif platform.system() == "Darwin":
            subprocess.call(["open", caminho])
        else:
            subprocess.call(["xdg-open", caminho])
    except:
        messagebox.showerror("Erro", "Não foi possível abrir o arquivo.")

# ================= INTERFACE ================= #

app = ctk.CTk()
app.title("CRM de Clientes")
app.geometry("1100x600")

frame_form = ctk.CTkFrame(app)
frame_form.pack(fill="x", padx=10, pady=10)

def criar_campo(texto, coluna):
    ctk.CTkLabel(frame_form, text=texto).grid(row=0, column=coluna, padx=5)
    entry = ctk.CTkEntry(frame_form, width=140)
    entry.grid(row=1, column=coluna, padx=5)
    return entry

entry_nome = criar_campo("Nome", 0)
entry_marca = criar_campo("Marca", 1)
entry_telefone = criar_campo("Telefone", 2)
entry_cidade = criar_campo("Cidade", 3)
entry_estado = criar_campo("Estado", 4)

combo_categoria = ctk.CTkComboBox(frame_form, values=[
    "White Label",
    "Private Label Catalogo",
    "Desenvolvimento"
])
combo_categoria.grid(row=1, column=5, padx=5)

combo_status = ctk.CTkComboBox(frame_form, values=[
    "Novo Cliente",
    "Orçamento enviado",
    "Negociando",
    "Fechado",
    "Sem resposta"
])
combo_status.grid(row=1, column=6, padx=5)

# BOTÕES
frame_btn = ctk.CTkFrame(app)
frame_btn.pack(fill="x", padx=10)

ctk.CTkButton(frame_btn, text="Salvar", command=salvar_cliente).pack(side="left", padx=5)
ctk.CTkButton(frame_btn, text="Limpar", command=limpar_campos).pack(side="left", padx=5)
ctk.CTkButton(frame_btn, text="Deletar", command=deletar_cliente).pack(side="left", padx=5)
ctk.CTkButton(frame_btn, text="Abrir Planilha", command=abrir_planilha).pack(side="right", padx=5)

# BUSCA / FILTRO
frame_filtro = ctk.CTkFrame(app)
frame_filtro.pack(fill="x", padx=10, pady=5)

entry_busca = ctk.CTkEntry(frame_filtro, placeholder_text="Buscar por nome")
entry_busca.pack(side="left", padx=5)

ctk.CTkButton(frame_filtro, text="Buscar", command=buscar).pack(side="left")

combo_filtro = ctk.CTkComboBox(frame_filtro, values=[
    "Novo Cliente",
    "Orçamento enviado",
    "Negociando",
    "Fechado",
    "Sem resposta"
])
combo_filtro.pack(side="left", padx=5)

ctk.CTkButton(frame_filtro, text="Filtrar", command=filtrar).pack(side="left")
ctk.CTkButton(frame_filtro, text="Mostrar Todos", command=atualizar_tabela).pack(side="left")

# TABELA
frame_tabela = ctk.CTkFrame(app)
frame_tabela.pack(fill="both", expand=True, padx=10, pady=10)

tree = ttk.Treeview(frame_tabela, columns=CAMPOS, show="headings")

for col in CAMPOS:
    tree.heading(col, text=col)
    tree.column(col, anchor="center")

tree.pack(fill="both", expand=True)

tree.bind("<<TreeviewSelect>>", selecionar_cliente)

# INIT
criar_arquivo()
atualizar_tabela()

app.mainloop()

 