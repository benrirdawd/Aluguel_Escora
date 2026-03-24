from tkinter import *
from PIL import Image, ImageTk
import time
import sqlite3
import winsound 

import os
import shutil
import threading
from tkinter import filedialog, messagebox
from datetime import datetime, timedelta
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import mm
import tempfile
import webbrowser
import io
import sys
from email.message import EmailMessage
import smtplib
from ctypes import windll
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import subprocess

# Caminho do banco
db_path = os.path.expanduser("~/Documents/alugueis/backup/banco_local.db")

# Garante que a pasta existe
os.makedirs(os.path.dirname(db_path), exist_ok=True)

# Verifica se o arquivo já existe
criar_tabelas = not os.path.exists(db_path)

# Conecta ao banco (cria se não existir)
conn = sqlite3.connect(db_path)
cursor = conn.cursor()

# Definindo todos os temas
temas = {
    "Padrão": {
        "bg_hover_icon": "#c4c4c4", "txt_select_icon": "black", "txt_icon": "white",
        "bg_sidebar": "#7a7a7a", "bg_main": "#f0f0f0",
        "txt_entry": "#f6f4f4", "bg_entry": "#383838", "txt_placeholder_entry": "gray",
        "txt_select_entry": "#b0b0b0", "bg_select_entry": "#5a5a5a",
        "bg_bt_tiny": "#cccccc", "txt_bt_tiny": "#333333",
        "bg_bt_big": "#4a4a4a", "txt_bt_big": "white",
        "wh": "white"
    },
    "Dark Blue": {
        "bg_hover_icon": "#3a4f63", "txt_select_icon": "white", "txt_icon": "white",
        "bg_sidebar": "#2a3947", "bg_main": "#e0e6ed",
        "txt_entry": "#f0f4f7", "bg_entry": "#1f2b36", "txt_placeholder_entry": "#7d8a96",
        "txt_select_entry": "#a8b4c4", "bg_select_entry": "#34495e",
        "bg_bt_tiny": "#5c6b7c", "txt_bt_tiny": "white",
        "bg_bt_big": "#1c2833", "txt_bt_big": "white",
        "wh": "white"
    }, 
    "Beige & Coffee": {
        "bg_hover_icon": "#d8c3a5", "txt_select_icon": "black", "txt_icon": "white",
        "bg_sidebar": "#a67c52", "bg_main": "#f5f0e1",
        "txt_entry": "#fefefe", "bg_entry": "#7e5a3c", "txt_placeholder_entry": "#b9a38d",
        "txt_select_entry": "#d4b59e", "bg_select_entry": "#a67c52",
        "bg_bt_tiny": "#d6bfa7", "txt_bt_tiny": "#5b3924",
        "bg_bt_big": "#5b3924", "txt_bt_big": "white",
        "wh": "white"
    },
    "Verde Floresta": {
        "bg_hover_icon": "#6d9773", "txt_select_icon": "white", "txt_icon": "white",
        "bg_sidebar": "#355e3b", "bg_main": "#e8f5e9",
        "txt_entry": "#e0f2f1", "bg_entry": "#264d30", "txt_placeholder_entry": "#80b292",
        "txt_select_entry": "#a5d6a7", "bg_select_entry": "#4caf50",
        "bg_bt_tiny": "#81c784", "txt_bt_tiny": "#1b5e20",
        "bg_bt_big": "#2e7d32", "txt_bt_big": "white",
        "wh": "white"
    },
    "Dark Elegant": {
        "bg_hover_icon": "#444444", "txt_select_icon": "white", "txt_icon": "#d3d3d3",
        "bg_sidebar": "#1e1e1e", "bg_main": "#2b2b2b",
        "txt_entry": "#ffffff", "bg_entry": "#121212", "txt_placeholder_entry": "#888888",
        "txt_select_entry": "#b0b0b0", "bg_select_entry": "#333333",
        "bg_bt_tiny": "#3a3a3a", "txt_bt_tiny": "white",
        "bg_bt_big": "#555555", "txt_bt_big": "white",
        "wh": "white"
    }
}

# Tema atual
tema_atual = temas["Padrão"]

if criar_tabelas:
    # Criação da tabela de clientes
    cursor.execute("""
        CREATE TABLE clientes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome TEXT NOT NULL,
            telefone TEXT,
            endereco TEXT,
            observacoes TEXT
        );
    """)

    # Criação da tabela de alugueis
    cursor.execute("""
        CREATE TABLE alugueis (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cliente_id INTEGER,
            data_inicio TEXT,
            data_prevista TEXT,

            quantidade INTEGER,      -- ANDAIME ou ESCORA
            sub_item1 INTEGER,       -- ANDAIME: Plataforma | ESCORA: 3,6
            sub_item2 INTEGER,       -- ANDAIME: Trava      | ESCORA: 4
            sub_item3 INTEGER,       -- ANDAIME: Rodízio    | ESCORA: NULL

            total REAL,
            estado_pagamento INTEGER,
            observacoes TEXT,
            item TEXT,

            FOREIGN KEY(cliente_id) REFERENCES clientes(id)
        );
    """)

    print("Banco de dados criado com sucesso!")
    conn.commit()

largura = 1000
altura = 700

last_update_time = 0
modo_edicao = False
id_em_edicao = None
backup_intervalo_horas = 8
ultimo_backup = None

backup_dir = os.path.expanduser("~/Documents/alugueis/backup")
ultimo_backup_path = os.path.join(backup_dir, "ultimo_backup.txt")

CAMINHO_BACKUP = os.path.expanduser("~/Documents/alugueis/backup")
CAMINHO_ALUGUEIS = os.path.expanduser("~/Documents/alugueis")
CAMINHO_ARQUIVO_REGISTRO = os.path.join(CAMINHO_ALUGUEIS, "ultimo_email.txt")

def formatar_data(event, entry):
    texto = entry.get()

    # Permite apenas números e barra
    permitido = ''.join(c for c in texto if c.isdigit() or c == '/')

    if texto != permitido:
        entry.delete(0, END)
        entry.insert(0, permitido)

def corrigir_valor(event, entry):
    texto = entry.get()

    # Trocar vírgula por ponto
    texto = texto.replace(".", ",")

    # Permitir apenas números e um ponto
    novo_texto = ""
    ponto_usado = False
    for c in texto:
        if c.isdigit():
            novo_texto += c
        elif c == "," and not ponto_usado:
            novo_texto += c
            ponto_usado = True

    entry.delete(0, END)
    entry.insert(0, novo_texto)

def preencher_data_hoje(entry):
    hoje = datetime.today()
    entry.delete(0, END)
    entry.insert(0, hoje.strftime("%d/%m/%Y"))

def criar_pasta_backup():
    caminho = os.path.expanduser("~/Documents/alugueis/backup")
    if not os.path.exists(caminho):
        os.makedirs(caminho)
    return caminho

def gerar_backup():
    global ultimo_backup
    try:
        # Caminho completo do banco original
        caminho_banco = os.path.expanduser("~/Documents/alugueis/backup/banco_local.db")

        # Verifica se o banco existe
        if not os.path.exists(caminho_banco):
            print("Erro: banco_local.db não encontrado!")
            return

        caminho_backup = criar_pasta_backup()
        timestamp = datetime.now().strftime("%d-%m-%Y_%H-%M-%S")
        nome_backup = f"backup_{timestamp}.db"
        destino = os.path.join(caminho_backup, nome_backup)

        shutil.copy(caminho_banco, destino)

        label_backup_atual.config(text=f"Backup {datetime.now().strftime('%d/%m/%Y - %H:%M')}")
        ultimo_backup = datetime.now()

        print(f"Backup criado em: {destino}")
        return destino  # <-- Adicione esta linha

    except Exception as e:
        print(f"Erro ao criar backup: {e}")

def selecionar_backup(event=None):
    global conexao, cursor

    arquivo_selecionado = filedialog.askopenfilename(
        initialdir=os.path.expanduser("~/Documents/alugueis/backup"),
        title="Selecione um backup",
        filetypes=(("Arquivos de backup", "*.db"), ("Todos os arquivos", "*.*"))
    )

    if arquivo_selecionado:
        try:
            destino = os.path.expanduser("~/Documents/alugueis/backup/banco_local.db")
            shutil.copy2(arquivo_selecionado, destino)

            # FECHAR banco antigo
            try:
                conexao.close()
            except:
                pass

            # ABRIR banco novo
            conexao = sqlite3.connect(destino)
            cursor = conexao.cursor()

            # Atualizar ID de aluguel e outras informações
            atualizar_proximo_id_aluguel()

            nome_arquivo = os.path.basename(arquivo_selecionado)
            label_backup_atual.config(text=f"Backup selecionado: {nome_arquivo}")

            messagebox.showinfo("Backup Restaurado", "Backup restaurado com sucesso!")

        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao restaurar backup: {e}")

def enviar_email_com_backup(caminho_arquivo):
    try:
        msg = EmailMessage()
        msg["Subject"] = "Backup Automático - Sistema de Aluguel"
        msg["From"] = "" #nop
        msg["To"] =  "" #nan
        msg.set_content("Segue em anexo o backup automático realizado.")

        with open(caminho_arquivo, "rb") as f:
            conteudo = f.read()
            nome_arquivo = os.path.basename(caminho_arquivo)
            msg.add_attachment(conteudo, maintype="application", subtype="zip", filename=nome_arquivo)

        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
            smtp.login() #Não vou upar no git informação privada :)
            smtp.send_message(msg)

        print("E-mail com backup enviado com sucesso.")

        with open(CAMINHO_ARQUIVO_REGISTRO, "w") as f:
            f.write(datetime.now().isoformat())

    except Exception as e:
        print(f"Erro ao enviar e-mail: {e}")

def verificar_backup_automatico():
    try:
        arquivos = [f for f in os.listdir(CAMINHO_BACKUP) if f.startswith("backup_") and f.endswith(".db")]
        if not arquivos:
            caminho_backup = gerar_backup()
        else:
            mais_recente = max(arquivos, key=lambda f: datetime.strptime(f[7:-3], "%d-%m-%Y_%H-%M-%S"))
            data_backup = datetime.strptime(mais_recente[7:-3], "%d-%m-%Y_%H-%M-%S")
            horas_passadas = (datetime.now() - data_backup).total_seconds() / 3600

            if horas_passadas > 8:
                caminho_backup = gerar_backup()
            else:
                caminho_backup = os.path.join(CAMINHO_BACKUP, mais_recente)

        # Verifica se precisa enviar e-mail
        agora = datetime.now()
        ultima_data = None
        if os.path.exists(CAMINHO_ARQUIVO_REGISTRO):
            with open(CAMINHO_ARQUIVO_REGISTRO, "r") as f:
                try:
                    ultima_data = datetime.fromisoformat(f.read().strip())
                except:
                    pass

        precisa_enviar = False
        if agora.weekday() == 4:  # Sexta-feira
            if not ultima_data or ultima_data.date() != agora.date():
                precisa_enviar = True
        elif not ultima_data or (agora - ultima_data).days >= 7:
            precisa_enviar = True

        if precisa_enviar:
            enviar_email_com_backup(caminho_backup)

    except Exception as e:
        print(f"Erro ao verificar backup automático: {e}")

def atualizar_sidebar(event):
    global last_update_time
    now = time.time()

    if now - last_update_time < 0.2:  # Ignora eventos muito próximos (200ms)
        return
    
    verificar_backup_automatico()
    
    last_update_time = now

    largura_total = event.width
    nova_largura = max(int(largura_total / 6.4), 200)
    sidebar.config(width=nova_largura)

    for i, (frame, btn) in enumerate(botoes):
        # Redimensiona a imagem para novo tamanho
        icone_resized = icones_originais[i].resize((int(nova_largura*0.8), int(nova_largura*0.8)), Image.Resampling.LANCZOS)
        icone_tk = ImageTk.PhotoImage(icone_resized)
        if btn.winfo_exists():
            btn.config(
                image=icone_tk,
                width=nova_largura,
                height=nova_largura
            )
        
        btn.image = icone_tk  # Referência para evitar GC
        btn.place_configure(width=nova_largura, height=nova_largura)

def tela_x(i):

    tela_inicial.pack_forget()

    for idx, (frame, btn) in enumerate(botoes):
        if idx == i:
            if btn.winfo_exists():
                btn.configure(fg=tema_atual["txt_select_icon"], bg=tema_atual["bg_hover_icon"])
        else:
            if btn.winfo_exists():
                btn.configure(fg=tema_atual["txt_icon"], bg=tema_atual["bg_sidebar"])
    mostrar_tela(i)
    limpar_formulario()
    limpar_formulario_aluguel()
    atualizar_proximo_id()
    atualizar_proximo_id_aluguel()

def mostrar_tela(i):
    for idx, tela in enumerate(telas):
        if idx == i:
            tela.pack(fill="both", expand=True)
        else:
            tela.pack_forget()

def on_enter(event, btn):
    if btn["bg"] != tema_atual["bg_hover_icon"] and btn.winfo_exists():  # Só se o botão não estiver selecionado
        btn.config(bg=tema_atual["bg_hover_icon"], cursor="hand2")

def on_leave(event, btn):
    if btn["bg"] != tema_atual["bg_sidebar"] and btn.winfo_exists():  # Só se o botão não estiver selecionado
        btn.config(bg=tema_atual["bg_sidebar"], cursor="arrow")

def atualizar_proximo_id():
    cursor.execute("SELECT MAX(id) FROM clientes")
    ultimo_id = cursor.fetchone()[0]
    proximo_id = (ultimo_id or 0) + 1

    entry_id.delete(0, END)
    entry_id.insert(0, str(proximo_id))
    
def atualizar_proximo_id_aluguel():
    try:
        cursor.execute("SELECT MAX(id) FROM alugueis")
        resultado = cursor.fetchone()
        proximo_id = (resultado[0] or 0) + 1
    except Exception as e:
        proximo_id = 1  # fallback se der erro

    entry_id_aluguel.config(state="normal")
    entry_id_aluguel.delete(0, END)
    entry_id_aluguel.insert(0, str(proximo_id))
    entry_id_aluguel.config(state="disabled")

def criar_cliente_para_edicao():
    global modo_edicao

    if modo_edicao:
        # Aqui você poderia até usar uma confirmação visual, mas vamos simplificar:
        criar_cliente()  # Salva a edição
        btn_criar.config(command=criar_cliente, text="SALVAR CLIENTE")
    else:
        criar_cliente()

def limpar_formulario():
    global modo_edicao, id_em_edicao

    modo_edicao = False
    id_em_edicao = None

    entry_nome.delete(0, END)

    entry_telefone.delete(0, END)
    adicionar_placeholder(entry_telefone, "(  ) _____-____", tipo="entry")

    entry_endereco.delete("1.0", END)
    adicionar_placeholder(entry_endereco, "LOGRADOURO, NUMERO, COMPLEMENTO, BAIRRO, CEP, LOCALIDADE", tipo="text")

    text_observacoes.delete("1.0", END)

    btn_lupa.config(
    text="🔍",
    font=("Arial", 16),
    bg=tema_atual["bg_bt_tiny"],
    fg="black",
    activebackground=tema_atual["bg_bt_tiny"],
    activeforeground="black",
    command=abrir_lista_clientes
    )

    btn_criar.config(text="SALVAR CLIENTE", command=criar_cliente)
    entry_id.grid()
    label_id_fake.grid_remove()

def limpar_formulario_aluguel():
    global modo_edicao, id_em_edicao

    modo_edicao = False
    id_em_edicao = None

    entry_cliente_id.delete(0, END)
    entry_emprestimo.delete(0, END)
    data_hoje = datetime.now().strftime("%d/%m/%Y")
    entry_emprestimo.insert(0, data_hoje)
    entry_prevista.delete(0, END)
    limpar_quantidades()
    entry_total.delete(0, END)
    estado_pagamento_var.set(0)
    entry_observacoes.delete(0, END)
    selecionar_item(None)
    item_selecionado = None

    btn_lupa_aluguel.config(
        text="🔍",
        font=("Arial", 14),
        bg=tema_atual["bg_bt_tiny"],
        fg="black",
        activebackground=tema_atual["bg_bt_tiny"],
        activeforeground="black",
        command=abrir_lista_alugueis
    )

    btn_criar_aluguel.config(text="SALVAR ALUGUEL", command=criar_aluguel)
    entry_id_aluguel.grid()
    label_id_aluguel_fake.grid_remove()

    atualizar_proximo_id_aluguel()

def criar_cliente():
    global modo_edicao, id_em_edicao

    id_cliente = entry_id.get()
    nome = entry_nome.get().strip()
    telefone = entry_telefone.get().strip()
    endereco = entry_endereco.get("1.0", END).strip()
    observacoes = text_observacoes.get("1.0", END).strip()

    if telefone == "(  ) _____-____":
        telefone = ""

    if endereco == "LOGRADOURO, NUMERO, COMPLEMENTO, BAIRRO, CEP, LOCALIDADE":
        endereco = ""


    if not nome:
        winsound.MessageBeep(winsound.MB_ICONHAND)
        entry_nome.config(highlightthickness=2, highlightbackground="red")
        entry_nome.focus()
        return
    else:
        entry_nome.config(highlightthickness=0)

    try:
        if modo_edicao and id_em_edicao:
            cursor.execute("""
                UPDATE clientes SET nome = ?, telefone = ?, endereco = ?, observacoes = ? WHERE id = ?
            """, (nome, telefone, endereco, observacoes, id_em_edicao))
            print(f"Cliente {nome} atualizado com sucesso!")
        else:
            cursor.execute("""
                INSERT INTO clientes (id, nome, telefone, endereco, observacoes)
                VALUES (?, ?, ?, ?, ?)
            """, (id_cliente, nome, telefone, endereco, observacoes))
            print(f"Cliente {nome} cadastrado com sucesso!")

        conn.commit()
        limpar_formulario()
        atualizar_proximo_id()

    except Exception as e:
        print(f"Erro ao salvar cliente: {e}")

def preencher_entry_cliente(id_cliente):
    cursor.execute("SELECT nome FROM clientes WHERE id = ?", (id_cliente,))
    resultado = cursor.fetchone()
    if resultado:
        nome_cliente = resultado[0]
        entry_cliente_id.delete(0, "end")
        entry_cliente_id.insert(0, f"{id_cliente} - {nome_cliente}")

def criar_aluguel():
    global modo_edicao, id_em_edicao

    id_aluguel = entry_id_aluguel.get().strip()
    cliente_id = extrair_id_cliente(entry_cliente_id)
    data_inicio = entry_emprestimo.get().strip()
    data_prevista = entry_prevista.get().strip()
    observacoes = entry_observacoes.get().strip()
    estado_pagamento = estado_pagamento_var.get()
    item = item_selecionado

    quantidade = sub1 = sub2 = sub3 = None

    if item == "ANDAIME":
        quantidade = int(entry_andaimes.get() or 0)
        sub1 = int(entry_plataforma.get() or 0)
        sub2 = int(entry_trava.get() or 0)
        sub3 = int(entry_rodizio.get() or 0)

    elif item == "ESCORA":
        quantidade = int(entry_escoras.get() or 0)
        sub1 = int(entry_36.get() or 0)
        sub2 = int(entry_4.get() or 0)
        sub3 = None

    if not item:
        messagebox.showwarning("Atenção", "Selecione ANDAIME ou ESCORA!")
        return

    try:
        total = float(entry_total.get().replace(",", ".")) if entry_total.get() else 0
    except ValueError:
        messagebox.showerror("Erro", "total inválido.")
        entry_total.config(highlightthickness=2, highlightbackground="red", highlightcolor="red")
        return

    # -------- Validação dos campos obrigatórios --------
    campos_validos = True

    if not cliente_id:
        entry_cliente_id.config(highlightthickness=2, highlightbackground="red", highlightcolor="red")
        campos_validos = False
    else:
        entry_cliente_id.config(highlightthickness=0)

    if not data_inicio:
        entry_emprestimo.config(highlightthickness=2, highlightbackground="red", highlightcolor="red")
        campos_validos = False
    else:
        entry_emprestimo.config(highlightthickness=0)

    if not campos_validos:
        messagebox.showwarning("Atenção", "Preencha todos os campos obrigatórios!")
        return

    # -------- Verificar se o cliente existe --------
    cursor.execute("SELECT id FROM clientes WHERE id = ?", (cliente_id,))
    if not cursor.fetchone():
        messagebox.showerror("Erro", "O cliente informado não existe!")
        entry_cliente_id.config(highlightthickness=2, highlightbackground="red", highlightcolor="red")
        return

    try:
        if modo_edicao and id_em_edicao:
            cursor.execute("""
                UPDATE alugueis
                SET cliente_id = ?, data_inicio = ?, data_prevista = ?,
                    quantidade = ?, sub_item1 = ?, sub_item2 = ?, sub_item3 = ?,
                    total = ?, estado_pagamento = ?, observacoes = ?, item = ?
                WHERE id = ?
            """, (
                cliente_id, data_inicio, data_prevista,
                quantidade, sub1, sub2, sub3,
                total, estado_pagamento, observacoes, item,
                id_em_edicao
            ))
            print("Aluguel atualizado com sucesso!")
        else:
            cursor.execute("""
                INSERT INTO alugueis
                (cliente_id, data_inicio, data_prevista,
                quantidade, sub_item1, sub_item2, sub_item3,
                total, estado_pagamento, observacoes, item)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                cliente_id, data_inicio, data_prevista,
                quantidade, sub1, sub2, sub3,
                total, estado_pagamento, observacoes, item
            ))
            print("Aluguel cadastrado com sucesso!")

        conn.commit()
        limpar_formulario_aluguel()
        atualizar_proximo_id_aluguel()

    except Exception as e:
        print(f"Erro ao salvar aluguel: {e}")

def deletar_cliente():
    global modo_edicao, id_em_edicao

    if not modo_edicao or not id_em_edicao:
        print("Nenhum cliente em edição para deletar.")
        return

    confirmar = messagebox.askyesno(
        "Confirmar exclusão",
        f"Tem certeza que deseja deletar o cliente ID {id_em_edicao}?"
    )

    if not confirmar:
        print("Exclusão cancelada pelo usuário.")
        return

    try:
        cursor.execute("""
            DELETE FROM clientes
            WHERE id = ?
        """, (id_em_edicao,))

        conn.commit()

        print(f"Cliente ID {id_em_edicao} deletado com sucesso!")

        # Limpa a tela e volta para modo criação
        resetar_para_criacao()

    except Exception as e:
        print(f"Erro ao deletar cliente: {e}")

def carregar_cliente_por_id(event=None):
    global modo_edicao, id_em_edicao

    valor = entry_id.get().strip()
    if not valor.isdigit():
        atualizar_proximo_id()
        return

    try:
        cursor.execute("SELECT * FROM clientes WHERE id = ?", (int(valor),))
        cliente = cursor.fetchone()

        if cliente:
            modo_edicao = True
            id_em_edicao = cliente[0]

            entry_nome.delete(0, END)
            entry_nome.insert(0, cliente[1] or "")
            entry_nome.config(fg=tema_atual["bg_hover_icon"])  # Deixa cor branca

            entry_id.grid_remove()
            label_id_fake.config(text=str(cliente[0]))
            label_id_fake.grid()

            entry_telefone.delete(0, END)

            btn_lupa.config(
                text="✖",
                font=("Arial", 16, "bold"),
                bg="#c0392b",              # vermelho forte
                fg="white",
                activebackground="#e74c3c",
                activeforeground="white",
                command=deletar_cliente
            )


            if cliente[2] != "":
                entry_telefone.insert(0, cliente[2] or "")
                entry_telefone.config(fg=tema_atual["txt_entry"])  # Deixa cor branca
            else:
                entry_telefone.insert(0, "(  ) _____-____")
                entry_telefone.config(fg=tema_atual["txt_placeholder_entry"])  # Deixa cor branca

            entry_endereco.delete("1.0", END)

            if cliente[3] != "":
                entry_endereco.insert("1.0", cliente[3] or "")
                entry_endereco.config(fg=tema_atual["txt_entry"])  # Deixa cor branca
            else:
                entry_endereco.insert("1.0", "LOGRADOURO, NUMERO, COMPLEMENTO, BAIRRO, CEP, LOCALIDADE")
                entry_endereco.config(fg=tema_atual["txt_placeholder_entry"])

            text_observacoes.delete("1.0", END)
            text_observacoes.insert("1.0", cliente[4] or "")
            text_observacoes.config(fg=tema_atual["txt_entry"])  # Deixa cor branca

            btn_criar.config(text="SALVAR EDIÇÃO", command=criar_cliente_para_edicao)
        else:
            modo_edicao = False
            id_em_edicao = None
            atualizar_proximo_id()

    except Exception as e:
        print(f"Erro ao carregar cliente por ID: {e}")
        atualizar_proximo_id()

def deletar_aluguel():
    global modo_edicao, id_em_edicao

    if not modo_edicao or not id_em_edicao:
        return

    resposta = messagebox.askyesno(
        "Confirmar exclusão",
        f"Deseja realmente excluir o aluguel ID {id_em_edicao}?"
    )

    if not resposta:
        return

    try:
        cursor.execute(
            "DELETE FROM alugueis WHERE id = ?",
            (id_em_edicao,)
        )
        conn.commit()

        messagebox.showinfo(
            "Sucesso",
            f"Aluguel {id_em_edicao} excluído com sucesso!"
        )

        limpar_formulario_aluguel()

    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao deletar aluguel:\n{e}")

def carregar_aluguel_por_id(event=None):
    global modo_edicao, id_em_edicao

    valor = entry_id_aluguel.get().strip()
    if not valor.isdigit():
        atualizar_proximo_id_aluguel()
        return

    try:
        cursor.execute("""
            SELECT id, cliente_id, data_inicio, data_prevista,
                   quantidade, sub_item1, sub_item2, sub_item3,
                   total, estado_pagamento, observacoes, item
            FROM alugueis
            WHERE id = ?
        """, (int(valor),))

        aluguel = cursor.fetchone()

        if not aluguel:
            atualizar_proximo_id_aluguel()
            return

        # ===== ESTADO DE EDIÇÃO =====
        modo_edicao = True
        id_em_edicao = aluguel[0]

        btn_lupa_aluguel.config(
            text="✖",
            font=("Arial", 14, "bold"),
            bg="#c0392b",
            fg="white",
            activebackground="#e74c3c",
            activeforeground="white",
            command=deletar_aluguel
        )

        # ===== CLIENTE =====
        id_cliente = aluguel[1]
        cursor.execute("SELECT nome FROM clientes WHERE id = ?", (id_cliente,))
        resultado = cursor.fetchone()
        nome_cliente = resultado[0] if resultado else "Desconhecido"

        entry_cliente_id.delete(0, END)
        entry_cliente_id.insert(0, f"{id_cliente} - {nome_cliente}")

        # ===== ID VISUAL =====
        entry_id.grid_remove()
        label_id_aluguel_fake.config(text=str(aluguel[0]))
        label_id_aluguel_fake.grid()

        # ===== CAMPOS SIMPLES =====
        entry_emprestimo.delete(0, END)
        entry_emprestimo.insert(0, aluguel[2] or "")

        entry_prevista.delete(0, END)
        entry_prevista.insert(0, aluguel[3] or "")

        entry_total.delete(0, END)
        entry_total.insert(0, aluguel[8] or "")

        entry_observacoes.delete(0, END)
        entry_observacoes.insert(0, aluguel[10] or "")

        # ===== ITEM =====
        item = aluguel[11]
        selecionar_item(item)

        # ===== QUANTIDADES =====
        quantidade = aluguel[4]
        sub1 = aluguel[5]
        sub2 = aluguel[6]
        sub3 = aluguel[7]

        if item == "ESCORA":
            entry_escoras.delete(0, END)
            entry_escoras.insert(0, quantidade or "")

            entry_36.delete(0, END)
            entry_36.insert(0, sub1 or "")

            entry_4.delete(0, END)
            entry_4.insert(0, sub2 or "")

        elif item == "ANDAIME":
            entry_andaimes.delete(0, END)
            entry_andaimes.insert(0, quantidade or "")

            entry_plataforma.delete(0, END)
            entry_plataforma.insert(0, sub1 or "")

            entry_trava.delete(0, END)
            entry_trava.insert(0, sub2 or "")

            entry_rodizio.delete(0, END)
            entry_rodizio.insert(0, sub3 or "")

        # ===== ESTADO PAGAMENTO =====
        estado_pagamento_var.set(aluguel[9])

        # ===== BOTÃO =====
        btn_criar_aluguel.config(
            text="SALVAR EDIÇÃO",
            command=criar_aluguel
        )

    except Exception as e:
        print(f"Erro ao carregar aluguel: {e}")
        atualizar_proximo_id_aluguel()

def cancelar_edicao():
    limpar_formulario()
    atualizar_proximo_id()

def resetar_para_criacao():
    limpar_formulario()
    atualizar_proximo_id()
    entry_id.grid()              # Mostra de volta o Entry
    label_id_fake.grid_remove() # Esconde o botão fake

def resource_path(relative_path):
    """Pega o caminho correto, se está rodando no .exe ou no .py"""
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")

    return os.path.join(base_path, relative_path)

def abrir_lista_clientes(selecionar_apenas_id=False):
    try:
        def atualizar_lista(filtro=""):
            lista.delete(0, END)
            for cliente in clientes:
                if filtro.lower() in cliente[1].lower():
                    lista.insert(END, f"{cliente[0]} - {cliente[1]}")

        cursor.execute("SELECT id, nome FROM clientes ORDER BY id ASC")
        clientes = cursor.fetchall()

        if not clientes:
            print("Nenhum cliente cadastrado.")
            return

        lista_janela = Toplevel(janela)
        lista_janela.title("Lista de Clientes")
        lista_janela.geometry("400x500")
        lista_janela.configure(bg=tema_atual["bg_main"])

        Label(lista_janela, text="Clientes Cadastrados", font=("Arial", 16, "bold"), bg=tema_atual["bg_main"]).pack(pady=(10, 0))

        # Entrada de busca
        entrada_busca = Entry(lista_janela, font=("Arial", 13), insertbackground="black")
        entrada_busca.pack(fill="x", padx=10, pady=(10, 5))
        
        # Lista
        lista = Listbox(lista_janela, font=("Arial", 14), bg=tema_atual["wh"], fg=tema_atual["txt_select_icon"])
        lista.pack(fill="both", expand=True, padx=10, pady=10)

        atualizar_lista()

        def ao_selecionar(event):
            selecao = lista.curselection()
            if selecao:
                valor = lista.get(selecao[0])  # pega o texto completo (ex: "5 - João da Silva")
                id_cliente = valor.split(" - ")[0].strip()

                if selecionar_apenas_id:
                    # Buscar o nome do cliente no banco de dados
                    cursor.execute("SELECT nome FROM clientes WHERE id = ?", (id_cliente,))
                    resultado = cursor.fetchone()

                    if resultado:
                        nome_cliente = resultado[0]
                        entry_cliente_id.delete(0, END)
                        entry_cliente_id.insert(0, f"{id_cliente} - {nome_cliente}")
                else:
                    entry_id.delete(0, END)
                    entry_id.insert(0, id_cliente)
                    carregar_cliente_por_id()

                lista_janela.destroy()

        def ao_digitar(event):
            filtro = entrada_busca.get()
            atualizar_lista(filtro)

        entrada_busca.bind("<KeyRelease>", ao_digitar)
        lista.bind("<Double-Button-1>", ao_selecionar)

    except Exception as e:
        print(f"Erro ao abrir lista de clientes: {e}")

def abrir_lista_alugueis():
    try:
        # Garantir conexão e cursor válidos
        caminho_banco = os.path.expanduser("~/Documents/alugueis/backup/banco_local.db")
        conn = sqlite3.connect(caminho_banco)
        cursor = conn.cursor()

        # Buscar aluguéis com nome do cliente
        cursor.execute("""
            SELECT a.id, c.nome, a.data_inicio, a.estado_pagamento 
            FROM alugueis a
            JOIN clientes c ON a.cliente_id = c.id
            ORDER BY a.id ASC
        """)
        alugueis = cursor.fetchall()
        conn.close()

        if not alugueis:
            print("Nenhum aluguel cadastrado.")
            return

        def atualizar_lista(filtro=""):
            lista.delete(0, END)
            for aluguel in alugueis:
                id_aluguel, nome_cliente, data_inicio, estado_pagamento = aluguel
                estado = "Pago" if estado_pagamento == 1 else "Pendente"
                texto_lista = f"{id_aluguel} - {nome_cliente} ({data_inicio}) - [{estado}]"
                if filtro.lower() in nome_cliente.lower() or filtro in data_inicio:
                    lista.insert(END, texto_lista)

        # Janela
        lista_janela = Toplevel(janela)
        lista_janela.title("Lista de Aluguéis")
        lista_janela.geometry("600x500")
        lista_janela.configure(bg=tema_atual["bg_main"])

        Label(lista_janela, text="Aluguéis", font=("Arial", 16, "bold"), bg=tema_atual["bg_main"],
              fg=tema_atual["bg_main"]).pack(pady=(10, 0))

        # Campo de busca
        entrada_busca = Entry(lista_janela, font=("Arial", 13), insertbackground="black")
        entrada_busca.pack(fill="x", padx=10, pady=(10, 5))

        # Lista
        lista = Listbox(lista_janela, font=("Arial", 13), bg=tema_atual["wh"], 
                        fg=tema_atual["txt_select_icon"], selectbackground=tema_atual["txt_select_icon"])
        lista.pack(fill="both", expand=True, padx=10, pady=10)

        atualizar_lista()  # Inicializa lista

        # Eventos
        def ao_selecionar(event):
            selecao = lista.curselection()
            if selecao:
                valor = lista.get(selecao[0]).split(" - ")[0]
                entry_id_aluguel.config(state="normal")
                entry_id_aluguel.delete(0, END)
                entry_id_aluguel.insert(0, valor)
                entry_id_aluguel.config(state="disabled")
                carregar_aluguel_por_id()
                lista_janela.destroy()

        def ao_digitar(event):
            filtro = entrada_busca.get()
            atualizar_lista(filtro)

        entrada_busca.bind("<KeyRelease>", ao_digitar)
        lista.bind("<Double-Button-1>", ao_selecionar)

    except Exception as e:
        print(f"Erro ao abrir lista de aluguéis: {e}")

def capitalizar_primeira_letra(event, widget, tipo="entry"):
    try:
        placeholder = getattr(widget, "placeholder", None)  # pega o placeholder se tiver

        if tipo == "entry":
            texto = widget.get().strip()
            if texto and texto != placeholder:
                texto_capitalizado = texto[0].upper() + texto[1:]
                widget.delete(0, END)
                widget.insert(0, texto_capitalizado)
        elif tipo == "text":
            texto = widget.get("1.0", "end-1c").strip()
            if texto and texto != placeholder:
                texto_capitalizado = texto[0].upper() + texto[1:]
                widget.delete("1.0", END)
                widget.insert("1.0", texto_capitalizado)
    except Exception as e:
        print(f"Erro ao capitalizar: {e}")

def set_placeholder(entry_widget, placeholder_text, tipo="entry"):
    def on_focus_in(event):
        if tipo == "entry":
            if entry_widget.get() == placeholder_text:
                entry_widget.delete(0, END)
                entry_widget.config(fg=tema_atual["txt_entry"])
        elif tipo == "text":
            if entry_widget.get("1.0", END).strip() == placeholder_text:
                entry_widget.delete("1.0", END)
                entry_widget.config(fg=tema_atual["txt_entry"])

    def on_focus_out(event):
        if tipo == "entry":
            if entry_widget.get().strip() == "":
                entry_widget.insert(0, placeholder_text)
                entry_widget.config(fg=tema_atual["txt_entry"])
        elif tipo == "text":
            if entry_widget.get("1.0", END).strip() == "":
                entry_widget.insert("1.0", placeholder_text)
                entry_widget.config(fg=tema_atual["txt_entry"])

    entry_widget.bind("<FocusIn>", on_focus_in)
    entry_widget.bind("<FocusOut>", on_focus_out)

    # Inicializa com placeholder
    if tipo == "entry":
        entry_widget.insert(0, placeholder_text)
        entry_widget.config(fg=tema_atual["txt_entry"])
    elif tipo == "text":
        entry_widget.insert("1.0", placeholder_text)
        entry_widget.config(fg=tema_atual["txt_entry"])

def gerar_pdf(cliente_id, aluguel_id):
    try:
        caminho_banco = os.path.expanduser("~/Documents/alugueis/backup/banco_local.db")
        conn = sqlite3.connect(caminho_banco)
        cursor = conn.cursor()

        # Buscar dados do cliente
        cursor.execute("SELECT nome, telefone, endereco, observacoes FROM clientes WHERE id = ?", (cliente_id,))
        cliente = cursor.fetchone()

        # Buscar dados do aluguel, incluindo o novo campo 'item'
        cursor.execute("""
            SELECT data_inicio, data_prevista,
                quantidade, sub_item1, sub_item2, sub_item3,
                total, estado_pagamento, item, observacoes
            FROM alugueis
            WHERE id = ?
        """, (aluguel_id,))
        aluguel = cursor.fetchone()

        conn.close()

        if not cliente or not aluguel:
            print("Dados não encontrados para os IDs fornecidos.")
            return

        buffer = io.BytesIO()
        c = canvas.Canvas(buffer, pagesize=A4)
        largura_pagina, altura_pagina = A4

        margem_x = 20
        margem_y = 20

        c.setFont("Helvetica-Bold", 10)

        # Cabeçalho
        y = altura_pagina - margem_y
        c.drawString(margem_x, y, "ESCORA METAL E ANDAIMES")
        c.drawString(margem_x, y - 15, "RAZÃO SOCIAL: AGOSTINHO FREDDI JÚNIOR IBATÉ M E")
        c.drawString(margem_x, y - 30, "AVENIDA SÃO JOÃO.1604, CENTRO, IBATÉ CEP.14815-017")
        c.drawString(margem_x, y - 45, "CNPJ.00523338/0001_28, I.E_341008374113")
        c.drawString(margem_x, y - 60, "TELEFONE: (16) 99153-3803 (WHATSAPP)")

        # Caixa principal
        caixa_topo = y + 10
        caixa_base = 80
        c.rect(margem_x - 5, caixa_base, largura_pagina - 2*margem_x + 10, caixa_topo - caixa_base)

        # Linhas divisórias
        y_cliente = y - 80
        c.line(margem_x - 5, y_cliente, largura_pagina - margem_x + 5, y_cliente)

        y_aluguel = y_cliente - 90
        c.line(margem_x - 5, y_aluguel, largura_pagina - margem_x + 5, y_aluguel)

        y_valores = y_aluguel - 90
        c.line(margem_x - 5, y_valores, largura_pagina - margem_x + 5, y_valores)

        # Conteúdo - Cliente
        c.setFont("Helvetica-Bold", 12)
        y = y_cliente - 15
        c.drawString(margem_x, y, "DADOS DO CLIENTE")

        c.setFont("Helvetica", 10)
        y -= 20
        c.drawString(margem_x, y, f"CLIENTE: {cliente[0]}")
        y -= 15
        c.drawString(margem_x, y, f"TELEFONE: {cliente[1]}")
        y -= 15
        c.drawString(margem_x, y, f"ENDEREÇO: {cliente[2]}")
        y -= 15
        c.drawString(margem_x, y, f"OBSERVAÇÕES: {cliente[3]}")

        # Conteúdo - Aluguel
        c.setFont("Helvetica-Bold", 12)
        y = y_aluguel - 15
        c.drawString(margem_x, y, "DADOS DO ALUGUEL")

        c.setFont("Helvetica", 10)
        y -= 20
        c.drawString(margem_x, y, f"DATA DO EMPRÉSTIMO: {aluguel[0]}")
        y -= 15
        c.drawString(margem_x, y, f"DEVOLUÇÃO PREVISTA: {aluguel[1]}")
        y -= 15
        c.drawString(margem_x, y, f"ITEM: {aluguel[8]}")  # item alugado 
        y -= 15
        c.drawString(margem_x, y, f"OBSERVAÇÃO DO PEDIDO: {aluguel[9]}")

        # Conteúdo - Valores
        c.setFont("Helvetica-Bold", 12)
        y = y_valores - 15
        c.drawString(margem_x, y, "VALORES")

        c.setFont("Helvetica", 10)
        y -= 20
        if aluguel[8] == "ESCORA":
            c.drawString(margem_x, y, f"ESCORAS: {aluguel[2]}")
            y -= 15
            c.drawString(margem_x, y, f"PARA VIGA ATÉ 3,6: {aluguel[3]}")
            y -= 15
            c.drawString(margem_x, y, f"PARA VIGA ATÉ 4: {aluguel[4]}")
        else:
            c.drawString(margem_x, y, f"ANDAIMES: {aluguel[2]}")
            y -= 15
            c.drawString(margem_x, y, f"PLATAFORMAS: {aluguel[3]}")
            y -= 15
            c.drawString(margem_x, y, f"TRAVAS: {aluguel[4]}")
            y -= 15
            c.drawString(margem_x, y, f"RODÍZIOS: {aluguel[5]}")

        y -= 15
        valor_total = aluguel[6]
        valor_total_formatado = f"{valor_total:,.2f}".replace(",", "v").replace(".", ",").replace("v", ".")
        c.drawString(margem_x, y, f"VALOR TOTAL: R$ {valor_total_formatado}")
        y -= 15
        estado_pagamento = "PAGO" if aluguel[7] else "A PAGAR"
        c.drawString(margem_x, y, f"ESTADO DE PAGAMENTO: {estado_pagamento}")

        # Rodapé com data/hora
        data_atual = datetime.now().strftime("GERADO EM %d/%m/%Y %H:%M")
        c.setFont("Helvetica", 9)
        c.drawRightString(largura_pagina - margem_x, caixa_base + 10, data_atual)

        c.save()

        buffer.seek(0)

        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as temp_pdf:
            temp_pdf.write(buffer.read())
            temp_pdf_path = temp_pdf.name

        webbrowser.open(f"file://{temp_pdf_path}")

        print("PDF gerado e aberto com sucesso.")

    except Exception as e:
        print(f"Erro ao gerar PDF: {e}")

def adicionar_placeholder(widget, placeholder, tipo="entry"):
    widget.placeholder = placeholder  # agora salva o placeholder no próprio widget

    def on_focus_in(event):
        if tipo == "entry":
            if widget.get() == widget.placeholder:
                widget.delete(0, END)
            widget.config(fg=tema_atual["txt_entry"])  # cor branca ao focar
        else:
            if widget.get("1.0", "end-1c") == widget.placeholder:
                widget.delete("1.0", END)
            widget.config(fg=tema_atual["txt_entry"])

    def on_focus_out(event):
        if tipo == "entry":
            texto = widget.get().strip()
            if not texto:
                widget.delete(0, END)
                widget.insert(0, widget.placeholder)
                widget.config(fg=tema_atual["txt_placeholder_entry"])
            elif texto != widget.placeholder:
                # Capitalizar entrada normal (se não for placeholder)
                texto = texto[0].upper() + texto[1:]
                widget.delete(0, END)
                widget.insert(0, texto)
        else:
            texto = widget.get("1.0", "end-1c").strip()
            if not texto:
                widget.delete("1.0", END)
                widget.insert("1.0", widget.placeholder[0].upper() + widget.placeholder[1:])
                widget.config(fg=tema_atual["txt_placeholder_entry"])
            elif texto != widget.placeholder:
                # Capitalizar entrada normal (se não for placeholder)
                texto = texto[0].upper() + texto[1:]
                widget.delete("1.0", END)
                widget.insert("1.0", texto)

    # Inicialização do placeholder
    if tipo == "entry":
        if not widget.get():
            widget.insert(0, widget.placeholder)
            widget.config(fg=tema_atual["txt_placeholder_entry"])
    else:
        if not widget.get("1.0", "end-1c").strip():
            widget.insert("1.0", widget.placeholder[0].upper() + widget.placeholder[1:])
            widget.config(fg=tema_atual["txt_placeholder_entry"])

    widget.bind("<FocusIn>", on_focus_in)
    widget.bind("<FocusOut>", on_focus_out)

def formatar_telefone(event):
    texto = entry_telefone.get()

    # Permite apenas números, parênteses, hífen e espaço
    permitido = ''.join(c for c in texto if c.isdigit() or c in '()- ')

    if texto != permitido:
        entry_telefone.delete(0, END)
        entry_telefone.insert(0, permitido)

def extrair_id_cliente(entry):
    texto = entry.get()
    if "-" in texto:
        return texto.split("-")[0].strip()
    return texto.strip()

def gerar_relatorio():
    try:
        cursor.execute("""
            SELECT a.id,
                   c.nome,
                   a.data_inicio,
                   a.data_prevista,
                   a.quantidade,
                   a.sub_item1,
                   a.sub_item2,
                   a.sub_item3,
                   a.total,
                   a.estado_pagamento,
                   a.item
            FROM alugueis a
            JOIN clientes c ON a.cliente_id = c.id
        """)
        alugueis = cursor.fetchall()

        # Organizar por item
        relatorios = {}
        for aluguel in alugueis:
            item = aluguel[10] or "OUTROS"
            relatorios.setdefault(item, []).append(aluguel)

        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        # Estilos
        fonte_padrao = Font(name="Aptos Display", size=12)
        fonte_bold = Font(name="Aptos Display", size=12, bold=True)
        alinhamento = Alignment(horizontal="center", vertical="center")
        borda = Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin"),
        )

        for item, linhas in relatorios.items():

            if item == "ESCORA":
                headers = [
                    "CLIENTE",
                    "DATA EMPRÉSTIMO",
                    "DEVOLUÇÃO PREVISTA",
                    "ESCORAS",
                    "VIGA ATÉ 3,6",
                    "VIGA ATÉ 4,0",
                    "VALOR TOTAL",
                    "PAGAMENTO"
                ]
            else:  # ANDAIME / OUTROS
                headers = [
                    "CLIENTE",
                    "DATA EMPRÉSTIMO",
                    "DEVOLUÇÃO PREVISTA",
                    "ANDAIMES",
                    "PLATAFORMAS",
                    "TRAVAS",
                    "RODÍZIOS",
                    "VALOR TOTAL",
                    "PAGAMENTO"
                ]

            ws = wb.create_sheet(title=item.upper())
            ws.append(headers)

            # Cabeçalho
            for col in range(1, len(headers) + 1):
                cell = ws.cell(row=1, column=col)
                cell.font = Font(name="Aptos Display", bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", start_color="000001")
                cell.alignment = alinhamento
                cell.border = borda

            # Dados
            for aluguel in linhas:
                cliente = aluguel[1]
                data_inicio = aluguel[2]
                data_prevista = aluguel[3]
                quantidade = aluguel[4]
                sub1 = aluguel[5]
                sub2 = aluguel[6]
                sub3 = aluguel[7]
                total = aluguel[8]
                pagamento = aluguel[9]

                if item == "ESCORA":
                    linha = [
                        cliente,
                        data_inicio,
                        data_prevista,
                        quantidade,
                        sub1,   # viga 3,6
                        sub2,   # viga 4,0
                        total,
                        pagamento
                    ]
                else:
                    linha = [
                        cliente,
                        data_inicio,
                        data_prevista,
                        quantidade,
                        sub1,   # plataformas
                        sub2,   # travas
                        sub3,   # rodízios
                        total,
                        pagamento
                    ]

                ws.append(linha)

            # Estilo das células
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                for cell in row:
                    cell.font = fonte_padrao
                    cell.alignment = alinhamento
                    cell.border = borda

                # Cliente
                row[0].fill = PatternFill("solid", start_color="0070C0")
                row[0].font = Font(name="Aptos Display", size=12, color="FFFFFF")

                # Pagamento
                pagamento_cell = row[-1]
                if pagamento_cell.value == 1:
                    pagamento_cell.value = "PAGO"
                    pagamento_cell.fill = PatternFill("solid", start_color="00FF00")
                else:
                    pagamento_cell.value = "A PAGAR"
                    pagamento_cell.fill = PatternFill("solid", start_color="FF0000")
                pagamento_cell.font = fonte_bold

            # Ajustar largura
            for col in ws.columns:
                ws.column_dimensions[get_column_letter(col[0].column)].width = 22

        # Salvar arquivo
        documentos = os.path.join(os.path.expanduser("~"), "Documents")
        pasta = os.path.join(documentos, "alugueis")
        os.makedirs(pasta, exist_ok=True)

        caminho = os.path.join(pasta, "relatorio_alugueis.xlsx")

        try:
            wb.save(caminho)
        except PermissionError:
            messagebox.showerror("Erro", "Feche o Excel antes de gerar o relatório.")
            return

        subprocess.Popen(["start", "", caminho], shell=True)

    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao gerar relatório:\n{e}")
        
def limpar_quantidades():
    for widget in frame_quantidades.winfo_children():
        widget.destroy()

def mostrar_quantidades_escora():
    global entry_escoras, entry_36, entry_4
    limpar_quantidades()

    frame_quantidades.columnconfigure(1, weight=1)

    # ===== LINHA 0 – ESCORAS =====
    Label(
        frame_quantidades,
        text="ESCORAS",
        font=("Arial", 14, "bold"),
        bg=tela["bg"]
    ).grid(row=0, column=0, sticky="w", pady=10, padx=(0, 10))

    entry_escoras = Entry(
        frame_quantidades,
        font=("Arial", 14),
        bg=tema_atual["bg_entry"],
        fg=tema_atual["txt_entry"]
    )
    entry_escoras.grid(row=0, column=1, sticky="ew", pady=10)

    # ===== LINHA 1 – 3,6 / 4 =====
    sub_frame = Frame(frame_quantidades, bg=tela["bg"])
    sub_frame.grid(row=1, column=0, columnspan=2, sticky="ew", pady=5)

    # Configuração correta das colunas
    sub_frame.columnconfigure(1, weight=1)
    sub_frame.columnconfigure(3, weight=1)

    # 3,6
    Label(
        sub_frame,
        text="3,6",
        font=("Arial", 14, "bold"),
        bg=tela["bg"]
    ).grid(row=0, column=0, sticky="w", padx=(0, 10))

    entry_36 = Entry(
        sub_frame,
        font=("Arial", 14),
        bg=tema_atual["bg_entry"],
        fg=tema_atual["txt_entry"]
    )
    entry_36.grid(row=0, column=1, sticky="ew", padx=(0, 20))

    # 4
    Label(
        sub_frame,
        text="4",
        font=("Arial", 14, "bold"),
        bg=tela["bg"]
    ).grid(row=0, column=2, sticky="w", padx=(0, 10))

    entry_4 = Entry(
        sub_frame,
        font=("Arial", 14),
        bg=tema_atual["bg_entry"],
        fg=tema_atual["txt_entry"]
    )
    entry_4.grid(row=0, column=3, sticky="ew")

def mostrar_quantidades_andaime():
    global entry_andaimes, entry_plataforma, entry_rodizio, entry_trava
    limpar_quantidades()

    frame_quantidades.columnconfigure(1, weight=1)

    # ===== LINHA 0 – ANDAIMES =====
    Label(
        frame_quantidades,
        text="ANDAIMES",
        font=("Arial", 14, "bold"),
        bg=tela["bg"]
    ).grid(row=0, column=0, sticky="w", pady=10, padx=(0, 10))

    entry_andaimes = Entry(
        frame_quantidades,
        font=("Arial", 14),
        bg=tema_atual["bg_entry"],
        fg=tema_atual["txt_entry"]
    )
    entry_andaimes.grid(row=0, column=1, sticky="ew", pady=10)

    # ===== LINHA 1 – PLATAFORMA / RODÍZIO =====
    sub_frame = Frame(frame_quantidades, bg=tela["bg"])
    sub_frame.grid(row=1, column=0, columnspan=2, sticky="ew", pady=5)

    sub_frame.columnconfigure(1, weight=1)
    sub_frame.columnconfigure(3, weight=1)

    # Plataforma
    Label(
        sub_frame,
        text="PLATAFORMA",
        font=("Arial", 14, "bold"),
        bg=tela["bg"]
    ).grid(row=0, column=0, sticky="w", padx=(0, 10))

    entry_plataforma = Entry(
        sub_frame,
        font=("Arial", 14),
        bg=tema_atual["bg_entry"],
        fg=tema_atual["txt_entry"]
    )
    entry_plataforma.grid(row=0, column=1, sticky="ew", padx=(0, 20))

    # Rodízio
    Label(
        sub_frame,
        text="RODÍZIO",
        font=("Arial", 14, "bold"),
        bg=tela["bg"]
    ).grid(row=0, column=2, sticky="w", padx=(0, 10))

    entry_rodizio = Entry(
        sub_frame,
        font=("Arial", 14),
        bg=tema_atual["bg_entry"],
        fg=tema_atual["txt_entry"]
    )
    entry_rodizio.grid(row=0, column=3, sticky="ew")

    # ===== LINHA 2 – TRAVA DIAGONAL =====
    Label(
        frame_quantidades,
        text="TRAVA DIAGONAL",
        font=("Arial", 14, "bold"),
        bg=tela["bg"]
    ).grid(row=2, column=0, sticky="w", pady=10, padx=(0, 10))

    entry_trava = Entry(
        frame_quantidades,
        font=("Arial", 14),
        bg=tema_atual["bg_entry"],
        fg=tema_atual["txt_entry"]
    )
    entry_trava.grid(row=2, column=1, sticky="ew", pady=10)

def selecionar_item(item):
    global item_selecionado

    item_selecionado = item

    # Reset visual
    btn_andaime.config(
        relief="flat",
        bg=tema_atual["bg_bt_big"],
        fg=tema_atual["txt_bt_big"]
    )
    btn_escora.config(
        relief="flat",
        bg=tema_atual["bg_bt_big"],
        fg=tema_atual["txt_bt_big"]
    )

    # Ativar o botão selecionado
    if item == "ANDAIME":
        btn_andaime.config(
            relief="sunken",
            bg=tema_atual["txt_select_entry"],
            fg=tema_atual["bg_select_entry"]
        )
        mostrar_quantidades_andaime()
    elif item == "ESCORA":
        btn_escora.config(
            relief="sunken",
            bg=tema_atual["txt_select_entry"],
            fg=tema_atual["bg_select_entry"]
        )
        mostrar_quantidades_escora()

    if item is None:
        btn_andaime.config(relief="flat", bg=tema_atual["bg_bt_big"])
        btn_escora.config(relief="flat", bg=tema_atual["bg_bt_big"])
        limpar_quantidades()
        return 

janela = Tk()

# Força o ícone da barra de tarefas
try:
    from ctypes import windll
    from ctypes import POINTER, wintypes, byref

    GCL_HICON = -14
    hwnd = int(janela.winfo_id())
    hicon = windll.user32.LoadImageW(0, resource_path(r"imagens\ICON_SMALL.ico"), 1, 0, 0, 0x10)

    if hicon:
        windll.user32.SetClassLongPtrW(hwnd, GCL_HICON, hicon)
    else:
        print("Falha ao carregar ícone")
except Exception as e:
    print(f"Erro ao definir ícone da barra de tarefas: {e}")

janela.title("Escora Metal e Andaimes")
janela["bg"] = tema_atual["bg_main"]

monitor_largura = janela.winfo_screenwidth()
monitor_altura = janela.winfo_screenheight()

janela.option_add("*Text.insertBackground", "white")

#LxA+E+T
janela.geometry(f"{largura}x{altura}+{int(monitor_largura/2-largura*0.5)}+{int(monitor_altura/2-altura*0.55)}")
janela.minsize(largura, altura)
try:
    janela.iconbitmap(resource_path("imagens\ICON_SMALL.ico"))
except Exception as e:
    print(f"Ícone não carregado: {e}")

sidebar = Frame(janela, bg=tema_atual["bg_sidebar"])
sidebar.pack(side="left", fill="y")
sidebar.pack_propagate(False)

main_area = Frame(janela, bg=tema_atual["bg_main"])
main_area.pack(side="left", fill="both", expand=True)

icones_originais = [Image.open(resource_path("imagens\CLIENTE_ICON.png")), Image.open(resource_path("imagens\ALUGUEL_ICON.png")), Image.open(resource_path("imagens\CONFIG_ICON.png"))]

botoes = []
labels = []
telas = []

tela_inicial = Frame(main_area, bg=tema_atual["bg_main"])
tela_inicial.pack(fill="both", expand=True)

# Carregar a imagem
imagem_fundo = Image.open(resource_path("imagens/imagem.jpg"))
imagem_fundo = imagem_fundo.resize((600, 600), Image.Resampling.LANCZOS)
imagem_tk = ImageTk.PhotoImage(imagem_fundo) 

# Label da imagem
label_imagem = Label(tela_inicial, image=imagem_tk, bg=tema_atual["bg_main"])
label_imagem.image = imagem_tk  # Referência para evitar garbage collection
label_imagem.place(relx=0.5, rely=0.55, anchor="center")

# Label do texto sobreposto
texto_label = Label(
    tela_inicial,
    text="ESCORA METAL E ANDAIMES",
    font=("Arial", 24, "bold"), 
    bg=tema_atual["bg_main"],
    fg="black"
)

# Colocar o texto sobre a imagem (ajuste os valores de relx/rely conforme necessário)
texto_label.place(relx=0.5, rely=0.1, anchor="center")

for i in range(3):
    if i == 0:
        nome_temp = "CLIENTE"
    if i == 1:
        nome_temp = "ALUGUEL"
    if i == 2:
        nome_temp = "CONFIG"

    frame = Frame(sidebar, bg=tema_atual["bg_sidebar"])
    frame.pack(fill="both", expand=True)

    icone_tk = ImageTk.PhotoImage(icones_originais[i].resize((160, 160), Image.Resampling.LANCZOS))

    btn = Button(
        frame,
        text=f"{nome_temp}",
        image=icone_tk,
        compound="top",  # Ícone em cima, texto embaixo
        bg=tema_atual["bg_sidebar"],
        fg=tema_atual["txt_icon"],
        relief="flat",
        font=("Arial", 20),
        command= lambda i=i: tela_x(i)
    )

    def bind_btn_events(button):
        button.bind("<Enter>", lambda e: on_enter(e, button))
        button.bind("<Leave>", lambda e: on_leave(e, button))

    btn.place(relx=0.5, rely=0.5, anchor="center")  # Centralizado
    bind_btn_events(btn)


    botoes.append((frame, btn))

    tela = Frame(main_area, bg=[tema_atual["bg_main"], tema_atual["bg_main"], tema_atual["bg_main"]][i])


    from tkinter import ttk

    if i == 0:

        form_frame = Frame(tela, bg=tela["bg"])
        form_frame.pack(fill="both", expand=True, padx=20, pady=20)

        form_frame.columnconfigure(1, weight=1)

        Label(form_frame, text="ID CLIENTE", font=("Arial", 14, "bold"), bg=tela["bg"]).grid(
            row=0, column=0, sticky="w", pady=15, padx=(0, 10))
        id_frame = Frame(form_frame, bg=tela["bg"])
        id_frame.grid(row=0, column=1, pady=15, sticky="ew")

        id_frame.columnconfigure(0, weight=1)

        entry_id = Entry(id_frame, font=("Arial", 24), bg=tema_atual["bg_entry"], fg=tema_atual["txt_entry"], insertbackground="white")
        entry_id.grid(row=0, column=0, sticky="ew")

        btn_lupa = Button(id_frame, text="🔍", font=("Arial", 16), bg=tema_atual["bg_bt_tiny"], relief="flat", command=abrir_lista_clientes, cursor="hand2")
        btn_lupa.grid(row=0, column=1, padx=(5,0), ipadx=4)

        label_id_fake = Label(
            id_frame,
            text="",
            font=("Arial", 24),
            bg=tema_atual["txt_select_entry"],
            fg=tema_atual["bg_select_entry"],
            anchor="w",
            relief="sunken",
            cursor="hand2"
        )

        label_id_fake.grid(row=0, column=0, sticky="ew")
        label_id_fake.grid_remove()

        label_id_fake.bind("<Button-1>", lambda e: resetar_para_criacao())

        atualizar_proximo_id()

        Label(form_frame, text="NOME", font=("Arial", 14, "bold"), bg=tela["bg"]).grid(
            row=1, column=0, sticky="w", pady=15, padx=(0, 10))
        entry_nome = Entry(form_frame, font=("Arial", 24), bg=tema_atual["bg_entry"], fg=tema_atual["txt_entry"], insertbackground="white")
        entry_nome.grid(row=1, column=1, pady=15, sticky="ew")

        def remover_destaque_nome(event):
            entry_nome.config(highlightthickness=0)

        entry_nome.bind("<KeyRelease>", remover_destaque_nome)


        Label(form_frame, text="TELEFONE", font=("Arial", 14, "bold"), bg=tela["bg"]).grid(
            row=2, column=0, sticky="w", pady=15, padx=(0, 10))
        entry_telefone = Entry(form_frame, font=("Arial", 24), bg=tema_atual["bg_entry"], fg=tema_atual["txt_entry"], insertbackground="white")
        entry_telefone.grid(row=2, column=1, pady=15, sticky="ew")

        entry_telefone.bind("<KeyRelease>", formatar_telefone)

        entry_id.bind("<FocusOut>", carregar_cliente_por_id)
        entry_id.bind("<Return>", carregar_cliente_por_id)


        Label(form_frame, text="ENDEREÇO", font=("Arial", 14, "bold"), bg=tela["bg"]).grid(
            row=3, column=0, sticky="w", pady=15, padx=(0, 10))
        entry_endereco = Text(form_frame, font=("Arial", 24), bg=tema_atual["bg_entry"], fg=tema_atual["txt_entry"], height=2)
        entry_endereco.grid(row=3, column=1, pady=15, sticky="ew")

        Label(tela, text="OBSERVAÇÕES", font=("Arial", 24, "bold"), bg=tela["bg"]).pack(anchor="w", padx=20, pady=(10, 0))

        frame_obs = Frame(tela, bg=tela["bg"])
        frame_obs.pack(fill="both", expand=True, padx=20, pady=15)

        text_observacoes = Text(frame_obs, font=("Arial", 24), bg=tema_atual["bg_entry"], fg=tema_atual["txt_entry"], height=5)
        text_observacoes.pack(fill="both", expand=True)

        button_frame = Frame(tela, bg=tela["bg"])
        button_frame.pack(fill="x", padx=20, pady=10)

        btn_criar = Button(button_frame, text="SALVAR CLIENTE", font=("Arial", 16, "bold"), bg=tema_atual["bg_bt_big"], fg=tema_atual["txt_bt_big"], command=criar_cliente)
        btn_criar.pack(fill="x")

        entry_nome.bind("<FocusOut>", lambda e: capitalizar_primeira_letra(e, entry_nome, "entry"))
        text_observacoes.bind("<FocusOut>", lambda e: capitalizar_primeira_letra(e, text_observacoes, "text"))
        entry_endereco.bind("<FocusOut>", lambda e: capitalizar_primeira_letra(e, text_observacoes, "text"))

    if i == 1:

        item_selecionado = None  # "ANDAIME" ou "ESCORA"
        
        # ===== SELEÇÃO DE ITEM (ANDAIME / ESCORA) =====
        item_frame = Frame(tela, bg=tela["bg"])
        item_frame.pack(fill="x", padx=20, pady=(10, 5))
        item_frame.columnconfigure((0, 1), weight=1)

        btn_andaime = Button(
            item_frame,
            text="ANDAIME",
            font=("Arial", 14, "bold"),
            bg=tema_atual["bg_bt_big"],
            fg=tema_atual["txt_bt_big"],
            relief="flat",
            height=2,
            cursor="hand2",
            command=lambda: selecionar_item("ANDAIME")
        )
        btn_andaime.grid(row=0, column=0, sticky="ew", padx=(0, 5))

        btn_escora = Button(
            item_frame,
            text="ESCORA",
            font=("Arial", 14, "bold"),
            bg=tema_atual["bg_bt_big"],
            fg=tema_atual["txt_bt_big"],
            relief="flat",
            height=2,
            cursor="hand2",
            command=lambda: selecionar_item("ESCORA")
        )
        btn_escora.grid(row=0, column=1, sticky="ew", padx=(5, 0))

        form_frame = Frame(tela, bg=tela["bg"])
        form_frame.pack(fill="both", expand=True, padx=20, pady=10)
        form_frame.columnconfigure(1, weight=1)

        # ID ALUGUEL
        Label(form_frame, text="ID ALUGUEL", font=("Arial", 14, "bold"), bg=tela["bg"]).grid(
            row=0, column=0, sticky="w", pady=10, padx=(0, 10))
        id_aluguel_frame = Frame(form_frame, bg=tela["bg"])
        id_aluguel_frame.grid(row=0, column=1, sticky="ew", pady=10)
        id_aluguel_frame.columnconfigure(0, weight=1)

        entry_id_aluguel = Entry(id_aluguel_frame, font=("Arial", 14), bg=tema_atual["bg_entry"], fg=tema_atual["txt_entry"], insertbackground="white")
        entry_id_aluguel.grid(row=0, column=0, sticky="ew")

        btn_lupa_aluguel = Button(id_aluguel_frame, text="🔍", font=("Arial", 14), bg=tema_atual["bg_bt_tiny"], relief="flat",
                                command=abrir_lista_alugueis, cursor="hand2")
        btn_lupa_aluguel.grid(row=0, column=1, padx=(5, 0), ipadx=4)

        entry_id_aluguel.bind("<FocusOut>", carregar_aluguel_por_id)
        entry_id_aluguel.bind("<Return>", carregar_aluguel_por_id)

        atualizar_proximo_id_aluguel()
        entry_id_aluguel.config(state="disabled")

        # ID CLIENTE
        Label(form_frame, text="ID CLIENTE", font=("Arial", 14, "bold"), bg=tela["bg"]).grid(
            row=1, column=0, sticky="w", pady=10, padx=(0, 10))
        cliente_frame = Frame(form_frame, bg=tela["bg"])
        cliente_frame.grid(row=1, column=1, sticky="ew", pady=10)
        cliente_frame.columnconfigure(0, weight=1) 
    

        entry_cliente_id = Entry(cliente_frame, font=("Arial", 14), bg=tema_atual["bg_entry"], fg=tema_atual["txt_entry"], insertbackground="white")
        entry_cliente_id.grid(row=0, column=0, sticky="ew")

        btn_lupa_cliente = Button(cliente_frame, text="🔍", font=("Arial", 14), bg=tema_atual["bg_bt_tiny"], relief="flat",
                                command=lambda: abrir_lista_clientes(selecionar_apenas_id=True), cursor="hand2")
        btn_lupa_cliente.grid(row=0, column=1, padx=(5, 0), ipadx=4)

        label_id_aluguel_fake = Label(
            id_aluguel_frame,
            text="",
            font=("Arial", 14),
            bg=tema_atual["txt_select_entry"],
            fg=tema_atual["bg_select_entry"],
            anchor="w",
            relief="sunken",
            cursor="hand2"
        )

        label_id_aluguel_fake.grid(row=0, column=0, sticky="ew")
        label_id_aluguel_fake.grid_remove()

        label_id_aluguel_fake.bind("<Button-1>", lambda e: limpar_formulario_aluguel())

        # Após os campos de ID, ainda dentro de form_frame
        Label(form_frame, text="LOCAÇÃO", font=("Arial", 14, "bold"), bg=tela["bg"]).grid(
            row=2, column=0, sticky="w", pady=10, padx=(0, 10))
        entry_emprestimo = Entry(form_frame, font=("Arial", 14), bg=tema_atual["bg_entry"], fg=tema_atual["txt_entry"], insertbackground="white")
        entry_emprestimo.grid(row=2, column=1, pady=10, sticky="ew")

        Label(form_frame, text="DEVOLUÇÃO PREVISTA", font=("Arial", 14, "bold"), bg=tela["bg"]).grid(
            row=3, column=0, sticky="w", pady=10, padx=(0, 10))
        entry_prevista = Entry(form_frame, font=("Arial", 14), bg=tema_atual["bg_entry"], fg=tema_atual["txt_entry"], insertbackground="white")
        entry_prevista.grid(row=3, column=1, pady=10, sticky="ew")

        Label(form_frame, text="VALOR TOTAL", font=("Arial", 14, "bold"), bg=tela["bg"]).grid(
            row=7, column=0, sticky="w", pady=10, padx=(0, 10))
        entry_total = Entry(form_frame, font=("Arial", 14), bg=tema_atual["bg_entry"], fg=tema_atual["txt_entry"], insertbackground="white")
        entry_total.grid(row=7, column=1, pady=10, sticky="ew")

        # OBSERVAÇÕES - versão com Entry
        Label(form_frame, text="OBSERVAÇÕES", font=("Arial", 14, "bold"), bg=tela["bg"]).grid(
            row=8, column=0, sticky="w", pady=10, padx=(0, 10))

        entry_observacoes = Entry(form_frame, font=("Arial", 14), bg=tema_atual["bg_entry"], fg=tema_atual["txt_entry"], insertbackground="white")
        entry_observacoes.grid(row=8, column=1, pady=10, sticky="ew")
        entry_observacoes.bind("<FocusOut>", lambda e: capitalizar_primeira_letra(e, entry_observacoes, "entry"))

        # ESTADO DE PAGAMENTO
        Label(form_frame, text="ESTADO DE PAGAMENTO", font=("Arial", 14, "bold"), bg=tela["bg"]).grid(
            row=9, column=0, sticky="w", pady=10, padx=(0, 10))

        estado_pagamento_var = IntVar()
        estado_pagamento_var.set(0)  # A PAGAR por padrão

        # Frame para agrupar os botões lado a lado
        frame_estado_pagamento = Frame(form_frame, bg=tela["bg"])
        frame_estado_pagamento.grid(row=9, column=1, columnspan=2, sticky="w")

        Radiobutton(frame_estado_pagamento, text="PAGO", variable=estado_pagamento_var, value=1, bg=tela["bg"]).pack(side="left", padx=(0, 10))
        Radiobutton(frame_estado_pagamento, text="A PAGAR", variable=estado_pagamento_var, value=0, bg=tela["bg"]).pack(side="left", padx=(0, 10))

        # Preencher a data de hoje no empréstimo
        preencher_data_hoje(entry_emprestimo)

        # Formatar datas
        entry_emprestimo.bind("<KeyRelease>", lambda e: formatar_data(e, entry_emprestimo))
        entry_prevista.bind("<KeyRelease>", lambda e: formatar_data(e, entry_prevista))

        btn_pdf = Button(form_frame, text="📄 PDF", font=("Arial", 12), command=lambda: gerar_pdf(extrair_id_cliente(entry_cliente_id), entry_id_aluguel.get()), cursor="hand2", bg=tema_atual["bg_bt_tiny"], relief="flat")
        btn_pdf.grid(row=9, column=2, sticky="w", padx=(5, 0)) 

        # ===== FRAME DE QUANTIDADES (DINÂMICO) =====
        frame_quantidades = Frame(form_frame, bg=tela["bg"])
        frame_quantidades.grid(column=0, columnspan=3, sticky="ew", pady=(10, 0))

        # BOTÃO CRIAR
        button_frame = Frame(tela, bg=tela["bg"])
        button_frame.pack(fill="x", padx=20, pady=10)

        btn_criar_aluguel = Button(button_frame, text="CRIAR", font=("Arial", 14, "bold"),
                                bg=tema_atual["bg_bt_big"], fg=tema_atual["txt_bt_big"], relief="flat", height=2, command=criar_aluguel)
        btn_criar_aluguel.pack(fill="x", padx=0, pady=0)

        entry_cliente_id.bind("<KeyRelease>", lambda e: entry_cliente_id.config(highlightthickness=0))
        entry_emprestimo.bind("<KeyRelease>", lambda e: entry_emprestimo.config(highlightthickness=0))

    if i == 2:
        form_frame = Frame(tela, bg=tela["bg"])
        form_frame.pack(fill="both", expand=True, padx=20, pady=20)
        form_frame.columnconfigure(0, weight=1)

        Label(form_frame, text="BACKUP ATUAL", font=("Arial", 14, "bold"), bg=tela["bg"]).pack(anchor="w", pady=(0,5))

        frame_backup_atual = Frame(form_frame, bg=tema_atual["bg_entry"], height=40)
        frame_backup_atual.pack(fill="x", pady=(0, 20))

        label_backup_atual = Label(frame_backup_atual, text="Nenhum backup", font=("Arial", 12), 
                                bg=tema_atual["bg_entry"], fg=tema_atual["txt_entry"], anchor="w", padx=10)
        label_backup_atual.pack(fill="both", expand=True)

        # Tornar toda a caixa clicável
        frame_backup_atual.bind("<Button-1>", selecionar_backup)
        label_backup_atual.bind("<Button-1>", selecionar_backup)
        frame_backup_atual.config(cursor="hand2")
        label_backup_atual.config(cursor="hand2")

        btn_gerar_backup = Button(form_frame, text="GERAR BACKUP", font=("Arial", 14, "bold"),
                                bg=tema_atual["bg_bt_tiny"], fg=tema_atual["txt_bt_tiny"], relief="flat", command=gerar_backup)
        btn_gerar_backup.pack(pady=(50, 0))

        btn_gerar_relatorio = Button(form_frame, text="GERAR RELATÓRIO", font=("Arial", 14, "bold"),
                             bg=tema_atual["bg_bt_tiny"], fg=tema_atual["txt_bt_tiny"], relief="flat",
                             command=gerar_relatorio)
        btn_gerar_relatorio.pack(pady=(10, 0))


    telas.append(tela)


janela.bind("<Configure>", atualizar_sidebar)

janela.icone_tk = icone_tk


janela.mainloop()

print("Programa fechado!")