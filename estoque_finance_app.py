# estoque_finance_app.py
"""
Sistema simples de Estoque + Financeiro
- GUI: Tkinter
- Excel: pandas + openpyxl
- Gráficos: matplotlib (embed com FigureCanvasTkAgg)
Salva em: estoque_finance.xlsx (cria se não existir)
"""

import os
import datetime
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import pandas as pd
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

# CONFIG
EXCEL_FILE = "estoque_finance.xlsx"
SHEET_ESTOQUE = "estoque"
SHEET_FINANCE = "financeiro"

# Colunas padrão
COLS_ESTOQUE = ["item", "quantidade", "unidade", "preco_custo", "preco_venda", "ultima_atualizacao"]
COLS_FINANCE = ["data", "tipo", "descricao", "valor", "categoria"]

# ---------- Helpers para Excel (pandas/openpyxl) ----------
def ensure_workbook():
    """Cria arquivo Excel com abas padrão caso não exista."""
    if not os.path.exists(EXCEL_FILE):
        df_e = pd.DataFrame(columns=COLS_ESTOQUE)
        df_f = pd.DataFrame(columns=COLS_FINANCE)
        with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
            df_e.to_excel(writer, index=False, sheet_name=SHEET_ESTOQUE)
            df_f.to_excel(writer, index=False, sheet_name=SHEET_FINANCE)

def load_data():
    ensure_workbook()
    try:
        xls = pd.read_excel(EXCEL_FILE, sheet_name=None)
    except Exception as e:
        messagebox.showerror("Erro", f"Falha ao abrir {EXCEL_FILE}: {e}")
        # cria vazios
        return pd.DataFrame(columns=COLS_ESTOQUE), pd.DataFrame(columns=COLS_FINANCE)
    estoque = xls.get(SHEET_ESTOQUE, pd.DataFrame(columns=COLS_ESTOQUE))
    financeiro = xls.get(SHEET_FINANCE, pd.DataFrame(columns=COLS_FINANCE))
    # garantir colunas
    for c in COLS_ESTOQUE:
        if c not in estoque.columns: estoque[c] = ""
    for c in COLS_FINANCE:
        if c not in financeiro.columns: financeiro[c] = ""
    return estoque, financeiro

def save_data(estoque_df, financeiro_df):
    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl", mode="w") as writer:
        estoque_df.to_excel(writer, index=False, sheet_name=SHEET_ESTOQUE)
        financeiro_df.to_excel(writer, index=False, sheet_name=SHEET_FINANCE)

# ---------- Operações de negócio ----------
def registrar_movimento(financeiro_df, tipo, descricao, valor, categoria="venda/compra"):
    """tipo: 'entrada' ou 'saida'"""
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    registro = {"data": now, "tipo": tipo, "descricao": descricao, "valor": float(valor), "categoria": categoria}
    financeiro_df = financeiro_df.append(registro, ignore_index=True)
    return financeiro_df

def adicionar_item(estoque_df, item, quantidade, unidade="un", preco_custo=0.0, preco_venda=0.0):
    item = str(item).strip()
    if item == "":
        raise ValueError("Nome de item vazio")
    # se já existe, incrementar quantidade
    mask = estoque_df["item"].astype(str).str.lower() == item.lower()
    if mask.any():
        idx = estoque_df[mask].index[0]
        estoque_df.at[idx, "quantidade"] = float(estoque_df.at[idx, "quantidade"]) + float(quantidade)
        estoque_df.at[idx, "preco_custo"] = preco_custo if preco_custo is not None else estoque_df.at[idx, "preco_custo"]
        estoque_df.at[idx, "preco_venda"] = preco_venda if preco_venda is not None else estoque_df.at[idx, "preco_venda"]
        estoque_df.at[idx, "ultima_atualizacao"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    else:
        novo = {"item": item, "quantidade": float(quantidade), "unidade": unidade,
               "preco_custo": float(preco_custo), "preco_venda": float(preco_venda),
               "ultima_atualizacao": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
        estoque_df = estoque_df.append(novo, ignore_index=True)
    return estoque_df

def diminuir_item(estoque_df, item, quantidade):
    item = str(item).strip()
    mask = estoque_df["item"].astype(str).str.lower() == item.lower()
    if not mask.any():
        raise ValueError("Item não existe no estoque")
    idx = estoque_df[mask].index[0]
    atual = float(estoque_df.at[idx, "quantidade"])
    if quantidade > atual:
        raise ValueError(f"Quantidade insuficiente. Atual: {atual}")
    estoque_df.at[idx, "quantidade"] = atual - float(quantidade)
    estoque_df.at[idx, "ultima_atualizacao"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return estoque_df

# ---------- GUI ----------
class App:
    def __init__(self, root):
        self.root = root
        root.title("Controle de Estoque e Financeiro")
        root.geometry("1000x600")

        # carregar dados
        self.estoque_df, self.financeiro_df = load_data()

        # frames
        left = ttk.Frame(root, padding=8)
        left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        right = ttk.Frame(root, padding=8)
        right.pack(side=tk.RIGHT, fill=tk.Y)

        # Treeview de estoque
        self.tree = ttk.Treeview(left, columns=COLS_ESTOQUE, show="headings", height=18)
        for c in COLS_ESTOQUE:
            self.tree.heading(c, text=c.capitalize())
            self.tree.column(c, width=100, anchor=tk.CENTER)
        self.tree.pack(fill=tk.BOTH, expand=True)
        self.refresh_treeview()

        # Buttons abaixo do treeview
        btn_frame = ttk.Frame(left)
        btn_frame.pack(fill=tk.X, pady=6)
        ttk.Button(btn_frame, text="Adicionar Item (compra)", command=self.ui_adicionar_compra).pack(side=tk.LEFT, padx=4)
        ttk.Button(btn_frame, text="Registrar Venda", command=self.ui_registrar_venda).pack(side=tk.LEFT, padx=4)
        ttk.Button(btn_frame, text="Editar Item", command=self.ui_editar_item).pack(side=tk.LEFT, padx=4)
        ttk.Button(btn_frame, text="Atualizar/Salvar Excel", command=self.ui_salvar).pack(side=tk.LEFT, padx=4)
        ttk.Button(btn_frame, text="Importar Excel...", command=self.ui_importar).pack(side=tk.LEFT, padx=4)

        # Painel direito: formulário rápido + gráfico
        form = ttk.LabelFrame(right, text="Entrada rápida")
        form.pack(fill=tk.X, pady=4)
        ttk.Label(form, text="Item:").grid(row=0, column=0, sticky=tk.W, padx=4, pady=2)
        self.entry_item = ttk.Entry(form)
        self.entry_item.grid(row=0, column=1, pady=2)
        ttk.Label(form, text="Qtd:").grid(row=1, column=0, sticky=tk.W, padx=4)
        self.entry_qtd = ttk.Entry(form)
        self.entry_qtd.grid(row=1, column=1, pady=2)
        ttk.Label(form, text="Unidade:").grid(row=2, column=0, sticky=tk.W, padx=4)
        self.entry_un = ttk.Entry(form)
        self.entry_un.grid(row=2, column=1, pady=2)
        ttk.Label(form, text="Preço Custo:").grid(row=3, column=0, sticky=tk.W, padx=4)
        self.entry_pc = ttk.Entry(form)
        self.entry_pc.grid(row=3, column=1, pady=2)
        ttk.Label(form, text="Preço Venda:").grid(row=4, column=0, sticky=tk.W, padx=4)
        self.entry_pv = ttk.Entry(form)
        self.entry_pv.grid(row=4, column=1, pady=2)
        ttk.Button(form, text="Adicionar (Compra)", command=self.ui_adicionar_compra_quick).grid(row=5, column=0, columnspan=2, pady=6)

        # gráfico
        graph_box = ttk.LabelFrame(right, text="Gráfico mensal (Entradas x Saídas)")
        graph_box.pack(fill=tk.BOTH, expand=True, pady=8)
        self.fig = Figure(figsize=(4,3))
        self.ax = self.fig.add_subplot(111)
        self.canvas = FigureCanvasTkAgg(self.fig, master=graph_box)
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        ttk.Button(right, text="Atualizar Gráfico", command=self.update_plot).pack(pady=4)

        # indicadores simples
        stats = ttk.LabelFrame(right, text="Resumo rápido")
        stats.pack(fill=tk.X)
        self.lbl_total_entrada = ttk.Label(stats, text="Total Entradas: R$0.00")
        self.lbl_total_entrada.pack(anchor=tk.W, padx=6, pady=2)
        self.lbl_total_saida = ttk.Label(stats, text="Total Saídas: R$0.00")
        self.lbl_total_saida.pack(anchor=tk.W, padx=6, pady=2)

        # inicial
        self.update_stats()
        self.update_plot()

    # ---------- UI actions ----------
    def refresh_treeview(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        for _, row in self.estoque_df.iterrows():
            vals = [row.get(c, "") for c in COLS_ESTOQUE]
            # format quantidade
            vals[1] = float(vals[1]) if vals[1] != "" else 0
            self.tree.insert("", tk.END, values=vals)

    def ui_adicionar_compra(self):
    
        item = simpledialog.askstring("Item", "Nome do item (ex: leite):", parent=self.root)
        if not item: return
        try:
            qtd = float(simpledialog.askstring("Quantidade", "Quantidade comprada:", parent=self.root))
        except:
            messagebox.showerror("Erro", "Quantidade inválida")
            return
        unidade = simpledialog.askstring("Unidade", "Unidade (ex: un, kg, ml):", parent=self.root) or "un"
        try:
            preco_custo = float(simpledialog.askstring("Preço custo (por unidade)", "Preço custo por unidade:", parent=self.root) or 0)
        except:
            preco_custo = 0.0
        try:
            preco_venda = float(simpledialog.askstring("Preço venda (por unidade)", "Preço venda por unidade:", parent=self.root) or 0)
        except:
            preco_venda = 0.0

        
        try:
            self.estoque_df = adicionar_item(self.estoque_df, item, qtd, unidade, preco_custo, preco_venda)
        except Exception as e:
            messagebox.showerror("Erro ao adicionar", str(e))
            return
        
        custo_total = qtd * (preco_custo or 0)
        descricao = f"Compra: {qtd} {unidade} de {item}"
        self.financeiro_df = registrar_movimento(self.financeiro_df, "saida", descricao, custo_total, categoria="compra")
        save_data(self.estoque_df, self.financeiro_df)
        self.refresh_treeview()
        self.update_stats()
        self.update_plot()
        messagebox.showinfo("OK", "Compra registrada e Excel atualizado.")

    def ui_adicionar_compra_quick(self):
        item = self.entry_item.get().strip()
        if item == "":
            messagebox.showerror("Erro", "Preencha o nome do item")
            return
        try:
            qtd = float(self.entry_qtd.get() or 0)
        except:
            messagebox.showerror("Erro", "Quantidade inválida")
            return
        unidade = self.entry_un.get() or "un"
        try:
            pc = float(self.entry_pc.get() or 0)
        except:
            pc = 0.0
        try:
            pv = float(self.entry_pv.get() or 0)
        except:
            pv = 0.0
        try:
            self.estoque_df = adicionar_item(self.estoque_df, item, qtd, unidade, pc, pv)
            custo_total = qtd * pc
            self.financeiro_df = registrar_movimento(self.financeiro_df, "saida", f"Compra rápida: {item}", custo_total, categoria="compra")
            save_data(self.estoque_df, self.financeiro_df)
            self.refresh_treeview()
            self.update_stats()
            self.update_plot()
            messagebox.showinfo("OK", f"Compra de {qtd} {unidade} de {item} registrada.")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def ui_registrar_venda(self):
        item = simpledialog.askstring("Venda - Item", "Nome do item vendido:", parent=self.root)
        if not item:
            return
        try:
            qtd = float(simpledialog.askstring("Quantidade", "Quantidade vendida:", parent=self.root))
        except:
            messagebox.showerror("Erro", "Quantidade inválida")
            return
        try:
            preco_venda = float(simpledialog.askstring("Preço venda por unidade", "Preço venda por unidade:", parent=self.root) or 0)
        except:
            preco_venda = 0
        # diminuir estoque e registrar entrada
        try:
            self.estoque_df = diminuir_item(self.estoque_df, item, qtd)
            receita = qtd * preco_venda
            self.financeiro_df = registrar_movimento(self.financeiro_df, "entrada", f"Venda: {item}", receita, categoria="venda")
            save_data(self.estoque_df, self.financeiro_df)
            self.refresh_treeview()
            self.update_stats()
            self.update_plot()
            messagebox.showinfo("OK", f"Venda de {qtd} {item} registrada. Receita R${receita:.2f}")
        except Exception as e:
            messagebox.showerror("Erro na venda", str(e))

    def ui_editar_item(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Selecionar", "Selecione um item na tabela")
            return
        vals = self.tree.item(sel[0])["values"]
        item = vals[0]
       
        try:
            nova_q = float(simpledialog.askstring("Editar quantidade", f"Quantidade atual {vals[1]}. Nova quantidade:", parent=self.root) or vals[1])
        except:
            messagebox.showerror("Erro", "Quantidade inválida")
            return
       
        mask = self.estoque_df["item"].astype(str).str.lower() == str(item).lower()
        if not mask.any():
            messagebox.showerror("Erro", "Item não encontrado")
            return
        idx = self.estoque_df[mask].index[0]
        self.estoque_df.at[idx, "quantidade"] = float(nova_q)
        self.estoque_df.at[idx, "ultima_atualizacao"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        save_data(self.estoque_df, self.financeiro_df)
        self.refresh_treeview()
        messagebox.showinfo("OK", "Item atualizado.")

    def ui_salvar(self):
        try:
            save_data(self.estoque_df, self.financeiro_df)
            messagebox.showinfo("OK", f"Salvo em {EXCEL_FILE}")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def ui_importar(self):
        path = filedialog.askopenfilename(title="Selecionar planilha Excel", filetypes=[("Excel", "*.xlsx *.xls")])
        if not path:
            return
        try:
            xls = pd.read_excel(path, sheet_name=None)
            estoque = xls.get(SHEET_ESTOQUE, pd.DataFrame(columns=COLS_ESTOQUE))
            financeiro = xls.get(SHEET_FINANCE, pd.DataFrame(columns=COLS_FINANCE))
           
            self.estoque_df = estoque
            self.financeiro_df = financeiro
            save_data(self.estoque_df, self.financeiro_df)
            self.refresh_treeview()
            self.update_stats()
            self.update_plot()
            messagebox.showinfo("OK", "Importado e salvo localmente.")
        except Exception as e:
            messagebox.showerror("Erro ao importar", str(e))

   
    def update_plot(self):
      
        if self.financeiro_df is None or len(self.financeiro_df) == 0:
            self.ax.clear(); self.ax.text(0.5,0.5,"Sem dados financeiros", ha="center"); self.canvas.draw(); return
        df = self.financeiro_df.copy()
       
        df["data_parsed"] = pd.to_datetime(df["data"], errors="coerce")
        df = df.dropna(subset=["data_parsed"])
        df["ano_mes"] = df["data_parsed"].dt.to_period("M").astype(str)
        entradas = df[df["tipo"] == "entrada"].groupby("ano_mes")["valor"].sum()
        saidas = df[df["tipo"] == "saida"].groupby("ano_mes")["valor"].sum()
        meses = sorted(list(set(list(entradas.index) + list(saidas.index))))
        entradas_list = [entradas.get(m, 0) for m in meses]
        saidas_list = [saidas.get(m, 0) for m in meses]

        self.ax.clear()
        x = range(len(meses))
        self.ax.plot(x, entradas_list, marker='o', label="Entradas")
        self.ax.plot(x, saidas_list, marker='o', label="Saídas")
        self.ax.set_xticks(x)
        self.ax.set_xticklabels(meses, rotation=45, ha="right")
        self.ax.set_title("Entradas x Saídas por mês")
        self.ax.set_ylabel("Valor (R$)")
        self.ax.legend()
        self.fig.tight_layout()
        self.canvas.draw()

    def update_stats(self):
        if self.financeiro_df is None or len(self.financeiro_df) == 0:
            self.lbl_total_entrada.config(text="Total Entradas: R$0.00")
            self.lbl_total_saida.config(text="Total Saídas: R$0.00")
            return
        df = self.financeiro_df.copy()
        df["valor"] = pd.to_numeric(df["valor"], errors="coerce").fillna(0)
        tot_ent = df[df["tipo"] == "entrada"]["valor"].sum()
        tot_sai = df[df["tipo"] == "saida"]["valor"].sum()
        self.lbl_total_entrada.config(text=f"Total Entradas: R${tot_ent:.2f}")
        self.lbl_total_saida.config(text=f"Total Saídas: R${tot_sai:.2f}")


def main():
    ensure_workbook()
    root = tk.Tk()
    app = App(root)
    root.mainloop()

if __name__ == "__main__":
    main()
