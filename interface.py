import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from montarBaseCompleta import gerar_base_completa


class GeradorPDDApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Gerador Base Completa PDD")
        self.root.geometry("800x350")
        self.root.resizable(False, False)

        self.base_anterior = tk.StringVar()
        self.sap_file = tk.StringVar()
        self.fluxo_file = tk.StringVar()
        self.mes_referencia = tk.StringVar()

        self.criar_interface()

    def selecionar_arquivo(self, var):
        arquivo = filedialog.askopenfilename(
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls")]
        )
        if arquivo:
            var.set(arquivo)

    def adicionar_campo(self, parent, texto, var):
        ttk.Label(parent, text=texto).grid(sticky="w", pady=6)

        entry = ttk.Entry(parent, textvariable=var)
        entry.grid(row=self.linha, column=1, sticky="ew", padx=8)

        ttk.Button(
            parent,
            text="📂",
            width=3,
            command=lambda: self.selecionar_arquivo(var)
        ).grid(row=self.linha, column=2)

        self.linha += 1

    def criar_interface(self):

        titulo = ttk.Label(
            self.root,
            text="Gerador Base Completa PDD",
            font=("Segoe UI", 16, "bold")
        )
        titulo.pack(pady=(15, 10))

        frame = ttk.LabelFrame(self.root, text="Arquivos")
        frame.pack(fill="x", padx=20, pady=10)

        frame.columnconfigure(1, weight=1)

        self.linha = 0

        self.adicionar_campo(frame, "Base de Referência", self.base_anterior)
        self.adicionar_campo(frame, "Extração SAP", self.sap_file)
        self.adicionar_campo(frame, "Fluxo de Caixa", self.fluxo_file)

        ttk.Label(frame, text="Mês de Referência").grid(
            row=self.linha,
            column=0,
            sticky="w",
            pady=6
        )

        ttk.Entry(
            frame,
            textvariable=self.mes_referencia,
            width=15
        ).grid(
            row=self.linha,
            column=1,
            sticky="w",
            padx=8
        )

        ttk.Button(
            self.root,
            text="Gerar Base Completa",
            command=self.gerar_base
        ).pack(pady=25)

    def gerar_base(self):

        if not all([
            self.base_anterior.get(),
            self.sap_file.get(),
            self.fluxo_file.get(),
            self.mes_referencia.get()
        ]):
            messagebox.showwarning(
                "Atenção",
                "Preencha todos os campos."
            )
            return

        try:

            gerar_base_completa(
                self.base_anterior.get(),
                self.sap_file.get(),
                self.fluxo_file.get(),
                self.mes_referencia.get()
            )

            messagebox.showinfo(
                "Sucesso",
                "Base gerada com sucesso!"
            )

        except Exception as e:
            messagebox.showerror("Erro", str(e))


if __name__ == "__main__":
    root = tk.Tk()

    style = ttk.Style(root)
    style.theme_use("vista")   # Windows moderno

    GeradorPDDApp(root)
    root.mainloop()