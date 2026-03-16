# organizar_processos.py
# Instalar dependências: pip install pandas openpyxl
# tkinter já vem incluso no Python padrão (Windows/macOS/Linux)

import os
import re
import shutil
import threading
import logging
from datetime import datetime

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from tkinter import ttk

try:
    import pandas as pd
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pandas", "openpyxl"])
    import pandas as pd

# ---------------------------------------------------------------------------
# CONSTANTES
# ---------------------------------------------------------------------------

MESES_NUM = {
    1: "Janeiro", 2: "Fevereiro", 3: "Março", 4: "Abril",
    5: "Maio", 6: "Junho", 7: "Julho", 8: "Agosto",
    9: "Setembro", 10: "Outubro", 11: "Novembro", 12: "Dezembro"
}

MESES_TEXTO = {
    "janeiro": "Janeiro", "fevereiro": "Fevereiro", "marco": "Março",
    "março": "Março", "abril": "Abril", "maio": "Maio", "junho": "Junho",
    "julho": "Julho", "agosto": "Agosto", "setembro": "Setembro",
    "outubro": "Outubro", "novembro": "Novembro", "dezembro": "Dezembro"
}

# ---------------------------------------------------------------------------
# FUNÇÕES AUXILIARES
# ---------------------------------------------------------------------------

def normalizar_cpf(valor):
    """
    Remove formatação e completa com zeros à esquerda até 11 dígitos.
    Retorna None se inválido (mais de 11 dígitos).
    """
    if pd.isna(valor):
        return None
    cpf = re.sub(r"[^\d]", "", str(valor))
    cpf = cpf.zfill(11)
    if len(cpf) > 11:
        return None
    return cpf


def normalizar_mes_ano(valor):
    """
    Retorna (mes_extenso, ano_str) a partir de vários formatos possíveis.
    Retorna (None, None) se não conseguir interpretar.
    """
    if pd.isna(valor):
        return None, None

    # Se já é um objeto datetime / Timestamp do pandas
    if isinstance(valor, (pd.Timestamp, datetime)):
        mes = MESES_NUM.get(valor.month)
        ano = str(valor.year)
        return mes, ano

    texto = str(valor).strip()

    # Formato MM/AAAA ou MM-AAAA
    m = re.match(r"^(\d{1,2})[/\-](\d{4})$", texto)
    if m:
        mes_num = int(m.group(1))
        ano = m.group(2)
        mes = MESES_NUM.get(mes_num)
        return mes, ano

    # Formato AAAA/MM ou AAAA-MM
    m = re.match(r"^(\d{4})[/\-](\d{1,2})$", texto)
    if m:
        ano = m.group(1)
        mes_num = int(m.group(2))
        mes = MESES_NUM.get(mes_num)
        return mes, ano

    # Nome do mês por extenso com ano: "Setembro/2025", "setembro 2025", etc.
    m = re.match(r"^([A-Za-zÀ-ú]+)[/\s\-]+(\d{4})$", texto)
    if m:
        nome = m.group(1).lower()
        # remover acentos simples para busca
        nome_sem_acento = nome.replace("ç", "c").replace("ã", "a").replace("é", "e")
        ano = m.group(2)
        mes = MESES_TEXTO.get(nome) or MESES_TEXTO.get(nome_sem_acento)
        return mes, ano

    # Apenas nome do mês
    nome = texto.lower().replace("ç", "c").replace("ã", "a").replace("é", "e")
    mes = MESES_TEXTO.get(nome)
    if mes:
        return mes, None

    return None, None


def nome_unico(destino_arquivo):
    """Evita sobrescrever: adiciona sufixo _1, _2, ... se o arquivo já existir."""
    if not os.path.exists(destino_arquivo):
        return destino_arquivo
    base, ext = os.path.splitext(destino_arquivo)
    contador = 1
    while True:
        novo = f"{base}_{contador}{ext}"
        if not os.path.exists(novo):
            return novo
        contador += 1


def remover_acentos_lower(texto):
    """Normaliza texto para comparação: lowercase + remove acentos comuns."""
    mapa = str.maketrans("àáâãäéêëíîïóôõöúûüçÀÁÂÃÄÉÊËÍÎÏÓÔÕÖÚÛÜÇ",
                         "aaaaaeeeiiioooouuucAAAAEEEIIIOOOOUUUC")
    return texto.lower().translate(mapa)


# ---------------------------------------------------------------------------
# LÓGICA PRINCIPAL
# ---------------------------------------------------------------------------

def processar(excel_path, origem_path, destino_path, mover, col_cpf, col_mes_ano,
              col_tipo, col_pa, log_func, progress_func, concluido_func):
    """
    Função principal executada em thread separada.
    log_func(str)         → adiciona linha na área de log
    progress_func(v, max) → atualiza barra de progresso
    concluido_func()      → chamado ao terminar
    """

    log_lines = []
    planilha_destinos = []

    def log(msg):
        log_func(msg)
        log_lines.append(msg)

    log(f"{'='*60}")
    log(f"  Iniciando organização — {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
    log(f"{'='*60}")
    log(f"  Excel  : {excel_path}")
    log(f"  Origem : {origem_path}")
    log(f"  Destino: {destino_path}")
    log(f"  Modo   : {'MOVER' if mover else 'COPIAR'}")
    log("")

    # --- Leitura do Excel ---
    try:
        df = pd.read_excel(excel_path, dtype=str)
    except FileNotFoundError:
        log(f"❌ ERRO: Arquivo Excel não encontrado: {excel_path}")
        concluido_func()
        return
    except Exception as e:
        log(f"❌ ERRO ao abrir Excel: {e}")
        concluido_func()
        return

    # Verificar colunas
    colunas_necessarias = {col_cpf, col_mes_ano, col_tipo, col_pa}
    colunas_faltando = colunas_necessarias - set(df.columns)
    if colunas_faltando:
        log(f"❌ ERRO: Colunas não encontradas no Excel: {colunas_faltando}")
        log(f"   Colunas disponíveis: {list(df.columns)}")
        concluido_func()
        return

    # Normalizar CPFs da planilha
    registros = []
    for _, row in df.iterrows():
        cpf = normalizar_cpf(row[col_cpf])
        mes, ano = normalizar_mes_ano(row[col_mes_ano])
        tipo = str(row[col_tipo]).strip() if pd.notna(row[col_tipo]) else "Sem Tipo"
        pa = re.sub(r"\s+", "", str(row[col_pa])) if pd.notna(row[col_pa]) else "Sem PA"

        if cpf is None:
            log(f"⚠️  CPF inválido na planilha (linha ignorada): '{row[col_cpf]}'")
            continue
        if mes is None:
            log(f"⚠️  Mês/Ano não reconhecido (linha ignorada): '{row[col_mes_ano]}'")
            continue

        registros.append({"cpf": cpf, "mes": mes, "ano": ano or "SemAno",
                          "tipo": tipo, "pa": pa})

    log(f"📋 {len(registros)} registros válidos carregados do Excel.")
    log("")

    # Indexar por CPF → lista de destinos
    indice = {}
    for r in registros:
        indice.setdefault(r["cpf"], []).append(r)

    # --- Varredura da pasta de origem ---
    try:
        entradas = [e for e in os.scandir(origem_path) if e.is_dir()]
    except FileNotFoundError:
        log(f"❌ ERRO: Pasta de origem não encontrada: {origem_path}")
        concluido_func()
        return

    total_pastas = len(entradas)
    total_arquivos = 0
    total_copiados = 0
    total_nao_id = 0
    total_invalidos = 0

    pasta_nao_id = os.path.join(destino_path, "Não identificados")

    progress_func(0, max(total_pastas, 1))

    for idx, entrada in enumerate(entradas, 1):
        nome_pasta = entrada.name
        cpf_pasta = re.sub(r"[^\d]", "", nome_pasta).zfill(11)

        # Validar CPF da pasta
        if len(cpf_pasta) > 11:
            log(f"❌ Pasta '{nome_pasta}' ignorada → CPF inválido (mais de 11 dígitos)")
            total_invalidos += 1
            progress_func(idx, total_pastas)
            continue

        # Verificar se CPF existe na planilha
        if cpf_pasta not in indice:
            log(f"⚠️  CPF {cpf_pasta} não encontrado na planilha → movendo para 'Não identificados'")
            destino_nao_id = os.path.join(pasta_nao_id, nome_pasta)
            os.makedirs(pasta_nao_id, exist_ok=True)
            if os.path.exists(destino_nao_id):
                destino_nao_id = nome_unico(destino_nao_id)
            shutil.copytree(entrada.path, destino_nao_id)
            total_nao_id += 1
            progress_func(idx, total_pastas)
            continue

        # Listar arquivos dentro da pasta CPF
        arquivos = []
        for raiz, _, nomes in os.walk(entrada.path):
            for nome_arq in nomes:
                arquivos.append(os.path.join(raiz, nome_arq))

        total_arquivos += len(arquivos)

        # Para cada registro correspondente ao CPF
        destinos_registro = indice[cpf_pasta]
        for reg in destinos_registro:
            pasta_destino_final = os.path.join(
                destino_path,
                f"PA {reg['pa']}",
                reg["ano"],
                reg["mes"],
                reg["tipo"],
                cpf_pasta
            )
            os.makedirs(pasta_destino_final, exist_ok=True)

            # Registrar destino desta combinação CPF / Mês-Ano / Tipo / PA
            mes_ano_str = f"{reg['mes']}/{reg['ano']}" if reg["ano"] != "SemAno" else reg["mes"]
            planilha_destinos.append({
                col_cpf: cpf_pasta,
                col_mes_ano: mes_ano_str,
                col_tipo: reg["tipo"],
                col_pa: reg["pa"],
                "Pasta de Destino": pasta_destino_final,
            })

            for arq_path in arquivos:
                nome_arq = os.path.basename(arq_path)
                destino_arq = nome_unico(os.path.join(pasta_destino_final, nome_arq))

                try:
                    if mover and reg == destinos_registro[-1]:
                        # Mover apenas na última iteração (se múltiplos destinos, copia nos anteriores)
                        shutil.move(arq_path, destino_arq)
                    else:
                        shutil.copy2(arq_path, destino_arq)
                    total_copiados += 1
                except Exception as e:
                    log(f"   ❌ Erro ao {'mover' if mover else 'copiar'} '{nome_arq}': {e}")
                    continue

            log(f"✅ CPF {cpf_pasta} → PA {reg['pa']}/{reg['ano']}/{reg['mes']}/{reg['tipo']}")

        progress_func(idx, total_pastas)

    # --- Resumo final ---
    log("")
    log(f"{'='*60}")
    log(f"  CONCLUÍDO — {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
    log(f"{'='*60}")
    log(f"  Pastas de CPF processadas : {total_pastas}")
    log(f"  Arquivos copiados/movidos : {total_copiados}")
    log(f"  CPFs não identificados    : {total_nao_id}")
    log(f"  Pastas inválidas ignoradas: {total_invalidos}")
    log(f"{'='*60}")

    # Gerar planilha Excel com o resumo de destinos
    try:
        if planilha_destinos:
            os.makedirs(destino_path, exist_ok=True)
            df_destinos = pd.DataFrame(planilha_destinos)
            excel_destinos_path = os.path.join(destino_path, "resumo_destinos.xlsx")
            df_destinos.to_excel(excel_destinos_path, index=False)
            log(f"📄 Planilha de destinos salva em: {excel_destinos_path}")
        else:
            log("⚠️  Nenhum registro de destino para gerar planilha.")
    except Exception as e:
        log(f"⚠️  Não foi possível gerar a planilha de destinos: {e}")

    # Salvar log
    try:
        os.makedirs(destino_path, exist_ok=True)
        log_path = os.path.join(destino_path, "log_organizacao.txt")
        with open(log_path, "w", encoding="utf-8") as f:
            f.write("\n".join(log_lines))
        log(f"\n📄 Log salvo em: {log_path}")
    except Exception as e:
        log(f"⚠️  Não foi possível salvar o log: {e}")

    concluido_func()


# ---------------------------------------------------------------------------
# INTERFACE GRÁFICA
# ---------------------------------------------------------------------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Organizador de Processos")
        self.resizable(True, True)
        self.minsize(700, 600)
        self._build_ui()
        self.center_window(750, 680)

    def center_window(self, w, h):
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build_ui(self):
        pad = {"padx": 10, "pady": 4}

        # ---------- Título ----------
        tk.Label(self, text="Organizador de Processos Jurídicos",
                 font=("Segoe UI", 14, "bold")).pack(pady=(14, 2))
        tk.Label(self, text="Organiza PDFs em estrutura PA / Ano / Mês / Tipo / CPF",
                 font=("Segoe UI", 9), fg="#555").pack(pady=(0, 10))

        # ---------- Frame de seleção ----------
        frame = tk.LabelFrame(self, text="Configuração", padx=10, pady=8,
                              font=("Segoe UI", 9, "bold"))
        frame.pack(fill="x", padx=14, pady=4)
        frame.columnconfigure(1, weight=1)

        def linha_seletor(row, label, var, comando, tipo="file"):
            tk.Label(frame, text=label, anchor="w",
                     font=("Segoe UI", 9)).grid(row=row, column=0, sticky="w", pady=3)
            tk.Entry(frame, textvariable=var, font=("Segoe UI", 9))\
                .grid(row=row, column=1, sticky="ew", padx=6)
            tk.Button(frame, text="Selecionar", command=comando,
                      font=("Segoe UI", 8), width=10)\
                .grid(row=row, column=2, padx=(0, 4))

        self.var_excel   = tk.StringVar()
        self.var_origem  = tk.StringVar()
        self.var_destino = tk.StringVar()
        self.var_mover   = tk.BooleanVar(value=False)

        linha_seletor(0, "Arquivo Excel (.xlsx):", self.var_excel,  self._sel_excel)
        linha_seletor(1, "Pasta de Origem (CPFs):", self.var_origem, self._sel_origem)
        linha_seletor(2, "Pasta de Destino:", self.var_destino, self._sel_destino)

        tk.Checkbutton(frame, text="Mover arquivos ao invés de copiar",
                       variable=self.var_mover, font=("Segoe UI", 9))\
            .grid(row=3, column=0, columnspan=3, sticky="w", pady=(6, 2))

        # ---------- Colunas avançadas (expansível) ----------
        self.frame_adv = tk.LabelFrame(self, text="Nomes das colunas no Excel (avançado)",
                                       padx=10, pady=6, font=("Segoe UI", 9, "bold"))
        self.frame_adv.pack(fill="x", padx=14, pady=2)
        self.frame_adv.columnconfigure((1, 3), weight=1)

        self.var_col_cpf     = tk.StringVar(value="CPF")
        self.var_col_mes     = tk.StringVar(value="Mês/Ano")
        self.var_col_tipo    = tk.StringVar(value="Tipo")
        self.var_col_pa      = tk.StringVar(value="N° PA")

        for col, label, var in [
            (0, "Coluna CPF:",     self.var_col_cpf),
            (2, "Coluna Mês/Ano:", self.var_col_mes),
        ]:
            tk.Label(self.frame_adv, text=label, font=("Segoe UI", 9))\
                .grid(row=0, column=col, sticky="w", padx=(0,4))
            tk.Entry(self.frame_adv, textvariable=var, font=("Segoe UI", 9), width=18)\
                .grid(row=0, column=col+1, sticky="ew", padx=(0,10))

        for col, label, var in [
            (0, "Coluna Tipo:", self.var_col_tipo),
            (2, "Coluna N° PA:", self.var_col_pa),
        ]:
            tk.Label(self.frame_adv, text=label, font=("Segoe UI", 9))\
                .grid(row=1, column=col, sticky="w", padx=(0,4), pady=(4,0))
            tk.Entry(self.frame_adv, textvariable=var, font=("Segoe UI", 9), width=18)\
                .grid(row=1, column=col+1, sticky="ew", padx=(0,10), pady=(4,0))

        # ---------- Botão iniciar ----------
        self.btn_iniciar = tk.Button(
            self, text="▶  Iniciar Organização",
            font=("Segoe UI", 10, "bold"), bg="#1a6fc4", fg="white",
            activebackground="#155a9e", activeforeground="white",
            relief="flat", cursor="hand2", height=2,
            command=self._iniciar
        )
        self.btn_iniciar.pack(fill="x", padx=14, pady=(8, 2))

        # ---------- Barra de progresso ----------
        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.pack(fill="x", padx=14, pady=(2, 4))
        self.lbl_progress = tk.Label(self, text="", font=("Segoe UI", 8), fg="#444")
        self.lbl_progress.pack()

        # ---------- Área de log ----------
        tk.Label(self, text="Log de execução:", anchor="w",
                 font=("Segoe UI", 9, "bold")).pack(fill="x", padx=14)
        self.txt_log = scrolledtext.ScrolledText(
            self, font=("Consolas", 8), state="disabled",
            bg="#1e1e1e", fg="#d4d4d4", height=14, relief="flat"
        )
        self.txt_log.pack(fill="both", expand=True, padx=14, pady=(2, 4))

        # Tags de cor
        self.txt_log.tag_config("ok",   foreground="#4ec9b0")
        self.txt_log.tag_config("warn", foreground="#dcdcaa")
        self.txt_log.tag_config("err",  foreground="#f44747")
        self.txt_log.tag_config("info", foreground="#9cdcfe")
        self.txt_log.tag_config("sep",  foreground="#569cd6")

        # ---------- Botão abrir destino (oculto até concluir) ----------
        self.btn_abrir = tk.Button(
            self, text="📂  Abrir pasta de destino",
            font=("Segoe UI", 9), bg="#2d7a2d", fg="white",
            relief="flat", cursor="hand2",
            command=self._abrir_destino
        )

    # --- Seletores ---
    def _sel_excel(self):
        path = filedialog.askopenfilename(
            title="Selecionar arquivo Excel",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")]
        )
        if path:
            self.var_excel.set(path)

    def _sel_origem(self):
        path = filedialog.askdirectory(title="Selecionar pasta de origem (contém subpastas de CPF)")
        if path:
            self.var_origem.set(path)

    def _sel_destino(self):
        path = filedialog.askdirectory(title="Selecionar pasta de destino")
        if path:
            self.var_destino.set(path)

    # --- Log ---
    def _log(self, msg):
        def _inserir():
            self.txt_log.configure(state="normal")
            if msg.startswith("✅"):
                tag = "ok"
            elif msg.startswith("⚠️") or msg.startswith("⚠"):
                tag = "warn"
            elif msg.startswith("❌"):
                tag = "err"
            elif msg.startswith("📋") or msg.startswith("📄"):
                tag = "info"
            elif msg.startswith("="):
                tag = "sep"
            else:
                tag = None
            self.txt_log.insert("end", msg + "\n", tag or "")
            self.txt_log.see("end")
            self.txt_log.configure(state="disabled")
        self.after(0, _inserir)

    # --- Progresso ---
    def _progress(self, valor, maximo):
        def _atualizar():
            self.progress["maximum"] = maximo
            self.progress["value"] = valor
            self.lbl_progress.config(text=f"{valor} / {maximo} pastas processadas")
        self.after(0, _atualizar)

    # --- Concluído ---
    def _concluido(self):
        def _finalizar():
            self.btn_iniciar.configure(state="normal", text="▶  Iniciar Organização")
            self.btn_abrir.pack(fill="x", padx=14, pady=(0, 10))
        self.after(0, _finalizar)

    def _abrir_destino(self):
        path = self.var_destino.get()
        if path and os.path.exists(path):
            import subprocess, sys
            if sys.platform == "win32":
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])

    # --- Iniciar ---
    def _iniciar(self):
        excel   = self.var_excel.get().strip()
        origem  = self.var_origem.get().strip()
        destino = self.var_destino.get().strip()

        if not excel:
            messagebox.showwarning("Atenção", "Selecione o arquivo Excel.")
            return
        if not origem:
            messagebox.showwarning("Atenção", "Selecione a pasta de origem.")
            return
        if not destino:
            messagebox.showwarning("Atenção", "Selecione a pasta de destino.")
            return

        # Limpar log e progresso
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", "end")
        self.txt_log.configure(state="disabled")
        self.progress["value"] = 0
        self.lbl_progress.config(text="")
        self.btn_abrir.pack_forget()
        self.btn_iniciar.configure(state="disabled", text="⏳ Processando...")

        t = threading.Thread(
            target=processar,
            args=(
                excel, origem, destino, self.var_mover.get(),
                self.var_col_cpf.get(), self.var_col_mes.get(),
                self.var_col_tipo.get(), self.var_col_pa.get(),
                self._log, self._progress, self._concluido
            ),
            daemon=True
        )
        t.start()


# ---------------------------------------------------------------------------
# ENTRY POINT
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    app = App()
    app.mainloop()
