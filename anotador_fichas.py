# -*- coding: utf-8 -*-
"""
Anotador (versão fichas + tabela) — aplicativo local em Python (Tkinter + SQLite)

Alterações solicitadas pelo Yvan:
- "Data do ocorrido" mantida, mas agora é AUTOMÁTICA (momento da criação). Não há campo para editar.
- Busca apenas por SOLICITANTE.
- Filtro apenas por STATUS.
- Exibição em FICHAS (lista vertical, tamanho MÉDIO) com Assunto, Solicitante, Data/Hora, Status, Responsáveis,
  descrição RESUMIDA com botão "Ver mais"; botões nas fichas: Encaminhar | Recado Dado | Concluir | Cancelar | Excluir.
- Alternância entre MODO FICHAS e MODO TABELA (botão "Modo Lista / Modo Fichas").
- Janela separada (modal) para editar o recado ao clicar em "Editar" na ficha ou duplo clique na tabela.
- Mantidos: SLA 24h, retenção 3 meses, exportação Excel, multi-responsáveis, edição pós-conclusão permitida.
"""

import sqlite3
from datetime import datetime, timedelta
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

# Exportação para Excel (opcional)
try:
    import pandas as pd
except Exception:
    pd = None

APP_TITLE = "Anotador — Fichas e Tabela"
DB_FILE = "anotador.db"
DATE_FMT = "%d/%m/%Y %H:%M"  # exibição
SLA_HOURS = 24
RETENTION_MONTHS = 3  # 3 meses (~90 dias)

STATUS_OPTIONS = ["Novo", "Repassado", "Recado dado", "Concluído", "Cancelado"]
CANAL_OPTIONS = ["Telefone", "WhatsApp", "E-mail", "Presencial"]
PRIORIDADE_OPTIONS = ["Baixa", "Média", "Alta"]

# ========= Utilitários de data =========

def now_ts():
    return datetime.now()


def to_iso(dt: datetime) -> str:
    return dt.strftime("%Y-%m-%d %H:%M:%S")


def from_iso(s: str | None) -> datetime | None:
    if not s:
        return None
    try:
        return datetime.strptime(s, "%Y-%m-%d %H:%M:%S")
    except Exception:
        return None


def fmt_user_dt(dt: datetime | None) -> str:
    return dt.strftime(DATE_FMT) if dt else ""

# ========= Banco (SQLite) =========

SCHEMA_SQL = """
CREATE TABLE IF NOT EXISTS recados (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    assunto TEXT NOT NULL,
    descricao TEXT NOT NULL,
    solicitante TEXT NOT NULL,
    contato TEXT,
    canal TEXT NOT NULL,
    data_ocorrido TEXT NOT NULL,           -- ISO string (auto na criação)
    data_registro TEXT NOT NULL,           -- ISO string (auto na criação)
    data_repassado TEXT,                   -- ISO string
    recado_dado INTEGER NOT NULL DEFAULT 0, -- 0/1
    data_recado_dado TEXT,                 -- ISO string
    status TEXT NOT NULL,
    prioridade TEXT NOT NULL,
    prazo TEXT NOT NULL,                   -- ISO string (registro + 24h)
    sla_status TEXT NOT NULL               -- "Dentro" / "Fora"
);

CREATE TABLE IF NOT EXISTS responsaveis (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    recado_id INTEGER NOT NULL,
    nome TEXT NOT NULL,
    FOREIGN KEY (recado_id) REFERENCES recados(id) ON DELETE CASCADE
);

CREATE INDEX IF NOT EXISTS idx_recados_status ON recados(status);
CREATE INDEX IF NOT EXISTS idx_recados_prazo ON recados(prazo);
CREATE INDEX IF NOT EXISTS idx_resp_recado ON responsaveis(recado_id);
"""


class Repo:
    def __init__(self, db_path: str):
        self._conn = sqlite3.connect(db_path)
        self._conn.execute("PRAGMA foreign_keys = ON;")
        self._conn.executescript(SCHEMA_SQL)
        self._conn.commit()

    def close(self):
        self._conn.close()

    def retention_cleanup(self):
        cutoff = now_ts() - timedelta(days=RETENTION_MONTHS * 30)
        cutoff_iso = to_iso(cutoff)
        cur = self._conn.cursor()
        cur.execute("DELETE FROM recados WHERE data_registro < ?", (cutoff_iso,))
        self._conn.commit()

    def _calc_sla(self, data_registro_iso: str) -> tuple[str, str]:
        reg = from_iso(data_registro_iso)
        prazo = reg + timedelta(hours=SLA_HOURS)
        sla = "Dentro" if now_ts() <= prazo else "Fora"
        return to_iso(prazo), sla

    def create_recado(self, data: dict) -> int:
        # data_ocorrido e data_registro são automáticos (agora)
        data_reg_iso = to_iso(now_ts())
        data_oc_iso = data_reg_iso  # mantemos o campo, porém automático na criação
        prazo_iso, sla_status = self._calc_sla(data_reg_iso)

        assunto = (data.get("assunto") or "").strip()
        descricao = (data.get("descricao") or "").strip()
        solicitante = (data.get("solicitante") or "").strip()
        contato = (data.get("contato") or "").strip()
        canal = data.get("canal") or CANAL_OPTIONS[0]
        prioridade = data.get("prioridade") or "Média"
        status = data.get("status") or "Novo"
        responsaveis = data.get("responsaveis") or []

        if not assunto or not descricao or not solicitante:
            raise ValueError("Preencha Assunto, Descrição e Solicitante.")

        cur = self._conn.cursor()
        cur.execute(
            """
            INSERT INTO recados(
                assunto, descricao, solicitante, contato, canal,
                data_ocorrido, data_registro, data_repassado,
                recado_dado, data_recado_dado, status, prioridade,
                prazo, sla_status
            ) VALUES (?, ?, ?, ?, ?, ?, ?, NULL, 0, NULL, ?, ?, ?, ?)
            """,
            (
                assunto, descricao, solicitante, contato, canal,
                data_oc_iso, data_reg_iso,
                status, prioridade, prazo_iso, sla_status,
            ),
        )
        rid = cur.lastrowid

        for nome in responsaveis:
            nome = (nome or "").strip()
            if nome:
                cur.execute("INSERT INTO responsaveis(recado_id, nome) VALUES (?, ?)", (rid, nome))
        self._conn.commit()
        return rid

    def update_recado(self, recado_id: int, updates: dict):
        allowed = {"assunto", "descricao", "solicitante", "contato", "canal", "status", "prioridade"}
        sets, params = [], []
        for k, v in updates.items():
            if k not in allowed:
                continue
            sets.append(f"{k} = ?")
            params.append(v)
        if not sets:
            return
        params.append(recado_id)
        sql = f"UPDATE recados SET {', '.join(sets)} WHERE id = ?"
        cur = self._conn.cursor()
        cur.execute(sql, tuple(params))
        self._conn.commit()

    def set_responsaveis(self, recado_id: int, nomes: list[str]):
        cur = self._conn.cursor()
        cur.execute("DELETE FROM responsaveis WHERE recado_id = ?", (recado_id,))
        for n in nomes:
            n = (n or "").strip()
            if n:
                cur.execute("INSERT INTO responsaveis(recado_id, nome) VALUES (?, ?)", (recado_id, n))
        self._conn.commit()

    def encaminhar(self, recado_id: int):
        cur = self._conn.cursor()
        cur.execute("UPDATE recados SET status='Repassado', data_repassado=? WHERE id=?", (to_iso(now_ts()), recado_id))
        self._conn.commit()

    def marcar_recado_dado(self, recado_id: int):
        cur = self._conn.cursor()
        cur.execute(
            "UPDATE recados SET recado_dado=1, data_recado_dado=?, status='Recado dado' WHERE id=?",
            (to_iso(now_ts()), recado_id),
        )
        self._conn.commit()

    def concluir(self, recado_id: int):
        cur = self._conn.cursor()
        cur.execute("UPDATE recados SET status='Concluído' WHERE id=?", (recado_id,))
        self._conn.commit()

    def cancelar(self, recado_id: int):
        cur = self._conn.cursor()
        cur.execute("UPDATE recados SET status='Cancelado' WHERE id=?", (recado_id,))
        self._conn.commit()

    def delete(self, recado_id: int):
        cur = self._conn.cursor()
        cur.execute("DELETE FROM recados WHERE id=?", (recado_id,))
        self._conn.commit()

    def refresh_sla(self):
        cur = self._conn.cursor()
        cur.execute("SELECT id, prazo FROM recados")
        for rid, prazo_iso in cur.fetchall():
            prazo = from_iso(prazo_iso)
            sla = "Dentro" if now_ts() <= prazo else "Fora"
            cur.execute("UPDATE recados SET sla_status=? WHERE id=?", (sla, rid))
        self._conn.commit()

    def fetch(self, filters: dict) -> list[dict]:
        sql_parts = [
            "SELECT r.*, GROUP_CONCAT(resp.nome, ', ') AS responsaveis_str",
            "FROM recados r",
            "LEFT JOIN responsaveis resp ON resp.recado_id = r.id",
        ]
        where, params = [], []
        status = filters.get("status")
        solicitante = (filters.get("solicitante") or "").strip()
        if status and status != "(todos)":
            where.append("r.status = ?")
            params.append(status)
        if solicitante:
            where.append("r.solicitante LIKE ?")
            params.append(f"%{solicitante}%")
        sql_parts.append("WHERE 1=1")
        if where:
            sql_parts.append("AND " + " AND ".join(where))
        sql_parts.append("GROUP BY r.id ORDER BY r.data_registro DESC")
        sql = "\n".join(sql_parts)
        cur = self._conn.cursor()
        cur.execute(sql, tuple(params))
        cols = [d[0] for d in cur.description]
        return [dict(zip(cols, r)) for r in cur.fetchall()]

    def get(self, recado_id: int) -> dict | None:
        cur = self._conn.cursor()
        cur.execute("SELECT * FROM recados WHERE id=?", (recado_id,))
        row = cur.fetchone()
        if not row:
            return None
        cols = [d[0] for d in cur.description]
        data = dict(zip(cols, row))
        cur.execute("SELECT nome FROM responsaveis WHERE recado_id=?", (recado_id,))
        data["responsaveis"] = [r[0] for r in cur.fetchall()]
        return data

# ========= UI (Tkinter) =========

class AnotadorApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1120x720")
        self.minsize(980, 640)

        self.repo = Repo(DB_FILE)
        self.repo.retention_cleanup()
        self.repo.refresh_sla()

        self.mode = "cards"  # cards | table

        self._build_menu()
        self._build_filters()
        self._build_new_form()
        self._build_cards_area()
        self._build_table_area()
        self._update_mode_ui()
        self.refresh()

    def destroy(self):
        try:
            self.repo.close()
        finally:
            super().destroy()

    # ---- Menu ----
    def _build_menu(self):
        menubar = tk.Menu(self)
        self.config(menu=menubar)

        m_arquivo = tk.Menu(menubar, tearoff=0)
        m_arquivo.add_command(label="Exportar para Excel...", command=self.export_excel)
        m_arquivo.add_separator()
        m_arquivo.add_command(label="Limpeza (retenção 3 meses)", command=self.run_retention)
        m_arquivo.add_separator()
        m_arquivo.add_command(label="Sair", command=self.quit)
        menubar.add_cascade(label="Arquivo", menu=m_arquivo)

        m_ver = tk.Menu(menubar, tearoff=0)
        m_ver.add_command(label="Alternar Modo (Fichas/Lista)", command=self.toggle_mode)
        menubar.add_cascade(label="Visualizar", menu=m_ver)

        m_ajuda = tk.Menu(menubar, tearoff=0)
        m_ajuda.add_command(label="Sobre", command=self.show_about)
        menubar.add_cascade(label="Ajuda", menu=m_ajuda)

    # ---- Filtros ----
    def _build_filters(self):
        frm = ttk.LabelFrame(self, text="Filtros")
        frm.pack(fill=tk.X, padx=8, pady=(8, 4))

        ttk.Label(frm, text="Status:").grid(row=0, column=0, padx=4, pady=6, sticky=tk.W)
        self.cb_status = ttk.Combobox(frm, state="readonly", width=18, values=["(todos)"] + STATUS_OPTIONS)
        self.cb_status.current(0)
        self.cb_status.grid(row=0, column=1, padx=4, pady=6)

        ttk.Label(frm, text="Solicitante:").grid(row=0, column=2, padx=4, pady=6, sticky=tk.W)
        self.ent_solic_filtro = ttk.Entry(frm, width=28)
        self.ent_solic_filtro.grid(row=0, column=3, padx=4, pady=6)

        self.btn_aplicar = ttk.Button(frm, text="Aplicar", command=self.refresh)
        self.btn_aplicar.grid(row=0, column=4, padx=6)
        self.btn_limpar = ttk.Button(frm, text="Limpar", command=self.clear_filters)
        self.btn_limpar.grid(row=0, column=5, padx=6)

        # Botão de alternância rápida
        self.btn_toggle = ttk.Button(frm, text="Modo: Fichas → Lista", command=self.toggle_mode)
        self.btn_toggle.grid(row=0, column=6, padx=6)

        frm.columnconfigure(7, weight=1)

    # ---- Formulário de novo recado (topo) ----
    def _build_new_form(self):
        frm = ttk.LabelFrame(self, text="Nova anotação")
        frm.pack(fill=tk.X, padx=8, pady=(0, 6))

        ttk.Label(frm, text="Assunto:").grid(row=0, column=0, sticky=tk.W, padx=4, pady=4)
        self.nv_assunto = ttk.Entry(frm, width=46)
        self.nv_assunto.grid(row=0, column=1, sticky=tk.W, padx=4, pady=4)

        ttk.Label(frm, text="Solicitante:").grid(row=0, column=2, sticky=tk.W, padx=4, pady=4)
        self.nv_solic = ttk.Entry(frm, width=28)
        self.nv_solic.grid(row=0, column=3, sticky=tk.W, padx=4, pady=4)

        ttk.Label(frm, text="Contato:").grid(row=0, column=4, sticky=tk.W, padx=4, pady=4)
        self.nv_contato = ttk.Entry(frm, width=26)
        self.nv_contato.grid(row=0, column=5, sticky=tk.W, padx=4, pady=4)

        ttk.Label(frm, text="Canal:").grid(row=1, column=0, sticky=tk.W, padx=4, pady=4)
        self.nv_canal = ttk.Combobox(frm, values=CANAL_OPTIONS, state="readonly", width=18)
        self.nv_canal.current(0)
        self.nv_canal.grid(row=1, column=1, sticky=tk.W, padx=4, pady=4)

        ttk.Label(frm, text="Prioridade:").grid(row=1, column=2, sticky=tk.W, padx=4, pady=4)
        self.nv_prior = ttk.Combobox(frm, values=PRIORIDADE_OPTIONS, state="readonly", width=12)
        self.nv_prior.current(1)
        self.nv_prior.grid(row=1, column=3, sticky=tk.W, padx=4, pady=4)

        ttk.Label(frm, text="Responsáveis (vírgula):").grid(row=1, column=4, sticky=tk.W, padx=4, pady=4)
        self.nv_resps = ttk.Entry(frm, width=26)
        self.nv_resps.grid(row=1, column=5, sticky=tk.W, padx=4, pady=4)

        ttk.Label(frm, text="Descrição:").grid(row=2, column=0, sticky=tk.NW, padx=4, pady=4)
        self.nv_desc = tk.Text(frm, width=120, height=3)
        self.nv_desc.grid(row=2, column=1, columnspan=5, sticky="ew", padx=4, pady=4)

        ttk.Button(frm, text="Salvar anotação", command=self.create_new).grid(row=0, column=6, rowspan=2, padx=8)

    # ---- Área de Fichas (cards) ----
    def _build_cards_area(self):
        self.cards_frame_container = ttk.LabelFrame(self, text="Recados (Fichas)")
        self.cards_frame_container.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))

        # Canvas + scroll para fichas
        self.cards_canvas = tk.Canvas(self.cards_frame_container, highlightthickness=0)
        self.cards_scrollbar = ttk.Scrollbar(self.cards_frame_container, orient="vertical", command=self.cards_canvas.yview)
        self.cards_list_frame = ttk.Frame(self.cards_canvas)

        self.cards_list_frame.bind(
            "<Configure>",
            lambda e: self.cards_canvas.configure(scrollregion=self.cards_canvas.bbox("all"))
        )
        self.cards_canvas.create_window((0, 0), window=self.cards_list_frame, anchor="nw")
        self.cards_canvas.configure(yscrollcommand=self.cards_scrollbar.set)

        self.cards_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.cards_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

    # ---- Área de Tabela (Treeview) ----
    def _build_table_area(self):
        self.table_frame_container = ttk.LabelFrame(self, text="Recados (Lista)")
        self.table_frame_container.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))

        cols = ("id", "assunto", "solicitante", "responsaveis", "canal", "prioridade", "ocorrido", "registro", "prazo", "sla", "status")
        self.tree = ttk.Treeview(self.table_frame_container, columns=cols, show="headings")
        for c, title in zip(cols, [
            "ID", "Assunto", "Solicitante", "Responsáveis", "Canal", "Prioridade", "Ocorrido", "Registro", "Prazo (24h)", "SLA", "Status"
        ]):
            self.tree.heading(c, text=title)
        self.tree.column("id", width=60, anchor=tk.CENTER)
        self.tree.column("assunto", width=240)
        self.tree.column("solicitante", width=160)
        self.tree.column("responsaveis", width=220)
        self.tree.column("canal", width=100, anchor=tk.CENTER)
        self.tree.column("prioridade", width=90, anchor=tk.CENTER)
        self.tree.column("ocorrido", width=140, anchor=tk.CENTER)
        self.tree.column("registro", width=140, anchor=tk.CENTER)
        self.tree.column("prazo", width=140, anchor=tk.CENTER)
        self.tree.column("sla", width=80, anchor=tk.CENTER)
        self.tree.column("status", width=120, anchor=tk.CENTER)

        yb = ttk.Scrollbar(self.table_frame_container, orient="vertical", command=self.tree.yview)
        xb = ttk.Scrollbar(self.table_frame_container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=yb.set, xscrollcommand=xb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        yb.grid(row=0, column=1, sticky="ns")
        xb.grid(row=1, column=0, sticky="ew")

        # Barra de ações
        bar = ttk.Frame(self.table_frame_container)
        bar.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        ttk.Button(bar, text="Encaminhar", command=self.tbl_encaminhar).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="Recado dado", command=self.tbl_recado_dado).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="Concluir", command=self.tbl_concluir).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="Cancelar", command=self.tbl_cancelar).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="Excluir", command=self.tbl_excluir).pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="Editar...", command=self.tbl_editar).pack(side=tk.LEFT, padx=3)

        self.tree.bind("<Double-1>", lambda e: self.tbl_editar())

        self.table_frame_container.rowconfigure(0, weight=1)
        self.table_frame_container.columnconfigure(0, weight=1)

    # ---- Alternância de modo ----
    def toggle_mode(self):
        self.mode = "table" if self.mode == "cards" else "cards"
        self._update_mode_ui()
        self.refresh()

    def _update_mode_ui(self):
        if self.mode == "cards":
            self.cards_frame_container.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))
            self.table_frame_container.forget()
            self.btn_toggle.configure(text="Modo: Fichas → Lista")
        else:
            self.table_frame_container.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))
            self.cards_frame_container.forget()
            self.btn_toggle.configure(text="Modo: Lista → Fichas")

    # ---- Ações principais ----
    def clear_filters(self):
        self.cb_status.current(0)
        self.ent_solic_filtro.delete(0, tk.END)
        self.refresh()

    def _filters(self):
        return {
            "status": self.cb_status.get(),
            "solicitante": self.ent_solic_filtro.get().strip(),
        }

    def refresh(self):
        try:
            self.repo.refresh_sla()
            data = self.repo.fetch(self._filters())
            if self.mode == "cards":
                self._render_cards(data)
            else:
                self._render_table(data)
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    # ---- Criação de novo recado ----
    def create_new(self):
        try:
            assunto = self.nv_assunto.get().strip()
            solicitante = self.nv_solic.get().strip()
            contato = self.nv_contato.get().strip()
            canal = self.nv_canal.get()
            prioridade = self.nv_prior.get()
            descricao = self.nv_desc.get("1.0", tk.END).strip()
            responsaveis = [x.strip() for x in self.nv_resps.get().split(",") if x.strip()]

            rid = self.repo.create_recado({
                "assunto": assunto,
                "descricao": descricao,
                "solicitante": solicitante,
                "contato": contato,
                "canal": canal,
                "prioridade": prioridade,
                "responsaveis": responsaveis,
                "status": "Novo",
            })
            # Limpar campos
            self.nv_assunto.delete(0, tk.END)
            self.nv_solic.delete(0, tk.END)
            self.nv_contato.delete(0, tk.END)
            self.nv_canal.current(0)
            self.nv_prior.current(1)
            self.nv_resps.delete(0, tk.END)
            self.nv_desc.delete("1.0", tk.END)
            messagebox.showinfo("OK", f"Recado criado (ID {rid}).")
            self.refresh()
        except Exception as e:
            messagebox.showerror("Erro ao salvar", str(e))

    # ---- Renderização de fichas ----
    def _render_cards(self, data: list[dict]):
        for w in self.cards_list_frame.winfo_children():
            w.destroy()

        for idx, r in enumerate(data):
            card = ttk.Frame(self.cards_list_frame, padding=10)
            card.grid(row=idx, column=0, sticky="ew", padx=6, pady=6)
            self.cards_list_frame.columnconfigure(0, weight=1)

            # Cabeçalho: Assunto (negrito) + Status (à direita)
            top = ttk.Frame(card)
            top.pack(fill=tk.X)
            lbl_assunto = ttk.Label(top, text=r["assunto"], font=("Segoe UI", 11, "bold"))
            lbl_assunto.pack(side=tk.LEFT)
            lbl_status = ttk.Label(top, text=f"Status: {r['status']}")
            lbl_status.pack(side=tk.RIGHT)

            # Linha 2: Solicitante | Data/Hora | Responsáveis
            mid = ttk.Frame(card)
            mid.pack(fill=tk.X, pady=(4, 2))
            ttk.Label(mid, text=f"Solicitante: {r['solicitante']}").pack(side=tk.LEFT)
            ttk.Label(mid, text=f"  •  Data/Hora: {fmt_user_dt(from_iso(r['data_ocorrido']))}").pack(side=tk.LEFT)
            resp_str = r.get("responsaveis_str") or "—"
            ttk.Label(mid, text=f"  •  Responsáveis: {resp_str}").pack(side=tk.LEFT)

            # Descrição (resumo + ver mais)
            desc_full = r.get("descricao") or ""
            resumo = (desc_full[:180] + "...") if len(desc_full) > 200 else desc_full
            desc_var = tk.StringVar(value=resumo)
            lbl_desc = ttk.Label(card, textvariable=desc_var, wraplength=980, justify=tk.LEFT)
            lbl_desc.pack(fill=tk.X, pady=(2, 4))

            def toggle_desc(var=desc_var, full=desc_full):
                if var.get().endswith("...") and len(full) > 200:
                    var.set(full)
                else:
                    var.set(resumo)

            ttk.Button(card, text="Ver mais", command=toggle_desc).pack(anchor=tk.W)

            # Barra de botões (ações)
            actions = ttk.Frame(card)
            actions.pack(fill=tk.X, pady=(6, 0))
            ttk.Button(actions, text="Encaminhar", command=lambda rid=r['id']: self._act_encaminhar(rid)).pack(side=tk.LEFT, padx=3)
            ttk.Button(actions, text="Recado Dado", command=lambda rid=r['id']: self._act_recado_dado(rid)).pack(side=tk.LEFT, padx=3)
            ttk.Button(actions, text="Concluir", command=lambda rid=r['id']: self._act_concluir(rid)).pack(side=tk.LEFT, padx=3)
            ttk.Button(actions, text="Cancelar", command=lambda rid=r['id']: self._act_cancelar(rid)).pack(side=tk.LEFT, padx=3)
            ttk.Button(actions, text="Excluir", command=lambda rid=r['id']: self._act_excluir(rid)).pack(side=tk.LEFT, padx=3)
            ttk.Button(actions, text="Editar...", command=lambda rid=r['id']: self.open_editor(rid)).pack(side=tk.LEFT, padx=3)

            sep = ttk.Separator(self.cards_list_frame, orient=tk.HORIZONTAL)
            sep.grid(row=idx+1, column=0, sticky="ew", padx=6)

    # ---- Renderização de tabela ----
    def _render_table(self, data: list[dict]):
        self.tree.delete(*self.tree.get_children())
        for r in data:
            self.tree.insert("", tk.END, iid=r["id"], values=(
                r["id"], r["assunto"], r["solicitante"], r.get("responsaveis_str") or "",
                r["canal"], r["prioridade"],
                fmt_user_dt(from_iso(r["data_ocorrido"])),
                fmt_user_dt(from_iso(r["data_registro"])),
                fmt_user_dt(from_iso(r["prazo"])),
                r["sla_status"], r["status"]
            ))

    # ---- Ações de cards ----
    def _act_encaminhar(self, rid: int):
        self.repo.encaminhar(rid)
        self.refresh()

    def _act_recado_dado(self, rid: int):
        self.repo.marcar_recado_dado(rid)
        self.refresh()

    def _act_concluir(self, rid: int):
        self.repo.concluir(rid)
        self.refresh()

    def _act_cancelar(self, rid: int):
        self.repo.cancelar(rid)
        self.refresh()

    def _act_excluir(self, rid: int):
        if messagebox.askyesno("Confirmar", f"Excluir recado {rid} definitivamente?"):
            self.repo.delete(rid)
            self.refresh()

    # ---- Ações da tabela ----
    def _get_selected_id(self) -> int | None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Atenção", "Selecione um recado na lista.")
            return None
        return int(sel[0])

    def tbl_encaminhar(self):
        rid = self._get_selected_id()
        if rid:
            self.repo.encaminhar(rid)
            self.refresh()

    def tbl_recado_dado(self):
        rid = self._get_selected_id()
        if rid:
            self.repo.marcar_recado_dado(rid)
            self.refresh()

    def tbl_concluir(self):
        rid = self._get_selected_id()
        if rid:
            self.repo.concluir(rid)
            self.refresh()

    def tbl_cancelar(self):
        rid = self._get_selected_id()
        if rid:
            self.repo.cancelar(rid)
            self.refresh()

    def tbl_excluir(self):
        rid = self._get_selected_id()
        if rid and messagebox.askyesno("Confirmar", f"Excluir recado {rid} definitivamente?"):
            self.repo.delete(rid)
            self.refresh()

    def tbl_editar(self):
        rid = self._get_selected_id()
        if rid:
            self.open_editor(rid)

    # ---- Editor (janela modal) ----
    def open_editor(self, recado_id: int):
        rec = self.repo.get(recado_id)
        if not rec:
            messagebox.showerror("Erro", "Registro não encontrado.")
            return

        win = tk.Toplevel(self)
        win.title(f"Editar recado #{recado_id}")
        win.transient(self)
        win.grab_set()
        win.geometry("780x560")

        # Campos
        frm = ttk.Frame(win)
        frm.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        ttk.Label(frm, text="Assunto:").grid(row=0, column=0, sticky=tk.W, padx=4, pady=4)
        ent_ass = ttk.Entry(frm, width=64)
        ent_ass.grid(row=0, column=1, columnspan=3, sticky=tk.W, padx=4, pady=4)
        ent_ass.insert(0, rec["assunto"])

        ttk.Label(frm, text="Solicitante:").grid(row=1, column=0, sticky=tk.W, padx=4, pady=4)
        ent_sol = ttk.Entry(frm, width=28)
        ent_sol.grid(row=1, column=1, sticky=tk.W, padx=4, pady=4)
        ent_sol.insert(0, rec["solicitante"])

        ttk.Label(frm, text="Contato:").grid(row=1, column=2, sticky=tk.W, padx=4, pady=4)
        ent_cont = ttk.Entry(frm, width=28)
        ent_cont.grid(row=1, column=3, sticky=tk.W, padx=4, pady=4)
        ent_cont.insert(0, rec.get("contato") or "")

        ttk.Label(frm, text="Canal:").grid(row=2, column=0, sticky=tk.W, padx=4, pady=4)
        cb_canal = ttk.Combobox(frm, values=CANAL_OPTIONS, state="readonly", width=18)
        cb_canal.grid(row=2, column=1, sticky=tk.W, padx=4, pady=4)
        try:
            cb_canal.set(rec["canal"]) if rec.get("canal") in CANAL_OPTIONS else cb_canal.set(CANAL_OPTIONS[0])
        except Exception:
            cb_canal.set(CANAL_OPTIONS[0])

        ttk.Label(frm, text="Prioridade:").grid(row=2, column=2, sticky=tk.W, padx=4, pady=4)
        cb_prior = ttk.Combobox(frm, values=PRIORIDADE_OPTIONS, state="readonly", width=12)
        cb_prior.grid(row=2, column=3, sticky=tk.W, padx=4, pady=4)
        try:
            cb_prior.set(rec["prioridade"]) if rec.get("prioridade") in PRIORIDADE_OPTIONS else cb_prior.set("Média")
        except Exception:
            cb_prior.set("Média")

        ttk.Label(frm, text="Status:").grid(row=3, column=0, sticky=tk.W, padx=4, pady=4)
        cb_status = ttk.Combobox(frm, values=STATUS_OPTIONS, state="readonly", width=18)
        cb_status.grid(row=3, column=1, sticky=tk.W, padx=4, pady=4)
        try:
            cb_status.set(rec["status"]) if rec.get("status") in STATUS_OPTIONS else cb_status.set("Novo")
        except Exception:
            cb_status.set("Novo")

        ttk.Label(frm, text="Responsáveis (vírgula):").grid(row=3, column=2, sticky=tk.W, padx=4, pady=4)
        ent_resp = ttk.Entry(frm, width=28)
        ent_resp.grid(row=3, column=3, sticky=tk.W, padx=4, pady=4)
        ent_resp.insert(0, ", ".join(rec.get("responsaveis", [])))

        ttk.Label(frm, text="Descrição:").grid(row=4, column=0, sticky=tk.NW, padx=4, pady=4)
        txt_desc = tk.Text(frm, width=90, height=14)
        txt_desc.grid(row=4, column=1, columnspan=3, sticky="ew", padx=4, pady=4)
        txt_desc.insert("1.0", rec.get("descricao") or "")

        # Info (somente leitura): datas
        info = ttk.LabelFrame(frm, text="Informações")
        info.grid(row=5, column=0, columnspan=4, sticky="ew", padx=4, pady=8)
        ttk.Label(info, text=f"Ocorrido: {fmt_user_dt(from_iso(rec['data_ocorrido']))}").pack(side=tk.LEFT, padx=6, pady=4)
        ttk.Label(info, text=f"Registro: {fmt_user_dt(from_iso(rec['data_registro']))}").pack(side=tk.LEFT, padx=6, pady=4)
        ttk.Label(info, text=f"Prazo: {fmt_user_dt(from_iso(rec['prazo']))} ({rec['sla_status']})").pack(side=tk.LEFT, padx=6, pady=4)

        # Botões
        btns = ttk.Frame(win)
        btns.pack(fill=tk.X, padx=10, pady=(0, 10))

        def salvar_edicao():
            try:
                self.repo.update_recado(recado_id, {
                    "assunto": ent_ass.get().strip(),
                    "descricao": txt_desc.get("1.0", tk.END).strip(),
                    "solicitante": ent_sol.get().strip(),
                    "contato": ent_cont.get().strip(),
                    "canal": cb_canal.get(),
                    "prioridade": cb_prior.get(),
                    "status": cb_status.get(),
                })
                nomes = [x.strip() for x in ent_resp.get().split(",") if x.strip()]
                self.repo.set_responsaveis(recado_id, nomes)
                win.destroy()
                self.refresh()
            except Exception as e:
                messagebox.showerror("Erro", str(e))

        ttk.Button(btns, text="Salvar", command=salvar_edicao).pack(side=tk.LEFT)
        ttk.Button(btns, text="Fechar", command=win.destroy).pack(side=tk.LEFT, padx=6)

    # ---- Exportar / Retenção / Sobre ----
    def export_excel(self):
        if pd is None:
            messagebox.showerror("Erro", "Pandas não está disponível para exportação.")
            return
        data = self.repo.fetch(self._filters())
        if not data:
            messagebox.showinfo("Exportação", "Nenhum registro para exportar com os filtros atuais.")
            return
        rows = []
        for r in data:
            rows.append({
                "ID": r["id"],
                "Assunto": r["assunto"],
                "Descrição": r["descricao"],
                "Solicitante": r["solicitante"],
                "Contato": r.get("contato"),
                "Canal": r["canal"],
                "Responsáveis": r.get("responsaveis_str") or "",
                "Ocorrido": fmt_user_dt(from_iso(r["data_ocorrido"])),
                "Registro": fmt_user_dt(from_iso(r["data_registro"])),
                "Repassado em": fmt_user_dt(from_iso(r.get("data_repassado"))),
                "Recado dado?": "Sim" if r["recado_dado"] else "Não",
                "Data recado dado": fmt_user_dt(from_iso(r.get("data_recado_dado"))),
                "Status": r["status"],
                "Prioridade": r["prioridade"],
                "Prazo (24h)": fmt_user_dt(from_iso(r["prazo"])),
                "SLA": r["sla_status"],
            })
        path = filedialog.asksaveasfilename(
            title="Salvar como",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")]
        )
        if not path:
            return
        try:
            pd.DataFrame(rows).to_excel(path, index=False, engine="openpyxl")
            messagebox.showinfo("Exportação", f"Arquivo exportado em:\n{path}")
        except Exception as e:
            messagebox.showerror("Erro na exportação", str(e))

    def run_retention(self):
        self.repo.retention_cleanup()
        self.refresh()
        messagebox.showinfo("Limpeza", f"Registros com mais de {RETENTION_MONTHS} meses foram removidos.")

    def show_about(self):
        messagebox.showinfo(
            "Sobre",
            (
                f"{APP_TITLE}\n\n"
                "Programa local para anotar e controlar recados.\n"
                f"SLA: {SLA_HOURS}h | Retenção: {RETENTION_MONTHS} meses\n"
                "Sem anexos. Exporta para Excel.\n"
                "Modos: Fichas e Lista.\n"
            ),
        )


if __name__ == "__main__":
    app = AnotadorApp()
    app.mainloop()
