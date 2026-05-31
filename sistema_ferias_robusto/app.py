import sqlite3
from datetime import datetime, date, timedelta
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from pathlib import Path

DB = 'ferias_funcionarios.db'
DATE_FMT = '%d/%m/%Y'


def parse_date(text):
    return datetime.strptime(text.strip(), DATE_FMT).date()


def fmt(d):
    if not d:
        return ''
    if isinstance(d, str):
        d = datetime.strptime(d, '%Y-%m-%d').date()
    return d.strftime(DATE_FMT)


def iso(d):
    return d.strftime('%Y-%m-%d')


def dias_entre(inicio, fim):
    return (fim - inicio).days + 1


def status_ferias(inicio, fim):
    hoje = date.today()
    if inicio <= hoje <= fim:
        return 'Em férias'
    if hoje < inicio:
        return 'Agendada'
    return 'Retornou'


def proximo_vencimento(admissao, tipo_contrato='CLT'):
    hoje = date.today()
    venc = admissao.replace(year=admissao.year + 1)
    while venc <= hoje:
        venc = venc.replace(year=venc.year + 1)
    return venc


def ferias_vencidas(admissao, tipo_contrato='CLT'):
    """Retorna quantidade de períodos aquisitivos vencidos sem férias tiradas (simplificado)."""
    hoje = date.today()
    primeiro = admissao.replace(year=admissao.year + 1)
    if hoje < primeiro:
        return 0
    return hoje.year - primeiro.year - ((hoje.month, hoje.day) < (primeiro.month, primeiro.day)) + 1


def aniversarios_contrato(admissao, hoje=None):
    """Conta quantos aniversários completos de contrato já passaram."""
    if hoje is None:
        hoje = date.today()
    periodos = 0
    ano = admissao.year + 1
    while True:
        try:
            venc = admissao.replace(year=ano)
        except ValueError:
            # Caso 29/02 em ano não bissexto
            venc = admissao.replace(year=ano, day=28)
        if venc > hoje:
            break
        periodos += 1
        ano += 1
    return periodos


def calcular_saldo_pj(admissao, ferias_lancadas_dias, hoje=None):
    """
    Regra PJ solicitada:
    - Com 1 ano completo de contrato: libera 15 dias.
    - Se não sair de férias e completar mais 1 ano: acumula até 30 dias.
    - O saldo PJ fica limitado a 30 dias.
    - Desconta férias já lançadas/agendadas.
    Retorna: (saldo_disponivel, periodos_completos, direito_total)
    """
    if hoje is None:
        hoje = date.today()

    periodos = aniversarios_contrato(admissao, hoje)
    if periodos == 0:
        return 0, 0, 0

    direito_total = min(periodos * 15, 30)
    saldo = direito_total - ferias_lancadas_dias
    return max(saldo, 0), periodos, direito_total


def calcular_saldo_clt(admissao, ferias_lancadas_dias, hoje=None):
    """
    Regra CLT simplificada para controle interno:
    - A cada 12 meses completos libera 30 dias.
    - Desconta férias já lançadas/agendadas.
    """
    if hoje is None:
        hoje = date.today()
    periodos = aniversarios_contrato(admissao, hoje)
    direito_total = periodos * 30
    saldo = direito_total - ferias_lancadas_dias
    return max(saldo, 0), periodos, direito_total


def dias_ferias_lancados(conn, funcionario_id, incluir_futuras=True):
    """Soma dias de férias lançadas. Por padrão inclui futuras para não duplicar saldo."""
    hoje = date.today()
    cur = conn.cursor()
    total = 0
    for ini, fim, dias in cur.execute(
        'SELECT inicio, fim, dias FROM ferias WHERE funcionario_id=?', (funcionario_id,)
    ):
        ini_d = datetime.strptime(ini, '%Y-%m-%d').date()
        if incluir_futuras or ini_d <= hoje:
            total += dias
    return total


# Mantido para compatibilidade com partes antigas do código
def dias_ferias_tirados(conn, funcionario_id):
    return dias_ferias_lancados(conn, funcionario_id, incluir_futuras=True)

class App:
    def __init__(self, root):
        self.root = root
        self.root.title('Sistema de Controle de Férias - CLT e PJ')
        self.root.geometry('1280x780')
        self.root.minsize(1100, 680)
        self.conn = sqlite3.connect(DB)
        self.create_db()
        self.selected_func_id = None
        self.build_ui()
        self.refresh_all()

    def create_db(self):
        cur = self.conn.cursor()
        cur.execute('''CREATE TABLE IF NOT EXISTS funcionarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome TEXT NOT NULL,
            cargo TEXT,
            setor TEXT,
            admissao TEXT NOT NULL,
            tipo_contrato TEXT DEFAULT 'CLT',
            ativo INTEGER DEFAULT 1
        )''')
        # Migração: adiciona coluna tipo_contrato se não existir
        try:
            cur.execute('ALTER TABLE funcionarios ADD COLUMN tipo_contrato TEXT DEFAULT "CLT"')
        except sqlite3.OperationalError:
            pass
        cur.execute('''CREATE TABLE IF NOT EXISTS ferias (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            funcionario_id INTEGER NOT NULL,
            inicio TEXT NOT NULL,
            fim TEXT NOT NULL,
            dias INTEGER NOT NULL,
            observacao TEXT,
            FOREIGN KEY(funcionario_id) REFERENCES funcionarios(id)
        )''')
        self.conn.commit()

    def build_ui(self):
        style = ttk.Style()
        style.theme_use('clam')
        style.configure('Title.TLabel', font=('Segoe UI', 18, 'bold'))
        style.configure('KPI.TLabel', font=('Segoe UI', 14, 'bold'))
        style.configure('Small.TLabel', font=('Segoe UI', 9))
        style.configure('PJ.TLabel', font=('Segoe UI', 10, 'bold'), foreground='#1a6b2e')
        style.configure('CLT.TLabel', font=('Segoe UI', 10, 'bold'), foreground='#1a3b6b')

        # Tags de cor para treeview
        # (serão configuradas após criação das trees)

        top = ttk.Frame(self.root, padding=12)
        top.pack(fill='x')
        ttk.Label(top, text='Sistema de Controle de Férias', style='Title.TLabel').pack(side='left')
        ttk.Button(top, text='Exportar Excel', command=self.export_excel).pack(side='right', padx=4)
        ttk.Button(top, text='Exportar PDF', command=self.export_pdf).pack(side='right', padx=4)

        kpi_frame = ttk.Frame(self.root, padding=(12, 0, 12, 8))
        kpi_frame.pack(fill='x')
        self.kpis = {}
        for key, label in [
            ('total', 'Funcionários'),
            ('ferias', 'Em férias'),
            ('agendadas', 'Férias agendadas'),
            ('retorno', 'Retornam em até 7 dias'),
            ('vencidas', 'Férias vencidas'),
            ('saldo_total', 'Saldo total disponível'),
        ]:
            box = ttk.LabelFrame(kpi_frame, text=label, padding=10)
            box.pack(side='left', fill='x', expand=True, padx=4)
            var = tk.StringVar(value='0')
            ttk.Label(box, textvariable=var, style='KPI.TLabel').pack(anchor='center')
            self.kpis[key] = var

        main = ttk.PanedWindow(self.root, orient='horizontal')
        main.pack(fill='both', expand=True, padx=12, pady=8)

        left = ttk.Frame(main, padding=8)
        right = ttk.Frame(main, padding=8)
        main.add(left, weight=1)
        main.add(right, weight=2)

        # ── Cadastro de funcionário ──────────────────────────────────────
        form = ttk.LabelFrame(left, text='Cadastro de funcionário', padding=10)
        form.pack(fill='x')
        self.nome = tk.StringVar()
        self.cargo = tk.StringVar()
        self.setor = tk.StringVar()
        self.admissao = tk.StringVar()
        self.tipo_contrato = tk.StringVar(value='CLT')

        self._field(form, 'Nome', self.nome, 0)
        self._field(form, 'Cargo', self.cargo, 1)
        self._field(form, 'Setor', self.setor, 2)
        self._field(form, 'Admissão (dd/mm/aaaa)', self.admissao, 3)

        # Tipo de contrato
        ttk.Label(form, text='Tipo de contrato').grid(row=4, column=0, sticky='w', pady=3)
        contrato_frame = ttk.Frame(form)
        contrato_frame.grid(row=4, column=1, sticky='ew', pady=3)
        ttk.Radiobutton(contrato_frame, text='CLT', variable=self.tipo_contrato, value='CLT').pack(side='left', padx=8)
        ttk.Radiobutton(contrato_frame, text='PJ', variable=self.tipo_contrato, value='PJ').pack(side='left', padx=8)

        btns = ttk.Frame(form)
        btns.grid(row=5, column=0, columnspan=2, pady=8, sticky='ew')
        ttk.Button(btns, text='Salvar funcionário', command=self.save_func).pack(side='left', fill='x', expand=True, padx=2)
        ttk.Button(btns, text='Limpar', command=self.clear_func).pack(side='left', fill='x', expand=True, padx=2)
        ttk.Button(btns, text='Excluir', command=self.delete_func).pack(side='left', fill='x', expand=True, padx=2)

        # ── Lançar / Agendar férias ──────────────────────────────────────
        vac = ttk.LabelFrame(left, text='Lançar / Agendar férias', padding=10)
        vac.pack(fill='x', pady=10)
        self.ferias_inicio = tk.StringVar()
        self.ferias_fim = tk.StringVar()
        self.obs = tk.StringVar()
        self._field(vac, 'Início (dd/mm/aaaa)', self.ferias_inicio, 0)
        self._field(vac, 'Fim (dd/mm/aaaa)', self.ferias_fim, 1)
        self._field(vac, 'Observação', self.obs, 2)

        # Preview de dias
        self.preview_dias = tk.StringVar(value='')
        ttk.Label(vac, textvariable=self.preview_dias, style='Small.TLabel').grid(row=3, column=0, columnspan=2, sticky='w')
        self.ferias_inicio.trace_add('write', self._update_preview)
        self.ferias_fim.trace_add('write', self._update_preview)

        ttk.Button(vac, text='💾  Salvar férias do selecionado', command=self.save_vacation).grid(
            row=4, column=0, columnspan=2, sticky='ew', pady=8)

        # Saldo do funcionário selecionado
        self.saldo_label_var = tk.StringVar(value='')
        ttk.Label(left, textvariable=self.saldo_label_var, style='PJ.TLabel').pack(anchor='w', padx=4)

        ttk.Label(left, text='Use datas no formato 27/05/2026.', style='Small.TLabel').pack(anchor='w')

        # ── Tabela de funcionários ───────────────────────────────────────
        cols = ('id', 'nome', 'contrato', 'cargo', 'setor', 'admissao', 'vencidas', 'prox_venc', 'saldo', 'status')
        self.tree = ttk.Treeview(right, columns=cols, show='headings', height=12)
        headers = {
            'id': 'ID', 'nome': 'Nome', 'contrato': 'Contrato', 'cargo': 'Cargo',
            'setor': 'Setor', 'admissao': 'Admissão', 'vencidas': 'Vencidas',
            'prox_venc': 'Próx. venc.', 'saldo': 'Saldo dias', 'status': 'Status'
        }
        widths = {
            'id': 35, 'nome': 170, 'contrato': 70, 'cargo': 110, 'setor': 90,
            'admissao': 85, 'vencidas': 75, 'prox_venc': 95, 'saldo': 80, 'status': 100
        }
        for c in cols:
            self.tree.heading(c, text=headers[c])
            self.tree.column(c, width=widths[c], anchor='center' if c != 'nome' else 'w')

        # Tags visuais para tipos de contrato e status
        self.tree.tag_configure('pj', background='#eafaf1')
        self.tree.tag_configure('clt', background='#eaf0fb')
        self.tree.tag_configure('em_ferias', background='#fff3cd')
        self.tree.tag_configure('agendada', background='#d1ecf1')

        self.tree.pack(fill='both', expand=True)
        self.tree.bind('<<TreeviewSelect>>', self.on_select_func)

        # ── Histórico de férias ──────────────────────────────────────────
        ttk.Label(right, text='Histórico de férias do funcionário selecionado',
                  font=('Segoe UI', 11, 'bold')).pack(anchor='w', pady=(10, 4))
        vac_cols = ('id', 'inicio', 'fim', 'dias', 'retorno', 'dias_retorno', 'status', 'obs')
        self.vac_tree = ttk.Treeview(right, columns=vac_cols, show='headings', height=8)
        vac_headers = {
            'id': 'ID', 'inicio': 'Início', 'fim': 'Fim', 'dias': 'Dias',
            'retorno': 'Retorno', 'dias_retorno': 'Dias até/desde retorno', 'status': 'Status', 'obs': 'Obs'
        }
        for c in vac_cols:
            self.vac_tree.heading(c, text=vac_headers[c])
            self.vac_tree.column(c, width=105, anchor='center')
        self.vac_tree.column('obs', width=180, anchor='w')

        self.vac_tree.tag_configure('agendada', background='#d1ecf1', foreground='#0c5460')
        self.vac_tree.tag_configure('em_ferias', background='#fff3cd', foreground='#856404')
        self.vac_tree.tag_configure('retornou', background='#f8f9fa', foreground='#495057')

        self.vac_tree.pack(fill='both', expand=True)

        btn_row = ttk.Frame(right)
        btn_row.pack(fill='x', pady=5)
        ttk.Button(btn_row, text='🗑  Excluir férias selecionada', command=self.delete_vacation).pack(side='right')

    def _field(self, parent, label, var, row):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky='w', pady=3)
        ttk.Entry(parent, textvariable=var).grid(row=row, column=1, sticky='ew', pady=3)
        parent.columnconfigure(1, weight=1)

    def _update_preview(self, *_):
        try:
            ini = parse_date(self.ferias_inicio.get())
            fim = parse_date(self.ferias_fim.get())
            if fim >= ini:
                d = dias_entre(ini, fim)
                self.preview_dias.set(f'→ {d} dias de férias')
            else:
                self.preview_dias.set('⚠ Fim anterior ao início')
        except Exception:
            self.preview_dias.set('')

    def refresh_all(self):
        self.load_funcs()
        self.load_vacations()
        self.update_kpis()
        self._update_saldo_label()

    def load_funcs(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        cur = self.conn.cursor()
        for row in cur.execute(
            'SELECT id, nome, cargo, setor, admissao, tipo_contrato FROM funcionarios WHERE ativo=1 ORDER BY nome'
        ):
            fid, nome, cargo, setor, adm, tipo = row
            tipo = tipo or 'CLT'
            adm_d = datetime.strptime(adm, '%Y-%m-%d').date()
            status = self.current_status(fid)

            if tipo == 'PJ':
                dias_tirados = dias_ferias_tirados(self.conn, fid)
                saldo, periodos, direito = calcular_saldo_pj(adm_d, dias_tirados)
                saldo_txt = f'{saldo} dias' if periodos > 0 else 'Aguardando 1 ano'
                vencidas = periodos  # períodos aquisitivos vencidos
                prox_venc = fmt(proximo_vencimento(adm_d, tipo))
            else:
                dias_lancados = dias_ferias_lancados(self.conn, fid)
                saldo, periodos, direito = calcular_saldo_clt(adm_d, dias_lancados)
                saldo_txt = f'{saldo} dias' if periodos > 0 else 'Aguardando 1 ano'
                vencidas = ferias_vencidas(adm_d, tipo)
                prox_venc = fmt(proximo_vencimento(adm_d, tipo))

            tag = 'pj' if tipo == 'PJ' else 'clt'
            if status == 'Em férias':
                tag = 'em_ferias'
            elif status == 'Agendada':
                tag = 'agendada'

            self.tree.insert('', 'end', tags=(tag,), values=(
                fid, nome, tipo, cargo or '', setor or '',
                fmt(adm_d), vencidas, prox_venc, saldo_txt, status
            ))

    def current_status(self, fid):
        cur = self.conn.cursor()
        # Pega a féria mais recente (ou futura agendada)
        rows = cur.execute(
            'SELECT inicio, fim FROM ferias WHERE funcionario_id=? ORDER BY inicio DESC', (fid,)
        ).fetchall()
        if not rows:
            return 'Sem férias'
        hoje = date.today()
        # Verifica se alguma está em andamento ou agendada
        for ini_s, fim_s in rows:
            ini_d = datetime.strptime(ini_s, '%Y-%m-%d').date()
            fim_d = datetime.strptime(fim_s, '%Y-%m-%d').date()
            s = status_ferias(ini_d, fim_d)
            if s in ('Em férias', 'Agendada'):
                return s
        # Nenhuma ativa: pega a mais recente
        ini_d = datetime.strptime(rows[0][0], '%Y-%m-%d').date()
        fim_d = datetime.strptime(rows[0][1], '%Y-%m-%d').date()
        return status_ferias(ini_d, fim_d)

    def load_vacations(self):
        for i in self.vac_tree.get_children():
            self.vac_tree.delete(i)
        if not self.selected_func_id:
            return
        cur = self.conn.cursor()
        hoje = date.today()
        for row in cur.execute(
            'SELECT id, inicio, fim, dias, observacao FROM ferias WHERE funcionario_id=? ORDER BY inicio DESC',
            (self.selected_func_id,)
        ):
            vid, ini, fim, dias, obs = row
            ini_d = datetime.strptime(ini, '%Y-%m-%d').date()
            fim_d = datetime.strptime(fim, '%Y-%m-%d').date()
            retorno = fim_d + timedelta(days=1)
            dif = (retorno - hoje).days
            st = status_ferias(ini_d, fim_d)

            tag = {'Agendada': 'agendada', 'Em férias': 'em_ferias', 'Retornou': 'retornou'}.get(st, 'retornou')
            self.vac_tree.insert('', 'end', tags=(tag,), values=(
                vid, fmt(ini_d), fmt(fim_d), dias, fmt(retorno), dif, st, obs or ''
            ))

    def _update_saldo_label(self):
        if not self.selected_func_id:
            self.saldo_label_var.set('')
            return
        cur = self.conn.cursor()
        row = cur.execute(
            'SELECT admissao, tipo_contrato FROM funcionarios WHERE id=?', (self.selected_func_id,)
        ).fetchone()
        if not row:
            self.saldo_label_var.set('')
            return
        adm_d = datetime.strptime(row[0], '%Y-%m-%d').date()
        tipo = row[1] or 'CLT'
        if tipo == 'PJ':
            dias_tirados = dias_ferias_tirados(self.conn, self.selected_func_id)
            saldo, periodos, direito = calcular_saldo_pj(adm_d, dias_tirados)
            if periodos == 0:
                self.saldo_label_var.set('PJ · Ainda no 1º ano de contrato — sem direito a férias')
            else:
                self.saldo_label_var.set(
                    f'PJ · {periodos} período(s) · Direito: {direito} dias · Lançados: {dias_tirados} dias · '
                    f'Saldo disponível: {saldo} dias'
                )
        else:
            dias_lancados = dias_ferias_lancados(self.conn, self.selected_func_id)
            saldo, periodos, direito = calcular_saldo_clt(adm_d, dias_lancados)
            if periodos == 0:
                self.saldo_label_var.set('CLT · Ainda no 1º ano de contrato — sem período vencido')
            else:
                self.saldo_label_var.set(
                    f'CLT · {periodos} período(s) · Direito: {direito} dias · Lançados: {dias_lancados} dias · '
                    f'Saldo disponível: {saldo} dias'
                )

    def update_kpis(self):
        cur = self.conn.cursor()
        total = cur.execute('SELECT COUNT(*) FROM funcionarios WHERE ativo=1').fetchone()[0]
        hoje = date.today()
        em_ferias = 0
        agendadas = 0
        retornos = 0
        vencidas_total = 0
        saldo_total = 0

        funcionarios = cur.execute(
            'SELECT id, admissao, tipo_contrato FROM funcionarios WHERE ativo=1'
        ).fetchall()

        for fid, adm, tipo in funcionarios:
            tipo = tipo or 'CLT'
            adm_d = datetime.strptime(adm, '%Y-%m-%d').date()
            dias_lancados = dias_ferias_lancados(self.conn, fid)

            if tipo == 'CLT':
                saldo, periodos, direito = calcular_saldo_clt(adm_d, dias_lancados)
                if ferias_vencidas(adm_d) > 0 and saldo > 0:
                    vencidas_total += 1
            else:
                saldo, periodos, direito = calcular_saldo_pj(adm_d, dias_lancados)
                if saldo > 0:
                    vencidas_total += 1

            saldo_total += saldo

            ferias = cur.execute('SELECT inicio, fim FROM ferias WHERE funcionario_id=?', (fid,)).fetchall()
            for ini, fim in ferias:
                ini_d = datetime.strptime(ini, '%Y-%m-%d').date()
                fim_d = datetime.strptime(fim, '%Y-%m-%d').date()
                if ini_d <= hoje <= fim_d:
                    em_ferias += 1
                if hoje < ini_d:
                    agendadas += 1
                ret = fim_d + timedelta(days=1)
                if 0 <= (ret - hoje).days <= 7:
                    retornos += 1

        self.kpis['total'].set(str(total))
        self.kpis['ferias'].set(str(em_ferias))
        self.kpis['agendadas'].set(str(agendadas))
        self.kpis['retorno'].set(str(retornos))
        self.kpis['vencidas'].set(str(vencidas_total))
        self.kpis['saldo_total'].set(str(saldo_total))

    def save_func(self):
        try:
            adm = parse_date(self.admissao.get())
            if not self.nome.get().strip():
                raise ValueError('Nome é obrigatório')
            tipo = self.tipo_contrato.get()
            cur = self.conn.cursor()
            if self.selected_func_id:
                cur.execute(
                    'UPDATE funcionarios SET nome=?, cargo=?, setor=?, admissao=?, tipo_contrato=? WHERE id=?',
                    (self.nome.get(), self.cargo.get(), self.setor.get(), iso(adm), tipo, self.selected_func_id)
                )
            else:
                cur.execute(
                    'INSERT INTO funcionarios(nome, cargo, setor, admissao, tipo_contrato) VALUES(?,?,?,?,?)',
                    (self.nome.get(), self.cargo.get(), self.setor.get(), iso(adm), tipo)
                )
            self.conn.commit()
            self.clear_func()
            self.refresh_all()
        except Exception as e:
            messagebox.showerror('Erro', str(e))

    def clear_func(self):
        self.selected_func_id = None
        for var in [self.nome, self.cargo, self.setor, self.admissao,
                    self.ferias_inicio, self.ferias_fim, self.obs]:
            var.set('')
        self.tipo_contrato.set('CLT')
        self.tree.selection_remove(self.tree.selection())
        self.load_vacations()
        self._update_saldo_label()

    def delete_func(self):
        if not self.selected_func_id:
            return messagebox.showwarning('Atenção', 'Selecione um funcionário')
        if messagebox.askyesno('Confirmar', 'Deseja desativar este funcionário?'):
            self.conn.execute('UPDATE funcionarios SET ativo=0 WHERE id=?', (self.selected_func_id,))
            self.conn.commit()
            self.clear_func()
            self.refresh_all()

    def on_select_func(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        vals = self.tree.item(sel[0], 'values')
        self.selected_func_id = vals[0]
        self.nome.set(vals[1])
        self.tipo_contrato.set(vals[2])
        self.cargo.set(vals[3])
        self.setor.set(vals[4])
        self.admissao.set(vals[5])
        self.load_vacations()
        self._update_saldo_label()

    def save_vacation(self):
        if not self.selected_func_id:
            return messagebox.showwarning('Atenção', 'Selecione um funcionário')
        try:
            ini = parse_date(self.ferias_inicio.get())
            fim = parse_date(self.ferias_fim.get())
            if fim < ini:
                raise ValueError('Fim não pode ser antes do início')
            dias = dias_entre(ini, fim)

            # Verificação de saldo por tipo de contrato (CLT ou PJ)
            cur = self.conn.cursor()
            row = cur.execute(
                'SELECT admissao, tipo_contrato FROM funcionarios WHERE id=?', (self.selected_func_id,)
            ).fetchone()
            if row:
                adm_d = datetime.strptime(row[0], '%Y-%m-%d').date()
                tipo = row[1] or 'CLT'
                dias_lancados = dias_ferias_lancados(self.conn, self.selected_func_id)

                if tipo == 'PJ':
                    saldo, periodos, direito = calcular_saldo_pj(adm_d, dias_lancados)
                    if periodos == 0:
                        raise ValueError('Funcionário PJ ainda está no 1º ano — sem direito a férias.')
                    regra = 'PJ: 15 dias após 1 ano, acumulando no máximo 30 dias.'
                else:
                    saldo, periodos, direito = calcular_saldo_clt(adm_d, dias_lancados)
                    if periodos == 0:
                        raise ValueError('Funcionário CLT ainda está no 1º ano — sem período aquisitivo vencido.')
                    regra = 'CLT: 30 dias após cada período de 12 meses.'

                if dias > saldo:
                    if not messagebox.askyesno(
                        'Atenção — saldo de férias',
                        f'Contrato: {tipo}\n{regra}\n\n'
                        f'Direito atual: {direito} dias\n'
                        f'Já lançado/agendado: {dias_lancados} dias\n'
                        f'Saldo disponível: {saldo} dias\n'
                        f'Você está tentando lançar: {dias} dias.\n\n'
                        f'Deseja salvar mesmo assim?'
                    ):
                        return

            self.conn.execute(
                'INSERT INTO ferias(funcionario_id, inicio, fim, dias, observacao) VALUES(?,?,?,?,?)',
                (self.selected_func_id, iso(ini), iso(fim), dias, self.obs.get())
            )
            self.conn.commit()
            self.ferias_inicio.set('')
            self.ferias_fim.set('')
            self.obs.set('')
            self.refresh_all()

            tipo_label = 'agendadas' if ini > date.today() else 'registradas'
            messagebox.showinfo('Sucesso', f'{dias} dias de férias {tipo_label} com sucesso!')
        except Exception as e:
            messagebox.showerror('Erro', str(e))

    def delete_vacation(self):
        sel = self.vac_tree.selection()
        if not sel:
            return messagebox.showwarning('Atenção', 'Selecione um registro de férias para excluir')
        vid = self.vac_tree.item(sel[0], 'values')[0]
        vals = self.vac_tree.item(sel[0], 'values')
        msg = f'Excluir férias de {vals[1]} a {vals[2]} ({vals[3]} dias)?\nEsta ação não pode ser desfeita.'
        if messagebox.askyesno('Confirmar exclusão', msg):
            self.conn.execute('DELETE FROM ferias WHERE id=?', (vid,))
            self.conn.commit()
            self.refresh_all()

    def all_rows(self):
        cur = self.conn.cursor()
        hoje = date.today()
        rows = []
        query = '''SELECT f.nome, f.cargo, f.setor, f.admissao, f.tipo_contrato,
                          fe.inicio, fe.fim, fe.dias, fe.observacao, f.id
                   FROM funcionarios f LEFT JOIN ferias fe ON fe.funcionario_id=f.id
                   WHERE f.ativo=1 ORDER BY f.nome, fe.inicio DESC'''
        for nome, cargo, setor, adm, tipo, ini, fim, dias, obs, fid in cur.execute(query):
            tipo = tipo or 'CLT'
            adm_d = datetime.strptime(adm, '%Y-%m-%d').date()
            if tipo == 'PJ':
                dias_tirados = dias_ferias_tirados(self.conn, fid)
                saldo, periodos, _ = calcular_saldo_pj(adm_d, dias_tirados)
                saldo_txt = f'{saldo}' if periodos > 0 else 'Aguardando'
                vencidas = periodos
            else:
                dias_lancados = dias_ferias_lancados(self.conn, fid)
                saldo, periodos, _ = calcular_saldo_clt(adm_d, dias_lancados)
                saldo_txt = f'{saldo}' if periodos > 0 else 'Aguardando'
                vencidas = ferias_vencidas(adm_d, tipo)

            if ini:
                ini_d = datetime.strptime(ini, '%Y-%m-%d').date()
                fim_d = datetime.strptime(fim, '%Y-%m-%d').date()
                ret = fim_d + timedelta(days=1)
                rows.append([
                    nome, tipo, cargo or '', setor or '', fmt(adm_d), vencidas,
                    fmt(proximo_vencimento(adm_d, tipo)), saldo_txt,
                    fmt(ini_d), fmt(fim_d), dias, fmt(ret), (ret - hoje).days,
                    status_ferias(ini_d, fim_d), obs or ''
                ])
            else:
                rows.append([
                    nome, tipo, cargo or '', setor or '', fmt(adm_d), vencidas,
                    fmt(proximo_vencimento(adm_d, tipo)), saldo_txt,
                    '', '', '', '', '', 'Sem férias', ''
                ])
        return rows

    def export_excel(self):
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill, Alignment
            path = filedialog.asksaveasfilename(
                defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')], initialfile='relatorio_ferias.xlsx'
            )
            if not path:
                return
            wb = Workbook()
            ws = wb.active
            ws.title = 'Relatório de Férias'
            headers = [
                'Nome', 'Contrato', 'Cargo', 'Setor', 'Admissão', 'Períodos vencidos',
                'Próx. vencimento', 'Saldo dias', 'Início férias', 'Fim férias',
                'Dias', 'Retorno', 'Dias até/desde retorno', 'Status', 'Observação'
            ]
            ws.append(headers)
            for row in self.all_rows():
                ws.append(row)
            for cell in ws[1]:
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='1F4E78')
                cell.alignment = Alignment(horizontal='center')
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(
                    max(len(str(c.value or '')) for c in col) + 2, 35
                )
            wb.save(path)
            messagebox.showinfo('Sucesso', f'Excel exportado: {path}')
        except ImportError:
            messagebox.showerror('Biblioteca faltando', 'Instale com: pip install openpyxl')
        except Exception as e:
            messagebox.showerror('Erro', str(e))

    def export_pdf(self):
        try:
            from reportlab.lib import colors
            from reportlab.lib.pagesizes import A4, landscape
            from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
            from reportlab.lib.styles import getSampleStyleSheet
            path = filedialog.asksaveasfilename(
                defaultextension='.pdf', filetypes=[('PDF', '*.pdf')], initialfile='relatorio_ferias.pdf'
            )
            if not path:
                return
            doc = SimpleDocTemplate(path, pagesize=landscape(A4),
                                    rightMargin=18, leftMargin=18, topMargin=18, bottomMargin=18)
            styles = getSampleStyleSheet()
            data = [['Nome', 'Contrato', 'Setor', 'Admissão', 'Saldo', 'Início', 'Fim', 'Dias', 'Retorno', 'Status']]
            for r in self.all_rows():
                data.append([r[0], r[1], r[3], r[4], r[7], r[8], r[9], r[10], r[11], r[13]])
            table = Table(data, repeatRows=1)
            table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1F4E78')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                ('GRID', (0, 0), (-1, -1), 0.25, colors.grey),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 8),
                ('ALIGN', (1, 1), (-1, -1), 'CENTER'),
            ]))
            story = [
                Paragraph('Relatório de Controle de Férias', styles['Title']),
                Paragraph(f'Gerado em {date.today().strftime(DATE_FMT)}', styles['Normal']),
                Spacer(1, 10),
                table,
            ]
            doc.build(story)
            messagebox.showinfo('Sucesso', f'PDF exportado: {path}')
        except ImportError:
            messagebox.showerror('Biblioteca faltando', 'Instale com: pip install reportlab')
        except Exception as e:
            messagebox.showerror('Erro', str(e))


if __name__ == '__main__':
    root = tk.Tk()
    App(root)
    root.mainloop()