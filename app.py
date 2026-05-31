import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3, hashlib, os, sys
from datetime import datetime, date, timedelta
from pathlib import Path

APP_NAME = 'Controle de Férias Pro'
DB_FILE = 'ferias.db'
ALERTA_DIAS = 7

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
except Exception:
    Workbook = None
try:
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet
except Exception:
    SimpleDocTemplate = None

BASE_DIR = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent))
RUN_DIR = Path.cwd()
DB_PATH = RUN_DIR / DB_FILE
ICON_PATH = BASE_DIR / 'icone.ico'


def br_to_date(text):
    text = (text or '').strip()
    for fmt in ('%d/%m/%Y', '%Y-%m-%d'):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise ValueError('Data inválida. Use DD/MM/AAAA')


def fmt(d):
    if isinstance(d, str):
        d = date.fromisoformat(d)
    return d.strftime('%d/%m/%Y')


def hash_pwd(p):
    return hashlib.sha256(p.encode('utf-8')).hexdigest()


class Database:
    def __init__(self, path=DB_PATH):
        self.conn = sqlite3.connect(path)
        self.conn.row_factory = sqlite3.Row
        self.setup()

    def setup(self):
        c = self.conn.cursor()
        c.execute('''CREATE TABLE IF NOT EXISTS usuarios(
            id INTEGER PRIMARY KEY AUTOINCREMENT, usuario TEXT UNIQUE, senha_hash TEXT, nivel TEXT DEFAULT 'admin')''')
        c.execute('''CREATE TABLE IF NOT EXISTS funcionarios(
            id INTEGER PRIMARY KEY AUTOINCREMENT, matricula TEXT UNIQUE, nome TEXT NOT NULL, cargo TEXT, setor TEXT,
            admissao TEXT NOT NULL, status TEXT DEFAULT 'Ativo')''')
        cols = [r[1] for r in c.execute('PRAGMA table_info(funcionarios)').fetchall()]
        if 'matricula' not in cols:
            c.execute('ALTER TABLE funcionarios ADD COLUMN matricula TEXT')
            c.execute("UPDATE funcionarios SET matricula = printf('MAT%04d', id) WHERE matricula IS NULL OR matricula = ''")
        c.execute('''CREATE TABLE IF NOT EXISTS ferias(
            id INTEGER PRIMARY KEY AUTOINCREMENT, funcionario_id INTEGER NOT NULL,
            periodo_inicio TEXT NOT NULL, periodo_fim TEXT NOT NULL,
            dias INTEGER NOT NULL, observacao TEXT,
            FOREIGN KEY(funcionario_id) REFERENCES funcionarios(id))''')
        c.execute('SELECT COUNT(*) FROM usuarios')
        if c.fetchone()[0] == 0:
            c.execute('INSERT INTO usuarios(usuario, senha_hash, nivel) VALUES(?,?,?)', ('admin', hash_pwd('admin123'), 'admin'))
        self.conn.commit()

    def login(self, user, pwd):
        r = self.conn.execute('SELECT * FROM usuarios WHERE usuario=? AND senha_hash=?', (user, hash_pwd(pwd))).fetchone()
        return bool(r)

    def add_func(self, matricula, nome, cargo, setor, admissao):
        if not matricula:
            matricula = None
        self.conn.execute('INSERT INTO funcionarios(matricula,nome,cargo,setor,admissao,status) VALUES(?,?,?,?,?,?)',
                          (matricula, nome, cargo, setor, admissao.isoformat(), 'Ativo'))
        if not matricula:
            fid = self.conn.execute('SELECT last_insert_rowid()').fetchone()[0]
            self.conn.execute('UPDATE funcionarios SET matricula=? WHERE id=?', (f'MAT{fid:04d}', fid))
        self.conn.commit()

    def update_func(self, fid, matricula, nome, cargo, setor, admissao, status):
        self.conn.execute('UPDATE funcionarios SET matricula=?,nome=?,cargo=?,setor=?,admissao=?,status=? WHERE id=?',
                          (matricula, nome, cargo, setor, admissao.isoformat(), status, fid))
        self.conn.commit()

    def del_func(self, fid):
        self.conn.execute('DELETE FROM ferias WHERE funcionario_id=?', (fid,))
        self.conn.execute('DELETE FROM funcionarios WHERE id=?', (fid,))
        self.conn.commit()

    def add_ferias(self, fid, ini, fim, obs):
        dias = (fim - ini).days + 1
        self.conn.execute('INSERT INTO ferias(funcionario_id,periodo_inicio,periodo_fim,dias,observacao) VALUES(?,?,?,?,?)',
                          (fid, ini.isoformat(), fim.isoformat(), dias, obs))
        self.conn.commit()

    def funcionarios(self):
        return self.conn.execute('SELECT * FROM funcionarios ORDER BY nome').fetchall()

    def ferias_full(self):
        return self.conn.execute('''SELECT f.id, fu.matricula, fu.nome, fu.cargo, fu.setor, fu.admissao, f.periodo_inicio, f.periodo_fim, f.dias, f.observacao
        FROM ferias f JOIN funcionarios fu ON fu.id=f.funcionario_id ORDER BY f.periodo_inicio DESC''').fetchall()

    def dashboard(self):
        funcs = self.funcionarios()
        ferias = self.ferias_full()
        return funcs, ferias


class Login(tk.Tk):
    def __init__(self):
        super().__init__()
        self.db = Database()
        self.title(APP_NAME + ' - Login')
        self.geometry('420x300')
        self.resizable(False, False)
        if ICON_PATH.exists():
            self.iconbitmap(str(ICON_PATH))
        frm = ttk.Frame(self, padding=28)
        frm.pack(fill='both', expand=True)
        ttk.Label(frm, text='Controle de Férias Pro', font=('Segoe UI', 18, 'bold')).pack(pady=(0,6))
        ttk.Label(frm, text='Acesso restrito', font=('Segoe UI', 10)).pack(pady=(0,20))
        ttk.Label(frm, text='Usuário').pack(anchor='w')
        self.user = ttk.Entry(frm)
        self.user.pack(fill='x', pady=(2,10))
        self.user.insert(0, 'admin')
        ttk.Label(frm, text='Senha').pack(anchor='w')
        self.pwd = ttk.Entry(frm, show='*')
        self.pwd.pack(fill='x', pady=(2,16))
        ttk.Button(frm, text='Entrar', command=self.do_login).pack(fill='x')
        ttk.Label(frm, text='Primeiro acesso: admin / admin123', foreground='#666').pack(pady=(16,0))
        self.bind('<Return>', lambda e: self.do_login())

    def do_login(self):
        if self.db.login(self.user.get(), self.pwd.get()):
            self.destroy()
            app = App(self.db)
            app.mainloop()
        else:
            messagebox.showerror('Erro', 'Usuário ou senha inválidos')


class App(tk.Tk):
    def __init__(self, db):
        super().__init__()
        self.db = db
        self.title(APP_NAME)
        self.geometry('1180x720')
        if ICON_PATH.exists():
            self.iconbitmap(str(ICON_PATH))
        style = ttk.Style(self)
        style.theme_use('clam')
        style.configure('Title.TLabel', font=('Segoe UI', 18, 'bold'))
        style.configure('Card.TFrame', relief='ridge', borderwidth=1)
        self.create_ui()
        self.refresh_all()

    def create_ui(self):
        top = ttk.Frame(self, padding=12)
        top.pack(fill='x')
        ttk.Label(top, text='Controle de Férias Pro', style='Title.TLabel').pack(side='left')
        search_box = ttk.Frame(top)
        search_box.pack(side='left', padx=24, fill='x', expand=True)
        ttk.Label(search_box, text='Pesquisar matrícula ou nome').pack(anchor='w')
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(search_box, textvariable=self.search_var, width=42)
        self.search_entry.pack(side='left', fill='x', expand=True)
        self.search_entry.bind('<KeyRelease>', lambda e: self.apply_search())
        ttk.Button(search_box, text='Limpar', command=self.clear_search).pack(side='left', padx=4)
        ttk.Button(top, text='Exportar Excel', command=self.export_excel).pack(side='right', padx=4)
        ttk.Button(top, text='Exportar PDF', command=self.export_pdf).pack(side='right', padx=4)
        ttk.Button(top, text='Atualizar', command=self.refresh_all).pack(side='right', padx=4)

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill='both', expand=True, padx=12, pady=8)
        self.tab_dash = ttk.Frame(self.nb, padding=10)
        self.tab_func = ttk.Frame(self.nb, padding=10)
        self.tab_ferias = ttk.Frame(self.nb, padding=10)
        self.nb.add(self.tab_dash, text='Painel')
        self.nb.add(self.tab_func, text='Funcionários')
        self.nb.add(self.tab_ferias, text='Férias')
        self.build_dash(); self.build_func(); self.build_ferias()

    def build_dash(self):
        cards = ttk.Frame(self.tab_dash)
        cards.pack(fill='x')
        self.card_vars = {}
        for key, title in [('ativos','Funcionários ativos'), ('ferias','Em férias'), ('volta','Retornam em até 7 dias'), ('vencidas','Férias vencidas')]:
            f = ttk.Frame(cards, style='Card.TFrame', padding=14)
            f.pack(side='left', fill='x', expand=True, padx=6)
            ttk.Label(f, text=title).pack(anchor='w')
            v = ttk.Label(f, text='0', font=('Segoe UI', 24, 'bold'))
            v.pack(anchor='w')
            self.card_vars[key]=v
        ttk.Label(self.tab_dash, text='Alertas importantes', font=('Segoe UI', 13, 'bold')).pack(anchor='w', pady=(18,5))
        self.alert_tree = ttk.Treeview(self.tab_dash, columns=('tipo','nome','data','dias'), show='headings', height=10)
        for col, w in [('tipo',180),('nome',280),('data',130),('dias',120)]:
            self.alert_tree.heading(col, text=col.title())
            self.alert_tree.column(col, width=w)
        self.alert_tree.pack(fill='both', expand=True)

    def build_func(self):
        form = ttk.LabelFrame(self.tab_func, text='Cadastrar / editar funcionário', padding=10)
        form.pack(fill='x')
        self.f_matricula=tk.StringVar(); self.f_nome=tk.StringVar(); self.f_cargo=tk.StringVar(); self.f_setor=tk.StringVar(); self.f_adm=tk.StringVar(); self.f_status=tk.StringVar(value='Ativo')
        labels=[('Matrícula',self.f_matricula),('Nome',self.f_nome),('Cargo',self.f_cargo),('Setor',self.f_setor),('Admissão DD/MM/AAAA',self.f_adm)]
        for i,(lab,var) in enumerate(labels):
            ttk.Label(form,text=lab).grid(row=0,column=i,sticky='w')
            ttk.Entry(form,textvariable=var,width=24).grid(row=1,column=i,padx=4,pady=4)
        ttk.Combobox(form,textvariable=self.f_status,values=['Ativo','Inativo'],width=12).grid(row=1,column=5,padx=4)
        ttk.Button(form,text='Salvar novo',command=self.save_func).grid(row=1,column=6,padx=4)
        ttk.Button(form,text='Excluir selecionado',command=self.delete_func).grid(row=1,column=7,padx=4)
        self.func_tree=ttk.Treeview(self.tab_func,columns=('id','matricula','nome','cargo','setor','admissao','status'),show='headings')
        for col,w in [('id',50),('matricula',110),('nome',240),('cargo',160),('setor',140),('admissao',120),('status',90)]:
            self.func_tree.heading(col,text=col.title()); self.func_tree.column(col,width=w)
        self.func_tree.pack(fill='both',expand=True,pady=10)

    def build_ferias(self):
        form=ttk.LabelFrame(self.tab_ferias,text='Lançar férias',padding=10); form.pack(fill='x')
        self.v_func=tk.StringVar(); self.v_ini=tk.StringVar(); self.v_fim=tk.StringVar(); self.v_obs=tk.StringVar()
        ttk.Label(form,text='Funcionário').grid(row=0,column=0,sticky='w')
        self.cb_func=ttk.Combobox(form,textvariable=self.v_func,width=36,state='readonly'); self.cb_func.grid(row=1,column=0,padx=4)
        for i,(lab,var) in enumerate([('Início DD/MM/AAAA',self.v_ini),('Fim DD/MM/AAAA',self.v_fim),('Observação',self.v_obs)], start=1):
            ttk.Label(form,text=lab).grid(row=0,column=i,sticky='w')
            ttk.Entry(form,textvariable=var,width=22).grid(row=1,column=i,padx=4)
        ttk.Button(form,text='Lançar férias',command=self.save_ferias).grid(row=1,column=4,padx=4)
        self.ferias_tree=ttk.Treeview(self.tab_ferias,columns=('id','matricula','nome','inicio','fim','dias','status','obs'),show='headings')
        for col,w in [('id',50),('matricula',110),('nome',220),('inicio',120),('fim',120),('dias',80),('status',180),('obs',250)]:
            self.ferias_tree.heading(col,text=col.title()); self.ferias_tree.column(col,width=w)
        self.ferias_tree.pack(fill='both',expand=True,pady=10)

    def status_ferias(self, ini, fim):
        hoje=date.today()
        if ini <= hoje <= fim:
            return f'Em férias - volta em {(fim-hoje).days+1} dia(s)'
        if hoje < ini:
            return f'Sai em {(ini-hoje).days} dia(s)'
        return 'Finalizada'

    def ferias_vencidas_count(self):
        hoje=date.today(); count=0
        funcs=self.db.funcionarios()
        ferias=self.db.ferias_full()
        last_by={}
        for f in ferias:
            last_by[f['nome']]=max(last_by.get(f['nome'], date.min), date.fromisoformat(f['periodo_fim']))
        for fu in funcs:
            if fu['status']!='Ativo': continue
            adm=date.fromisoformat(fu['admissao'])
            base=last_by.get(fu['nome'], adm)
            if (hoje - base).days >= 365:
                count += 1
        return count

    def matches_search(self, row, q):
        if not q:
            return True
        q = q.lower().strip()
        nome = str(row['nome'] or '').lower()
        matricula = str(row['matricula'] or '').lower() if 'matricula' in row.keys() else ''
        return q in nome or q in matricula

    def clear_search(self):
        self.search_var.set('')
        self.apply_search()

    def apply_search(self):
        self.refresh_all(show_alert=False)

    def refresh_all(self, show_alert=True):
        for t in [getattr(self,'func_tree',None),getattr(self,'ferias_tree',None),getattr(self,'alert_tree',None)]:
            if t:
                for i in t.get_children(): t.delete(i)
        funcs, ferias = self.db.dashboard()
        q = self.search_var.get().strip() if hasattr(self, 'search_var') else ''
        visible_funcs = [fu for fu in funcs if self.matches_search(fu, q)]
        visible_names = set(fu['nome'] for fu in visible_funcs)
        for fu in visible_funcs:
            self.func_tree.insert('', 'end', values=(fu['id'],fu['matricula'] or f"MAT{fu['id']:04d}",fu['nome'],fu['cargo'],fu['setor'],fmt(fu['admissao']),fu['status']))
        self.func_map={f"{fu['matricula'] or ('MAT%04d' % fu['id'])} - {fu['nome']}": fu['id'] for fu in funcs}
        self.cb_func['values']=list(self.func_map.keys())
        hoje=date.today(); em=0; volta=0; alerts=[]
        for f in ferias:
            ini=date.fromisoformat(f['periodo_inicio']); fim=date.fromisoformat(f['periodo_fim'])
            st=self.status_ferias(ini,fim)
            if ini <= hoje <= fim: em += 1
            if 0 <= (fim-hoje).days <= ALERTA_DIAS: volta += 1; alerts.append(('Retorno próximo',f['nome'],fmt(fim),(fim-hoje).days))
            if 0 <= (ini-hoje).days <= ALERTA_DIAS: alerts.append(('Entrada de férias próxima',f['nome'],fmt(ini),(ini-hoje).days))
            if not q or f['nome'] in visible_names or q.lower() in str(f['matricula'] or '').lower() or q.lower() in str(f['nome'] or '').lower():
                self.ferias_tree.insert('', 'end', values=(f['id'],f['matricula'] or '',f['nome'],fmt(ini),fmt(fim),f['dias'],st,f['observacao']))
        venc=self.ferias_vencidas_count()
        self.card_vars['ativos'].config(text=str(sum(1 for f in funcs if f['status']=='Ativo')))
        self.card_vars['ferias'].config(text=str(em)); self.card_vars['volta'].config(text=str(volta)); self.card_vars['vencidas'].config(text=str(venc))
        # vencidas alerts
        last_by={}
        for f in ferias:
            last_by[f['nome']]=max(last_by.get(f['nome'], date.min), date.fromisoformat(f['periodo_fim']))
        for fu in funcs:
            if fu['status']=='Ativo':
                base=last_by.get(fu['nome'], date.fromisoformat(fu['admissao']))
                if (hoje-base).days>=365:
                    alerts.append(('Férias vencidas',fu['nome'],fmt(base+timedelta(days=365)),(hoje-base).days-365))
        for a in sorted(alerts, key=lambda x: x[3]): self.alert_tree.insert('', 'end', values=a)
        if alerts and show_alert:
            messagebox.showwarning('Alertas de férias', f'Você tem {len(alerts)} alerta(s) de férias no painel.')

    def save_func(self):
        try:
            if not self.f_nome.get().strip(): raise ValueError('Nome obrigatório')
            self.db.add_func(self.f_matricula.get().strip(), self.f_nome.get().strip(), self.f_cargo.get(), self.f_setor.get(), br_to_date(self.f_adm.get()))
            self.f_matricula.set(''); self.f_nome.set(''); self.f_cargo.set(''); self.f_setor.set(''); self.f_adm.set('')
            self.refresh_all()
        except Exception as e: messagebox.showerror('Erro', str(e))

    def delete_func(self):
        sel=self.func_tree.selection()
        if not sel: return messagebox.showinfo('Selecione','Selecione um funcionário')
        fid=self.func_tree.item(sel[0])['values'][0]
        if messagebox.askyesno('Confirmar','Excluir funcionário e férias vinculadas?'):
            self.db.del_func(fid); self.refresh_all()

    def save_ferias(self):
        try:
            fid=self.func_map[self.v_func.get()]
            ini=br_to_date(self.v_ini.get()); fim=br_to_date(self.v_fim.get())
            if fim < ini: raise ValueError('Fim não pode ser menor que início')
            self.db.add_ferias(fid,ini,fim,self.v_obs.get())
            self.v_ini.set(''); self.v_fim.set(''); self.v_obs.set('')
            self.refresh_all()
        except Exception as e: messagebox.showerror('Erro', str(e))

    def report_rows(self):
        rows=[]
        for f in self.db.ferias_full():
            ini=date.fromisoformat(f['periodo_inicio']); fim=date.fromisoformat(f['periodo_fim'])
            rows.append([f['matricula'] or '', f['nome'],f['cargo'],f['setor'],fmt(ini),fmt(fim),f['dias'],self.status_ferias(ini,fim),f['observacao'] or ''])
        return rows

    def export_excel(self):
        if Workbook is None: return messagebox.showerror('Erro','Instale openpyxl: pip install openpyxl')
        path=filedialog.asksaveasfilename(defaultextension='.xlsx',filetypes=[('Excel','*.xlsx')])
        if not path: return
        wb=Workbook(); ws=wb.active; ws.title='Férias'
        headers=['Matrícula','Nome','Cargo','Setor','Início','Fim','Dias','Status','Observação']; ws.append(headers)
        for cell in ws[1]: cell.font=Font(bold=True); cell.fill=PatternFill('solid', fgColor='D9EAF7'); cell.alignment=Alignment(horizontal='center')
        for r in self.report_rows(): ws.append(r)
        for col in ws.columns: ws.column_dimensions[col[0].column_letter].width=18
        wb.save(path); messagebox.showinfo('Exportado','Excel gerado com sucesso')

    def export_pdf(self):
        if SimpleDocTemplate is None: return messagebox.showerror('Erro','Instale reportlab: pip install reportlab')
        path=filedialog.asksaveasfilename(defaultextension='.pdf',filetypes=[('PDF','*.pdf')])
        if not path: return
        doc=SimpleDocTemplate(path,pagesize=landscape(A4)); styles=getSampleStyleSheet(); elems=[]
        elems.append(Paragraph('Relatório de Férias', styles['Title'])); elems.append(Spacer(1,12))
        data=[['Matrícula','Nome','Cargo','Setor','Início','Fim','Dias','Status','Obs']] + self.report_rows()
        table=Table(data, repeatRows=1)
        table.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.lightblue),('GRID',(0,0),(-1,-1),0.25,colors.grey),('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),('FONTSIZE',(0,0),(-1,-1),8)]))
        elems.append(table); doc.build(elems); messagebox.showinfo('Exportado','PDF gerado com sucesso')

if __name__ == '__main__':
    Login().mainloop()
