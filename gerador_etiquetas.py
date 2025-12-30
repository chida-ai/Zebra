import tkinter as tk
from tkinter import filedialog, messagebox, ttk, simpledialog
from PIL import Image, ImageTk
import pandas as pd
import os 
import time 
import json
from datetime import datetime
import sys
import re

# --- CONSTANTES GLOBAIS ---
DPI = 203
PAPER_WIDTH_MM = 104
LABEL_WIDTH_MM = 25
LABEL_HEIGHT_MM = 14 
GAP_VERTICAL_MM = 3

# --- CONFIGURAÇÕES DE LAYOUT (agora carregadas de arquivo) ---
CONFIG_LAYOUT = {
    "x_qrcode_offset_mm": 2.0,     # QR Code: +0.5mm para direita
    "x_text_offset_mm": 9.5,       # Texto offset
    "alinhamento_direita": True,   # Alinhar texto à direita
    "remover_ano_ca": True,        # Remover /AAAA do CA
    "font_height": 30,             # Altura fonte ID
    "font_height_normal": 25,      # Altura fonte normal
    "y_offset": 1,                 # Offset vertical
    "spacing": 1                   # Espaçamento entre linhas
}

# --- ESTRUTURAS DE DADOS ---
DIC_MATRIZES = {}
DIC_METODOS_SIGLAS = {}
METODOS_IGNORADOS = []
CATEGORIAS_METODOS = {}
PERFIS_CONFIG = {}

# Ordem padrão das categorias
CATEGORIAS_ORDEM_PADRAO = {
    "INDIVIDUAIS": 1,
    "MS/PA COMBINADA": 2,
    "HIDROCARBONETOS": 3,
    "ECD COMBINADA": 4
}

# --- FUNÇÕES UTILITÁRIAS ---
def get_app_path():
    """Retorna o caminho da aplicação"""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    else:
        return os.path.dirname(os.path.abspath(__file__))

def criar_diretorios_padrao():
    """Cria estrutura de diretórios"""
    app_path = get_app_path()
    dirs = ['config', 'data', 'logs', 'temp', 'images']
    for dir_name in dirs:
        dir_path = os.path.join(app_path, dir_name)
        if not os.path.exists(dir_path):
            os.makedirs(dir_path)
    return app_path

def mm_to_pixels(mm_value):
    """Converte milímetros para pixels"""
    return int(mm_value * DPI / 25.4)

def carregar_config_layout():
    """Carrega configurações de layout do arquivo JSON"""
    global CONFIG_LAYOUT
    app_path = get_app_path()
    config_file = os.path.join(app_path, 'config', 'layout_config.json')
    
    try:
        if os.path.exists(config_file):
            with open(config_file, 'r', encoding='utf-8') as f:
                CONFIG_LAYOUT = json.load(f)
                print("Configuração de layout carregada:", CONFIG_LAYOUT)
        else:
            # Criar arquivo com configurações padrão
            salvar_config_layout()
    except Exception as e:
        print(f"Erro ao carregar configuração de layout: {e}")

def salvar_config_layout():
    """Salva configurações de layout no arquivo JSON"""
    app_path = get_app_path()
    config_file = os.path.join(app_path, 'config', 'layout_config.json')
    
    try:
        with open(config_file, 'w', encoding='utf-8') as f:
            json.dump(CONFIG_LAYOUT, f, indent=4, ensure_ascii=False)
        print("Configuração de layout salva:", CONFIG_LAYOUT)
        return True
    except Exception as e:
        print(f"Erro ao salvar configuração de layout: {e}")
        return False

def processar_atividade(ca_completo):
    """Extrai apenas o número do CA (remove ano se configurado)"""
    if not ca_completo:
        return "CA_INDEF"
    
    ca_str = str(ca_completo).strip().upper()
    
    # Se não começar com CA, tenta encontrar padrão
    if not ca_str.startswith('CA'):
        # Procura padrão CA no texto
        match = re.search(r'CA\d+', ca_str)
        if match:
            ca_str = match.group(0)
        else:
            # Se for apenas números, adiciona CA
            if ca_str.isdigit():
                ca_str = f"CA{ca_str}"
            else:
                return "CA_INDEF"
    
    # Remove ano se configurado
    if CONFIG_LAYOUT.get("remover_ano_ca", True) and '/' in ca_str:
        return ca_str.split('/')[0]
    
    return ca_str

# --- GERENCIADOR DE IMAGENS ---
class ImageManager:
    def __init__(self, app_path):
        self.app_path = app_path
        self.images_dir = os.path.join(app_path, 'images')
        self.logo_image = None
        self.logo_photo = None
        
    def carregar_logo(self, filename="op50.png"):
        """Carrega a imagem do logo"""
        logo_path = os.path.join(self.images_dir, filename)
        
        # Se não encontrar na pasta images, tenta no diretório atual
        if not os.path.exists(logo_path):
            logo_path = os.path.join(self.app_path, filename)
        
        if os.path.exists(logo_path):
            try:
                self.logo_image = Image.open(logo_path)
                # Redimensionar se necessário
                if self.logo_image.width > 200 or self.logo_image.height > 100:
                    self.logo_image.thumbnail((200, 100), Image.Resampling.LANCZOS)
                self.logo_photo = ImageTk.PhotoImage(self.logo_image)
                return True
            except Exception as e:
                print(f"Erro ao carregar logo: {e}")
                return False
        else:
            print(f"Arquivo de logo não encontrado: {logo_path}")
            return False
    
    def criar_logo_padrao(self):
        """Cria um logo padrão se o arquivo não existir"""
        try:
            from PIL import ImageDraw, ImageFont
            
            # Criar imagem
            img = Image.new('RGB', (200, 80), color='#2c3e50')
            d = ImageDraw.Draw(img)
            
            # Texto simples
            d.text((20, 20), "OperatorLab", fill='white')
            d.text((20, 50), "Meio Ambiente", fill='#3498db')
            
            # Salvar
            logo_path = os.path.join(self.images_dir, "op50.png")
            img.save(logo_path)
            
            self.logo_image = img
            self.logo_photo = ImageTk.PhotoImage(img)
            return True
        except Exception as e:
            print(f"Erro ao criar logo padrão: {e}")
            return False

# --- GERENCIADOR DE CONFIGURAÇÕES ---
class GerenciadorConfiguracoes:
    def __init__(self, app_path):
        self.app_path = app_path
        self.config_excel_path = os.path.join(app_path, 'config', 'config_etiquetas.xlsx')
        self.criar_template_excel()
    
    def criar_template_excel(self):
        """Cria template Excel se não existir"""
        if not os.path.exists(self.config_excel_path):
            try:
                # DataFrame para Métodos
                df_metodos = pd.DataFrame(columns=[
                    'Metodo Original', 
                    'Sigla', 
                    'Categoria', 
                    'Ignorar'
                ])
                
                # DataFrame para Matrizes
                df_matrizes = pd.DataFrame(columns=[
                    'Matriz Original',
                    'Abreviacao'
                ])
                
                # Salvar Excel
                with pd.ExcelWriter(self.config_excel_path, engine='openpyxl') as writer:
                    df_metodos.to_excel(writer, sheet_name='Metodos', index=False)
                    df_matrizes.to_excel(writer, sheet_name='Matrizes', index=False)
                
                print(f"Template criado: {self.config_excel_path}")
                return True
            except Exception as e:
                print(f"Erro ao criar template: {e}")
                return False
        return True
    
    def carregar_configuracao(self):
        """Carrega configurações do Excel"""
        global DIC_MATRIZES, DIC_METODOS_SIGLAS, METODOS_IGNORADOS, CATEGORIAS_METODOS
        
        try:
            if not os.path.exists(self.config_excel_path):
                messagebox.showwarning("Aviso", 
                    f"Arquivo de configuração não encontrado.\nCriando template...")
                self.criar_template_excel()
                return False
            
            # Carregar Métodos
            df_metodos = pd.read_excel(self.config_excel_path, sheet_name='Metodos')
            DIC_METODOS_SIGLAS.clear()
            METODOS_IGNORADOS.clear()
            CATEGORIAS_METODOS.clear()
            
            # Inicializar categorias
            for cat_name in CATEGORIAS_ORDEM_PADRAO.keys():
                CATEGORIAS_METODOS[cat_name] = []
            
            for _, row in df_metodos.iterrows():
                metodo_original = str(row['Metodo Original']).strip() if pd.notna(row['Metodo Original']) else ""
                sigla = str(row['Sigla']).strip() if pd.notna(row['Sigla']) else ""
                categoria = str(row['Categoria']).strip() if pd.notna(row['Categoria']) else "INDIVIDUAIS"
                ignorar = str(row.get('Ignorar', 'Não')).strip().lower() == 'sim'
                
                if metodo_original and sigla:
                    DIC_METODOS_SIGLAS[metodo_original] = sigla
                    if ignorar:
                        METODOS_IGNORADOS.append(metodo_original)
                    else:
                        if categoria not in CATEGORIAS_METODOS:
                            CATEGORIAS_METODOS[categoria] = []
                        if sigla not in CATEGORIAS_METODOS[categoria]:
                            CATEGORIAS_METODOS[categoria].append(sigla)
            
            # Carregar Matrizes
            df_matrizes = pd.read_excel(self.config_excel_path, sheet_name='Matrizes')
            DIC_MATRIZES.clear()
            for _, row in df_matrizes.iterrows():
                matriz_original = str(row['Matriz Original']).strip() if pd.notna(row['Matriz Original']) else ""
                abreviacao = str(row['Abreviacao']).strip() if pd.notna(row['Abreviacao']) else ""
                if matriz_original and abreviacao:
                    DIC_MATRIZES[matriz_original] = abreviacao
            
            # Log
            log_file = os.path.join(self.app_path, 'logs', f'config_{datetime.now().strftime("%Y%m%d")}.log')
            with open(log_file, 'a', encoding='utf-8') as f:
                f.write(f"{datetime.now()}: Carregado {len(DIC_METODOS_SIGLAS)} métodos, {len(DIC_MATRIZES)} matrizes\n")
            
            return True
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao carregar configuração: {str(e)}")
            return False
    
    def abrir_editor_config(self):
        """Abre o arquivo Excel para edição"""
        try:
            os.startfile(self.config_excel_path)
            return True
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível abrir o Excel: {str(e)}")
            return False
    
    def adicionar_metodo_rapido(self, metodo, sigla, categoria="INDIVIDUAIS"):
        """Adiciona um método rapidamente"""
        try:
            # Carregar dados atuais
            df_metodos = pd.read_excel(self.config_excel_path, sheet_name='Metodos')
            
            # Verificar se já existe
            if metodo in df_metodos['Metodo Original'].values:
                return "Método já existe!"
            
            # Adicionar nova linha
            nova_linha = pd.DataFrame([{
                'Metodo Original': metodo,
                'Sigla': sigla,
                'Categoria': categoria,
                'Ignorar': 'Não'
            }])
            
            df_metodos = pd.concat([df_metodos, nova_linha], ignore_index=True)
            
            # Salvar de volta
            with pd.ExcelWriter(self.config_excel_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                df_metodos.to_excel(writer, sheet_name='Metodos', index=False)
            
            # Atualizar memória
            self.carregar_configuracao()
            
            return "Método adicionado com sucesso!"
        except Exception as e:
            return f"Erro: {str(e)}"

# --- GERENCIADOR DE PERFIS ---
class GerenciadorPerfis:
    def __init__(self, app_path):
        self.app_path = app_path
        self.config_file = os.path.join(app_path, 'config', 'perfis_config.json')
        self.carregar_perfis()
    
    def carregar_perfis(self):
        """Carrega os perfis de configuração"""
        global PERFIS_CONFIG
        try:
            if os.path.exists(self.config_file):
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    PERFIS_CONFIG = json.load(f)
            else:
                # Criar perfil padrão
                PERFIS_CONFIG = {
                    "ORGANICO": {
                        "nome": "Orgânico",
                        "colunas": {
                            "id": "Id",
                            "atividades": "Atividades",
                            "tipo_amostra": "Tipo de Amostra",
                            "metodo_analise": "Método de Análise",
                            "area_servico": "Área de Serviço",
                            "filtro_area": "Orgânico"
                        },
                        "categorias_ordem": CATEGORIAS_ORDEM_PADRAO,
                        "ativo": True
                    }
                }
                self.salvar_perfis()
        except Exception as e:
            print(f"Erro ao carregar perfis: {e}")
            PERFIS_CONFIG = {}
    
    def salvar_perfis(self):
        """Salva os perfis no arquivo JSON"""
        try:
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(PERFIS_CONFIG, f, indent=4, ensure_ascii=False)
            return True
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao salvar perfis: {e}")
            return False
    
    def criar_novo_perfil(self, nome, colunas_personalizadas=None):
        """Cria um novo perfil de configuração"""
        perfil_id = nome.upper().replace(" ", "_")
        
        if perfil_id in PERFIS_CONFIG:
            messagebox.showwarning("Aviso", f"Perfil '{nome}' já existe!")
            return False
        
        PERFIS_CONFIG[perfil_id] = {
            "nome": nome,
            "colunas": colunas_personalizadas or {
                "id": "Id",
                "atividades": "Atividades",
                "tipo_amostra": "Tipo de Amostra",
                "metodo_analise": "Método de Análise",
                "area_servico": "Área de Serviço",
                "filtro_area": ""
            },
            "categorias_ordem": CATEGORIAS_ORDEM_PADRAO.copy(),
            "ativo": True
        }
        
        return self.salvar_perfis()
    
    def get_perfil_ativos(self):
        """Retorna lista de perfis ativos"""
        return [perfil for perfil in PERFIS_CONFIG.values() if perfil.get("ativo", True)]

# --- JANELA DE GERENCIAMENTO DE PERFIS ---
class JanelaGerenciarPerfis(tk.Toplevel):
    def __init__(self, parent, gerenciador_perfis, callback_atualizar):
        super().__init__(parent)
        self.title("Gerenciar Perfis de Configuração")
        self.geometry("700x500")
        self.transient(parent)
        self.grab_set()
        
        self.gerenciador_perfis = gerenciador_perfis
        self.callback_atualizar = callback_atualizar
        
        self.setup_ui()
        self.carregar_lista_perfis()
    
    def setup_ui(self):
        """Configura a interface da janela de perfis"""
        
        # Frame principal
        main_frame = tk.Frame(self)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Título
        tk.Label(main_frame, 
                text="GERENCIAR PERFIS DE CONFIGURAÇÃO",
                font=('Arial', 14, 'bold'),
                fg='#2c3e50').pack(pady=(0, 10))
        
        # Frame da lista
        list_frame = tk.LabelFrame(main_frame, text="Perfis Existentes", font=('Arial', 10, 'bold'))
        list_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        # Treeview para lista de perfis
        columns = ('Nome', 'ID', 'Filtro', 'Colunas', 'Ativo')
        self.tree = ttk.Treeview(list_frame, columns=columns, show='headings', height=10)
        
        # Configurar colunas
        self.tree.heading('Nome', text='Nome do Perfil')
        self.tree.heading('ID', text='ID Interno')
        self.tree.heading('Filtro', text='Filtro de Área')
        self.tree.heading('Colunas', text='Colunas Configuradas')
        self.tree.heading('Ativo', text='Ativo')
        
        self.tree.column('Nome', width=150)
        self.tree.column('ID', width=100)
        self.tree.column('Filtro', width=100)
        self.tree.column('Colunas', width=200)
        self.tree.column('Ativo', width=50)
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Frame de botões
        buttons_frame = tk.Frame(main_frame)
        buttons_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Botões de ação
        tk.Button(buttons_frame, text="➕ Novo Perfil", 
                 command=self.criar_novo_perfil,
                 bg='#27ae60', fg='white',
                 font=('Arial', 10, 'bold')).pack(side=tk.LEFT, padx=2)
        
        tk.Button(buttons_frame, text="✏️ Editar Selecionado", 
                 command=self.editar_perfil_selecionado,
                 bg='#f39c12', fg='white',
                 font=('Arial', 10)).pack(side=tk.LEFT, padx=2)
        
        tk.Button(buttons_frame, text="🗑️ Excluir Selecionado", 
                 command=self.excluir_perfil_selecionado,
                 bg='#e74c3c', fg='white',
                 font=('Arial', 10)).pack(side=tk.LEFT, padx=2)
        
        tk.Button(buttons_frame, text="📋 Duplicar Perfil", 
                 command=self.duplicar_perfil,
                 bg='#3498db', fg='white',
                 font=('Arial', 10)).pack(side=tk.LEFT, padx=2)
        
        tk.Button(buttons_frame, text="✅ Ativar/Desativar", 
                 command=self.toggle_ativo,
                 bg='#9b59b6', fg='white',
                 font=('Arial', 10)).pack(side=tk.LEFT, padx=2)
        
        # Botão fechar
        tk.Button(main_frame, text="Fechar", 
                 command=self.destroy,
                 width=20,
                 font=('Arial', 10)).pack(pady=(10, 0))
    
    def carregar_lista_perfis(self):
        """Carrega a lista de perfis na treeview"""
        # Limpar treeview
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Adicionar perfis
        for perfil_id, config in PERFIS_CONFIG.items():
            colunas_config = len(config.get("colunas", {}))
            filtro = config.get("colunas", {}).get("filtro_area", "Nenhum")
            ativo = "Sim" if config.get("ativo", True) else "Não"
            
            self.tree.insert('', 'end', 
                           values=(config.get("nome", "Sem nome"),
                                  perfil_id,
                                  filtro,
                                  f"{colunas_config} colunas",
                                  ativo),
                           tags=(perfil_id,))
    
    def criar_novo_perfil(self):
        """Abre janela para criar novo perfil"""
        JanelaEditorPerfil(self, self.gerenciador_perfis, None, self.atualizar_lista)
    
    def editar_perfil_selecionado(self):
        """Edita o perfil selecionado"""
        selecionado = self.tree.selection()
        if not selecionado:
            messagebox.showwarning("Aviso", "Selecione um perfil para editar!")
            return
        
        item = self.tree.item(selecionado[0])
        perfil_id = item['tags'][0]
        
        JanelaEditorPerfil(self, self.gerenciador_perfis, perfil_id, self.atualizar_lista)
    
    def excluir_perfil_selecionado(self):
        """Exclui o perfil selecionado"""
        selecionado = self.tree.selection()
        if not selecionado:
            messagebox.showwarning("Aviso", "Selecione um perfil para excluir!")
            return
        
        item = self.tree.item(selecionado[0])
        perfil_nome = item['values'][0]
        perfil_id = item['tags'][0]
        
        # Não permitir excluir o perfil padrão
        if perfil_id == "ORGANICO":
            messagebox.showwarning("Aviso", "Não é possível excluir o perfil padrão 'Orgânico'!")
            return
        
        resposta = messagebox.askyesno("Confirmar Exclusão", 
                                      f"Tem certeza que deseja excluir o perfil '{perfil_nome}'?")
        
        if resposta:
            del PERFIS_CONFIG[perfil_id]
            self.gerenciador_perfis.salvar_perfis()
            self.carregar_lista_perfis()
            self.callback_atualizar()
            messagebox.showinfo("Sucesso", f"Perfil '{perfil_nome}' excluído!")
    
    def duplicar_perfil(self):
        """Duplica o perfil selecionado"""
        selecionado = self.tree.selection()
        if not selecionado:
            messagebox.showwarning("Aviso", "Selecione um perfil para duplicar!")
            return
        
        item = self.tree.item(selecionado[0])
        perfil_original = item['values'][0]
        perfil_id = item['tags'][0]
        
        # Pedir nome para o novo perfil
        novo_nome = simpledialog.askstring("Duplicar Perfil", 
                                          f"Nome para a cópia de '{perfil_original}':",
                                          initialvalue=f"{perfil_original} - Cópia")
        
        if novo_nome and novo_nome.strip():
            novo_id = novo_nome.upper().replace(" ", "_") + "_" + str(int(time.time()))
            
            # Duplicar configuração
            config_original = PERFIS_CONFIG[perfil_id].copy()
            config_original["nome"] = novo_nome.strip()
            
            PERFIS_CONFIG[novo_id] = config_original
            self.gerenciador_perfis.salvar_perfis()
            
            self.carregar_lista_perfis()
            self.callback_atualizar()
            messagebox.showinfo("Sucesso", f"Perfil duplicado como '{novo_nome}'!")
    
    def toggle_ativo(self):
        """Ativa/desativa perfil selecionado"""
        selecionado = self.tree.selection()
        if not selecionado:
            messagebox.showwarning("Aviso", "Selecione um perfil!")
            return
        
        item = self.tree.item(selecionado[0])
        perfil_id = item['tags'][0]
        
        # Não permitir desativar o perfil padrão se for o único
        if perfil_id == "ORGANICO" and len([p for p in PERFIS_CONFIG.values() if p.get("ativo", True)]) <= 1:
            messagebox.showwarning("Aviso", "Deve haver pelo menos um perfil ativo!")
            return
        
        # Alternar status
        PERFIS_CONFIG[perfil_id]["ativo"] = not PERFIS_CONFIG[perfil_id].get("ativo", True)
        self.gerenciador_perfis.salvar_perfis()
        
        self.carregar_lista_perfis()
        self.callback_atualizar()
    
    def atualizar_lista(self):
        """Atualiza a lista de perfis"""
        self.carregar_lista_perfis()
        self.callback_atualizar()

# --- JANELA EDITOR DE PERFIL ---
class JanelaEditorPerfil(tk.Toplevel):
    def __init__(self, parent, gerenciador_perfis, perfil_id=None, callback_salvar=None):
        super().__init__(parent)
        
        self.gerenciador_perfis = gerenciador_perfis
        self.perfil_id = perfil_id
        self.callback_salvar = callback_salvar
        
        if perfil_id:
            self.title(f"Editar Perfil: {perfil_id}")
            self.config_original = PERFIS_CONFIG[perfil_id].copy()
        else:
            self.title("Novo Perfil")
            self.config_original = None
        
        self.geometry("600x700")
        self.transient(parent)
        self.grab_set()
        
        self.setup_ui()
        
        if perfil_id:
            self.carregar_dados()
    
    def setup_ui(self):
        """Configura a interface do editor"""
        
        main_frame = tk.Frame(self)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Nome do perfil
        tk.Label(main_frame, text="Nome do Perfil:", 
                font=('Arial', 10, 'bold')).pack(anchor=tk.W, pady=(0, 5))
        
        self.nome_var = tk.StringVar()
        tk.Entry(main_frame, textvariable=self.nome_var, 
                font=('Arial', 10), width=40).pack(fill=tk.X, pady=(0, 10))
        
        # Frame para colunas
        colunas_frame = tk.LabelFrame(main_frame, text="Mapeamento de Colunas", font=('Arial', 10, 'bold'))
        colunas_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Dicionário para armazenar as variáveis das colunas
        self.colunas_vars = {}
        
        colunas_config = [
            ("ID da Amostra:", "id", "Id"),
            ("Atividades (CA):", "atividades", "Atividades"),
            ("Tipo de Amostra:", "tipo_amostra", "Tipo de Amostra"),
            ("Método de Análise:", "metodo_analise", "Método de Análise"),
            ("Área de Serviço:", "area_servico", "Área de Serviço"),
        ]
        
        for label_text, chave, valor_padrao in colunas_config:
            frame = tk.Frame(colunas_frame)
            frame.pack(fill=tk.X, padx=10, pady=5)
            
            tk.Label(frame, text=label_text, width=20, anchor=tk.W).pack(side=tk.LEFT)
            
            var = tk.StringVar(value=valor_padrao)
            self.colunas_vars[chave] = var
            
            tk.Entry(frame, textvariable=var, width=30).pack(side=tk.LEFT, padx=(10, 0))
        
        # Filtro de área
        filtro_frame = tk.LabelFrame(main_frame, text="Filtro de Área (Opcional)", font=('Arial', 10, 'bold'))
        filtro_frame.pack(fill=tk.X, pady=(0, 10))
        
        tk.Label(filtro_frame, text="Filtrar por texto na coluna 'Área de Serviço':", 
                font=('Arial', 9)).pack(anchor=tk.W, padx=10, pady=(5, 0))
        
        self.filtro_var = tk.StringVar()
        tk.Entry(filtro_frame, textvariable=self.filtro_var, 
                font=('Arial', 9), width=40).pack(padx=10, pady=(0, 5))
        
        tk.Label(filtro_frame, text="Deixe em branco para processar todas as áreas.", 
                font=('Arial', 8), fg='#7f8c8d').pack(anchor=tk.W, padx=10, pady=(0, 5))
        
        # Categorias (simplificado)
        categorias_frame = tk.LabelFrame(main_frame, text="Categorias (Ordem de Impressão)", 
                                        font=('Arial', 10, 'bold'))
        categorias_frame.pack(fill=tk.X, pady=(0, 10))
        
        tk.Label(categorias_frame, 
                text="As categorias são configuradas no arquivo Excel de métodos.",
                font=('Arial', 9)).pack(padx=10, pady=5)
        
        tk.Label(categorias_frame, 
                text="A ordem padrão será usada: INDIVIDUAIS → MS/PA → HIDROCARBONETOS → ECD",
                font=('Arial', 8), fg='#7f8c8d').pack(padx=10, pady=(0, 5))
        
        # Status do perfil
        status_frame = tk.Frame(main_frame)
        status_frame.pack(fill=tk.X, pady=(0, 10))
        
        self.ativo_var = tk.BooleanVar(value=True)
        tk.Checkbutton(status_frame, text="Perfil Ativo", 
                      variable=self.ativo_var,
                      font=('Arial', 9)).pack(side=tk.LEFT)
        
        # Botões
        buttons_frame = tk.Frame(main_frame)
        buttons_frame.pack(fill=tk.X, pady=(10, 0))
        
        tk.Button(buttons_frame, text="💾 Salvar Perfil", 
                 command=self.salvar_perfil,
                 bg='#27ae60', fg='white',
                 font=('Arial', 10, 'bold')).pack(side=tk.LEFT, padx=2)
        
        tk.Button(buttons_frame, text="❌ Cancelar", 
                 command=self.destroy,
                 bg='#e74c3c', fg='white',
                 font=('Arial', 10)).pack(side=tk.LEFT, padx=2)
        
        if self.perfil_id:
            tk.Button(buttons_frame, text="🔄 Restaurar Padrão", 
                     command=self.restaurar_padrao,
                     bg='#3498db', fg='white',
                     font=('Arial', 10)).pack(side=tk.LEFT, padx=2)
    
    def carregar_dados(self):
        """Carrega dados do perfil existente"""
        if not self.perfil_id or self.perfil_id not in PERFIS_CONFIG:
            return
        
        config = PERFIS_CONFIG[self.perfil_id]
        
        # Nome
        self.nome_var.set(config.get("nome", ""))
        
        # Colunas
        colunas = config.get("colunas", {})
        for chave, var in self.colunas_vars.items():
            if chave in colunas:
                var.set(colunas[chave])
        
        # Filtro
        self.filtro_var.set(colunas.get("filtro_area", ""))
        
        # Ativo
        self.ativo_var.set(config.get("ativo", True))
    
    def salvar_perfil(self):
        """Salva o perfil"""
        nome = self.nome_var.get().strip()
        if not nome:
            messagebox.showerror("Erro", "O nome do perfil é obrigatório!")
            return
        
        # Preparar configuração
        colunas_config = {}
        for chave, var in self.colunas_vars.items():
            valor = var.get().strip()
            if valor:
                colunas_config[chave] = valor
        
        # Adicionar filtro
        filtro = self.filtro_var.get().strip()
        if filtro:
            colunas_config["filtro_area"] = filtro
        
        # Criar ou atualizar perfil
        if self.perfil_id:
            # Atualizar existente
            PERFIS_CONFIG[self.perfil_id].update({
                "nome": nome,
                "colunas": colunas_config,
                "ativo": self.ativo_var.get()
            })
        else:
            # Criar novo
            perfil_id = nome.upper().replace(" ", "_")
            
            # Garantir ID único
            contador = 1
            perfil_id_original = perfil_id
            while perfil_id in PERFIS_CONFIG:
                perfil_id = f"{perfil_id_original}_{contador}"
                contador += 1
            
            PERFIS_CONFIG[perfil_id] = {
                "nome": nome,
                "colunas": colunas_config,
                "categorias_ordem": CATEGORIAS_ORDEM_PADRAO.copy(),
                "ativo": self.ativo_var.get()
            }
        
        # Salvar
        self.gerenciador_perfis.salvar_perfis()
        
        if self.callback_salvar:
            self.callback_salvar()
        
        messagebox.showinfo("Sucesso", f"Perfil '{nome}' salvo com sucesso!")
        self.destroy()
    
    def restaurar_padrao(self):
        """Restaura configurações padrão para este perfil"""
        if not self.perfil_id:
            return
        
        resposta = messagebox.askyesno("Confirmar", 
                                      "Restaurar configurações padrão?\n"
                                      "Isso redefinirá todas as colunas para os valores padrão.")
        
        if resposta:
            # Configurações padrão
            padroes = {
                "id": "Id",
                "atividades": "Atividades", 
                "tipo_amostra": "Tipo de Amostra",
                "metodo_analise": "Método de Análise",
                "area_servico": "Área de Serviço"
            }
            
            for chave, valor in padroes.items():
                if chave in self.colunas_vars:
                    self.colunas_vars[chave].set(valor)
            
            self.filtro_var.set("")

# --- JANELA CONFIGURAÇÃO DE LAYOUT ---
class JanelaConfigLayout(tk.Toplevel):
    def __init__(self, parent, callback_atualizar=None):
        super().__init__(parent)
        self.title("Configuração de Layout da Etiqueta")
        self.geometry("500x500")
        self.transient(parent)
        self.grab_set()
        
        self.callback_atualizar = callback_atualizar
        
        self.setup_ui()
        self.carregar_config()
    
    def setup_ui(self):
        """Configura a interface de configuração"""
        
        main_frame = tk.Frame(self)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        tk.Label(main_frame, text="CONFIGURAÇÃO DE LAYOUT", 
                font=('Arial', 14, 'bold'), fg='#2c3e50').pack(pady=(0, 20))
        
        # QR Code Offset
        frame_qr = tk.Frame(main_frame)
        frame_qr.pack(fill=tk.X, pady=5)
        tk.Label(frame_qr, text="Posição QR Code (mm):", 
                width=25, anchor=tk.W).pack(side=tk.LEFT)
        
        self.qr_var = tk.StringVar()
        tk.Spinbox(frame_qr, from_=1.0, to=5.0, increment=0.1,
                  textvariable=self.qr_var, width=10).pack(side=tk.LEFT)
        tk.Label(frame_qr, text="(da borda esquerda)").pack(side=tk.LEFT, padx=(10, 0))
        
        # Texto Offset
        frame_text = tk.Frame(main_frame)
        frame_text.pack(fill=tk.X, pady=5)
        tk.Label(frame_text, text="Posição Texto (mm):", 
                width=25, anchor=tk.W).pack(side=tk.LEFT)
        
        self.text_var = tk.StringVar()
        tk.Spinbox(frame_text, from_=5.0, to=20.0, increment=0.1,
                  textvariable=self.text_var, width=10).pack(side=tk.LEFT)
        tk.Label(frame_text, text="(da borda direita)").pack(side=tk.LEFT, padx=(10, 0))
        
        # Alinhamento
        frame_align = tk.Frame(main_frame)
        frame_align.pack(fill=tk.X, pady=5)
        self.align_var = tk.BooleanVar()
        tk.Checkbutton(frame_align, text="Alinhar texto à direita",
                      variable=self.align_var).pack(anchor=tk.W)
        
        # Remover ano do CA
        frame_ca = tk.Frame(main_frame)
        frame_ca.pack(fill=tk.X, pady=5)
        self.ca_var = tk.BooleanVar()
        tk.Checkbutton(frame_ca, text="Remover /AAAA do CA (CA1234/2024 → CA1234)",
                      variable=self.ca_var).pack(anchor=tk.W)
        
        # Tamanhos de fonte
        frame_font = tk.LabelFrame(main_frame, text="Tamanhos de Fonte", 
                                  font=('Arial', 10, 'bold'))
        frame_font.pack(fill=tk.X, pady=10)
        
        # Fonte ID
        frame_font_id = tk.Frame(frame_font)
        frame_font_id.pack(fill=tk.X, padx=10, pady=5)
        tk.Label(frame_font_id, text="Fonte ID:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        self.font_id_var = tk.StringVar()
        tk.Spinbox(frame_font_id, from_=20, to=40, increment=1,
                  textvariable=self.font_id_var, width=10).pack(side=tk.LEFT)
        
        # Fonte normal
        frame_font_normal = tk.Frame(frame_font)
        frame_font_normal.pack(fill=tk.X, padx=10, pady=5)
        tk.Label(frame_font_normal, text="Fonte normal:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        self.font_normal_var = tk.StringVar()
        tk.Spinbox(frame_font_normal, from_=15, to=35, increment=1,
                  textvariable=self.font_normal_var, width=10).pack(side=tk.LEFT)
        
        # Espaçamento
        frame_spacing = tk.LabelFrame(main_frame, text="Espaçamento", 
                                     font=('Arial', 10, 'bold'))
        frame_spacing.pack(fill=tk.X, pady=10)
        
        frame_y = tk.Frame(frame_spacing)
        frame_y.pack(fill=tk.X, padx=10, pady=5)
        tk.Label(frame_y, text="Offset vertical:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        self.y_var = tk.StringVar()
        tk.Spinbox(frame_y, from_=0, to=10, increment=1,
                  textvariable=self.y_var, width=10).pack(side=tk.LEFT)
        
        frame_sp = tk.Frame(frame_spacing)
        frame_sp.pack(fill=tk.X, padx=10, pady=5)
        tk.Label(frame_sp, text="Espaço entre linhas:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        self.sp_var = tk.StringVar()
        tk.Spinbox(frame_sp, from_=0, to=10, increment=1,
                  textvariable=self.sp_var, width=10).pack(side=tk.LEFT)
        
        # Botões
        buttons_frame = tk.Frame(main_frame)
        buttons_frame.pack(pady=20)
        
        tk.Button(buttons_frame, text="💾 Salvar", 
                 command=self.salvar_config,
                 bg='#27ae60', fg='white',
                 font=('Arial', 10, 'bold'), width=15).pack(side=tk.LEFT, padx=5)
        
        tk.Button(buttons_frame, text="🔄 Padrão", 
                 command=self.restaurar_padrao,
                 bg='#3498db', fg='white',
                 font=('Arial', 10), width=15).pack(side=tk.LEFT, padx=5)
        
        tk.Button(buttons_frame, text="❌ Cancelar", 
                 command=self.destroy,
                 bg='#e74c3c', fg='white',
                 font=('Arial', 10), width=15).pack(side=tk.LEFT, padx=5)
    
    def carregar_config(self):
        """Carrega configurações atuais"""
        self.qr_var.set(str(CONFIG_LAYOUT["x_qrcode_offset_mm"]))
        self.text_var.set(str(CONFIG_LAYOUT["x_text_offset_mm"]))
        self.align_var.set(CONFIG_LAYOUT["alinhamento_direita"])
        self.ca_var.set(CONFIG_LAYOUT["remover_ano_ca"])
        self.font_id_var.set(str(CONFIG_LAYOUT["font_height"]))
        self.font_normal_var.set(str(CONFIG_LAYOUT["font_height_normal"]))
        self.y_var.set(str(CONFIG_LAYOUT["y_offset"]))
        self.sp_var.set(str(CONFIG_LAYOUT["spacing"]))
    
    def salvar_config(self):
        """Salva configurações"""
        try:
            CONFIG_LAYOUT["x_qrcode_offset_mm"] = float(self.qr_var.get())
            CONFIG_LAYOUT["x_text_offset_mm"] = float(self.text_var.get())
            CONFIG_LAYOUT["alinhamento_direita"] = self.align_var.get()
            CONFIG_LAYOUT["remover_ano_ca"] = self.ca_var.get()
            CONFIG_LAYOUT["font_height"] = int(self.font_id_var.get())
            CONFIG_LAYOUT["font_height_normal"] = int(self.font_normal_var.get())
            CONFIG_LAYOUT["y_offset"] = int(self.y_var.get())
            CONFIG_LAYOUT["spacing"] = int(self.sp_var.get())
            
            if salvar_config_layout():
                messagebox.showinfo("Sucesso", "Configurações de layout salvas!")
                if self.callback_atualizar:
                    self.callback_atualizar()
                self.destroy()
            else:
                messagebox.showerror("Erro", "Falha ao salvar configurações.")
        except ValueError as e:
            messagebox.showerror("Erro", f"Valor inválido: {e}")
    
    def restaurar_padrao(self):
        """Restaura configurações padrão"""
        padroes = {
            "x_qrcode_offset_mm": 2.0,
            "x_text_offset_mm": 9.5,
            "alinhamento_direita": True,
            "remover_ano_ca": True,
            "font_height": 30,
            "font_height_normal": 25,
            "y_offset": 1,
            "spacing": 1
        }
        
        CONFIG_LAYOUT.update(padroes)
        self.carregar_config()
        messagebox.showinfo("Info", "Configurações restauradas para padrão.")

# --- INTERFACE GRÁFICA PRINCIPAL ---
class AppEtiquetadora:
    def __init__(self, master):
        self.master = master
        master.title("Gerador de Etiquetas - Laboratório Ambiental")
        
        # Configurar caminhos primeiro
        self.app_path = criar_diretorios_padrao()
        
        # Carregar configurações de layout
        carregar_config_layout()
        
        # Configurar ícone
        self.set_icon()
        
        # Inicializar gerenciadores
        self.image_manager = ImageManager(self.app_path)
        self.gerenciador_config = GerenciadorConfiguracoes(self.app_path)
        self.gerenciador_perfis = GerenciadorPerfis(self.app_path)
        
        # Variáveis de estado
        self.file_path = ""
        self.etiquetas_processadas = []
        self.porta_impressora = tk.StringVar(value="LPT1")
        self.modo_compacta_var = tk.BooleanVar(value=True)
        self.perfil_selecionado = tk.StringVar(value="Orgânico")
        
        # Carregar logo
        self.logo_carregado = self.image_manager.carregar_logo()
        if not self.logo_carregado:
            self.logo_carregado = self.image_manager.criar_logo_padrao()
        
        # Configurar interface
        self.setup_ui()
        
        # Carregar configuração inicial
        self.carregar_config()
    
    def set_icon(self):
        """Tenta configurar ícone da janela"""
        icon_path = os.path.join(self.app_path, "icon.ico")
        if os.path.exists(icon_path):
            try:
                self.master.iconbitmap(icon_path)
            except:
                pass
    
    def setup_ui(self):
        """Configura a interface gráfica"""
        
        # Container principal
        main_container = tk.Frame(self.master)
        main_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Cabeçalho com logo
        header_frame = tk.Frame(main_container, bg='white', height=100)
        header_frame.pack(fill=tk.X, pady=(0, 10))
        header_frame.pack_propagate(False)
        
        # Logo
        if self.logo_carregado and self.image_manager.logo_photo:
            logo_label = tk.Label(header_frame, image=self.image_manager.logo_photo, bg='white')
            logo_label.pack(side=tk.LEFT, padx=20)
        
        # Título
        title_frame = tk.Frame(header_frame, bg='white')
        title_frame.pack(side=tk.LEFT, expand=True, fill=tk.BOTH)
        
        tk.Label(title_frame, 
                text="GERADOR DE ETIQUETAS",
                font=('Arial', 20, 'bold'),
                fg='#2c3e50',
                bg='white').pack(pady=5)
        
        tk.Label(title_frame, 
                text="Sistema de Impressão de Etiquetas para Laboratório",
                font=('Arial', 10),
                fg='#7f8c8d',
                bg='white').pack()
        
        # Frame de configurações
        controls_frame = tk.LabelFrame(main_container, text="CONFIGURAÇÕES", font=('Arial', 10, 'bold'))
        controls_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Porta da impressora
        porta_frame = tk.Frame(controls_frame)
        porta_frame.pack(fill=tk.X, padx=10, pady=5)
        
        tk.Label(porta_frame, text="Porta da Impressora:", 
                font=('Arial', 9)).pack(side=tk.LEFT, padx=(0, 10))
        
        porta_entry = tk.Entry(porta_frame, textvariable=self.porta_impressora, 
                              width=20, font=('Arial', 9))
        porta_entry.pack(side=tk.LEFT, padx=(0, 20))
        
        # Perfil
        perfil_frame = tk.Frame(controls_frame)
        perfil_frame.pack(fill=tk.X, padx=10, pady=5)
        
        tk.Label(perfil_frame, text="Perfil:", 
                font=('Arial', 9)).pack(side=tk.LEFT, padx=(0, 10))
        
        perfis = self.gerenciador_perfis.get_perfil_ativos()
        perfil_options = [p["nome"] for p in perfis] if perfis else ["Orgânico"]
        
        self.perfil_combobox = ttk.Combobox(perfil_frame, 
                                          textvariable=self.perfil_selecionado,
                                          values=perfil_options,
                                          state="readonly",
                                          width=20)
        self.perfil_combobox.pack(side=tk.LEFT)
        self.perfil_combobox.current(0)
        
        # Frame de ações
        actions_frame = tk.LabelFrame(main_container, text="AÇÕES", font=('Arial', 10, 'bold'))
        actions_frame.pack(fill=tk.X, pady=(0, 10))
        
        buttons_frame = tk.Frame(actions_frame)
        buttons_frame.pack(padx=10, pady=10)
        
        # Botões principais - PRIMEIRA LINHA
        tk.Button(buttons_frame, text="📁 Selecionar Arquivo", 
                 command=self.select_data_file,
                 width=20, height=2,
                 bg='#34495e', fg='white',
                 font=('Arial', 10)).pack(side=tk.LEFT, padx=5)
        
        tk.Button(buttons_frame, text="⚙️ Recarregar Config", 
                 command=self.carregar_config,
                 width=20, height=2,
                 bg='#95a5a6', fg='white',
                 font=('Arial', 10)).pack(side=tk.LEFT, padx=5)
        
        tk.Button(buttons_frame, text="✏️ Editar Config", 
                 command=self.editar_configuracoes,
                 width=20, height=2,
                 bg='#f39c12', fg='white',
                 font=('Arial', 10)).pack(side=tk.LEFT, padx=5)
        
        # Botões principais - SEGUNDA LINHA
        buttons_frame2 = tk.Frame(actions_frame)
        buttons_frame2.pack(padx=10, pady=(0, 10))
        
        tk.Button(buttons_frame2, text="👥 Gerenciar Perfis", 
                 command=self.gerenciar_perfis,
                 width=20, height=2,
                 bg='#9b59b6', fg='white',
                 font=('Arial', 10, 'bold')).pack(side=tk.LEFT, padx=5)
        
        tk.Button(buttons_frame2, text="📐 Layout Etiqueta", 
                 command=self.configurar_layout,
                 width=20, height=2,
                 bg='#8e44ad', fg='white',
                 font=('Arial', 10)).pack(side=tk.LEFT, padx=5)
        
        tk.Button(buttons_frame2, text="📊 Estatísticas", 
                 command=self.mostrar_estatisticas,
                 width=20, height=2,
                 bg='#3498db', fg='white',
                 font=('Arial', 10)).pack(side=tk.LEFT, padx=5)
        
        # Frame de status
        status_frame = tk.LabelFrame(main_container, text="STATUS", font=('Arial', 10, 'bold'))
        status_frame.pack(fill=tk.X, pady=(0, 10))
        
        self.label_file = tk.Label(status_frame, 
                                  text="Nenhum arquivo selecionado",
                                  font=('Arial', 9),
                                  fg='#7f8c8d')
        self.label_file.pack(anchor=tk.W, padx=10, pady=(5, 0))
        
        self.status_label = tk.Label(status_frame, 
                                    text="Aguardando...",
                                    font=('Arial', 10),
                                    fg='#2c3e50')
        self.status_label.pack(anchor=tk.W, padx=10, pady=(0, 5))
        
        # Frame de impressão
        print_frame = tk.Frame(main_container)
        print_frame.pack(fill=tk.X, pady=(10, 0))
        
        tk.Checkbutton(print_frame, 
                      text="Modo Compacta",
                      variable=self.modo_compacta_var,
                      font=('Arial', 9)).pack(side=tk.LEFT, padx=(0, 20))
        
        self.btn_print = tk.Button(print_frame, 
                                  text="🖨️ IMPRIMIR ETIQUETAS",
                                  command=self.print_labels,
                                  state=tk.DISABLED,
                                  width=20, height=2,
                                  bg='#27ae60', fg='white',
                                  font=('Arial', 12, 'bold'))
        self.btn_print.pack(side=tk.RIGHT)
    
    def carregar_config(self):
        """Carrega a configuração"""
        self.status_label.config(text="Carregando configuração...", fg='#f39c12')
        self.master.update()
        
        if self.gerenciador_config.carregar_configuracao():
            self.status_label.config(text="Configuração carregada!", fg='#27ae60')
            if self.file_path:
                self.process_data_file()
        else:
            self.status_label.config(text="Erro na configuração", fg='#e74c3c')
            self.btn_print.config(state=tk.DISABLED)
    
    def select_data_file(self):
        """Seleciona arquivo de dados"""
        self.file_path = filedialog.askopenfilename(
            title="Selecione o arquivo de dados",
            filetypes=[
                ("Excel files", "*.xlsx *.xls"),
                ("CSV files", "*.csv"),
                ("Todos os arquivos", "*.*")
            ]
        )
        
        if self.file_path:
            filename = os.path.basename(self.file_path)
            self.label_file.config(text=f"Arquivo: {filename}", fg='#2c3e50')
            self.process_data_file()
        else:
            self.label_file.config(text="Nenhum arquivo selecionado", fg='#7f8c8d')
    
    def process_data_file(self):
        """Processa o arquivo de dados"""
        try:
            if not DIC_METODOS_SIGLAS:
                messagebox.showwarning("Aviso", "Carregue a configuração primeiro!")
                return
            
            # Carregar arquivo
            if self.file_path.endswith(('.xlsx', '.xls')):
                df = pd.read_excel(self.file_path)
            elif self.file_path.endswith('.csv'):
                df = pd.read_csv(self.file_path)
            else:
                messagebox.showerror("Erro", "Formato não suportado!")
                return
            
            # Obter perfil
            perfil_nome = self.perfil_selecionado.get()
            perfil_config = None
            
            for config in PERFIS_CONFIG.values():
                if config["nome"] == perfil_nome:
                    perfil_config = config
                    break
            
            if not perfil_config:
                perfil_config = {
                    "nome": "Orgânico",
                    "colunas": {
                        "id": "Id",
                        "atividades": "Atividades",
                        "tipo_amostra": "Tipo de Amostra",
                        "metodo_analise": "Método de Análise",
                        "area_servico": "Área de Serviço",
                        "filtro_area": "Orgânico"
                    },
                    "categorias_ordem": CATEGORIAS_ORDEM_PADRAO
                }
            
            # Processar etiquetas
            self.status_label.config(text="Processando dados...", fg='#f39c12')
            self.master.update()
            
            etiquetas = aplicar_dicionarios_e_categorizar(df, perfil_config)
            self.etiquetas_processadas = ordenar_etiquetas(etiquetas)
            
            if self.etiquetas_processadas:
                self.status_label.config(
                    text=f"{len(self.etiquetas_processadas)} etiquetas processadas!",
                    fg='#27ae60'
                )
                self.btn_print.config(state=tk.NORMAL)
            else:
                self.status_label.config(text="Nenhuma etiqueta gerada", fg='#e74c3c')
                self.btn_print.config(state=tk.DISABLED)
                
        except Exception as e:
            messagebox.showerror("Erro", f"Falha no processamento:\n{str(e)}")
            self.status_label.config(text="Erro no processamento", fg='#e74c3c')
    
    def editar_configuracoes(self):
        """Abre Excel para editar configurações"""
        if self.gerenciador_config.abrir_editor_config():
            messagebox.showinfo("Aviso", "Excel aberto para edição.\nApós salvar, recarregue a configuração.")
    
    def gerenciar_perfis(self):
        """Abre janela para gerenciar perfis"""
        JanelaGerenciarPerfis(self.master, self.gerenciador_perfis, self.atualizar_combo_perfis)
    
    def configurar_layout(self):
        """Abre configuração de layout"""
        JanelaConfigLayout(self.master)
    
    def criar_perfil_rapido(self):
        """Cria um novo perfil rapidamente"""
        nome = simpledialog.askstring("Novo Perfil", "Nome do novo perfil:")
        if nome and nome.strip():
            if self.gerenciador_perfis.criar_novo_perfil(nome.strip()):
                messagebox.showinfo("Sucesso", f"Perfil '{nome}' criado!")
                self.atualizar_combo_perfis()
    
    def atualizar_combo_perfis(self):
        """Atualiza a lista de perfis no combobox"""
        perfis = self.gerenciador_perfis.get_perfil_ativos()
        perfil_options = [p["nome"] for p in perfis]
        
        self.perfil_combobox['values'] = perfil_options
        if perfil_options and self.perfil_selecionado.get() not in perfil_options:
            self.perfil_combobox.current(0)
    
    def mostrar_estatisticas(self):
        """Mostra estatísticas do sistema"""
        stats = f"ESTATÍSTICAS DO SISTEMA\n"
        stats += f"="*30 + "\n"
        stats += f"Perfis cadastrados: {len(PERFIS_CONFIG)}\n"
        stats += f"Perfis ativos: {len([p for p in PERFIS_CONFIG.values() if p.get('ativo', True)])}\n"
        stats += f"Métodos configurados: {len(DIC_METODOS_SIGLAS)}\n"
        stats += f"Matrizes configuradas: {len(DIC_MATRIZES)}\n"
        stats += f"Métodos ignorados: {len(METODOS_IGNORADOS)}\n"
        stats += f"Etiquetas processadas: {len(self.etiquetas_processadas)}\n"
        stats += f"\nPerfil atual: {self.perfil_selecionado.get()}\n"
        stats += f"\nLAYOUT:\n"
        stats += f"QR Code: {CONFIG_LAYOUT['x_qrcode_offset_mm']}mm | "
        stats += f"Texto: {CONFIG_LAYOUT['x_text_offset_mm']}mm\n"
        stats += f"Alinhamento: {'Direita' if CONFIG_LAYOUT['alinhamento_direita'] else 'Esquerda'} | "
        stats += f"Remover ano CA: {'Sim' if CONFIG_LAYOUT['remover_ano_ca'] else 'Não'}"
        
        messagebox.showinfo("Estatísticas", stats)
    
    def print_labels(self):
        """Envia etiquetas para impressão"""
        if not self.etiquetas_processadas:
            messagebox.showwarning("Aviso", "Nenhuma etiqueta para imprimir!")
            return
        
        resposta = messagebox.askyesno(
            "Confirmar",
            f"Imprimir {len(self.etiquetas_processadas)} etiquetas?"
        )
        
        if not resposta:
            return
        
        # Gerar ZPL com configurações atuais
        zpl_code = gerar_zpl(self.etiquetas_processadas, self.modo_compacta_var.get())
        
        # Enviar para impressora
        if enviar_para_impressora(zpl_code, self.porta_impressora.get()):
            self.status_label.config(text="Etiquetas enviadas!", fg='#27ae60')
            messagebox.showinfo("Sucesso", "Etiquetas enviadas para impressão!")
        else:
            self.status_label.config(text="Falha na impressão", fg='#e74c3c')

# --- FUNÇÕES DO PROCESSAMENTO ORIGINAL (adaptadas) ---
def aplicar_dicionarios_e_categorizar(df_raw, perfil_config):
    """Processa dados conforme perfil"""
    
    colunas = perfil_config["colunas"]
    filtro_area = colunas.get("filtro_area", "")
    
    # Aplicar filtro se especificado
    if filtro_area and colunas.get("area_servico") in df_raw.columns:
        df_filtrado = df_raw[df_raw[colunas["area_servico"]].astype(str).str.contains(
            filtro_area, na=False, case=False)].copy()
    else:
        df_filtrado = df_raw.copy()
    
    etiquetas = []
    amostras_agrupadas = {}
    
    # Verificar colunas necessárias
    required = [colunas["id"], colunas["atividades"], 
                colunas["tipo_amostra"], colunas["metodo_analise"]]
    
    for _, row in df_filtrado.iterrows():
        sample_id = str(row[colunas["id"]]).strip().split(' ')[0]
        
        # PROCESSAR ATIVIDADE (CA) - com nova função
        atividades_str = str(row[colunas["atividades"]])
        ca_label = "CA_INDEF"
        
        # Procura padrões CA no texto
        padroes_ca = re.findall(r'CA\d+[/]?\d*', atividades_str.upper())
        
        if padroes_ca:
            # Pega o primeiro CA encontrado
            ca_completo = padroes_ca[0]
            ca_label = processar_atividade(ca_completo)
        else:
            # Tenta encontrar números que possam ser CA
            numeros = re.findall(r'\d+', atividades_str)
            if numeros:
                # Assume que o maior número pode ser um CA
                maior_numero = max(numeros, key=len)
                if len(maior_numero) >= 3:  # Número razoável para CA
                    ca_label = f"CA{maior_numero}"
        
        # Matriz
        matriz_original = str(row[colunas["tipo_amostra"]]).strip()
        matriz_abreviada = DIC_MATRIZES.get(matriz_original, matriz_original[:10])
        
        metodo_raw = str(row[colunas["metodo_analise"]]).strip()
        
        key = (sample_id, ca_label, matriz_abreviada)
        if key not in amostras_agrupadas:
            amostras_agrupadas[key] = set()
        
        if metodo_raw not in METODOS_IGNORADOS:
            amostras_agrupadas[key].add(metodo_raw)
    
    # Gerar etiquetas
    for (sample_id, ca_label, matriz_abreviada), metodos_set in amostras_agrupadas.items():
        metodos_list = sorted(list(metodos_set))
        siglas_presentes = set()
        
        for metodo in metodos_list:
            sigla = DIC_METODOS_SIGLAS.get(metodo)
            if sigla:
                siglas_presentes.add(sigla)
        
        siglas_restantes = siglas_presentes.copy()
        
        # Ordem do perfil
        categorias_ordem = perfil_config.get("categorias_ordem", CATEGORIAS_ORDEM_PADRAO)
        categorias_processar = sorted(categorias_ordem.keys(), 
                                     key=lambda x: categorias_ordem.get(x, 99))
        
        for cat_name in categorias_processar:
            if cat_name not in CATEGORIAS_METODOS:
                continue
            
            siglas_encontradas = []
            for sigla in CATEGORIAS_METODOS[cat_name]:
                if sigla in siglas_restantes:
                    siglas_encontradas.append(sigla)
                    siglas_restantes.discard(sigla)
            
            if siglas_encontradas:
                siglas_encontradas.sort()
                l2_content = " · ".join(siglas_encontradas)
                if len(l2_content) > 20:
                    l2_content = l2_content[:17] + "..."
                
                etiquetas.append({
                    'id': sample_id,
                    'l1': sample_id,
                    'l2': l2_content,
                    'l3': ca_label,
                    'l4': matriz_abreviada,
                    'barcode_data': sample_id,
                    'categoria': cat_name,
                    'perfil': perfil_config["nome"]
                })
    
    return etiquetas

def ordenar_etiquetas(etiquetas):
    """Ordena as etiquetas"""
    etiquetas.sort(key=lambda x: (CATEGORIAS_ORDEM_PADRAO.get(x['categoria'], 99), int(x['id'])))
    return etiquetas

# --- FUNÇÃO ZPL ATUALIZADA ---
def gerar_zpl(etiquetas_ordenadas, modo_compacta=True):
    """Gera código ZPL com configurações de layout"""
    
    # Usar configurações de layout
    x_qrcode = CONFIG_LAYOUT["x_qrcode_offset_mm"]
    x_text = CONFIG_LAYOUT["x_text_offset_mm"]
    alinhar_direita = CONFIG_LAYOUT["alinhamento_direita"]
    
    label_width_dots = mm_to_pixels(LABEL_WIDTH_MM)
    line_total_height_dots = mm_to_pixels(LABEL_HEIGHT_MM + GAP_VERTICAL_MM)
    
    # Posições X
    x_barcode_bases = [mm_to_pixels(0), label_width_dots, 
                       2*label_width_dots, 3*label_width_dots]
    
    # Posição X do texto (com alinhamento)
    if alinhar_direita:
        # Para alinhar à direita, calculamos o final da etiqueta menos margem
        x_text_bases = [x + label_width_dots - mm_to_pixels(x_text) for x in x_barcode_bases]
    else:
        # Alinhamento à esquerda
        x_text_bases = [x + mm_to_pixels(x_text) for x in x_barcode_bases]
    
    # Posição X do QR Code
    x_qrcode_bases = [x + mm_to_pixels(x_qrcode) for x in x_barcode_bases]
    
    # Usar tamanhos de fonte configurados
    font_height = CONFIG_LAYOUT["font_height"]
    font_width = font_height
    font_height_normal = CONFIG_LAYOUT["font_height_normal"]
    font_width_normal = font_height_normal
    
    qr_code_m_model = "M"
    qr_code_e_correction = "2"
    qr_code_s_size = "3"
    
    y_l1_offset_in_label = CONFIG_LAYOUT["y_offset"]
    spacing = CONFIG_LAYOUT["spacing"]
    
    zpl_header = f"^XA^PW{mm_to_pixels(PAPER_WIDTH_MM)}^LL{line_total_height_dots}^LS0^LH0,0^MNY^MMT^CI27\n"
    zpl_content = ""
    etiquetas_por_linha = 4
    
    for i, etiqueta_info in enumerate(etiquetas_ordenadas):
        pos_na_linha = i % etiquetas_por_linha

        y_total_offset = 0
        
        # Posições X na linha atual
        x_qrcode_pos = x_qrcode_bases[pos_na_linha]
        x_text_pos = x_text_bases[pos_na_linha]
        
        # Cálculo das posições Y
        y_l1 = y_total_offset + y_l1_offset_in_label
        y_l2 = y_l1 + font_height + spacing
        y_l3 = y_l2 + font_height_normal + spacing
        y_l4 = y_l3 + font_height_normal + spacing

        # QR CODE (deslocado conforme configuração)
        zpl_content += f"^FO{x_qrcode_pos},{y_l1 + 1}^BQ{qr_code_m_model},{qr_code_e_correction},{qr_code_s_size}^FDLA,{etiqueta_info['barcode_data']}^FS\n"
        
        # L1: ID
        zpl_content += f"^FO{x_text_pos},{y_l1}^A0N,{font_height},{font_width}^FD{etiqueta_info['l1']}^FS\n"
        
        # L2: Métodos
        zpl_content += f"^FO{x_text_pos},{y_l2}^A0N,{font_height_normal},{font_width_normal}^FD{etiqueta_info['l2']}^FS\n"
        
        # L3: CA (sem ano, se configurado)
        zpl_content += f"^FO{x_text_pos},{y_l3}^A0N,{font_height_normal},{font_width_normal}^FD{etiqueta_info['l3']}^FS\n"
        
        # L4: Matriz
        zpl_content += f"^FO{x_text_pos},{y_l4}^A0N,{font_height_normal},{font_width_normal}^FD{etiqueta_info['l4']}^FS\n"
        
        if (i + 1) % etiquetas_por_linha == 0 or (i + 1) == len(etiquetas_ordenadas):
            zpl_content += "^XZ\n"
            if (i + 1) != len(etiquetas_ordenadas):
                zpl_content += f"^XA^PW{mm_to_pixels(PAPER_WIDTH_MM)}^LL{line_total_height_dots}^LS0^LH0,0^MNY^MMT^CI27\n"

    return zpl_header + zpl_content

def enviar_para_impressora(zpl_code, porta_impressora):
    """Envia para impressora"""
    if not porta_impressora:
        messagebox.showerror("Erro", "Porta da impressora não especificada.")
        return False
        
    try:
        with open(porta_impressora, "wb") as impressora:
            impressora.write(zpl_code.encode('utf-8'))
        
        time.sleep(0.5)
        return True
    except Exception as e:
        messagebox.showerror("Erro", f"Falha ao enviar para '{porta_impressora}': {e}")
        return False

# --- EXECUÇÃO ---
if __name__ == "__main__":
    root = tk.Tk()
    
    # Centralizar janela
    window_width = 800
    window_height = 700
    screen_width = root.winfo_screenwidth()
    screen_height = root.winfo_screenheight()
    x = (screen_width - window_width) // 2
    y = (screen_height - window_height) // 2
    root.geometry(f"{window_width}x{window_height}+{x}+{y}")
    
    app = AppEtiquetadora(root)
    root.mainloop()