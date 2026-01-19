import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import os
import sys
from PIL import Image, ImageTk
import shutil
import tempfile


class ConversorDuplicatas:
    def __init__(self, root):
        self.root = root
        self.root.title("Conversor de Duplicatas")
        self.root.geometry("700x550")
        self.root.resizable(False, False)
        
        # Configurar ícone da janela
        try:
            icon_path = self.resource_path("bds_assessoria_contbil_logo.jpg")
            if os.path.exists(icon_path):
                img = Image.open(icon_path)
                img = img.resize((64, 64), Image.Resampling.LANCZOS)
                ico_path = os.path.join(os.path.dirname(icon_path), "temp_icon.ico")
                img.save(ico_path, format='ICO')
                self.root.iconbitmap(ico_path)
        except Exception as e:
            print(f"Erro ao configurar ícone: {e}")
        
        # Variáveis
        self.arquivo_converte = None
        self.arquivo_dados = None
        self.logo_img = None
        self.dados_processados = []
        
        # Estilo
        style = ttk.Style()
        style.theme_use('clam')
        
        self.criar_interface()
    
    def resource_path(self, relative_path):
        """Obtém o caminho absoluto do recurso"""
        try:
            base_path = sys._MEIPASS
        except Exception:
            base_path = os.path.abspath(".")
        return os.path.join(base_path, relative_path)
    
    def criar_interface(self):
        # Frame principal
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Frame do cabeçalho
        header_frame = ttk.Frame(main_frame)
        header_frame.pack(pady=(0, 10))
        
        # Logo
        try:
            logo_path = self.resource_path("bds_assessoria_contbil_logo.jpg")
            if os.path.exists(logo_path):
                logo = Image.open(logo_path)
                logo = logo.resize((80, 80), Image.Resampling.LANCZOS)
                self.logo_img = ImageTk.PhotoImage(logo)
                logo_label = ttk.Label(header_frame, image=self.logo_img)
                logo_label.pack(side=tk.LEFT, padx=(0, 15))
        except Exception as e:
            print(f"Erro ao carregar logo: {e}")
        
        # Título
        titulo_frame = ttk.Frame(header_frame)
        titulo_frame.pack(side=tk.LEFT)
        
        titulo = ttk.Label(titulo_frame, text="Conversor de Duplicatas", 
                          font=("Arial", 20, "bold"))
        titulo.pack(anchor=tk.W)
        
        subtitulo = ttk.Label(titulo_frame, 
                             text="BDS Assessoria Contábil",
                             font=("Arial", 9, "italic"),
                             foreground="gray")
        subtitulo.pack(anchor=tk.W)
        
        # Descrição
        descricao = ttk.Label(main_frame, 
                             text="Gere um Excel editável com botão para converter em TXT",
                             font=("Arial", 10))
        descricao.pack(pady=(10, 20))
        
        # Frame Planilha de Duplicatas
        frame1 = ttk.LabelFrame(main_frame, text="Insira a Planilha de Duplicatas", padding="15")
        frame1.pack(fill=tk.X, pady=10)
        
        self.label_arquivo1 = ttk.Label(frame1, text="Nenhum arquivo selecionado", 
                                       foreground="gray")
        self.label_arquivo1.pack(pady=5)
        
        btn1 = ttk.Button(frame1, text="Selecionar Arquivo", 
                         command=lambda: self.selecionar_arquivo(1))
        btn1.pack(pady=5)
        
        # Frame Planilha Dados
        frame2 = ttk.LabelFrame(main_frame, text="Insira a Planilha Dados", padding="15")
        frame2.pack(fill=tk.X, pady=10)
        
        self.label_arquivo2 = ttk.Label(frame2, text="Nenhum arquivo selecionado", 
                                       foreground="gray")
        self.label_arquivo2.pack(pady=5)
        
        btn2 = ttk.Button(frame2, text="Selecionar Arquivo", 
                         command=lambda: self.selecionar_arquivo(2))
        btn2.pack(pady=5)
        
        # Botão Gerar Excel
        style = ttk.Style()
        style.configure('Accent.TButton', font=('Arial', 11, 'bold'))
        
        self.btn_gerar_excel = ttk.Button(main_frame, text="📊 Gerar Excel Editável", 
                                         command=self.gerar_excel_com_macro,
                                         style='Accent.TButton',
                                         state=tk.DISABLED)
        self.btn_gerar_excel.pack(pady=25)
        
        # Label de instruções
        instrucoes_frame = ttk.Frame(main_frame)
        instrucoes_frame.pack(fill=tk.X, pady=10)
        
        ttk.Label(instrucoes_frame, 
                 text="✓ O Excel gerado terá um botão 'GERAR TXT' na coluna H",
                 font=("Arial", 9),
                 foreground="#2E7D32").pack(anchor=tk.W, padx=20)
        ttk.Label(instrucoes_frame, 
                 text="✓ Edite os dados à vontade nas colunas A-G",
                 font=("Arial", 9),
                 foreground="#2E7D32").pack(anchor=tk.W, padx=20)
        ttk.Label(instrucoes_frame, 
                 text="✓ Pressione Alt+F8, escolha 'GerarTXT' e clique em Executar",
                 font=("Arial", 9),
                 foreground="#2E7D32").pack(anchor=tk.W, padx=20)
        
        # Aviso sobre macros
        aviso_frame = ttk.LabelFrame(main_frame, text="⚠ Importante", padding="10")
        aviso_frame.pack(fill=tk.X, pady=10)
        
        ttk.Label(aviso_frame, 
                 text="Ao abrir o Excel, clique em 'Habilitar Conteúdo' para usar a macro",
                 font=("Arial", 8, "italic"),
                 foreground="#F57C00").pack()
        
        # Label status
        self.label_status = ttk.Label(main_frame, text="", font=("Arial", 9))
        self.label_status.pack(pady=5)
    
    def selecionar_arquivo(self, numero):
        arquivo = filedialog.askopenfilename(
            title="Selecionar arquivo Excel",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        
        if arquivo:
            if numero == 1:
                self.arquivo_converte = arquivo
                self.label_arquivo1.config(text=os.path.basename(arquivo), 
                                          foreground="green")
            else:
                self.arquivo_dados = arquivo
                self.label_arquivo2.config(text=os.path.basename(arquivo), 
                                          foreground="green")
            
            if self.arquivo_converte and self.arquivo_dados:
                self.btn_gerar_excel.config(state=tk.NORMAL)
    
    def gerar_excel_com_macro(self):
        try:
            # Verificar se o template existe
            template_path = self.resource_path("template_duplicatas.xlsm")
            
            if not os.path.exists(template_path):
                messagebox.showerror("Erro - Template não encontrado", 
                    "O arquivo 'template_duplicatas.xlsm' não foi encontrado!\n\n"
                    "Por favor, certifique-se de que o template está na mesma pasta do executável.")
                return
            
            self.label_status.config(text="⏳ Processando dados...", foreground="blue")
            self.btn_gerar_excel.config(state=tk.DISABLED)
            self.root.update()
            
            # Processar dados
            converte_data = self.ler_excel(self.arquivo_converte)
            dados_data = self.ler_excel(self.arquivo_dados)
            self.dados_processados = self.converter_duplicatas(converte_data, dados_data)
            
            self.label_status.config(text="📝 Criando Excel temporário...", foreground="blue")
            self.root.update()
            
            # Criar arquivo temporário
            import tempfile
            temp_dir = tempfile.gettempdir()
            arquivo_temp = os.path.join(temp_dir, "DuplicatasEditavel_temp.xlsm")
            
            # Copiar template e preencher com dados
            self.criar_excel_do_template(template_path, self.dados_processados, arquivo_temp)
            
            self.label_status.config(
                text=f"✅ Excel criado com {len(self.dados_processados)} lançamentos!", 
                foreground="green"
            )
            
            messagebox.showinfo("✅ Pronto!", 
                f"Excel temporário criado com sucesso!\n\n"
                f"📊 {len(self.dados_processados)} lançamentos processados\n\n"
                f"📝 O Excel vai abrir agora:\n\n"
                f"1. Clique em 'Habilitar Conteúdo' no topo\n"
                f"2. Edite os dados se necessário\n"
                f"3. Pressione Alt+F8\n"
                f"4. Selecione 'GerarTXT' e clique em 'Executar'\n"
                f"5. Escolha onde salvar o TXT\n\n"
                f"O arquivo Excel é temporário e pode ser fechado\n"
                f"sem salvar depois de gerar o TXT! 🎉")
            
            # Abrir Excel temporário
            try:
                os.startfile(arquivo_temp)
            except:
                messagebox.showinfo("Arquivo criado", 
                    f"Arquivo criado em:\n{arquivo_temp}\n\nAbra manualmente se não abriu automaticamente.")
                
        except Exception as e:
            self.label_status.config(text="❌ Erro ao processar", foreground="red")
            messagebox.showerror("Erro", f"Erro ao gerar Excel:\n{str(e)}")
        finally:
            self.btn_gerar_excel.config(state=tk.NORMAL)
    
    def criar_excel_do_template(self, template_path, dados, output_path):
        """Copia o template e preenche com os dados"""
        
        # Copiar template para o destino
        shutil.copy2(template_path, output_path)
        
        # Abrir o arquivo copiado e preencher com dados
        wb = load_workbook(output_path, keep_vba=True)
        ws = wb.active
        ws.title = 'Duplicatas Convertidas'
        
        # Limpar dados antigos (manter apenas cabeçalho se existir)
        ws.delete_rows(2, ws.max_row)
        
        # Formatos
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        
        data_font = Font(size=10)
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Botão visual
        button_fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
        button_font = Font(bold=True, color="FFFFFF", size=14)
        
        # Cabeçalhos
        headers = ["OPERADORA", "DATA", "DÉBITO", "CRÉDITO", "VALOR", "HISTÓRICO", "COMPLEMENTO"]
        
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border
        
        # Dados
        for row_idx, row_data in enumerate(dados, 2):
            ws.cell(row=row_idx, column=1, value=row_data.get("OPERADORA", "")).font = data_font
            ws.cell(row=row_idx, column=2, value=row_data.get("DATA", "")).font = data_font
            ws.cell(row=row_idx, column=3, value=row_data.get("DEBITO", "")).font = data_font
            ws.cell(row=row_idx, column=4, value=row_data.get("CREDITO", "")).font = data_font
            ws.cell(row=row_idx, column=5, value=row_data.get("VALOR", "")).font = data_font
            ws.cell(row=row_idx, column=6, value=row_data.get("HISTORICO", "")).font = data_font
            ws.cell(row=row_idx, column=7, value=row_data.get("COMPLEMENTO", "")).font = data_font
            
            # Bordas
            for col in range(1, 8):
                ws.cell(row=row_idx, column=col).border = thin_border
        
        # Ajustar larguras
        ws.column_dimensions['A'].width = 15
        ws.column_dimensions['B'].width = 12
        ws.column_dimensions['C'].width = 10
        ws.column_dimensions['D'].width = 10
        ws.column_dimensions['E'].width = 15
        ws.column_dimensions['F'].width = 40
        ws.column_dimensions['G'].width = 15
        ws.column_dimensions['H'].width = 18
        
        # Criar botão visual na coluna H
        for i in range(1, 7):
            cell = ws.cell(row=i, column=8)
            cell.fill = button_fill
            cell.font = button_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(
                left=Side(style='thick'),
                right=Side(style='thick'),
                top=Side(style='thick'),
                bottom=Side(style='thick')
            )
        
        ws.cell(row=1, column=8, value="⬇")
        ws.cell(row=2, column=8, value="PRESSIONE")
        ws.cell(row=3, column=8, value="Alt+F8")
        ws.cell(row=4, column=8, value="EXECUTE")
        ws.cell(row=5, column=8, value="'GerarTXT'")
        ws.cell(row=6, column=8, value="✓")
        
        # Instruções
        instruction_font = Font(italic=True, color="666666", size=9)
        ws.cell(row=9, column=8, value="INSTRUÇÕES:").font = Font(bold=True, size=10)
        ws.cell(row=10, column=8, value="1. Edite os dados").font = instruction_font
        ws.cell(row=11, column=8, value="2. Pressione Alt+F8").font = instruction_font
        ws.cell(row=12, column=8, value="3. Execute 'GerarTXT'").font = instruction_font
        ws.cell(row=13, column=8, value="4. Salve o TXT").font = instruction_font
        
        # Salvar
        wb.save(output_path)
        wb.close()
    
    def ler_excel(self, caminho):
        wb = openpyxl.load_workbook(caminho)
        ws = wb.active
        dados = []
        for row in ws.iter_rows(values_only=True):
            dados.append(list(row))
        wb.close()
        return dados
    
    def converter_duplicatas(self, converte_data, dados_data):
        conta_map = {}
        for i, row in enumerate(dados_data):
            if i > 0 and len(row) > 2 and row[1]:
                conta_map[row[1]] = row[2]
        
        resultado = []
        operadora_atual = ""
        
        for row in converte_data:
            if not row or all(cell is None for cell in row):
                continue
            
            primeira_coluna = str(row[0] or "").strip().upper()
            operadoras = ["OPERA", "RNX", "ZZA", "SANTANDER", "ITAÚ", "FINAXIS", "MATRIZ FIDC"]
            
            if primeira_coluna in operadoras:
                operadora_atual = primeira_coluna
                continue
            
            if operadora_atual and row[0]:
                try:
                    data = self.formatar_data(row[0])
                    valor_desc = self.parse_valor(row[1])
                    valor_entrou = self.parse_valor(row[2])
                    taxas = self.parse_valor(row[3])
                    desc_clientes = self.parse_valor(row[4])
                    nf = row[7] if len(row) > 7 else ""
                    
                    if valor_desc > 0:
                        conta_credito = conta_map.get(operadora_atual, "")
                        
                        resultado.append(self.criar_linha(operadora_atual, data, "", 
                                                         conta_credito, valor_desc, nf))
                        resultado.append(self.criar_linha(operadora_atual, data, "10204", 
                                                         "", valor_entrou, nf))
                        
                        if taxas > 0:
                            resultado.append(self.criar_linha(operadora_atual, data, "45111", 
                                                             "", taxas, nf))
                        
                        if desc_clientes > 0:
                            resultado.append(self.criar_linha(operadora_atual, data, "45106", 
                                                             "", desc_clientes, nf))
                        
                        if operadora_atual == "ZZA" and len(row) > 5 and row[5]:
                            negociacao = self.parse_valor(row[5])
                            if negociacao > 0:
                                resultado.append(self.criar_linha(operadora_atual, data, "45111", 
                                                                 "", negociacao, nf))
                except:
                    continue
        
        return resultado
    
    def formatar_data(self, valor_data):
        if isinstance(valor_data, datetime):
            return valor_data.strftime("%d/%m/%Y")
        elif isinstance(valor_data, (int, float)):
            base_date = datetime(1899, 12, 30)
            delta = datetime.timedelta(days=valor_data)
            date = base_date + delta
            return date.strftime("%d/%m/%Y")
        elif isinstance(valor_data, str) and "/" in valor_data:
            return valor_data
        return str(valor_data)
    
    def parse_valor(self, valor):
        if valor is None:
            return 0.0
        if isinstance(valor, (int, float)):
            return float(valor)
        valor_str = str(valor).replace("R$", "").replace(" ", "").replace(".", "").replace(",", ".")
        try:
            return float(valor_str)
        except:
            return 0.0
    
    def formatar_moeda(self, valor):
        # Formato: R$ 1234.56 (ponto para centavos)
        return f"R$ {valor:.2f}"
    
    def criar_linha(self, operadora, data, debito, credito, valor, nf):
        valor_formatado = self.formatar_moeda(valor)
        valor_arquivo = f"{valor:.2f}"
        historico = "RECEBIMENTO DE DESCONTO DE DUPLICATA"
        
        arquivo = f"{data}|{debito or ''}|{credito or ''}|{valor_arquivo}||{historico} {nf}"
        
        return {
            "OPERADORA": operadora,
            "DATA": data,
            "DEBITO": debito,
            "CREDITO": credito,
            "VALOR": valor_formatado,
            "HISTORICO": historico,
            "COMPLEMENTO": nf,
            "SEPARADOR": "|",
            "ARQUIVO": arquivo
        }


if __name__ == "__main__":
    root = tk.Tk()
    app = ConversorDuplicatas(root)
    root.mainloop()