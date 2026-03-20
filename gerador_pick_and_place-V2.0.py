import tkinter as tk
from tkinter import filedialog, messagebox
import openpyxl
import os
import re

def processar_arquivos(bom_path, centroid_path, output_path):
    pn_map = {}
    
    # 1. Processar o BOM (.xlsx)
    try:
        wb = openpyxl.load_workbook(bom_path, data_only=True)
        sheet = wb.active 
        
        idx_pn = 1       
        idx_desig = 8    
        
        # Busca dinamicamente em qual coluna estão os cabeçalhos
        for i, row in enumerate(sheet.iter_rows(values_only=True, max_row=20)):
            for col_idx, cell in enumerate(row):
                if isinstance(cell, str):
                    cell_lower = cell.lower().strip()
                    if cell_lower == "agl p/n" or cell_lower == "p/n":
                        idx_pn = col_idx
                    elif "designator" in cell_lower:
                        idx_desig = col_idx

        # Itera por todas as linhas extraindo os dados exatos
        for row in sheet.iter_rows(values_only=True):
            if row and len(row) > max(idx_pn, idx_desig):
                raw_pn = row[idx_pn]
                raw_desig = row[idx_desig]
                
                if raw_pn is None or raw_desig is None:
                    continue
                    
                if isinstance(raw_pn, float):
                    pn = str(int(raw_pn)).strip()
                else:
                    pn = str(raw_pn).strip()
                    
                if not pn or pn.lower() in ["agl p/n", "p/n", "item"]:
                    continue
                    
                designators_clean = str(raw_desig).replace('\n', ' ').replace('\r', '')
                refs = [r.strip() for r in designators_clean.split(',') if r.strip()]
                
                for ref in refs:
                    pn_map[ref] = pn
                    
    except Exception as e:
        raise Exception(f"Erro ao ler a planilha Excel (BOM): {str(e)}")

    if not pn_map:
        raise Exception("Nenhum Designator ou P/N foi extraído da BOM. Verifique as colunas do arquivo Excel.")

    linhas_saida = ["P/N\tREF.DES\tX\tY\tSAMSUNG\tJUKI"]
    referencias_cruzadas = 0
    
    # 2. Processar o CENTROID (.rpt / .txt)
    try:
        with open(centroid_path, 'r', encoding='utf-8-sig') as f:
            for linha in f:
                partes = linha.strip().split('\t')
                
                if len(partes) < 5:
                    partes = linha.strip().split()
                    
                if len(partes) >= 5:
                    ref = partes[0].strip()
                    
                    if ref == "REF.DES":
                        continue
                    
                    if ref in pn_map:
                        pn = pn_map[ref]
                        x = partes[1].strip()
                        y = partes[2].strip()
                        samsung = partes[3].strip()
                        juki = partes[4].strip()
                        
                        linhas_saida.append(f"{pn}\t{ref}\t{x}\t{y}\t{samsung}\t{juki}")
                        referencias_cruzadas += 1
                        
    except Exception as e:
        raise Exception(f"Erro ao ler o arquivo CENTROID: {str(e)}")

    if referencias_cruzadas == 0:
        raise Exception("O cruzamento falhou. Nenhuma referência (REF.DES) do CENTROID foi encontrada no BOM.")

    # 3. Salvar o arquivo de saída
    try:
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write('\n'.join(linhas_saida))
    except Exception as e:
        raise Exception(f"Erro ao salvar o arquivo final: {str(e)}")
        
    return referencias_cruzadas

# --- INTERFACE GRÁFICA (GUI) ---

class AppPickAndPlace:
    def __init__(self, root):
        self.root = root
        self.root.title("Gerador de Arquivo Pick and Place")
        self.root.geometry("500x350")
        self.root.configure(padx=20, pady=20)
        
        self.bom_path = None
        self.centroid_path = None
        self.nome_arquivo_sugerido = "OUTPUT-BOT"
        
        # Título
        tk.Label(root, text="Processador BOM + CENTROID", font=("Arial", 14, "bold")).pack(pady=(0, 20))
        
        # Frame Arquivo BOM
        frame_bom = tk.Frame(root)
        frame_bom.pack(fill="x", pady=5)
        tk.Button(frame_bom, text="1. Subir Arquivo BOM (.xlsx)", command=self.carregar_bom, width=25).pack(side="left")
        self.lbl_bom = tk.Label(frame_bom, text="Nenhum arquivo selecionado", fg="gray")
        self.lbl_bom.pack(side="left", padx=10)
        
        # Frame Arquivo Centroid
        frame_centroid = tk.Frame(root)
        frame_centroid.pack(fill="x", pady=5)
        tk.Button(frame_centroid, text="2. Subir CENTROID (.rpt / .txt)", command=self.carregar_centroid, width=25).pack(side="left")
        self.lbl_centroid = tk.Label(frame_centroid, text="Nenhum arquivo selecionado", fg="gray")
        self.lbl_centroid.pack(side="left", padx=10)
        
        # Botão de Gerar e Baixar
        tk.Label(root, text="--------------------------------------------------", fg="gray").pack(pady=15)
        self.btn_gerar = tk.Button(root, text="3. Gerar e Baixar Arquivo Final", command=self.gerar_arquivo, bg="#4CAF50", fg="black", font=("Arial", 10, "bold"), height=2)
        self.btn_gerar.pack(fill="x")

    def carregar_bom(self):
        caminho = filedialog.askopenfilename(filetypes=[("Arquivos Excel", "*.xlsx"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.bom_path = caminho
            self.lbl_bom.config(text=os.path.basename(caminho), fg="black")
            self.extrair_metadados_nome()

    def pegar_proximo_valor(self, row, start_idx):
        """Função auxiliar para buscar o valor logo após a célula de título (ex: acha 'Project:', pega o nome à direita)"""
        for val in row[start_idx+1:]:
            if val is not None and str(val).strip() != "":
                return str(val).strip()
        return ""

    def extrair_metadados_nome(self):
        """Varre o cabeçalho do Excel para extrair Código, Projeto e Revisão automaticamente"""
        try:
            wb = openpyxl.load_workbook(self.bom_path, data_only=True)
            sheet = wb.active
            
            pcb_code = "CODIGO"
            projeto = "PROJETO"
            revisao = "00"
            
            # Limita a busca às primeiras 20 linhas para ser mais rápido
            for row in sheet.iter_rows(values_only=True, max_row=20):
                for i, cell in enumerate(row):
                    if isinstance(cell, str):
                        val_limpo = cell.lower().strip()
                        if val_limpo in ["project:", "project", "projeto:", "projeto"]:
                            projeto = self.pegar_proximo_valor(row, i)
                        elif val_limpo in ["pcb code:", "pcb code", "código da placa:"]:
                            pcb_code = self.pegar_proximo_valor(row, i)
                        elif val_limpo in ["revision:", "revision", "revisão:"]:
                            revisao = self.pegar_proximo_valor(row, i)
            
            # Concatena as informações formatadas
            nome_base = f"{pcb_code}-{projeto}-REV.{revisao}"
            
            # Remove caracteres inválidos para nomes de arquivos no sistema operacional
            nome_limpo = re.sub(r'[\\/*?:"<>|]', "", nome_base)
            self.nome_arquivo_sugerido = nome_limpo
            
        except Exception as e:
            print(f"Aviso interno (Metadados ignorados): {e}")
            self.nome_arquivo_sugerido = "OUTPUT-BOT"

    def carregar_centroid(self):
        caminho = filedialog.askopenfilename(filetypes=[("Arquivos de Texto/RPT", "*.rpt *.txt"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.centroid_path = caminho
            self.lbl_centroid.config(text=os.path.basename(caminho), fg="black")

    def gerar_arquivo(self):
        if not self.bom_path or not self.centroid_path:
            messagebox.showwarning("Atenção", "Por favor, faça o upload do BOM e do CENTROID primeiro.")
            return
            
        output_path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            initialfile=self.nome_arquivo_sugerido + ".txt",
            filetypes=[("Arquivo de Texto", "*.txt")]
        )
        
        if output_path:
            try:
                qtd_cruzada = processar_arquivos(self.bom_path, self.centroid_path, output_path)
                messagebox.showinfo("Sucesso", f"Arquivo gerado com sucesso!\n\nForam cruzados e processados {qtd_cruzada} componentes no arquivo:\n{os.path.basename(output_path)}")
            except Exception as e:
                messagebox.showerror("Erro Crítico", str(e))

if __name__ == "__main__":
    root = tk.Tk()
    app = AppPickAndPlace(root)
    root.mainloop()