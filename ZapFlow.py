import customtkinter as ctk
import pandas as pd
import webbrowser as web
import pyautogui as pg
import time
import threading
import os
import re
import glob
import sys # Necessário para fechar o programa
from urllib.parse import quote
from tkinter import filedialog

# Configuração de segurança do PyAutoGUI
pg.FAILSAFE = True

class ZapFlowPro(ctk.CTk):
    def __init__(self):
        super().__init__()

        # --- CONFIGURAÇÃO DA JANELA ---
        self.title("ZapFlow Pro")
        self.geometry("650x780")
        self.rodando = False
        self.caminho_pasta = "" 

        # --- UI LAYOUT ---
        self.label_titulo = ctk.CTkLabel(self, text="ZapFlow Pro", font=("Roboto", 24, "bold"))
        self.label_titulo.pack(pady=15)

        # 1. Seleção de Pasta
        self.frame_pasta = ctk.CTkFrame(self)
        self.frame_pasta.pack(pady=10, padx=20, fill="x")

        self.btn_selecionar = ctk.CTkButton(self.frame_pasta, text="1. Escolher Pasta com Planilhas", command=self.escolher_pasta)
        self.btn_selecionar.pack(pady=10)

        self.label_pasta_exibida = ctk.CTkLabel(self.frame_pasta, text="Nenhuma pasta selecionada", font=("Roboto", 10), text_color="gray")
        self.label_pasta_exibida.pack(pady=5)

        # 2. Área da Mensagem
        self.label_msg = ctk.CTkLabel(self, text="2. Mensagem Personalizada:", font=("Roboto", 12, "bold"))
        self.label_msg.pack(pady=(10, 0))
        
        self.txt_mensagem = ctk.CTkTextbox(self, width=540, height=120)
        self.txt_mensagem.pack(pady=10)
        self.txt_mensagem.insert("0.0", "Olá {nome}, tudo bem?")

        # Texto ajustado conforme sua solicitação
        self.label_dica = ctk.CTkLabel(self, text="Use {nome} para inserir o nome do contato automaticamente.", font=("Roboto", 11), text_color="orange")
        self.label_dica.pack()

        # 3. Configuração de Intervalo
        self.frame_config = ctk.CTkFrame(self)
        self.frame_config.pack(pady=15, padx=20)

        self.label_int = ctk.CTkLabel(self.frame_config, text="Intervalo entre verificações: (min)")
        self.label_int.grid(row=0, column=0, padx=10, pady=10)
        self.entry_intervalo = ctk.CTkEntry(self.frame_config, width=80)
        self.entry_intervalo.insert(0, "10")
        self.entry_intervalo.grid(row=0, column=1, padx=10)

        # Botões de Controle
        self.btn_iniciar = ctk.CTkButton(self, text="LIGAR MOTOR", command=self.start_thread, 
                                         fg_color="#2ecc71", hover_color="#27ae60", font=("Roboto", 14, "bold"))
        self.btn_iniciar.pack(pady=10)

        # Botão ajustado para fechar o programa
        self.btn_parar = ctk.CTkButton(self, text="DESLIGAR", command=self.fechar_programa, 
                                       fg_color="#e74c3c", hover_color="#c0392b", font=("Roboto", 14, "bold"))
        self.btn_parar.pack(pady=5)

        # Log de Atividades
        self.txt_log = ctk.CTkTextbox(self, width=540, height=180, font=("Consolas", 12))
        self.txt_log.pack(pady=20)
        self.escrever_log("ZapFlow Pro pronto.")

    def escolher_pasta(self):
        caminho = filedialog.askdirectory(title="Selecione a pasta dos arquivos Excel")
        if caminho:
            self.caminho_pasta = caminho
            self.label_pasta_exibida.configure(text=f"Pasta: {caminho}", text_color="white")
            self.escrever_log(f"Pasta vinculada: {caminho}")

    def escrever_log(self, texto):
        horario = time.strftime("%H:%M:%S")
        self.txt_log.insert("end", f"[{horario}] {texto}\n")
        self.txt_log.see("end")

    def limpar_numero(self, num):
        return re.sub(r'\D', '', str(num))

    def fechar_programa(self):
        self.rodando = False
        self.escrever_log("⚠️ Encerrando sistema...")
        self.destroy() # Fecha a janela
        sys.exit()     # Encerra o processo Python

    def start_thread(self):
        if not self.caminho_pasta:
            self.escrever_log("❌ ERRO: Selecione a pasta primeiro!")
            return
        if not self.rodando:
            self.rodando = True
            threading.Thread(target=self.loop_principal, daemon=True).start()
            self.escrever_log("🚀 Motor ligado!")

    def processar_arquivos_da_pasta(self):
        tempo_espera_fixo = 20
        mensagem_app = self.txt_mensagem.get("0.0", "end").strip()
        arquivos = glob.glob(os.path.join(self.caminho_pasta, "*.xlsx")) + glob.glob(os.path.join(self.caminho_pasta, "*.xls"))
        
        for arquivo in arquivos:
            if not self.rodando: break
            if os.path.basename(arquivo).startswith("~$"): continue

            try:
                excel_file = pd.ExcelFile(arquivo)
                dict_dfs = {}
                alterou_arquivo = False

                for aba in excel_file.sheet_names:
                    df = pd.read_excel(arquivo, sheet_name=aba)
                    colunas_norm = [str(c).strip().lower() for c in df.columns]
                    
                    if 'nome' in colunas_norm and 'contato' in colunas_norm:
                        col_nome = [c for c in df.columns if str(c).strip().lower() == 'nome'][0]
                        col_contato = [c for c in df.columns if str(c).strip().lower() == 'contato'][0]

                        if 'Status' not in df.columns: df['Status'] = ""
                        df['Status'] = df['Status'].astype(str).replace('nan', '')
                        
                        pendentes = df[df['Status'] != 'Enviado']

                        for index, linha in pendentes.iterrows():
                            if not self.rodando: break
                            
                            nome_pessoa = str(linha[col_nome])
                            contato = self.limpar_numero(linha[col_contato])
                            
                            if not contato or len(contato) < 8: continue

                            msg_personalizada = mensagem_app.replace("{nome}", nome_pessoa)
                            link = f"https://web.whatsapp.com/send?phone=55{contato}&text={quote(msg_personalizada)}"
                            
                            self.escrever_log(f"➡️ Enviando: {nome_pessoa}")
                            web.open(link)
                            
                            time.sleep(tempo_espera_fixo)
                            if not self.rodando: break

                            pg.click(pg.size().width / 2, pg.size().height / 2)
                            time.sleep(1)
                            pg.press('enter')
                            time.sleep(4)
                            pg.hotkey('ctrl', 'w')
                            
                            df.at[index, 'Status'] = 'Enviado'
                            alterou_arquivo = True
                            time.sleep(5) 
                        
                    dict_dfs[aba] = df

                if alterou_arquivo:
                    with pd.ExcelWriter(arquivo, engine='openpyxl') as writer:
                        for nome_aba, df_aba in dict_dfs.items():
                            df_aba.to_excel(writer, sheet_name=nome_aba, index=False)
                    self.escrever_log(f"💾 {os.path.basename(arquivo)} atualizado.")

            except Exception as e:
                self.escrever_log(f"❌ Erro em {os.path.basename(arquivo)}: {e}")

    def loop_principal(self):
        while self.rodando:
            self.processar_arquivos_da_pasta()
            if not self.rodando: break
            minutos = int(self.entry_intervalo.get() or 10)
            self.escrever_log(f"🏁 Ciclo finalizado. Reiniciando em {minutos} min...")
            for _ in range(minutos * 60):
                if not self.rodando: break
                time.sleep(1)

if __name__ == "__main__":
    app = ZapFlowPro()
    app.mainloop()