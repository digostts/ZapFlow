import customtkinter as ctk
import pandas as pd
import webbrowser as web
import pyautogui as pg
import time
import threading
import os
import re
import glob
import sys
import io
from urllib.parse import quote
from tkinter import filedialog

# Para copiar imagem para o clipboard de forma multiplataforma
try:
    from PIL import Image
except ImportError:
    print("Instale a biblioteca Pillow: pip install Pillow")

pg.FAILSAFE = True
CONFIG_FILE = "zapflow_config.txt"

class ZapFlowPro(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("ZapFlow Pro")
        self.geometry("650x850")
        self.rodando = False
        self.thread_atual = None
        self.caminho_pasta = ""
        self.caminho_imagem = ""

        self.carregar_config()

        # ===== TÍTULO =====
        self.label_titulo = ctk.CTkLabel(self, text="ZapFlow Pro", font=("Roboto", 24, "bold"))
        self.label_titulo.pack(pady=15)

        # ===== SELEÇÃO DE PASTA =====
        self.frame_pasta = ctk.CTkFrame(self)
        self.frame_pasta.pack(pady=10, padx=20, fill="x")

        self.btn_selecionar = ctk.CTkButton(
            self.frame_pasta,
            text="1. Escolher Pasta com Planilhas",
            command=self.escolher_pasta
        )
        self.btn_selecionar.pack(pady=10)

        self.label_pasta_exibida = ctk.CTkLabel(
            self.frame_pasta,
            text="Nenhuma pasta selecionada",
            font=("Roboto", 10),
            text_color="gray"
        )
        self.label_pasta_exibida.pack(pady=5)

        if self.caminho_pasta:
            self.label_pasta_exibida.configure(
                text=f"Pasta: {self.caminho_pasta}",
                text_color="white"
            )

        # ===== IMAGEM =====
        self.btn_imagem = ctk.CTkButton(
            self,
            text="2. Selecionar Imagem (Opcional)",
            command=self.selecionar_imagem
        )
        self.btn_imagem.pack(pady=5)

        self.label_imagem = ctk.CTkLabel(
            self,
            text="Nenhuma imagem selecionada",
            font=("Roboto", 10),
            text_color="gray"
        )
        self.label_imagem.pack()

        # ===== MENSAGEM =====
        self.label_msg = ctk.CTkLabel(
            self,
            text="3. Mensagem Personalizada:",
            font=("Roboto", 12, "bold")
        )
        self.label_msg.pack(pady=(10, 0))

        self.txt_mensagem = ctk.CTkTextbox(self, width=540, height=120)
        self.txt_mensagem.pack(pady=10)
        self.txt_mensagem.insert("0.0", "Olá {nome}, tudo bem?")

        self.label_dica = ctk.CTkLabel(
            self,
            text="Use {nome} para inserir o nome do contato automaticamente.",
            font=("Roboto", 11),
            text_color="orange"
        )
        self.label_dica.pack()

        # ===== INTERVALO =====
        self.frame_config = ctk.CTkFrame(self)
        self.frame_config.pack(pady=15, padx=20)

        self.label_int = ctk.CTkLabel(
            self.frame_config,
            text="Intervalo entre verificações: (min)"
        )
        self.label_int.grid(row=0, column=0, padx=10, pady=10)

        self.entry_intervalo = ctk.CTkEntry(self.frame_config, width=80)
        self.entry_intervalo.insert(0, "10")
        self.entry_intervalo.grid(row=0, column=1, padx=10)

        # ===== BOTÕES =====
        self.btn_iniciar = ctk.CTkButton(
            self,
            text="LIGAR MOTOR",
            command=self.start_thread,
            fg_color="#2ecc71",
            hover_color="#27ae60",
            font=("Roboto", 14, "bold")
        )
        self.btn_iniciar.pack(pady=10)

        self.btn_parar = ctk.CTkButton(
            self,
            text="DESLIGAR",
            command=self.fechar_programa,
            fg_color="#e74c3c",
            hover_color="#c0392b",
            font=("Roboto", 14, "bold")
        )
        self.btn_parar.pack(pady=5)

        # ===== LOG =====
        self.txt_log = ctk.CTkTextbox(self, width=540, height=180, font=("Consolas", 12))
        self.txt_log.pack(pady=20)
        # Configuração da cor verde para o log de finalização
        self.txt_log.tag_config("sucesso", foreground="#2ecc71")

        # ===== RODAPÉ AJUSTADO =====
        self.rodape = ctk.CTkLabel(
            self,
            text="by Rodrigo Santos",
            font=("Roboto", 10, "italic"),
            text_color="gray"
        )
        self.rodape.pack(pady=(0, 10))

    # ================= UTILS =================

    def carregar_imagem_ao_clipboard(self, caminho):
        """Copia a imagem para o clipboard do Windows de forma nativa para o Ctrl+V."""
        if sys.platform == 'win32':
            import win32clipboard
            
            image = Image.open(caminho)
            output = io.BytesIO()
            image.convert("RGB").save(output, "BMP")
            data = output.getvalue()[14:]
            output.close()
            
            win32clipboard.OpenClipboard()
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardData(win32clipboard.CF_DIB, data)
            win32clipboard.CloseClipboard()
            return True
        return False

    def focar_janela(self):
        """Traz a janela do programa para frente."""
        self.deiconify()
        self.focus_force()
        self.attributes('-topmost', True)
        self.attributes('-topmost', False)

    # ================= CONFIG =================

    def salvar_config(self):
        with open(CONFIG_FILE, "w") as f:
            f.write(self.caminho_pasta or "")

    def carregar_config(self):
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, "r") as f:
                self.caminho_pasta = f.read().strip()

    def escrever_log(self, texto, tag=None):
        horario = time.strftime("%H:%M:%S")
        linha = f"[{horario}] {texto}\n"
        if tag:
            self.txt_log.insert("end", linha, tag)
        else:
            self.txt_log.insert("end", linha)
        self.txt_log.see("end")

    def escolher_pasta(self):
        caminho = filedialog.askdirectory(title="Selecione a pasta dos arquivos Excel")
        if caminho:
            self.caminho_pasta = caminho
            self.salvar_config()
            self.label_pasta_exibida.configure(text=f"Pasta: {caminho}", text_color="white")
            self.escrever_log(f"Pasta vinculada: {caminho}")

    def selecionar_imagem(self):
        caminho = filedialog.askopenfilename(
            title="Selecione uma imagem",
            filetypes=[("Imagens", "*.png *.jpg *.jpeg")]
        )
        if caminho:
            self.caminho_imagem = caminho
            self.label_imagem.configure(
                text=os.path.basename(caminho),
                text_color="white"
            )

    def limpar_numero(self, num):
        num = str(num).strip()
        num = re.sub(r'\D', '', num)
        if num.startswith("55") and len(num) >= 12:
            num = num[2:]
        return num

    def fechar_programa(self):
        self.rodando = False
        self.destroy()
        sys.exit()

    def start_thread(self):
        if not self.caminho_pasta:
            self.escrever_log("❌ ERRO: Selecione a pasta primeiro!")
            return
        
        if self.rodando:
            self.escrever_log("🔄 Reiniciando motor...")
            self.rodando = False # Sinaliza para a thread antiga parar
            time.sleep(1) # Aguarda brevemente a interrupção da thread anterior

        self.rodando = True
        self.thread_atual = threading.Thread(target=self.loop_principal, daemon=True)
        self.thread_atual.start()
        self.escrever_log("🚀 Motor ligado!")

    def enviar_whatsapp(self, contato, msg, imagem_path=None):
        """Lógica robusta de envio via Clipboard."""
        link = f"https://web.whatsapp.com/send?phone=55{contato}&text={quote(msg)}"
        web.open(link)
        
        # Espera o WhatsApp Web carregar
        time.sleep(25)
        
        if not self.rodando: return # Segurança caso o motor tenha sido desligado no meio

        if imagem_path and os.path.exists(imagem_path):
            try:
                self.carregar_imagem_ao_clipboard(imagem_path)
                time.sleep(1)
                pg.hotkey('ctrl', 'v')
                time.sleep(3) 
                pg.press('enter')
                time.sleep(2)
            except Exception as e:
                self.escrever_log(f"⚠️ Falha ao anexar imagem: {e}")
        else:
            pg.press('enter')
        
        time.sleep(3)
        pg.hotkey('ctrl', 'w') 

    def processar_arquivos_da_pasta(self):
        mensagem_app = self.txt_mensagem.get("0.0", "end").strip()
        arquivos = glob.glob(os.path.join(self.caminho_pasta, "*.xlsx")) + glob.glob(os.path.join(self.caminho_pasta, "*.xls"))

        for arquivo in arquivos:
            if not self.rodando: break
            if os.path.basename(arquivo).startswith("~$"): continue

            try:
                # Usando o gerenciador de contexto 'with' para garantir que o arquivo seja fechado
                dict_dfs = {}
                alterou_arquivo = False
                sheet_names = []

                with pd.ExcelFile(arquivo) as excel_file:
                    sheet_names = excel_file.sheet_names
                    for aba in sheet_names:
                        df = pd.read_excel(excel_file, sheet_name=aba)
                        df.columns = [str(c).strip().lower() for c in df.columns]

                        if 'nome' in df.columns and 'contato' in df.columns:
                            if 'status' not in df.columns:
                                df['status'] = ""

                            df['status'] = df['status'].astype(str).replace('nan', '')
                            
                            for index, linha in df.iterrows():
                                if not self.rodando: break
                                if str(linha['status']).lower() == 'enviado': continue

                                nome_pessoa = str(linha['nome'])
                                contato = self.limpar_numero(linha['contato'])

                                if not contato or len(contato) < 8: continue

                                msg_final = mensagem_app.replace("{nome}", nome_pessoa)
                                self.escrever_log(f"➡️ Enviando para: {nome_pessoa}")
                                
                                self.enviar_whatsapp(contato, msg_final, self.caminho_imagem)

                                df.at[index, 'status'] = 'Enviado'
                                alterou_arquivo = True
                                time.sleep(2)

                        dict_dfs[aba] = df

                # Fora do 'with ExcelFile', o arquivo original de leitura está livre.
                # Agora, se houver alteração, abrimos para escrita e fechamos imediatamente após.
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
            
            # Traz o programa de volta à tela após processar os arquivos
            self.after(0, self.focalizar_janela_com_sucesso)
            
            try:
                minutos = int(self.entry_intervalo.get() or 10)
            except:
                minutos = 10
                
            self.escrever_log(f"🏁 Ciclo finalizado. Aguardando {minutos} min...", tag="sucesso")
            for _ in range(minutos * 60):
                if not self.rodando: break
                time.sleep(1)

    def focalizar_janela_com_sucesso(self):
        """Método auxiliar para chamar o foco na interface."""
        self.focar_janela()

if __name__ == "__main__":
    app = ZapFlowPro()
    app.mainloop()
