import os
import threading
import datetime
import time
import requests
import pandas as pd
import openpyxl
import customtkinter as ctk
import tkintermapview

DB_FILE = "dados_clima.xlsx"

# ==========================================
# 1. FUNÇÕES DE BANCO DE DADOS (EXCEL)
# ==========================================

def inicializar_banco():
    if not os.path.exists(DB_FILE):
        wb = openpyxl.Workbook()
        ws_hist = wb.active
        ws_hist.title = "Historico_Consultas"
        ws_hist.append(["Cidade", "Latitude", "Longitude", "Temperatura (°C)", "Velocidade do Vento (km/h)", "Última Atualização"])
        
        ws_cid = wb.create_sheet(title="Cidades_Monitoradas")
        ws_cid.append(["Cidade", "Monitorar"])
        for cidade in ["Belo Horizonte", "Rio de Janeiro", "São Paulo"]:
            ws_cid.append([cidade, "Sim"])
        
        wb.save(DB_FILE)

def ler_historico():
    try:
        if os.path.exists(DB_FILE):
            df = pd.read_excel(DB_FILE, sheet_name="Historico_Consultas", engine="openpyxl")
            df = df.fillna("")
            if not df.empty:
                df = df.sort_values(by="Cidade", key=lambda col: col.str.lower())
            return df
    except Exception:
        pass
    return pd.DataFrame(columns=["Cidade", "Latitude", "Longitude", "Temperatura (°C)", "Velocidade do Vento (km/h)", "Última Atualização"])

def ler_todas_cidades():
    try:
        if os.path.exists(DB_FILE):
            df = pd.read_excel(DB_FILE, sheet_name="Cidades_Monitoradas", engine="openpyxl")
            df = df.dropna(subset=["Cidade"])
            if not df.empty:
                df = df.sort_values(by="Cidade", key=lambda col: col.str.lower())
            return df.to_dict(orient="records")
    except Exception:
        pass
    return []

def salvar_status_monitoramento(cidade, status):
    wb = openpyxl.load_workbook(DB_FILE)
    ws = wb["Cidades_Monitoradas"]
    for row in range(2, ws.max_row + 1):
        if ws.cell(row=row, column=1).value == cidade:
            ws.cell(row=row, column=2, value="Sim" if status else "Não")
            break
    wb.save(DB_FILE)

def garantir_cidade_na_lista(cidade):
    wb = openpyxl.load_workbook(DB_FILE)
    ws = wb["Cidades_Monitoradas"]
    existe = False
    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row=row, column=1).value).strip().lower() == cidade.strip().lower():
            existe = True
            break
    if not existe:
        ws.append([cidade, "Não"])
        wb.save(DB_FILE)

def remover_cidade_banco(cidade_nome):
    if not os.path.exists(DB_FILE):
        return False
        
    wb = openpyxl.load_workbook(DB_FILE)
    removeu = False
    
    ws_hist = wb["Historico_Consultas"]
    for row in range(ws_hist.max_row, 1, -1):
        val = ws_hist.cell(row=row, column=1).value
        if val and str(val).strip().lower() == cidade_nome.strip().lower():
            ws_hist.delete_rows(row, 1)
            removeu = True
            
    ws_cid = wb["Cidades_Monitoradas"]
    for row in range(ws_cid.max_row, 1, -1):
        val = ws_cid.cell(row=row, column=1).value
        if val and str(val).strip().lower() == cidade_nome.strip().lower():
            ws_cid.delete_rows(row, 1)
            removeu = True
            
    wb.save(DB_FILE)
    return removeu

def upsert_clima(cidade, lat, lon, temp, wind):
    wb = openpyxl.load_workbook(DB_FILE)
    ws = wb["Historico_Consultas"]
    
    timestamp = datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    linha_encontrada = None
    
    for row in range(2, ws.max_row + 1):
        celula_cidade = ws.cell(row=row, column=1).value
        if celula_cidade and str(celula_cidade).strip().lower() == cidade.strip().lower():
            linha_encontrada = row
            break
            
    if linha_encontrada:
        ws.cell(row=linha_encontrada, column=2, value=lat)
        ws.cell(row=linha_encontrada, column=3, value=lon)
        ws.cell(row=linha_encontrada, column=4, value=temp)
        ws.cell(row=linha_encontrada, column=5, value=wind)
        ws.cell(row=linha_encontrada, column=6, value=timestamp)
    else:
        ws.append([cidade, lat, lon, temp, wind, timestamp])
        
    wb.save(DB_FILE)
    garantir_cidade_na_lista(cidade)

# ==========================================
# 2. INTEGRAÇÃO COM APIS (OPEN-METEO)
# ==========================================

def buscar_dados_clima(nome_cidade):
    try:
        url_geo = f"https://geocoding-api.open-meteo.com/v1/search?name={nome_cidade}&count=1&language=pt"
        res_geo = requests.get(url_geo, timeout=10)
        res_geo.raise_for_status()
        dados_geo = res_geo.json()
        
        if not dados_geo.get("results"):
            return False, f"Cidade '{nome_cidade}' não encontrada.", None, None, None, None
            
        resultado = dados_geo["results"][0]
        nome_oficial = resultado.get("name")
        lat = resultado.get("latitude")
        lon = resultado.get("longitude")
        
        url_weather = f"https://api.open-meteo.com/v1/forecast?latitude={lat}&longitude={lon}&current_weather=true"
        res_weather = requests.get(url_weather, timeout=10)
        res_weather.raise_for_status()
        dados_clima = res_weather.json()
        
        current = dados_clima.get("current_weather")
        if not current:
            return False, "Dados climáticos não disponíveis.", None, None, None, None
            
        temp = current.get("temperature")
        wind = current.get("windspeed")
        
        upsert_clima(nome_oficial, lat, lon, temp, wind)
        return True, nome_oficial, lat, lon, temp, wind
        
    except requests.exceptions.RequestException as e:
        return False, f"Erro de conexão: {str(e)}", None, None, None, None
    except Exception as e:
        return False, f"Erro inesperado: {str(e)}", None, None, None, None

# ==========================================
# 3. INTERFACE GRÁFICA (CUSTOMTKINTER)
# ==========================================

class AppClimaRPA(ctk.CTk):
    def __init__(self):
        super().__init__()
        
        inicializar_banco()
        
        self.horario_agendado = None  
        self.ja_executou_no_minuto = False  
        
        self.title("Dashboard RPA - Monitoramento Geográfico")
        self.geometry("980x650")
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")
        
        self.tabview = ctk.CTkTabview(self, width=950, height=580)
        self.tabview.pack(padx=15, pady=(15, 5), fill="both", expand=True)
        
        self.tabview.add("Consulta Manual")
        self.tabview.add("Visualizar Dados")
        self.tabview.add("Automação Diária")
        self.tabview.add("Sobre")
        
        self.configurar_aba_manual()
        self.configurar_aba_dados()
        self.configurar_aba_automacao()
        self.configurar_aba_sobre()
        
        self.carregar_tabela_dados()
        self.iniciar_loop_agendamento()
        
        lbl_rodape = ctk.CTkLabel(self, text="Desenvolvido por: Gabriel Alonso | Partner: Gemini AI", font=("Arial", 11, "italic"), text_color="gray")
        lbl_rodape.pack(side="bottom", pady=5)

    def configurar_aba_manual(self):
        tab = self.tabview.tab("Consulta Manual")
        
        frame_esquerdo = ctk.CTkFrame(tab, width=280)
        frame_esquerdo.pack(side="left", fill="y", padx=(10, 5), pady=10)
        
        lbl = ctk.CTkLabel(frame_esquerdo, text="Painel de Controle", font=("Arial", 14, "bold"))
        lbl.pack(pady=15, padx=10)
        
        self.entry_cidade = ctk.CTkEntry(frame_esquerdo, placeholder_text="Digite a cidade...", width=240)
        self.entry_cidade.pack(pady=10, padx=10)
        
        self.btn_buscar = ctk.CTkButton(frame_esquerdo, text="Buscar e Mapear", command=self.acao_busca_manual)
        self.btn_buscar.pack(pady=10, padx=10)
        
        self.lbl_status_manual = ctk.CTkLabel(frame_esquerdo, text="Aguardando consulta...", wraplength=240, font=("Arial", 12))
        self.lbl_status_manual.pack(pady=20, padx=10)
        
        frame_direito = ctk.CTkFrame(tab)
        frame_direito.pack(side="right", fill="both", expand=True, padx=(5, 10), pady=10)
        
        self.mapa = tkintermapview.TkinterMapView(frame_direito, corner_radius=10)
        self.mapa.pack(fill="both", expand=True, padx=5, pady=5)
        self.mapa.set_position(-14.2350, -51.9253)
        self.mapa.set_zoom(4)

    def configurar_aba_dados(self):
        tab = self.tabview.tab("Visualizar Dados")
        
        frame_botoes = ctk.CTkFrame(tab, fg_color="transparent")
        frame_botoes.pack(pady=5, fill="x")
        
        btn_recarregar = ctk.CTkButton(frame_botoes, text="Recarregar Tabela", command=self.carregar_tabela_dados, width=140)
        btn_recarregar.pack(side="left", padx=5)
        
        self.btn_atualizar_tudo = ctk.CTkButton(frame_botoes, text="Atualizar Monitoradas Agora", command=self.acao_atualizar_todas_manual, fg_color="green", hover_color="darkgreen", width=190)
        self.btn_atualizar_tudo.pack(side="left", padx=5)
        
        btn_abrir_excel = ctk.CTkButton(frame_botoes, text="Abrir Planilha Excel 📊", command=self.abrir_excel_local, fg_color="#1F6AA5", width=160)
        btn_abrir_excel.pack(side="left", padx=5)
        
        self.entry_remover = ctk.CTkEntry(frame_botoes, placeholder_text="Cidade para remover...", width=160)
        self.entry_remover.pack(side="right", padx=5)
        
        btn_remover = ctk.CTkButton(frame_botoes, text="Remover", command=self.acao_remover_cidade, fg_color="#A83232", hover_color="#7A2222", width=90)
        btn_remover.pack(side="right", padx=5)
        
        self.txt_dados = ctk.CTkTextbox(tab, width=900, height=410, font=("Courier New", 12))
        self.txt_dados.pack(pady=10, fill="both", expand=True)

    def configurar_aba_automacao(self):
        tab = self.tabview.tab("Automação Diária")
        
        frame_config = ctk.CTkFrame(tab, width=320)
        frame_config.pack(side="left", fill="y", padx=10, pady=10)
        
        lbl_hora = ctk.CTkLabel(frame_config, text="Configurar Disparo Diário", font=("Arial", 14, "bold"))
        lbl_hora.pack(pady=15, padx=10)
        
        self.entry_horario = ctk.CTkEntry(frame_config, placeholder_text="09:00", width=140)
        self.entry_horario.insert(0, "09:00")
        self.entry_horario.pack(pady=5)
        self.entry_horario.bind("<KeyRelease>", self.aplicar_mascara_horario)
        
        btn_salvar_agenda = ctk.CTkButton(frame_config, text="Salvar Agendamento", command=self.configurar_agenda)
        btn_salvar_agenda.pack(pady=10, padx=10)
        
        self.btn_toggle_selecao = ctk.CTkButton(frame_config, text="Selecionar Todas", fg_color="#5a6268", hover_color="#495057", command=self.alternar_todas_checkboxes)
        self.btn_toggle_selecao.pack(pady=5, padx=10)
        
        self.lbl_status_agenda = ctk.CTkLabel(frame_config, text="Nenhum agendamento ativo.", font=("Arial", 11, "bold"), text_color="yellow", wraplength=200)
        self.lbl_status_agenda.pack(pady=15)
        
        self.frame_lista_cidades = ctk.CTkScrollableFrame(tab, label_text="Selecione as Cidades para Automatizar")
        self.frame_lista_cidades.pack(side="right", fill="both", expand=True, padx=10, pady=10)
        
        self.atualizar_checkboxes_cidades()

    def aplicar_mascara_horario(self, event):
        if event.keysym in ("Backspace", "Delete", "Left", "Right"):
            return
            
        texto_atual = self.entry_horario.get()
        apenas_numeros = "".join([char for char in texto_atual if char.isdigit()])
        apenas_numeros = apenas_numeros[:4]
        
        if len(apenas_numeros) >= 3:
            texto_formatado = f"{apenas_numeros[:2]}:{apenas_numeros[2:]}"
        else:
            texto_formatado = apenas_numeros
            
        self.entry_horario.delete(0, "end")
        self.entry_horario.insert(0, texto_formatado)

    def alternar_todas_checkboxes(self):
        cidades_data = ler_todas_cidades()
        if not cidades_data:
            return
            
        deve_marcar = self.btn_toggle_selecao.cget("text") == "Selecionar Todas"
        
        for item in cidades_data:
            nome_cidade = item["Cidade"]
            if nome_cidade in self.checkboxes:
                if deve_marcar:
                    self.checkboxes[nome_cidade].select()
                else:
                    self.checkboxes[nome_cidade].deselect()
                salvar_status_monitoramento(nome_cidade, deve_marcar)
                
        if deve_marcar:
            self.btn_toggle_selecao.configure(text="Limpar Seleção", fg_color="#212529")
        else:
            self.btn_toggle_selecao.configure(text="Selecionar Todas", fg_color="#5a6268")

    def configurar_aba_sobre(self):
        tab = self.tabview.tab("Sobre")
        
        frame_sobre = ctk.CTkFrame(tab, corner_radius=10)
        frame_sobre.pack(fill="both", expand=True, padx=20, pady=20)
        
        titulo_sobre = ctk.CTkLabel(frame_sobre, text="Sistema RPA - Monitoramento de Clima v1.3.0", font=("Arial", 16, "bold"), text_color="#1F6AA5")
        titulo_sobre.pack(pady=(20, 10))
        
        desc_projeto = (
            "Este projeto foi desenvolvido como um desafio de automação de processos (RPA) combinando "
            "coleta de dados via APIs públicas geográficas, persistência inteligente em planilhas Excel (mecanismo Upsert), "
            "e uma interface gráfica reativa de alta fidelidade com renderização de mapas dinâmicos."
        )
        lbl_desc = ctk.CTkLabel(frame_sobre, text=desc_projeto, font=("Arial", 12), wraplength=800, justify="center")
        lbl_desc.pack(pady=10, padx=20)
        
        lbl_tech_title = ctk.CTkLabel(frame_sobre, text="Stack Tecnológica Utilizada:", font=("Arial", 13, "bold"))
        lbl_tech_title.pack(pady=(15, 5))
        
        techs = (
            "• Python 3 — Linguagem base da aplicação\n"
            "• CustomTkinter — Interface gráfica moderna com suporte a temas nativos\n"
            "• TkinterMapView — Integração de mapas dinâmicos via OpenStreetMap\n"
            "• Open-Meteo API — Coleta de geolocalização e previsão de clima em tempo real\n"
            "• Pandas & Openpyxl — Gerenciamento e estruturação de dados em formato Excel (Lógica Upsert)\n"
            "• Threading Engine — Mecanismo interno de escuta de tempo real com precisão absoluta"
        )
        lbl_techs = ctk.CTkLabel(frame_sobre, text=techs, font=("Courier New", 12), justify="left")
        lbl_techs.pack(pady=5)
        
        lbl_creditos = ctk.CTkLabel(frame_sobre, text="Créditos de Engenharia & Design:", font=("Arial", 13, "bold"))
        lbl_creditos.pack(pady=(20, 5))
        
        nomes_creditos = "👨‍💻 Líder de Desenvolvimento: Gabriel Alonso\n🤖 Pair Programmer & Co-Autor: Gemini AI (Google)"
        lbl_nomes = ctk.CTkLabel(frame_sobre, text=nomes_creditos, font=("Arial", 12, "italic"), text_color="#A5A6A7")
        lbl_nomes.pack(pady=5)

    def atualizar_checkboxes_cidades(self):
        for widget in self.frame_lista_cidades.winfo_children():
            widget.destroy()
            
        cidades_data = ler_todas_cidades()
        self.checkboxes = {}
        all_checked = True if cidades_data else False
        
        for item in cidades_data:
            nome_cidade = item["Cidade"]
            monitorar_status = item.get("Monitorar", "Não") == "Sim"
            
            cb = ctk.CTkCheckBox(
                self.frame_lista_cidades, 
                text=nome_cidade,
                command=lambda n=nome_cidade: self.ao_mudar_checkbox(n)
            )
            if monitorar_status:
                cb.select()
            else:
                all_checked = False
                
            cb.pack(anchor="w", padx=15, pady=6)
            self.checkboxes[nome_cidade] = cb
            
        if all_checked:
            self.btn_toggle_selecao.configure(text="Limpar Seleção", fg_color="#212529")
        else:
            self.btn_toggle_selecao.configure(text="Selecionar Todas", fg_color="#5a6268")

    def ao_mudar_checkbox(self, nome_cidade):
        is_checked = self.checkboxes[nome_cidade].get() == 1
        salvar_status_monitoramento(nome_cidade, is_checked)
        
        cidades_data = ler_todas_cidades()
        all_checked = all(item.get("Monitorar", "Não") == "Sim" for item in cidades_data)
        if all_checked:
            self.btn_toggle_selecao.configure(text="Limpar Seleção", fg_color="#212529")
        else:
            self.btn_toggle_selecao.configure(text="Selecionar Todas", fg_color="#5a6268")

    def acao_busca_manual(self):
        cidade = self.entry_cidade.get().strip()
        if not cidade:
            self.lbl_status_manual.configure(text="Por favor, digite uma cidade.", text_color="red")
            return
            
        self.lbl_status_manual.configure(text="Buscando dados...", text_color="white")
        
        def thread_target():
            sucesso, msg, lat, lon, temp, wind = buscar_dados_clima(cidade)
            if sucesso:
                texto_status = f"Cidade: {msg}\nTemp: {temp}°C\nVento: {wind} km/h\nLat: {lat}\nLon: {lon}"
                self.after(0, lambda: self.lbl_status_manual.configure(text=texto_status, text_color="green"))
                self.after(0, lambda: self.atualizar_posicao_mapa(lat, lon, msg, temp))
                self.after(0, self.carregar_tabela_dados)
                self.after(0, self.atualizar_checkboxes_cidades)
            else:
                self.after(0, lambda: self.lbl_status_manual.configure(text=msg, text_color="red"))
                
        threading.Thread(target=thread_target, daemon=True).start()

    def acao_atualizar_todas_manual(self):
        self.btn_atualizar_tudo.configure(state="disabled", text="Atualizando lista...")
        
        def thread_target():
            df_historico = ler_historico()
            if not df_historico.empty:
                for lista_cidades in df_historico["Cidade"].unique():
                    if lista_cidades:
                        buscar_dados_clima(str(lista_cidades))
            
            self.after(0, self.carregar_tabela_dados)
            self.after(0, lambda: self.btn_atualizar_tudo.configure(state="normal", text="Atualizar Monitoradas Agora"))
            
        threading.Thread(target=thread_target, daemon=True).start()

    def acao_remover_cidade(self):
        cidade_para_remover = self.entry_remover.get().strip()
        if not cidade_para_remover:
            return
            
        if remover_cidade_banco(cidade_para_remover):
            self.entry_remover.delete(0, "end")
            self.carregar_tabela_dados()
            self.atualizar_checkboxes_cidades()

    def abrir_excel_local(self):
        if os.path.exists(DB_FILE):
            os.startfile(DB_FILE)

    def atualizar_posicao_mapa(self, lat, lon, nome, temp):
        self.mapa.delete_all_marker()
        self.mapa.set_position(lat, lon)
        self.mapa.set_zoom(10)
        self.mapa.set_marker(lat, lon, text=f"{nome} ({temp}°C)")

    def carregar_tabela_dados(self):
        df = ler_historico()
        if df.empty:
            texto_formatado = "Nenhum dado cadastrado ainda."
        else:
            colunas = f"{'Cidade':<20} | {'Lat':<8} | {'Lon':<8} | {'Temp (°C)':<10} | {'Vento (km/h)':<13} | {'Última Atualização'}\n"
            linhas = "-" * 98 + "\n"
            for _, row in df.iterrows():
                linhas += f"{str(row['Cidade']):<20} | {str(row['Latitude']):<8} | {str(row['Longitude']):<8} | {str(row['Temperatura (°C)']):<10} | {str(row['Velocidade do Vento (km/h)']):<13} | {str(row['Última Atualização'])}\n"
            texto_formatado = colunas + linhas
            
        self.txt_dados.configure(state="normal")
        self.txt_dados.delete("1.0", "end")
        self.txt_dados.insert("1.0", texto_formatado)
        self.txt_dados.configure(state="disabled")

    def configurar_agenda(self):
        horario = self.entry_horario.get().strip()
        try:
            time.strptime(horario, "%H:%M")
        except ValueError:
            self.lbl_status_agenda.configure(text="Formato inválido. Use HH:MM", text_color="red")
            return
            
        self.horario_agendado = horario
        self.ja_executou_no_minuto = False  
        
        self.lbl_status_agenda.configure(
            text=f"Agendado com sucesso para as {horario}!\nO robô irá disparar automaticamente.", 
            text_color="green"
        )

    def ejecutar_automacao_background(self):
        cidades_data = ler_todas_cidades()
        for item in cidades_data:
            if item.get("Monitorar", "Não") == "Sim":
                buscar_dados_clima(item["Cidade"])
        
        self.after(0, self.carregar_tabela_dados)
        
        horario = self.entry_horario.get().strip()
        self.after(0, lambda: self.lbl_status_agenda.configure(
            text=f"Agendado diariamente às {horario}.\n(Último disparo automático feito!)", 
            text_color="green"
        ))

    def iniciar_loop_agendamento(self):
        def loop():
            while True:
                agora_dt = datetime.datetime.now()
                tempo_atual_segundos = agora_dt.strftime("%H:%M:%S")
                tempo_atual_minuto = agora_dt.strftime("%H:%M")
                
                self.after(0, lambda: self.title(f"Dashboard RPA - Monitoramento Geográfico [Mecanismo Ativo: {tempo_atual_segundos}]"))
                
                if self.horario_agendado and tempo_atual_minuto == self.horario_agendado:
                    if not self.ja_executou_no_minuto:
                        self.ja_executou_no_minuto = True  
                        self.after(0, lambda: self.lbl_status_agenda.configure(text="Executando automação diária...", text_color="cyan"))
                        self.ejecutar_automacao_background()
                else:
                    if self.ja_executou_no_minuto:
                        self.ja_executou_no_minuto = False
                        
                time.sleep(1)
                
        threading.Thread(target=loop, daemon=True).start()

if __name__ == "__main__":
    app = AppClimaRPA()
    app.mainloop()