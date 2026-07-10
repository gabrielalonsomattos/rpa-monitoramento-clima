import os
import threading
import datetime
import time
import requests
import pandas as pd
import openpyxl
import customtkinter as ctk
import schedule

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
        ws_cid.append(["Cidade"])
        for cidade in ["Belo Horizonte", "São Paulo", "Rio de Janeiro"]:
            ws_cid.append([cidade])
        
        wb.save(DB_FILE)

def ler_historico():
    try:
        df = pd.read_excel(DB_FILE, sheet_name="Historico_Consultas")
        return df.fillna("")
    except Exception:
        return pd.DataFrame(columns=["Cidade", "Latitude", "Longitude", "Temperatura (°C)", "Velocidade do Vento (km/h)", "Última Atualização"])

def ler_cidades_monitoradas():
    try:
        df = pd.read_excel(DB_FILE, sheet_name="Cidades_Monitoradas")
        return df["Cidade"].dropna().tolist()
    except Exception:
        return []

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
            return False, f"Cidade '{nome_cidade}' não encontrada."
            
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
            return False, "Dados climáticos não disponíveis."
            
        temp = current.get("temperature")
        wind = current.get("windspeed")
        
        upsert_clima(nome_oficial, lat, lon, temp, wind)
        return True, nome_oficial
        
    except requests.exceptions.RequestException as e:
        return False, f"Erro de conexão: {str(e)}"
    except Exception as e:
        return False, f"Erro inesperado: {str(e)}"

# ==========================================
# 3. INTERFACE GRÁFICA (CUSTOMTKINTER)
# ==========================================

class AppClimaRPA(ctk.CTk):
    def __init__(self):
        super().__init__()
        
        inicializar_banco()
        
        self.title("Sistema RPA - Monitoramento de Clima")
        self.geometry("750x550")
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")
        
        self.tabview = ctk.CTkTabview(self, width=720, height=520)
        self.tabview.pack(padx=15, pady=15, fill="both", expand=True)
        
        self.tabview.add("Consulta Manual")
        self.tabview.add("Visualizar Dados")
        self.tabview.add("Automação Diária")
        
        self.configurar_aba_manual()
        self.configurar_aba_dados()
        self.configurar_aba_automacao()
        
        self.carregar_tabela_dados()
        self.iniciar_loop_agendamento()

    def configurar_aba_manual(self):
        tab = self.tabview.tab("Consulta Manual")
        
        lbl = ctk.CTkLabel(tab, text="Insira o nome da cidade para consulta:", font=("Arial", 14, "bold"))
        lbl.pack(pady=(30, 10))
        
        self.entry_cidade = ctk.CTkEntry(tab, placeholder_text="Ex: Belo Horizonte", width=350)
        self.entry_cidade.pack(pady=10)
        
        self.btn_buscar = ctk.CTkButton(tab, text="Buscar e Atualizar", command=self.acao_busca_manual)
        self.btn_buscar.pack(pady=15)
        
        self.lbl_status_manual = ctk.CTkLabel(tab, text="", font=("Arial", 12))
        self.lbl_status_manual.pack(pady=20)

    def configurar_aba_dados(self):
        tab = self.tabview.tab("Visualizar Dados")
        
        btn_recarregar = ctk.CTkButton(tab, text="Recarregar Tabela", command=self.carregar_tabela_dados)
        btn_recarregar.pack(pady=10)
        
        self.txt_dados = ctk.CTkTextbox(tab, width=680, height=380, font=("Courier New", 12))
        self.txt_dados.pack(pady=10, fill="both", expand=True)

    def configurar_aba_automacao(self):
        tab = self.tabview.tab("Automação Diária")
        
        lbl_cid = ctk.CTkLabel(tab, text="Cidades Configuradas para Monitoramento:", font=("Arial", 14, "bold"))
        lbl_cid.pack(pady=(20, 5))
        
        cidades = ler_cidades_monitoradas()
        texto_cidades = ", ".join(cidades) if cidades else "Nenhuma cidade configurada."
        
        self.lbl_lista_cidades = ctk.CTkLabel(tab, text=texto_cidades, wraplength=600, font=("Arial", 12, "italic"))
        self.lbl_lista_cidades.pack(pady=5)
        
        lbl_hora = ctk.CTkLabel(tab, text="Definir Horário de Disparo (HH:MM):", font=("Arial", 12))
        lbl_hora.pack(pady=(20, 5))
        
        self.entry_horario = ctk.CTkEntry(tab, placeholder_text="09:00", width=120)
        self.entry_horario.insert(0, "09:00")
        self.entry_horario.pack(pady=5)
        
        btn_salvar_agenda = ctk.CTkButton(tab, text="Salvar/Atualizar Agendamento", command=self.configurar_agenda)
        btn_salvar_agenda.pack(pady=15)
        
        self.lbl_status_agenda = ctk.CTkLabel(tab, text="Nenhum agendamento ativo.", font=("Arial", 11, "bold"), text_color="yellow")
        self.lbl_status_agenda.pack(pady=10)

    def acao_busca_manual(self):
        cidade = self.entry_cidade.get().strip()
        if not cidade:
            self.lbl_status_manual.configure(text="Por favor, digite uma cidade.", text_color="red")
            return
            
        self.lbl_status_manual.configure(text="Buscando...", text_color="white")
        
        def thread_target():
            sucesso, msg = buscar_dados_clima(cidade)
            if sucesso:
                self.after(0, lambda: self.lbl_status_manual.configure(text=f"Sucesso! Dados de '{msg}' atualizados.", text_color="green"))
                self.after(0, self.carregar_tabela_dados)
            else:
                self.after(0, lambda: self.lbl_status_manual.configure(text=msg, text_color="red"))
                
        threading.Thread(target=thread_target, daemon=True).start()

    def carregar_tabela_dados(self):
        df = ler_historico()
        if df.empty:
            texto_formatado = "Nenhum dado cadastrado ainda."
        else:
            colunas = f"{'Cidade':<20} | {'Lat':<8} | {'Lon':<8} | {'Temp (°C)':<10} | {'Vento (km/h)':<13} | {'Última Atualização'}\n"
            linhas = "-" * 85 + "\n"
            for _, row in df.iterrows():
                linhas += f"{str(row['Cidade']):<20} | {str(row['Latitude']):<8} | {str(row['Longitude']):<8} | {str(row['Temperatura (°C)']):<10} | {str(row['Velocidade do Vento (km/h)']):<13} | {str(row['Última Atualização'])}\n"
            texto_formatado = colunas + linhas  # Corrigido aqui (de lines para linhas)
            
        self.txt_dados.configure(state="normal")
        self.txt_dados.delete("1.0", "end")
        self.txt_dados.insert("1.0", texto_formatado)
        self.txt_dados.configure(state="disabled")

    def configurar_agenda(self):
        horario = self.entry_horario.get().strip()
        try:
            time.strptime(horario, "%H:%M")
        except ValueError:
            self.lbl_status_agenda.configure(text="Formato de horário inválido. Use HH:MM", text_color="red")
            return
            
        schedule.clear()
        schedule.every().day.at(horario).do(self.executar_automacao_background)
        self.lbl_status_agenda.configure(text=f"Agendado diariamente às {horario}", text_color="green")

    def executar_automacao_background(self):
        cidades = ler_cidades_monitoradas()
        for cidade in cidades:
            buscar_dados_clima(cidade)
        self.after(0, self.carregar_tabela_dados)

    def iniciar_loop_agendamento(self):
        def loop():
            while True:
                schedule.run_pending()
                time.sleep(1)
        threading.Thread(target=loop, daemon=True).start()

if __name__ == "__main__":
    app = AppClimaRPA()
    app.mainloop()