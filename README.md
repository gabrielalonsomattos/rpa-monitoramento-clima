# Sistema RPA - Monitoramento de Clima

Desafio de automação e interface gráfica desenvolvido em Python. O sistema realiza consultas encadeadas de geolocalização e previsão do tempo via API, tratando os dados em uma planilha Excel com lógica de Upsert.

## 🛠️ Tecnologias Utilizadas
* Python 3
* CustomTkinter (Interface Gráfica)
* Pandas e Openpyxl (Manipulação de Excel)
* Requests (Consumo de APIs)
* Schedule e Threading (Automação em segundo plano)

## 🚀 Como Executar o Projeto
1. Instale as dependências:
   ```bash
   pip install requests pandas openpyxl customtkinter schedule