import os
import subprocess
import webbrowser
from botcity.core import DesktopBot
import pyperclip
import re
import pyautogui
import pandas as pd  # Biblioteca para criar o Excel
import json

# --- CONFIGURAÇÕES GLOBAIS ---
URL = "https://www.dell.com/support/home/pt-br"
CHROME_PATH = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
CONFIDENCE = 0.9

# Carrega JSON de entrada
with open("tags.json", "r", encoding="utf-8") as f:
    dados_json = json.load(f)

LISTA_DE_TAGS = dados_json.get("tags", [])


def open_browser(url: str):
    """
    Abre o navegador Chrome em uma nova janela.
    """
    if os.path.exists(CHROME_PATH):
        try:
            subprocess.Popen([CHROME_PATH, "--new-window", url])
        except Exception as e:
            print(f"Erro ao abrir Chrome direto: {e}")
            webbrowser.open(url, new=1)
    else:
        print("Chrome não encontrado, usando navegador padrão.")
        webbrowser.open(url, new=1)


class DellBot(DesktopBot):
    def action(self, execution=None):

        # Lista para acumular os dados que irão para o Excel
        dados_para_excel = []

        # --- INÍCIO DO LAÇO DE REPETIÇÃO (FOR) ---
        for index, tag_atual in enumerate(LISTA_DE_TAGS):

            print(f"\n>>> INICIANDO PROCESSAMENTO DA TAG {index + 1}/{len(LISTA_DE_TAGS)}: {tag_atual}")

            # 1. NAVEGAÇÃO
            if index == 0:
                print("Abrindo navegador pela primeira vez...")
                open_browser(URL)
            else:
                print("Voltando para a Home (Ctrl + L)...")
                self.click_at(x=900, y=500)
                self.wait(200)
                pyautogui.hotkey('ctrl', 'l')
                self.wait(600)
                self.paste(URL)
                self.enter()

            self.wait(5000)

            # 2. PREPARAÇÃO E SCROLL
            self.click_at(x=900, y=500)
            self.wait(500)

            print("Procurando campo de input...")
            achou_input = False
            tentativas = 0
            max_tentativas = 10

            while not achou_input and tentativas < max_tentativas:
                if self.find("dell_input", matching=CONFIDENCE, waiting_time=1000):
                    achou_input = True
                    break
                print(f"Scroll {tentativas + 1}...")
                self.page_down()
                self.wait(800)
                tentativas += 1

            if not achou_input:
                print(f"ERRO: Não encontrei campo para {tag_atual}. Salvando como erro.")
                dados_para_excel.append({
                    "Service Tag": tag_atual,
                    "Modelo": "ERRO - Input não achado",
                    "Garantia": "-"
                })
                continue

            # 3. DIGITAÇÃO
            self.click()
            self.wait(500)
            self.control_a()
            self.backspace()
            self.paste(tag_atual)
            self.wait(500)

            # 4. PESQUISAR (tratando "Pesquisar" e "Search")
            achou_btn = False

            # Tenta primeiro o botão em português
            if self.find("dell_pesquisar", matching=CONFIDENCE, waiting_time=4000):
                achou_btn = True
            else:
                print("Botão 'Pesquisar' não encontrado, tentando 'Search'...")
                # Tenta o botão em inglês
                if self.find("dell_search", matching=CONFIDENCE, waiting_time=4000):
                    achou_btn = True

            if not achou_btn:
                print("ERRO: Nenhum botão de pesquisa encontrado (Pesquisar/Search).")
                dados_para_excel.append({
                    "Service Tag": tag_atual,
                    "Modelo": "ERRO - Botão Pesquisar/Search sumiu",
                    "Garantia": "-"
                })
                continue

            # Se chegou aqui, algum dos dois foi encontrado e está selecionado
            self.click()
            print("Aguardando resultados...")
            self.wait(6000)

            # 5. EXTRAÇÃO
            pyperclip.copy("")
            self.click_at(x=400, y=400)
            self.wait(200)
            self.control_a()
            self.wait(500)
            self.control_c()
            self.wait(500)
            self.click_at(x=400, y=400)

            texto_completo = pyperclip.paste()

            if not texto_completo:
                print("ERRO: Cópia falhou.")
                dados_para_excel.append({
                    "Service Tag": tag_atual,
                    "Modelo": "ERRO - Falha no Ctrl+C",
                    "Garantia": "-"
                })
                continue

            # 6. PROCESSAMENTO DOS DADOS
            modelo = self.get_dell_model(texto_completo)

            if modelo == "Modelo não encontrado":
                print(f"[ALERTA] Tag inválida ou página de erro: {tag_atual}")
                dados_para_excel.append({
                    "Service Tag": tag_atual,
                    "Modelo": "TAG INVÁLIDA / NÃO ENCONTRADO",
                    "Garantia": "-"
                })
                print("Executando reset e próximo...")
                continue

            garantia = self.get_warranty_date(texto_completo)

            # 7. SALVANDO NA LISTA E IMPRIMINDO
            print("=" * 40)
            print(f"SUCESSO: {tag_atual}")
            print(f"Modelo:   {modelo}")
            print(f"Garantia: {garantia}")
            print("=" * 40)

            dados_para_excel.append({
                "Service Tag": tag_atual,
                "Modelo": modelo,
                "Garantia": garantia
            })

        # --- FIM DO LOOP ---

        # 8. GERAR O ARQUIVO EXCEL
        print("\nProcessamento finalizado. Gerando Excel...")

        if dados_para_excel:
            try:
                df = pd.DataFrame(dados_para_excel)
                nome_arquivo = "Relatorio_Dell.xlsx"
                df.to_excel(nome_arquivo, index=False)
                print(f"ARQUIVO SALVO COM SUCESSO: {os.path.abspath(nome_arquivo)}")
                os.startfile(nome_arquivo)
            except Exception as e:
                print(f"Erro ao salvar Excel (verifique se ele já não está aberto): {e}")
        else:
            print("Nenhum dado foi coletado.")

    # =========================
    #   FUNÇÕES DE APOIO
    # =========================
    def get_dell_model(self, full_text):
        lines = full_text.splitlines()
        clean_lines = [line.strip() for line in lines if line.strip() != ""]

        for index, line in enumerate(clean_lines):
            padrao_tag = ["service tag", "etiqueta de serviço", "etiqueta de servico"]
            linha_lower = line.lower()

            if any(p in linha_lower for p in padrao_tag):
                if index > 0:
                    return clean_lines[index - 1]

        return "Modelo não encontrado"

    def get_warranty_date(self, full_text):

        # REGEX inglês:
        padrao_en = r"Ending on\s+([A-Za-zç]+)\s+(\d+),\s+(\d{4})"

        # REGEX português:
        padrao_pt = r"Termina em\s+(\d+)\s+de\s+([A-Za-zç]+)\s+de\s+(\d{4})"

        meses = {
            'janeiro': '01', 'fevereiro': '02', 'março': '03', 'marco': '03', 'abril': '04',
            'maio': '05', 'junho': '06', 'julho': '07', 'agosto': '08', 'setembro': '09',
            'outubro': '10', 'novembro': '11', 'dezembro': '12',
            'january': '01', 'february': '02', 'march': '03', 'april': '04', 'may': '05',
            'june': '06', 'july': '07', 'august': '08', 'september': '09', 'october': '10',
            'november': '11', 'december': '12'
        }

        # Primeiro tenta inglês
        match = re.search(padrao_en, full_text, re.IGNORECASE)
        if match:
            mes = match.group(1).lower()
            dia = match.group(2)
            ano = match.group(3)
            return f"{dia}/{meses.get(mes, '00')}/{ano}"

        # Depois tenta português
        match = re.search(padrao_pt, full_text, re.IGNORECASE)
        if match:
            dia = match.group(1)
            mes = match.group(2).lower()
            ano = match.group(3)
            return f"{dia}/{meses.get(mes, '00')}/{ano}"

        return "Data não encontrada"


if __name__ == '__main__':
    Bot = DellBot()
    Bot.action()
