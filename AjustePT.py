import pandas as pd
import pyperclip
from openpyxl import Workbook
from selenium import webdriver
from selenium.common.exceptions import (NoSuchElementException, TimeoutException,
                                        WebDriverException)
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.remote.webelement import WebElement
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from webdriver_manager.chrome import ChromeDriverManager
from typing import List, Dict, Any, Optional


class AutomacaoParcerias:
    """
    Automatiza o processo de verificação de status de instrumentos de parceria
    em um sistema web.

    Esta classe conecta-se a uma instância do Google Chrome, lê dados de uma
    planilha Excel, navega em um sistema web para consultar cada instrumento
    e extrai informações sobre o status de ajustes, salvando os resultados
    em um novo arquivo Excel.
    """

    # --- Constantes de Configuração ---
    ARQUIVO_ENTRADA_PATH = r'C:/Users/diego.brito/Downloads/robov1/CONTROLE DE PARCERIAS CGAP.xlsx'
    ARQUIVO_SAIDA_PATH = r'C:/Users/diego.brito/Downloads/Resultados_Processados.xlsx'
    NOME_PLANILHA_ENTRADA = 'PARCERIAS CGAP'
    DEBUG_PORT = 9222
    TIMEOUT_ESPERA = 10

    # --- Seletores XPath ---
    XPATHS = {
        'MENU_PRINCIPAL': '//*[@id="menuPrincipal"]/div[1]/div[4]',
        'MENU_CONVENIOS': '//*[@id="contentMenu"]/div[1]/ul/li[5]/a',
        'CAMPO_NUMERO_CONVENIO': '//*[@id="consultarNumeroConvenio"]',
        'BOTAO_SUBMIT': '//*[@id="form_submit"]',
        'LINK_INSTRUMENTO_ID': '//*[@id="instrumentoId"]/a',
        'ABA_AJUSTES': '//*[@id="div_-173460853"]/span/span',
        'SUBMENU_AJUSTES': '//*[@id="menu_link_-173460853_-1293190284"]/div/span/span',
        'SITUACAO_EM_ANALISE': '//*[@id="row"]//td[contains(text(),"Em Análise")]',
        'LINK_DETALHE_AJUSTE': '//*[@id="tbodyrow"]/tr[5]/td[4]/nobr/a',
        'DATA_SOLICITACAO': '//*[@id="tr-editarDataSolicitacao"]/td[2]',
        'LOGO_HOME': '//*[@id="logo"]/a/span'
    }

    def __init__(self):
        self.navegador = self._conectar_navegador_existente()

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.fechar()

    def _conectar_navegador_existente(self) -> Optional[webdriver.Chrome]:
        """
        Conecta-se a uma sessão do Chrome já em execução na porta de depuração.

        Returns:
            Uma instância do WebDriver do Chrome se a conexão for bem-sucedida,
            caso contrário, None.
        """
        try:
            print(f"Tentando conectar ao navegador na porta {self.DEBUG_PORT}...")
            opcoes_navegador = webdriver.ChromeOptions()
            opcoes_navegador.debugger_address = f"localhost:{self.DEBUG_PORT}"

            driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=opcoes_navegador)
            print("Conexão com o navegador existente estabelecida com sucesso.")
            return driver
        except WebDriverException as e:
            print(f"Erro ao conectar ao navegador: {e}")
            print("Verifique se o Chrome foi iniciado com a depuração remota ativada:")
            print(r'chrome.exe --remote-debugging-port=9222 --user-data-dir="C:\ChromeDebug"')
            return None

    def _clicar_elemento(self, xpath: str) -> None:
        """
        Aguarda um elemento se tornar clicável e o clica.

        Args:
            xpath: O seletor XPath do elemento.
        """
        try:
            elemento = WebDriverWait(self.navegador, self.TIMEOUT_ESPERA).until(
                EC.element_to_be_clickable((By.XPATH, xpath))
            )
            elemento.click()
            # print(f"Elemento clicado com sucesso: {xpath}")
        except (TimeoutException, NoSuchElementException) as e:
            print(f"Erro ao clicar no elemento {xpath}: {e}")
            raise

    def _clicar_e_colar(self, xpath: str) -> None:
        """
        Clica em um campo de input e cola o texto da área de transferência.

        Args:
            xpath: O seletor XPath do campo.
        """
        try:
            elemento = WebDriverWait(self.navegador, self.TIMEOUT_ESPERA).until(
                EC.element_to_be_clickable((By.XPATH, xpath))
            )
            elemento.click()
            elemento.send_keys(Keys.CONTROL, 'v')
            # print(f"Texto colado no campo: {xpath}")
        except (TimeoutException, NoSuchElementException) as e:
            print(f"Erro ao colar texto no elemento {xpath}: {e}")
            raise

    def _carregar_dados_excel(self) -> Optional[pd.DataFrame]:
        """
        Carrega os dados da planilha de entrada.

        Returns:
            Um DataFrame do Pandas com os dados, ou None em caso de erro.
        """
        try:
            print(f"Carregando dados de: {self.ARQUIVO_ENTRADA_PATH}")
            df = pd.read_excel(
                self.ARQUIVO_ENTRADA_PATH,
                sheet_name=self.NOME_PLANILHA_ENTRADA,
                engine='openpyxl'
            )

            print("Colunas disponíveis no arquivo:", df.columns.tolist())

            if "Instrumento nº" not in df.columns:
                print("Erro: A coluna 'Instrumento nº' não foi encontrada.")
                return None

            # Garante que a coluna do instrumento seja tratada como texto
            df["Instrumento nº"] = df["Instrumento nº"].astype(str).str.replace(r'\.0$', '', regex=True)
            return df
        except FileNotFoundError:
            print(f"Erro: Arquivo não encontrado em {self.ARQUIVO_ENTRADA_PATH}")
            return None
        except Exception as e:
            print(f"Erro inesperado ao carregar o arquivo Excel: {e}")
            return None

    def _salvar_resultados_excel(self, dados: List[Dict[str, Any]]) -> None:
        """
        Salva os dados processados em um novo arquivo Excel.

        Args:
            dados: Uma lista de dicionários contendo os resultados.
        """
        if not dados:
            print("Nenhum dado para salvar.")
            return

        try:
            df_resultado = pd.DataFrame(dados)
            df_resultado.to_excel(self.ARQUIVO_SAIDA_PATH, index=False, engine='openpyxl')
            print(f"Resultados salvos com sucesso em: {self.ARQUIVO_SAIDA_PATH}")
        except Exception as e:
            print(f"Erro ao salvar o arquivo Excel de saída: {e}")

    def _abrir_pagina_consulta(self) -> None:
        """Navega até a página de consulta de convênios."""
        self._clicar_elemento(self.XPATHS['MENU_PRINCIPAL'])
        self._clicar_elemento(self.XPATHS['MENU_CONVENIOS'])

    def _verificar_situacao_ajuste(self) -> tuple[str, str]:
        """
        Verifica a situação do ajuste e extrai a data de solicitação se aplicável.

        Returns:
            Uma tupla contendo a situação e a data da solicitação.
        """
        try:
            elemento_situacao = WebDriverWait(self.navegador, 5).until(
                EC.presence_of_element_located((By.XPATH, self.XPATHS['SITUACAO_EM_ANALISE']))
            )
            situacao = elemento_situacao.text

            # Procede para extrair a data
            self._clicar_elemento(self.XPATHS['LINK_DETALHE_AJUSTE'])
            data_solicitacao = self.navegador.find_element(
                By.XPATH, self.XPATHS['DATA_SOLICITACAO']
            ).text

            return situacao, data_solicitacao
        except TimeoutException:
            # Se não encontrar o elemento "Em Análise", assume que não há ajuste pendente.
            return "Sem ajuste pendente", ""

    def _processar_linha(self, linha: pd.Series) -> Dict[str, Any]:
        """
        Executa o fluxo de automação para uma única linha de dados.

        Args:
            linha: Uma Series do Pandas representando uma linha da planilha.

        Returns:
            Um dicionário com os dados extraídos.
        """
        instrumento_numero = linha["Instrumento nº"]
        print(f"\nProcessando Instrumento: {instrumento_numero}...")
        pyperclip.copy(instrumento_numero)

        try:
            # Fluxo de navegação e extração
            self._abrir_pagina_consulta()
            self._clicar_e_colar(self.XPATHS['CAMPO_NUMERO_CONVENIO'])
            self._clicar_elemento(self.XPATHS['BOTAO_SUBMIT'])
            self._clicar_elemento(self.XPATHS['LINK_INSTRUMENTO_ID'])
            self._clicar_elemento(self.XPATHS['ABA_AJUSTES'])
            self._clicar_elemento(self.XPATHS['SUBMENU_AJUSTES'])

            situacao, data_solicitacao = self._verificar_situacao_ajuste()
            print(f"Instrumento {instrumento_numero}: Situação encontrada -> {situacao}")

            # Retorna para a página inicial para o próximo ciclo
            self._clicar_elemento(self.XPATHS['LOGO_HOME'])

            return {
                "Instrumento nº": instrumento_numero,
                "Técnico": linha["Técnico"],
                "e-mail do Técnico": linha["e-mail do Técnico"],
                "AjustesPT": situacao,
                "Data da Solicitação": data_solicitacao
            }
        except Exception as e:
            print(f"Erro inesperado ao processar o instrumento {instrumento_numero}: {e}")
            # Garante o retorno à página inicial para não quebrar o loop
            try:
                self._clicar_elemento(self.XPATHS['LOGO_HOME'])
            except Exception as nav_err:
                print(f"Não foi possível retornar à página inicial: {nav_err}")
            return {
                "Instrumento nº": instrumento_numero,
                "Técnico": linha["Técnico"],
                "e-mail do Técnico": linha["e-mail do Técnico"],
                "AjustesPT": "Erro no processamento",
                "Data da Solicitação": ""
            }

    def executar(self) -> None:
        """
        Orquestra todo o processo de automação.
        """
        print("Iniciando processo de automação de parcerias...")
        if not self.navegador:
            print("Automação não pode continuar sem uma conexão com o navegador. Encerrando.")
            return

        dataframe = self._carregar_dados_excel()
        if dataframe is None:
            print("Falha ao carregar dados. Encerrando processo.")
            return

        colunas_necessarias = ["Instrumento nº", "Técnico", "e-mail do Técnico"]
        if not all(coluna in dataframe.columns for coluna in colunas_necessarias):
            print(f"Erro: Colunas necessárias {colunas_necessarias} não encontradas no arquivo.")
            return

        resultados = []
        total_linhas = len(dataframe)
        for i, (_, linha) in enumerate(dataframe.iterrows()):
            print(f"--- Processando linha {i + 1} de {total_linhas} ---")
            resultado_linha = self._processar_linha(linha)
            if resultado_linha:
                resultados.append(resultado_linha)

        self._salvar_resultados_excel(resultados)
        print("\nProcesso de automação concluído.")

    def fechar(self) -> None:
        """
        Fecha a conexão com o navegador, se estiver ativa.
        """
        if self.navegador:
            try:
                self.navegador.quit()
                print("Conexão com o navegador encerrada.")
            except Exception as e:
                print(f"Erro ao fechar o navegador: {e}")


def main():
    """
    Função principal para executar a automação.
    """
    try:
        with AutomacaoParcerias() as robo:
            robo.executar()
    except Exception as e:
        print(f"Ocorreu um erro fatal durante a execução: {e}")


if __name__ == "__main__":
    main()