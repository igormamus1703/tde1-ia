import speech_recognition as sr
import openpyxl
import webbrowser
import os
from urllib.parse import quote
from langchain_community.llms import Ollama
from langchain.prompts import ChatPromptTemplate
from langchain_core.output_parsers import StrOutputParser
from langchain_ollama import OllamaLLM as Ollama

NOME_ARQUIVO_PLANILHA = "lista_de_compras.xlsx"

MODELO_OLLAMA = "gemma:2b"

def inicializar_planilha():
    if not os.path.exists(NOME_ARQUIVO_PLANILHA):
        print(f"Criando a planilha '{NOME_ARQUIVO_PLANILHA}'...")
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "Lista de Compras"
        sheet["A1"] = "Produtos"
        workbook.save(NOME_ARQUIVO_PLANILHA)

def adicionar_item(item):
    print(f"Adicionando item: '{item}'...")
    workbook = openpyxl.load_workbook(NOME_ARQUIVO_PLANILHA)
    sheet = workbook.active
    sheet.append([item])
    workbook.save(NOME_ARQUIVO_PLANILHA)
    print(f"'{item}' foi adicionado à sua lista.")

def remover_item(item_para_remover):
    print(f"Tentando remover: '{item_para_remover}'...")
    workbook = openpyxl.load_workbook(NOME_ARQUIVO_PLANILHA)
    sheet = workbook.active
    item_encontrado = False
    # Itera de baixo para cima para evitar problemas ao deletar linhas
    for row_index in range(sheet.max_row, 1, -1):
        cell_value = sheet.cell(row=row_index, column=1).value
        if cell_value and cell_value.strip().lower() == item_para_remover.strip().lower():
            sheet.delete_rows(row_index)
            item_encontrado = True
            break
    
    if item_encontrado:
        print(f"'{item_para_remover}' foi removido da sua lista.")
    else:
        print(f"Não encontrei '{item_para_remover}' na sua lista.")
        
    workbook.save(NOME_ARQUIVO_PLANILHA)

def obter_lista():
    workbook = openpyxl.load_workbook(NOME_ARQUIVO_PLANILHA)
    sheet = workbook.active
    # Pula a primeira linha (cabeçalho)
    items = [cell.value for cell in sheet["A"][1:] if cell.value]
    return items

def enviar_lista_pelo_whatsapp():
    items = obter_lista()
    if not items:
        print("Sua lista de compras está vazia. Não há nada para enviar.")
        return

    print("Preparando sua lista para enviar pelo WhatsApp...")
    # Formata a lista com um item por linha
    string_lista = "\n".join(f"- {item}" for item in items)
    mensagem = f"Olá! Esta é a minha lista de compras:\n\n{string_lista}"
    
    # Codifica a mensagem para ser usada em uma URL e abre no navegador
    url_whatsapp = f"https://wa.me/?text={quote(mensagem)}"
    webbrowser.open(url_whatsapp)
    print("Abri uma aba no seu navegador para você enviar a mensagem.")

def processar_comando_com_llm(comando_usuario):
    print("Processando comando com o modelo de linguagem...")
    llm = Ollama(model=MODELO_OLLAMA)
    
    # Template do prompt para instruir o LLM
    template_prompt = """
    Sua única tarefa é extrair uma AÇÃO e um ITEM de um comando.
    Responda APENAS no formato "ACAO: [acao], ITEM: [item]", sem saudações, explicações ou qualquer outro texto.
    As ações válidas são: 'adicionar', 'remover', 'listar', 'enviar', 'sair'.
    Se a ação não precisar de um item, use 'None'.

    Exemplos de resposta:
    - Comando: "incluir maçãs" -> ACAO: adicionar, ITEM: maçãs
    - Comando: "tira o arroz da lista" -> ACAO: remover, ITEM: arroz
    - Comando: "me mostra a lista" -> ACAO: listar, ITEM: None
    - Comando: "desligar" -> ACAO: sair, ITEM: None

    Analise o comando abaixo e forneça a resposta estritamente no formato especificado.
    Comando: "{comando}" -> """
    
    prompt = ChatPromptTemplate.from_template(template_prompt)
    chain = prompt | llm | StrOutputParser()
    
    resposta_llm = chain.invoke({"comando": comando_usuario})
    print(f"Resposta bruta do LLM: '{resposta_llm}'")
    
    # Analisa a resposta do LLM para extrair ACAO e ITEM
    try:
        resposta_lower = resposta_llm.lower() # Converte para minúsculas

        # Encontra a posição de 'acao:' e 'item:'
        inicio_acao = resposta_lower.find("acao:") + len("acao:")
        inicio_item = resposta_lower.find("item:")
        
        # Extrai a ação
        acao = resposta_lower[inicio_acao:inicio_item].replace(",", "").strip()
        
        # Extrai o item
        item = resposta_lower[inicio_item + len("item:"):].strip()
        
        # Limpeza final
        if not acao: # Se a ação estiver vazia, houve um erro de parsing
            raise ValueError("Ação não encontrada na resposta do LLM")
        if item == 'none' or not item:
            item = 'None' # Padroniza para a string 'None'

        print(f"Ação interpretada: '{acao}', Item: '{item}'")
        return acao, item
        
    except Exception as e:
        print(f"Erro ao analisar a resposta do LLM de forma robusta: {e}")
        # Tenta uma última vez com um método simples para comandos como "sair"
        if "sair" in resposta_lower or "encerrar" in resposta_lower:
             return "sair", "None"
        return None, None
    
def ouvir_comando():
    r = sr.Recognizer()
    with sr.Microphone() as source:
        print("\nOuvindo...")
        r.pause_threshold = 1
        r.adjust_for_ambient_noise(source)
        try:
            audio = r.listen(source, timeout=5, phrase_time_limit=10)
            print("Reconhecendo...")
            comando = r.recognize_google(audio, language='pt-BR')
            print(f"Você disse: {comando}")
            return comando.lower()
        except sr.UnknownValueError:
            print("Desculpe, não consegui entender o áudio.")
            return None
        except sr.RequestError:
            print("Desculpe, estou com problemas para acessar o serviço de reconhecimento de voz.")
            return None
        except sr.WaitTimeoutError:
            print("Nenhum comando detectado. Tente novamente.")
            return None

if __name__ == "__main__":
    inicializar_planilha()
    print("="*50)
    print("Agente de Lista de Compras Iniciado!")
    print("Diga 'sair' ou 'desligar' para encerrar.")
    print("="*50)

    while True:
        comando_voz = ouvir_comando()

        if comando_voz:
            acao, item = processar_comando_com_llm(comando_voz)

            if acao == 'adicionar':
                if item and item != 'None':
                    adicionar_item(item)
                else:
                    print("Por favor, diga o que você quer adicionar.")
            
            elif acao == 'remover':
                if item and item != 'None':
                    remover_item(item)
                else:
                    print("Por favor, diga o que você quer remover.")

            elif acao == 'listar':
                lista_atual = obter_lista()
                if lista_atual:
                    print("\n--- Sua Lista de Compras ---")
                    for produto in lista_atual:
                        print(f"- {produto}")
                    print("--------------------------")
                else:
                    print("Sua lista de compras está vazia.")

            elif acao == 'enviar':
                enviar_lista_pelo_whatsapp()

            elif acao == 'sair':
                print("Encerrando o agente. Até mais!")
                break
            
            else:
                print("Não entendi a ação. Por favor, tente novamente.")