import pyautogui # Importando a biblioteca de automação
import pandas as pd # Importando a biblioteca para processamento de dados.
import time # Importando a biblioteca para trabalhar com tempo em segundos.
import keyboard # Importando a biblioteca para simular digitação

pyautogui.PAUSE = 0.7 # Tempo padrão entre as digitações

# Criando uma variável que armazenará a chamada de leitura da planilha.
df = pd.read_excel('apac-oci3-santos.xlsx', dtype={'TIPO DE APAC': str, 'CÓDIGO DO PROCEDIMENTO': str, 'CPF': str})

# O algoritmo abaixo realiza o procedimento com os dados da cidade de Santos no caso de uma APAC GERAL.
for index, row in df.iterrows():
    keyboard.write(str(row['NÚMERO DA APAC'])) # Digita o campo NÚMERO DA APAC
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.

    keyboard.press('enter') # Pular o campo NÚMERO DA APAC ANTERIOR.
    keyboard.write('9567674') # Digitar o CÓDIGO CNES SOLICITANTE (de Santos).
    keyboard.write('9567674') # Digitar o CÓDIGO CNES SOLICITANTE (de Santos).

    data_iv_original = row['INÍCIO DA VALIDADE'] # Armazena a célula de data de início de validade em uma varíavel
    data_iv_formatada = pd.to_datetime(data_iv_original, dayfirst=True).strftime("%d%m%Y") # Armazena o valor da varíavel de data de início formatada para o padrão de data que a APAC aceita na digitação.
    keyboard.write(data_iv_formatada) # Digita o campo INÍCIO DA VALIDADE

    data_fv_original = row['FIM DA VALIDADE'] # Armazena a célula de data de fim de validade em uma varíavel
    data_fv_formatada = pd.to_datetime(data_fv_original, dayfirst=True).strftime("%d%m%Y") # Armazena o valor da varíavel de data de início formatada para o padrão de data que a APAC aceita na digitação.
    keyboard.write(data_fv_formatada) # Digita o campo FIM DA VALIDADE

    keyboard.write('3') # Digita o campo TIPO DA APAC - Tipo 1 para geral / tipo 3 para Tratamento Medicamentoso e OCI III

    keyboard.write('010') # Digita o campo NACIONALIDADE
    keyboard.press('enter') # Pula o campo NÚMERO DO PRONTUÁRIO

    cpf = row['CPF'] # Armazena a célula de CPF em uma varíavel

    # Define uma função de substituição dos caracteres do CPF para formatação para inserção nos campos do sistema.
    def formatar_cpf(cpf):
        cpf_str = str(cpf)
        cpf_str = cpf_str.replace(".", "").replace("-", "").strip()
        keyboard.write(cpf_str)

    keyboard.write(str(row['CPF'])) # Digita o campo CPF
    time.sleep(1) # Espera 1 segundo para seguir para a próxima execução.
    keyboard.write('N') # Digita o campo SITUAÇÃO DE RUA

    # Este laço de repetição serve para pressionar 30 vezes (quantidade de caracteres do campo) a tecla delete para limpar o campo.
    for _ in range(30):
        keyboard.press('delete')

    nome = str(row['NOME']) # Armazena a célula de nome em uma varíavel
    nome_limitado = nome[:29] # Necessário limitar a 29 caracteres (O campo no total tem 30)
    keyboard.write(nome_limitado) # Digita o campo NOME
    keyboard.press('tab') # Pressiona a tecla TAB

    # Este laço de repetição serve para pressionar 2 vezes (quantidade de caracteres do campo) a tecla delete para limpar o campo.
    for _ in range(2):
        keyboard.press('delete')

    keyboard.write('SN') # Digita o campo NOME DA MÃE
    keyboard.press('enter') # Pressiona a tecla ENTER

    # Este laço de repetição serve para pressionar 2 vezes (quantidade de caracteres do campo) a tecla delete para limpar o campo.
    for _ in range(2):
        keyboard.press('delete')

    keyboard.write('SN') # Digita o campo NOME DO RESPONSÁVEL
    keyboard.press('enter') # Pressiona a tecla ENTER
    keyboard.write(str(row['CEP'])) # Digita o campo CEP (Sempre fixo, para após modificar o nome da rua)
    keyboard.write('081') # Digita o campo LOGRADOURO

    # Este laço de repetição serve para pressionar 30 vezes (quantidade de caracteres do campo) a tecla delete para limpar o campo.
    for _ in range(30):
        keyboard.press('delete')
    
    endereco = str(row['ENDEREÇO']) # Armazena a célula de endereço em uma varíavel
    endereco_limitado = endereco[:29] # Necessário limitar a 29 caracteres (O campo no total tem 30)
    keyboard.write(endereco_limitado) # Digita o campo ENDEREÇO
    keyboard.press('enter') # Pressiona a tecla ENTER
    keyboard.write(str(row['NÚMERO'])) # Digita o campo NÚMERO
    keyboard.press('enter') # Pressiona a tecla ENTER
    keyboard.press('enter') # Pula o campo COMPLEMENTO

    # Este laço de repetição serve para pressionar 30 vezes (quantidade de caracteres do campo) a tecla delete para limpar o campo.
    for _ in range(30):
        keyboard.press('delete')

    
    bairro = str(row['BAIRRO']) # Armazena a célula de bairro em uma varíavel
    bairro_limitado = bairro[:16] # Necessário limitar a 15 caracteres (O campo no total tem 16)
    keyboard.write(bairro_limitado) # Digita o campo BAIRRO
    keyboard.press('enter') # Pressiona a tecla ENTER 

    keyboard.press('enter') # Pressiona a tecla ENTER para pular o campo TELEFONE
    keyboard.press('enter') # Pressiona a tecla ENTER para pular o campo TELEFONE
    keyboard.press('enter') # Pressiona a tecla ENTER para pular o campo E-MAIL

    data_nsc_original = row['DATA DE NASCIMENTO'] # Armazena a célula de data de nascimento em uma varíavel
    data_nsc_formatada = pd.to_datetime(data_nsc_original, dayfirst=True).strftime("%d%m%Y") # Armazena o valor da varíavel de data de início formatada para o padrão de data que a APAC aceita na digitação.
    keyboard.write(data_nsc_formatada) # Digita o campo DATA DE NASCIMENTO
    keyboard.write(str(row['SEXO'])) # Digita o campo SEXO
    keyboard.write('01') # Digita o campo RAÇA

    ## >>> FIM DA AUTOMAÇÃO DA PRIMEIRA TELA <<<

    keyboard.write(str('0905010035')) # Digita o campo CÓDIGO DO PROCEDIMENTO
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.

    keyboard.write('225265') # Digita o campo CBO

    # Digitar o QUANTIDADE
    keyboard.write('1') # Digita o campo QUANTIDADE
    keyboard.press('enter') # Pressiona a tecla ENTER
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.
    keyboard.write('702305151988210') # Digita o campo CNS EXECUTANTE
    keyboard.press('enter') # Pula o campo EQUIPE
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.

    # Digitar o CNS EXECUTANTE
    # Necessário realizar uma verificação do procedimento, pois de acordo com o tipo, ele muda o CNS EXECUTANTE.
    # Todos os procedimentos que não são os abaixo utilizarão o CNS = 702305151988210
    # 04.05.05.037-2 FACO >> CNS = 700000676483601
    # 04.05.02.001-5 ESTRABISMO >> CNS = 706803278308820
    keyboard.write('702305151988210')

#########################

    # AO FINALIZAR A INSERÇAO DO PROCEDIMENTO OCI 3 É NECESSÁRIO DAR INSERT NOVAMENTE E DIGITAR OS SEGUINTES PROCEDIMENTOS
    keyboard.press('insert') # Pressiona a tecla INSERT
    keyboard.write('0301010072') # Digita o campo CÓDIGO DO PROCEDIMENTO
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.
    keyboard.write('225265') # Digita o campo CBO
    keyboard.write('2') # Digita o campo QUANTIDADE
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.
    keyboard.press('enter') # Pressiona a tecla ENTER
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.
    keyboard.press('enter') # Pressiona a tecla ENTER

    # A APAC JÁ PERMITE IR DIRETO PARA O LANÇAMENTO DO OUTRO PROCEDIMENTO, NÃO É NECESSÁRIO APERTAR INSERT
    keyboard.write('0211060020') # Digita o campo CÓDIGO DO PROCEDIMENTO
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.
    keyboard.write('225265') # Digita o campo CBO
    keyboard.write('1') # Digita o campo QUANTIDADE
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.
    keyboard.press('enter') # Pressiona a tecla ENTER
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.
    keyboard.press('enter') # Pressiona a tecla ENTER
    
    # A APAC JÁ PERMITE IR DIRETO PARA O LANÇAMENTO DO OUTRO PROCEDIMENTO, NÃO É NECESSÁRIO APERTAR INSERT
    keyboard.write('0211060127') # Digita o campo CÓDIGO DO PROCEDIMENTO
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.
    keyboard.write('225265') # Digita o campo CBO
    keyboard.write('1') # Digita o campo QUANTIDADE
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.
    keyboard.press('enter') # Pressiona a tecla ENTER
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.
    keyboard.press('enter') # Pressiona a tecla ENTER

    # A APAC JÁ PERMITE IR DIRETO PARA O LANÇAMENTO DO OUTRO PROCEDIMENTO, NÃO É NECESSÁRIO APERTAR INSERT
    keyboard.write('0211060232') # Digita o campo CÓDIGO DO PROCEDIMENTO
    time.sleep(0.5) # Digita o campo CBO
    keyboard.write('225265') # Digita o campo CBO
    keyboard.write('1') # Digita o campo QUANTIDADE
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução
    keyboard.press('enter') # Pressiona a tecla ENTER
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução
    keyboard.press('enter') # Pressiona a tecla ENTER

    # A APAC JÁ PERMITE IR DIRETO PARA O LANÇAMENTO DO OUTRO PROCEDIMENTO, NÃO É NECES´SARIO APERTAR INSERT
    keyboard.write('0211060259') # Digita o campo CÓDIGO DO PROCEDIMENTO
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução
    keyboard.write('225265') # Digita o campo CBO
    keyboard.write('1') # Digita o campo QUANTIDADE
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução
    keyboard.press('enter') # Pressiona a tecla ENTER
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução
    keyboard.press('enter') # Pressiona a tecla ENTER

    # Por padrão são 5 procedimentos, ao fim da digitação é necessário apertar ESC 2 vezes
    keyboard.press('esc') # Pressiona a tecla ESC
    keyboard.press('esc') # Pressiona a tecla ESC
    keyboard.write('12') # Digitar o MOTIVO DE SAÍDA
    keyboard.write(data_fv_formatada)  # Digita o campo DATA DE SAÍDA

######################    

    # Como nas OCI's 3 os CID tem apenas 3 digitos é necessário apertar enter depois de digitar.
    keyboard.write(str(row['CID PRINCIPAL'])) # Digita o campo CID PRINCIPAL
    keyboard.press('enter') # Pressiona a tecla ENTER
    keyboard.press('enter') # Pular o CID SECUNDÁRIO
    keyboard.press('enter') # Pular o CAUSAS ASSOCIADAS

    ## >>> FIM DA AUTOMAÇÃO DA TERCEIRA TELA <<<
    
    keyboard.write('01') # Digitar o CARATER DE ATENDIMENTO
    keyboard.write('702305151988210') # Digitar o CNS MÉDICO RESPONSÁVEL
    time.sleep(1) # Espera 1 segundo para seguir para a próxima execução.
    keyboard.press('enter') # Pressiona a tecla ENTER

    # for _ in range(30):
        # pyautogui.press('delete')
        # time.sleep(0)

    # Digitar o NOME MÉDICO RESPONSÁVEL
    # pyautogui.write('FERNANDA DAROZ PAULO')
    # pyautogui.press('enter')

    keyboard.write(data_iv_formatada) # Digitar a DATA DE SOLICITAÇÃO
    keyboard.write(str(row['CNS MÉDICO AUTORIZADOR'])) # Digitar o CNS MÉDICO AUTORIZADOR

    #for _ in range(30):
    #    pyautogui.press('delete')
    #    time.sleep(0)

    # pyautogui.write(str(row['NOME MÉDICO AUTORIZADOR'])) # Digitar o NOME MÉDICO AUTORIZADOR
    time.sleep(0.5) # Espera 0.5 segundo para seguir para a próxima execução.
    keyboard.press('enter') # Pressiona a tecla ENTER
    
    data_da_original = row['DATA AUTORIZAÇÃO'] # Armazena a célula de data de autorização em uma varíavel
    data_da_formatada = pd.to_datetime(data_da_original, dayfirst=True).strftime("%d%m%Y") # Armazena o valor da varíavel de data de início formatada para o padrão de data que a APAC aceita na digitação.
    keyboard.write(data_da_formatada) # Digita o campo DATA AUTORIZAÇÃO

    keyboard.write('M354850001') # Digitar o CÓD. ÓRGÃO EMISSOR
    keyboard.press('enter') # Pressiona a tecla ENTER
    time.sleep(1) # Esperar 1 segundos para a próxima execução
    keyboard.press('insert') # Pressiona a tecla ENTER