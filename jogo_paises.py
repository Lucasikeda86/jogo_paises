import openpyxl
import random
import math

Caminho_Arquivo="Coordenadas - Países.xlsx"
try:
    workbook = openpyxl.load_workbook(Caminho_Arquivo) # Carregar o arquivo excel.
    print("\nSeja Bem-Vindo ao jogo de adivinhação do país. Adivinhe o país sorteado com base na localização e proximidade do país.\n")
except FileNotFoundError:
    print (f"Erro: O arquivo {Caminho_Arquivo} não foi encontrado.")
except Exception as e:
    print(f"Erro: {e}")


# Descobrir qual aba do excel está ativa.
ws = workbook.active

# Saber a última linha preenchida da tabela.
ultima_linha = ws.max_row


resposta = "S"

while (resposta == "S"):

    busca = random.randint(2, ultima_linha) # Sortear um país aleatoriamente.

    pais = ws.cell(row = busca, column = 1).value # Corresponda ao nome do país.
    latitude = ws.cell(row = busca, column = 2).value # A latitude do país.
    longitude = ws.cell(row = busca, column = 3).value # A longitude do país.


    encontrada = False

    while not encontrada:
        escolha = input("\nQual o país: ")
        # Percorre as células da coluna específica.
        for celula in ws["A"]:
            # Verifica se o valor da célula não é nulo e é igual à palavra buscada.
            if celula.value is not None and str(celula.value).lower() == escolha.lower():
                encontrada = True
                break  # Encerra o loop "for" assim que encontrar a palavra.
        if not encontrada:
            print("Não existe este país. Tente novamente.")


    while (escolha.lower() != pais.lower()):
        # Iterar por todas as linhas da coluna.
        for celula in ws["A"]:
            # Verificar se o valor da célula não é nulo e contém a palavra.
            if celula.value and escolha.lower() in str(celula.value).lower():
                print(f"Palavra encontrada na linha {celula.row}, coluna {"A"}")
                x = ws.cell(row = celula.row, column = 2).value
                print("Latitude:", x)
                y = ws.cell(row = celula.row, column = 3).value
                print("Longitude:", y)

                if ((latitude - x == 0) and (longitude - y == 0)):
                    break

                # Zona de calor.
                zona_calor = 20
                distancia = ((latitude - x)**2 + (longitude - y)**2)**0.5

                if (distancia <= zona_calor):
                    print("Muito quente.")
                elif (zona_calor < distancia <= 2 * zona_calor):
                    print("Quente.")
                elif (2 * zona_calor < distancia <= 3 * zona_calor):
                    print("Morno.")
                elif (3 * zona_calor < distancia <= 4 * zona_calor):
                    print("Frio.")
                else:
                    print("Gelado.")


                # Converte 22,5 graus para radianos.
                angulo_rad = math.radians(22.5)

                # Calcula a tangente.
                tangente = math.tan(angulo_rad)


                # Distância vertical e horizontal.
                vertical = (longitude - y)/(latitude - x)
                horizontal = (latitude - x)/(longitude - y)

                # Marcador de bússola.
                if ((latitude - x > 0) and (-tangente <= vertical <= tangente)):
                    print("Está mais ao NORTE (N).")
                elif ((latitude - x > 0) and (longitude - y > 0) and ((horizontal > tangente) and (vertical > tangente))):
                    print("Está mais ao NORDESTE (NE).")
                elif ((longitude - y > 0) and (-tangente <= horizontal <= tangente)):
                    print("Está mais ao LESTE (L).")
                elif ((latitude - x < 0) and (longitude - y > 0) and ((horizontal < -tangente) and (vertical < -tangente))):
                    print("Está mais ao SUDESTE (SE).")
                elif ((latitude - x < 0) and (-tangente <= vertical <= tangente)):
                    print("Está mais ao SUL (S).")
                elif ((latitude - x < 0) and (longitude - y < 0) and ((horizontal > tangente) and (vertical > tangente))):
                    print("Está mais ao SUDOESTE (SO).")
                elif ((longitude - y < 0) and (-tangente <= horizontal <= tangente)):
                    print("Está mais ao OESTE (O).")
                elif ((latitude - x > 0) and (longitude - y < 0) and ((horizontal < -tangente) and (vertical < -tangente))):
                    print("Está mais ao NOROESTE (NO).")
                break


        encontrada = False

        while not encontrada:
            escolha = input("\nQual o país: ")
            # Percorre as células da coluna específica.
            for celula in ws["A"]:
                # Verifica se o valor da célula não é nulo e é igual à palavra buscada.
                if celula.value is not None and str(celula.value).lower() == escolha.lower():
                    encontrada = True
                    break  # Encerra o loop "for" assim que encontrar a palavra correspondida.
            if not encontrada:
                print("Não existe este país. Tente novamente.")


    print("ACERTOU!")       
    
    resposta = input("\nDeseja jogar novamente? (S/N): ").upper()