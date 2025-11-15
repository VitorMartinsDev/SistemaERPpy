from tabulate import tabulate #Biblioteca tabulate para formatar a lista
import pandas as pd #Biblioteca pandas para gerar tabela no excel
import locale #Biblioteca locale para formatar valores monetários no padrão brasileiro,
#com pontos de milhar e vírgula decimal, garantindo que os valores sejam exibidos corretamente
locale.setlocale(locale.LC_ALL, 'pt_BR.UTF-8') #Formato brasileiro

#Lista vazia onde serão armazenados os produtos
estoque = []

#Função que exibe a tabela de produtos cadastrados formatada pelo tabulate
def lista_de_produtos(lista):
    if not lista:
        print("(Nenhum produto cadastrado.)")
        return

    tabela = []
    for produto in reversed(lista):#Uso do método reversed() para exibir do último para o primeiro produto cadastrado
        item = produto.copy()
        #Uso do método copy() para criar uma cópia independente do dicionário original,
        #Evitando que alterações no item afetem os dados reais da lista de produtos
        item["Valor Unit."] = locale.currency(item["Valor Unit."], grouping=True)#locale.currency() para formatar valores como moeda, adicionando R$
        item["Total"] = locale.currency(item["Total"], grouping=True)#grouping=True Adiciona separadores de milhar
        tabela.append(item)

    print(tabulate(tabela, headers="keys", tablefmt="grid"))

  
#Função de cadastro dos produtos
def cadastrar_produto(lista):
  print("\n-----CADASTRO DE PRODUTOS-----")
  
  #Loop while que retorna para o input de digitar o código caso o usuário já tenha digitado o mesmo código anteriormente
  while True:
    codigo_item = input("Digite o código do item: ").upper()#Método upper() para deixar o código todo em letras(se houver) maiúsculas

    #Loop for que percorre pelos itens da lista para verificar se o código inserido pelo usuário já foi digitado anteriormente
    if any(produto["Código"] == codigo_item for produto in lista):
    #Uso do método any() para verificar em toda a lista se algum item já possui o código digitado, retornando True caso exista
      print("Este código já foi cadastrado! Tente novamente.\n")
    else:
      break

  descricao = input("Digite a descrição do produto: ").title()#Métofo title() para deixar a primeira letra da palavra maiúscula

  #Loop while que retorna para o input de escolha da categoria caso o usuário digite um valor inválido
  while True:
    categoria = int(input("\nDigite o número da categoria desejada:\n1-PA(Produto Acabado) \n2-MP(Matéria Prima) \nOpção:"))
    if categoria == 1:
      categoria_escolhida = "PA"
      break
    elif categoria == 2:
      categoria_escolhida = "MP"
      break
    else:
      print("Valor inválido. Tente novamente!")

  #Loop while que retorna para o input de escolha da unidade caso o usuário digite um valor inválido
  while True:
    unidade = int(input("\nDigite o número da unidade desejada:\n1-Kg(Kilograma) \n2-L(Litro) \n3-Un(Unidade) \nOpção:"))
    if unidade == 1:
      unidade_escolhida = "Kg"
      break
    elif unidade == 2:
      unidade_escolhida = "L"
      break
    elif unidade == 3:
      unidade_escolhida = "Un"
      break
    else:
      print("Valor inválido. Tente novamente!")

  qtd_inicial = int(input("\nDigite a quantidade incial em estoque do produto: "))

  valor_unit = float(input("\nDigite o valor unitário do prodtuto: "))
  valor_total = valor_unit * qtd_inicial 

  print("\nProduto cadastrado com sucesso!")

  #Dicionário que armazena os itens de cada produto e envia para a lista de estoque com o método append()
  produto = {"Código": codigo_item, "Descrição": descricao, "Categoria": categoria_escolhida, "Unidade": unidade_escolhida, "Quantidade": qtd_inicial, "Valor Unit.": valor_unit, "Total": valor_total}
  lista.append(produto)

  print("\n-----LISTA DE PRODUTOS ATUALIZADA-----")
  #Chamada da função lista_de_produtos para exibir os produtos cadastrados até o momento
  lista_de_produtos(lista)


#Função de remoção dos produtos
def remover_produto(lista):
  print("\n-----OPÇÕES DE PRODUTOS PARA A EXCLUSÃO-----")
  lista_de_produtos(lista)

  id = input("\nDigite o código do produto que deseja excluir: ").upper()

  #Procura o produto na lista
  for produto in lista:
    if produto["Código"] == id:
      lista.remove(produto)
      print(f"\nProduto '{produto['Descrição']}' removido com sucesso!\n")
      break
  else:
    print("\nProduto não encontrado! Verifique o código digitado.\n")

  print("\n-----LISTA DE PRODUTOS ATUALIZADA-----")
  lista_de_produtos(lista)


#Função de entrada e saída dos produtos
def entrada_saida(lista):
  print("\n-----ENTRADA/SAÍDA DE ESTOQUE-----")
  if not lista:
    print("O estoque está vazio.")
  else:
    lista_de_produtos(lista)

    opcao = input("\nDigite o código do produto que deseja alterar: ").upper()

    #Procura o produto na lista
    for produto in lista:
      if produto["Código"] == opcao:
          entra_sai = int(input("\nVocê deseja registrar:\n1 - Entrada\n2 - Saída\nOpção: "))

          if entra_sai == 1:
              print("\n-----ENTRADA DE ESTOQUE-----")
              entrada = int(input("Digite a quantidade da entrada: "))
              if entrada <= 0:
                  print("Digite uma quantidade válida maior que zero.")
                  return
              produto["Quantidade"] += entrada
              produto["Total"] = produto["Quantidade"] * produto["Valor Unit."]
              print(f"\nEntrada registrada! Nova quantidade de {produto['Descrição']}: {produto['Quantidade']}")

          elif entra_sai == 2:
              print("\n-----SAÍDA DE ESTOQUE-----")
              saida = int(input("Digite a quantidade de saída: "))
              if saida <= 0:
                  print("Digite uma quantidade válida maior que zero.")
              elif saida > produto["Quantidade"]:
                  print("O valor de saída não pode ser maior que a quantidade em estoque.")
              else:
                  produto["Quantidade"] -= saida
                  produto["Total"] = produto["Quantidade"] * produto["Valor Unit."]
                  print(f"\nSaída registrada! Nova quantidade de {produto['Descrição']}: {produto['Quantidade']}")
          else:
              print("Opção inválida.")

          break
    else:
        print("\nProduto não encontrado! Verifique o código digitado.")

    print("\n-----ESTOQUE ATUALIZADO-----")
    lista_de_produtos(lista)


#Função que exporta os dados e cria a planilha no excel com os dados exportados
#Caso esteja com o arquivo do excel aberto, feche antes de tentar rodar o código novamente, ou dará erro
def exportar_dados(lista):
  exporta = input("Deseja exportar os dados da lista para uma tabela excel? (s/n)").lower()
  if exporta == "s":

    #Cria uma cópia da lista para formatar os valores
    lista_formatada = []
    for produto in lista:
        item = produto.copy() #Não altera os valores originais
        #Formata os valores monetários usando locale
        item["Valor Unit."] = locale.currency(item["Valor Unit."], grouping=True)
        item["Total"] = locale.currency(item["Total"], grouping=True)
        lista_formatada.append(item)

    df = pd.DataFrame.from_dict(lista_formatada)
    df.to_excel("DadosProdutosCadastrados.xlsx", index=False)
    print("\nTabela excel criada com sucesso!\n")
  elif exporta == "n":
    print("\nOk! Encerrando programa...")
  else:
    print("Digite um valor válido.")


#Função que armazena o menu de opções do usuário
def menu(lista):
  while True:
    cadastro_prod = int(input("\nDigite a opção que deseja realizar:\n1 - Cadastrar Produto \n2 - Excluir Produto \n3 - Entrada/Saída de Produto \n4 - Listar Estoque \n5 - Encerrar Programa \nOpção: "))

    if cadastro_prod == 1:
      #Chamada da função de cadastrar produtos caso o usuário escolha cadastrar novos itens
      cadastrar_produto(lista)
    elif cadastro_prod == 2:
      #Chamada da função de remover produtos caso o usuário escolha remover um produto da lista
      remover_produto(lista)
    elif cadastro_prod == 3:
      #Chamada da função de entrda e saída caso o usuário escolha alterar a quantidade de algum produto
      entrada_saida(lista)
    elif cadastro_prod == 4:
      #Chamada da função lista de produtos caso o usuário escolha visualizar a lista no momento
      lista_de_produtos(lista)
    elif cadastro_prod == 5:
      print("\n-----LISTA DE PRODUTOS CADASTRADOS-----")
      #Chamada da função lista_de_produtos para exibir os produtos cadastrados no total
      lista_de_produtos(lista)
      print()
      #Chamada da função de exportar dados para o usuário decidir se quer transformar a tabela de produtos cadastrados em uma planilha excel
      exportar_dados(lista)
      print("\nPrograma encerrado.\n")
      break
    else:
      print("Digite um valor válido.\n")

#Chamada da função menu que fará rodar todo o código até o usuário decidir parar o programa
menu(estoque)