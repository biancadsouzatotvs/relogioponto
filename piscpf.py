import openpyxl

#print("teste")

# Arquivos
arquivo_txt = "Rep_Ref.txt"
arquivo_excel = "valores.xlsx"
arquivo_saida = "Rep_Ref2.txt"

# Carrega o Excel
wb = openpyxl.load_workbook(arquivo_excel)
ws = wb.active

# Cria dicionário com os valores do Excel
mapa = {}
for row in ws.iter_rows(min_row=2, values_only=True):
    if row[0] is not None and row[1] is not None:
        # Converte tudo para string e mantém zeros à esquerda
        chave = str(row[1]).strip()
        valor = str(row[0]).strip()
        mapa[chave] = valor

# Lê todas as linhas do TXT
with open(arquivo_txt, "r", encoding="utf-8") as f:
    linhas = [linha.rstrip("\n") for linha in f]

linhas_saida = []
for i, linha in enumerate(linhas):
    # Se for a primeira ou última linha -> não altera
    if i == 0 or i == len(linhas) - 1:
        linhas_saida.append(linha)
        continue

    # Pega o trecho a substituir
    trecho = linha[23:34]  # colunas 24 a 34 (11 posições)

    if trecho in mapa:
        novo_valor = mapa[trecho].zfill(11)
        linha = linha[:23] + novo_valor + linha[34:]

    # Agora altera a "coluna anterior"
    if linha[22] == "0":  # posição anterior ao trecho (coluna 23)
        linha = linha[:22] + "8" + linha[23:]

    linhas_saida.append(linha)

# Salva novo arquivo
with open(arquivo_saida, "w", encoding="utf-8") as f:
    for l in linhas_saida:
        f.write(l + "\n")

print("Processo concluído. Arquivo gerado:", arquivo_saida)


