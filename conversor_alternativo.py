from tkinter import *
from tkinter import filedialog
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Font
import os
import re
import pytz
import csv
import PyPDF2
import pandas as pd
from datetime import datetime
import traceback


def gerarCsv(dados):
    try:
        pasta_downloads = os.path.join(os.path.expanduser("~"), "Downloads")
        caminho_csv = os.path.join(pasta_downloads, "COLEÇÃO.csv")
        with open(caminho_csv, mode='w', newline='', encoding='utf-8-sig') as arquivo_csv:
            escritor = csv.writer(arquivo_csv)
            escritor.writerow(
                ["data_hora_entrada", "data_documento", "tipo_documento", "numero", "ano", "remetente", "documento",
                 "indice", "prioridade", "carater", "distribuicao", "primdistribuicao", "redistribuicao",
                 "primredistribuicao", "refdoc", "processos_sei", "teor", "corpo", "resumo", "paises_ois", "pasta",
                 "apenas_cumpre_instrucoes"])
            escritor.writerows(dados)
        print(f"Arquivo CSV criado em: {caminho_csv}")
    except Exception as e:
        print(f"Erro ao criar o arquivo CSV: {e}")


def gerarExcel(dados):
    try:
        pasta_downloads = os.path.join(os.path.expanduser("~"), "Downloads")
        caminho_arquivo = os.path.join(pasta_downloads, "COLEÇÃO.xlsx")
        workbook = Workbook()
        planilha = workbook.active
        planilha.title = "Coleção"
        cabecalhos = ["data_hora_entrada", "data_documento", "tipo_documento", "numero", "ano", "remetente",
                      "documento", "indice", "prioridade", "carater", "distribuicao", "primdistribuicao",
                      "redistribuicao", "primredistribuicao", "refdoc", "processos_sei", "teor", "corpo", "resumo",
                      "paises_ois", "pasta", "apenas_cumpre_instrucoes"]

        planilha.append(cabecalhos)
        for linha in dados:
            planilha.append(linha)

        ref = f"A1:{chr(64 + len(cabecalhos))}{len(dados) + 1}"
        tabela = Table(displayName="COLECAO", ref=ref)

        estilo = TableStyleInfo(
            name="TableStyleMedium9",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=False,
            showColumnStripes=False
        )

        tabela.tableStyleInfo = estilo
        planilha.add_table(tabela)

        for row in planilha.iter_rows(min_row=2, max_row=planilha.max_row, max_col=planilha.max_column):
            # Se encontrar "Reservado" em alguma célula da linha
            if any(cell.value == "Reservado" for cell in row):
                # Aplica a fonte vermelha para todas as células da linha
                for cell in row:
                    if cell.value == "Reservado":
                        cell.font = Font(color="FF0000")
        colunas_limitadas = ["indice", "teor", "resumo", "refdoc", "corpo"]
        for col in planilha.columns:
            max_lenght = 0
            col_letter = col[0].column_letter
            col_name = col[0].value
            """
            for cell in col:
                if cell.value:
                    cell_lenght = len(str(cell.value))
                    max_lenght = max(max_lenght, cell_lenght)
            """
            max_lenght = max((len(str(cell.value)) if cell.value else 0) for cell in col)
            if col_name in colunas_limitadas:
                planilha.column_dimensions[col_letter].width = min(28, max_lenght + 2)
            else:
                planilha.column_dimensions[col_letter].width = max_lenght + 2

        workbook.save(caminho_arquivo)
        print(f"Arquivo Excel criado em: {caminho_arquivo}")
    except Exception as e:
        print(f"Erro ao criar o arquivo Excel: {e}")


def gerarTxt(textoPdf, NumTel):
    # Função de debug, não utilizada para gerar o .xlsx ou .csv.
    try:
        nome_arquivo_txt = (f"TEL{NumTel}.txt")
        with open(nome_arquivo_txt, 'w', encoding='utf-8-sig') as arquivo_txt:
            if type(textoPdf) is list:
                for pagina in textoPdf:
                    arquivo_txt.write(str(pagina) + "\n")
            elif type(textoPdf) is str:
                arquivo_txt.write(textoPdf)
            caminhoTxt = os.path.join(os.path.expanduser("~"), "Downloads")
        print(f"Texto salvo em: {caminhoTxt}")
    except Exception as e:
        print(f"Erro ao salvar o arquivo .txt: {e}")


def Extracao(filepath, geraCsv, geraExcel, DPAgro):
    dicioDetecta = {'Afeganistão': 'Afeganistão', 'África do Sul': 'África do Sul', 'ALADI': 'aladi',
                    'Albânia': 'Albânia', 'Alemanha': 'Alemanha', 'Andorra': 'Andorra', 'Angola': 'Angola',
                    'ANGUILA': 'ANGUILA', 'Antígua e Barbuda': 'Antígua e Barbuda', 'Arábia Saudita': 'Arábia Saudita',
                    'Argélia': 'Argélia', 'Argentina': 'Argentina', 'Armênia': 'Armênia', 'Aruba': 'Aruba',
                    'Austrália': 'Austrália', 'Áustria': 'Áustria', 'Azerbaijão': 'Azerbaijão', 'Bahamas': 'Bahamas',
                    'Bahrein': 'Bahrein', 'Bangladesh': 'Bangladesh', 'Barbados': 'Barbados', 'Belarus': 'Belarus',
                    'Bélgica': 'Bélgica', 'Belize': 'Belize', 'Benin': 'Benin', 'BERMUDA': 'BERMUDA',
                    'Bolívia': 'Bolívia', 'BONAIRE, SINT EUSTATIUS E SABA': 'BONAIRE, SINT EUSTATIUS E SABA',
                    'Bósnia e Herzegovina': 'Bósnia e Herzegovina', 'Botsuana': 'Botsuana', 'Brunei': 'Brunei',
                    'Bulgária': 'Bulgária', 'Burkina Faso': 'Burkina Faso', 'Burundi': 'Burundi', 'Butão': 'Butão',
                    'Cabo Verde': 'Cabo Verde', 'Camboja': 'Camboja', 'Cameroun (Camarões)': 'Cameroun (Camarões)',
                    'Cameroun': 'Cameroun (Camarões)', 'Canadá': 'Canadá', 'CARICOM': 'CARICOM', 'Catar': 'Catar',
                    'Cazaquistão': 'Cazaquistão', 'CDB': 'CDB', 'CEEA': 'CEEA', 'CFC/FCPB': 'CFC/FCPB',
                    'Chade': 'Chade', 'Chile': 'Chile', 'China': 'China', 'Chipre': 'Chipre', 'CIPV': 'CIPV',
                    'Codex Alimentarius': 'Codex Alimentarius', 'COI': 'COI', 'Colômbia': 'Colômbia',
                    'Comores': 'Comores', 'Congo': 'Congo', 'Coreia do Norte': 'Coreia do Norte',
                    'Coreia do Sul': 'Coreia do Sul', 'Costa Rica': 'Costa Rica',
                    "Côte D'Ivoire (Costa do Marfim)": "Côte D'Ivoire (Costa do Marfim)",
                    "Côte D'Ivoire": "Côte D'Ivoire (Costa do Marfim)",
                    'Costa do Marfim': "Côte D'Ivoire (Costa do Marfim)", 'CPLP': 'cplp', 'Croácia': 'Croácia',
                    'Cuba': 'Cuba', 'CURAÇAO': 'CURAÇAO', 'Dinamarca': 'Dinamarca',
                    'Djibouti (Djibuti)': 'Djibouti (Djibuti)', 'Djibouti': 'Djibouti (Djibuti)',
                    'Djibuti': 'Djibouti (Djibuti)', 'Dominica': 'Dominica', 'Egito': 'Egito',
                    'El Salvador': 'El Salvador', 'Emirados Árabes': 'Emirados Árabes',
                    'Emirados Árabes Unidos': 'Emirados Árabes', 'EAU': 'Emirados Árabes', 'Equador': 'Equador',
                    'Eritreia': 'Eritreia', 'Eslováquia': 'Eslováquia', 'Eslovênia': 'Eslovênia', 'Espanha': 'Espanha',
                    'Estados Unidos': 'Estados Unidos', 'EUA': 'Estados Unidos', 'Estônia': 'Estônia',
                    'Etiópia': 'Etiópia', 'FAO': 'FAO', 'Fiji': 'Fiji', 'Filipinas': 'Filipinas',
                    'Finlândia': 'Finlândia', 'França': 'França', 'Gabão': 'Gabão', 'Gâmbia': 'Gâmbia', 'Gana': 'Gana',
                    'Geórgia': 'Geórgia', 'GEÓRGIA DO SUL E AS ILHAS SANDWICH': 'GEÓRGIA DO SUL E AS ILHAS SANDWICH',
                    'GIBRALTAR': 'GIBRALTAR', 'Granada': 'Granada', 'Grécia': 'Grécia', 'GROENLÂNDIA': 'GROENLÂNDIA',
                    'GUADALUPE': 'GUADALUPE', 'GUAM': 'GUAM', 'Guatemala': 'Guatemala', 'GUERNSEY': 'GUERNSEY',
                    'Guiana': 'Guiana', 'GUIANA FRANCESA': 'GUIANA FRANCESA', 'Guiné Equatorial': 'Guiné Equatorial',
                    'Guiné-Bissau': 'Guiné-Bissau', 'Guiné-Conacri': 'Guiné-Conacri', 'Guiné': 'Guiné-Conacri',
                    'Haiti': 'Haiti', 'Honduras': 'Honduras', 'Hong Kong': 'Hong Kong', 'Hungria': 'Hungria',
                    'ICAC': 'ICAC', 'Iêmen': 'Iêmen', 'ILHA DE BOUVET': 'ILHA DE BOUVET', 'ILHA DE MAN': 'ILHA DE MAN',
                    'ILHA DO NATAL': 'ILHA DO NATAL', 'ILHA NORFOLK': 'ILHA NORFOLK', 'ILHAS CAYMAN': 'ILHAS CAYMAN',
                    'ILHAS COCOS': 'ILHAS COCOS', 'ILHAS COOK': 'ILHAS COOK', 'ILHAS DE ÅLAND': 'ILHAS DE ÅLAND',
                    'ILHAS FAROE': 'ILHAS FAROE', 'ILHAS HEARD E ILHAS McDONALD': 'ILHAS HEARD E ILHAS McDONALD',
                    'ILHAS MALVINAS (FALKLAND)': 'ILHAS MALVINAS (FALKLAND)',
                    'ILHAS MARIANAS DO NORTE': 'ILHAS MARIANAS DO NORTE', 'Ilhas Marshall': 'Ilhas Marshall',
                    'ILHAS OUTONARES MENORES DOS ESTADOS UNIDOS': 'ILHAS OUTONARES MENORES DOS ESTADOS UNIDOS',
                    'Ilhas Salomão': 'Ilhas Salomão', 'ILHAS VIRGENS (BRITÂNICAS)': 'ILHAS VIRGENS (BRITÂNICAS)',
                    'ILHAS VIRGENS (EUA)': 'ILHAS VIRGENS (EUA)', 'Índia': 'Índia', 'Indonésia': 'Indonésia',
                    'Irã': 'Irã', 'Iraque': 'Iraque', 'Irlanda': 'Irlanda', 'Islândia': 'Islândia', 'Israel': 'Israel',
                    'Itália': 'Itália', 'Jamaica': 'Jamaica', 'Japão': 'Japão', 'JERSEY': 'JERSEY',
                    'Jordânia': 'Jordânia', 'Kiribati': 'Kiribati', 'Kuaite (Kuwait)': 'Kuaite (Kuwait)',
                    'Kuaite': 'Kuaite (Kuwait)', 'Kuwait': 'Kuaite (Kuwait)', 'Laos': 'Laos', 'Lesoto': 'Lesoto',
                    'Letônia': 'Letônia', 'Líbano': 'Líbano', 'Libéria': 'Libéria', 'Líbia': 'Líbia',
                    'Liechtenstein': 'Liechtenstein', 'Lituânia': 'Lituânia', 'Luxemburgo': 'Luxemburgo',
                    'MACAU': 'MACAU', 'Macedônia do Norte': 'Macedônia do Norte', 'Madagascar': 'Madagascar',
                    'Malásia': 'Malásia', 'Malauí (Malawi)': 'Malauí (Malawi)', 'Malauí': 'Malauí (Malawi)',
                    'Malawi': 'Malauí (Malawi)', 'Maldivas': 'Maldivas', 'Mali': 'Mali', 'Malta': 'Malta',
                    'Marrocos': 'Marrocos', 'MARTINICA': 'MARTINICA', 'Maurício': 'Maurício',
                    'Mauritânia': 'Mauritânia', 'MAYOTTE': 'MAYOTTE', 'MERCOSUL': 'MERCOSUL', 'México': 'México',
                    'Mianmar (Myanmar)': 'Mianmar (Myanmar)', 'Mianmar': 'Mianmar (Myanmar)',
                    'Myanmar': 'Mianmar (Myanmar)', 'Micronésia': 'Micronésia', 'Moçambique': 'Moçambique',
                    'Moldova (Moldávia)': 'Moldova (Moldávia)', 'Moldova': 'Moldova (Moldávia)',
                    'Moldávia': 'Moldova (Moldávia)', 'Mônaco': 'Mônaco', 'Mongólia': 'Mongólia',
                    'Montenegro': 'Montenegro', 'MONTSERRAT': 'MONTSERRAT', 'Namíbia': 'Namíbia', 'Nauru': 'Nauru',
                    'Nepal': 'Nepal', 'Nicarágua': 'Nicarágua', 'Níger': 'Níger', 'Nigéria': 'Nigéria', 'NIUE': 'NIUE',
                    'Noruega': 'Noruega', 'NOVA CALEDÔNIA': 'NOVA CALEDÔNIA', 'Nova Zelândia': 'Nova Zelândia',
                    'OCDE': 'OCDE', 'OEA': 'OEA', 'OIAçúcar': 'OIAçúcar',
                    'Organização Internacional do Açúcar': 'OIAçúcar', 'OICacau/ICCO': 'OICacau/ICCO',
                    'OICacau': 'OICacau/ICCO', 'ICCO': 'OICacau/ICCO', 'OICafé': 'OICafé',
                    'Organização Internacional do Café': 'OICafé', 'OIE': 'OIE', 'OIV': 'OIV', 'Omã': 'Omã',
                    'OMC': 'OMC', 'OMS': 'OMS', 'ONU': 'ONU', 'Nações Unidas': 'ONU', 'Países Baixos': 'Países Baixos',
                    'Palau': 'Palau', 'Palestina': 'Palestina', 'Panamá': 'Panamá',
                    'Papua Nova Guiné': 'Papua Nova Guiné', 'Paquistão': 'Paquistão', 'Paraguai': 'Paraguai',
                    'Peru': 'Peru', 'PITCAIRN': 'PITCAIRN', 'POLINÉSIA FRANCESA': 'POLINÉSIA FRANCESA',
                    'Polônia': 'Polônia', 'PORTO RICO': 'PORTO RICO', 'Portugal': 'Portugal', 'Quênia': 'Quênia',
                    'Quirguistão': 'Quirguistão', 'Reino Unido': 'Reino Unido',
                    'Rep. Centro-Africana': 'Rep. Centro-Africana', 'Rep. Dem. do Congo': 'Rep. Dem. do Congo',
                    'República Dominicana': 'República Dominicana', 'Rep. Dom.': 'República Dominicana',
                    'RepDom': 'República Dominicana', 'República Tcheca': 'República Tcheca', 'RÉUNION': 'RÉUNION',
                    'Romênia': 'Romênia', 'Ruanda': 'Ruanda', 'Rússia': 'Rússia', 'SAARA OCIDENTAL': 'SAARA OCIDENTAL',
                    'SAINT BARTHÉLEMY': 'SAINT BARTHÉLEMY',
                    'SAINT HELENA, ASCENSION E TRISTAN DA CUNHA': 'SAINT HELENA, ASCENSION E TRISTAN DA CUNHA',
                    'Samoa': 'Samoa', 'SAMOA AMERICANA': 'SAMOA AMERICANA', 'San Marino': 'San Marino',
                    'Santa Lúcia': 'Santa Lúcia', 'Santa Sé (Vaticano)': 'Santa Sé (Vaticano)',
                    'Santa Sé': 'Santa Sé (Vaticano)', 'Vaticano': 'Santa Sé (Vaticano)',
                    'São Cristóvão e Névis': 'São Cristóvão e Névis',
                    'SÃO MARTINHO (PARTE FRANCESA)': 'SÃO MARTINHO (PARTE FRANCESA)',
                    'SÃO PIERRE E MIQUELON': 'SÃO PIERRE E MIQUELON', 'São Tomé e Principe': 'São Tomé e Principe',
                    'São Vicente e Granadinas': 'São Vicente e Granadinas',
                    'Seichelles (Seychelles)': 'Seichelles (Seychelles)', 'Seichelles': 'Seichelles (Seychelles)',
                    'Seychelles': 'Seichelles (Seychelles)', 'Seicheles': 'Seichelles (Seychelles)',
                    'Senegal': 'Senegal', 'Serra Leoa': 'Serra Leoa', 'Sérvia': 'Sérvia',
                    'Singapura (Cingapura)': 'Singapura (Cingapura)', 'Singapura': 'Singapura (Cingapura)',
                    'Cingapura': 'Singapura (Cingapura)',
                    'SINT MAARTEN (PARTE HOLANDESA)': 'SINT MAARTEN (PARTE HOLANDESA)', 'Síria': 'Síria',
                    'Somália': 'Somália', 'Sri Lanka': 'Sri Lanka', 'Suazilândia': 'Suazilândia', 'Sudão': 'Sudão',
                    'Sudão do Sul': 'Sudão do Sul', 'Suécia': 'Suécia', 'Suíça': 'Suíça', 'Suriname': 'Suriname',
                    'SVALBARD E JAN MAYEN': 'SVALBARD E JAN MAYEN', 'Tadjiquistão': 'Tadjiquistão',
                    'Tailândia': 'Tailândia', 'Taiwan': 'Taiwan', 'Tanzânia': 'Tanzânia',
                    'TERRITÓRIO OCEANO BRITÂNICO (THE)': 'TERRITÓRIO OCEANO BRITÂNICO (THE)',
                    'TERRITÓRIOS DO SUL FRANCÊS': 'TERRITÓRIOS DO SUL FRANCÊS',
                    'Timor-Leste (Timor Leste)': 'Timor-Leste (Timor Leste)',
                    'Timor-Leste': 'Timor-Leste (Timor Leste)', 'Timor Leste': 'Timor-Leste (Timor Leste)',
                    'Togo': 'Togo', 'TOKELAU': 'TOKELAU', 'Tonga': 'Tonga', 'Trinidad e Tobago': 'Trinidad e Tobago',
                    'Tunísia': 'Tunísia', 'Turcomenistão': 'Turcomenistão',
                    'TURKS E CAICOS ISLANDS': 'TURKS E CAICOS ISLANDS', 'Turquia': 'Turquia', 'Tuvalu': 'Tuvalu',
                    'Ucrânia': 'Ucrânia', 'Uganda': 'Uganda', 'União Europeia': 'União Europeia',
                    'UE': 'União Europeia', 'Uruguai': 'Uruguai', 'Uzbequistão': 'Uzbequistão', 'Vanuatu': 'Vanuatu',
                    'VÁRIOS PAÍSES': 'VÁRIOS PAÍSES', 'Venezuela': 'Venezuela', 'Vietnã': 'Vietnã',
                    'WALLIS E FUTUNA': 'WALLIS E FUTUNA', 'Zâmbia': 'Zâmbia', 'Zimbábue': 'Zimbábue'}
    # ^ Dicionário com os países que aparecem no índice dos telegramas, sendo a Key do dicionário o nome do país a ser identificado no texto, e o seu Value o nome que ficará na coluna paises_ois da planilha.

    dicioPasta = {'Afeganistão': 'afeganistao', 'África do Sul': 'africa_do_sul', 'aladi': 'aladi',
                  'Albânia': 'albania', 'Alemanha': 'alemanha', 'Andorra': 'andorra', 'Angola': 'angola',
                  'ANGUILA': 'anguila', 'Antígua e Barbuda': 'antigua_e_barbuda', 'Arábia Saudita': 'arabia_saudita',
                  'Argélia': 'argelia', 'Argentina': 'argentina', 'Armênia': 'armenia', 'Aruba': 'aruba',
                  'Austrália': 'australia', 'Áustria': 'austria', 'Azerbaijão': 'azerbaijao', 'Bahamas': 'bahamas',
                  'Bahrein': 'bahrein', 'Bangladesh': 'bangladesh', 'Barbados': 'barbados', 'Belarus': 'belarus',
                  'Bélgica': 'belgica', 'Belize': 'belize', 'Benin': 'benin', 'BERMUDA': 'bermuda',
                  'Bolívia': 'bolivia', 'BONAIRE, SINT EUSTATIUS E SABA': 'bonaire_sint_eustatius_e_saba',
                  'Bósnia e Herzegovina': 'bosnia_e_herzegovina', 'Botsuana': 'botsuana', 'Brunei': 'brunei',
                  'Bulgária': 'bulgaria', 'Burkina Faso': 'burkina_faso', 'Burundi': 'burundi', 'Butão': 'butao',
                  'Cabo Verde': 'cabo_verde', 'Camboja': 'camboja', 'Cameroun (Camarões)': 'cameroun_camaroes',
                  'Canadá': 'canada', 'CARICOM': 'varios_paises', 'Catar': 'catar', 'Cazaquistão': 'cazaquistao',
                  'CDB': 'cdb', 'CEEA': 'ceea', 'CFC/FCPB': 'cfcfcpb', 'Chade': 'chade', 'Chile': 'chile',
                  'China': 'china', 'Chipre': 'chipre', 'CIPV': 'cipv', 'Codex Alimentarius': 'codex_alimentarius',
                  'COI': 'coi', 'Colômbia': 'colombia', 'Comores': 'comores', 'Congo': 'congo',
                  'Coreia do Norte': 'coreia_do_norte', 'Coreia do Sul': 'coreia_do_sul', 'Costa Rica': 'costa_rica',
                  "Côte D'Ivoire (Costa do Marfim)": 'cote_divoire_costa_do_marfim', 'cplp': 'cplp',
                  'Croácia': 'croacia', 'Cuba': 'cuba', 'CURAÇAO': 'curacao', 'Dinamarca': 'dinamarca',
                  'Djibouti (Djibuti)': 'djibouti_djibuti', 'Dominica': 'dominica', 'Egito': 'egito',
                  'El Salvador': 'el_salvador', 'Emirados Árabes': 'emirados_arabes', 'Equador': 'equador',
                  'Eritreia': 'eritreia', 'Eslováquia': 'eslovaquia', 'Eslovênia': 'eslovenia', 'Espanha': 'espanha',
                  'Estados Unidos': 'estados_unidos', 'Estônia': 'estonia', 'Etiópia': 'etiopia', 'FAO': 'fao',
                  'Fiji': 'fiji', 'Filipinas': 'filipinas', 'Finlândia': 'finlandia', 'França': 'franca',
                  'Gabão': 'gabao', 'Gâmbia': 'gambia', 'Gana': 'gana', 'Geórgia': 'georgia',
                  'GEÓRGIA DO SUL E AS ILHAS SANDWICH': 'georgia_do_sul_e_as_ilhas_sandwich', 'GIBRALTAR': 'gibraltar',
                  'Granada': 'granada', 'Grécia': 'grecia', 'GROENLÂNDIA': 'groenlandia', 'GUADALUPE': 'guadalupe',
                  'GUAM': 'guam', 'Guatemala': 'guatemala', 'GUERNSEY': 'guernsey', 'Guiana': 'guiana',
                  'GUIANA FRANCESA': 'guiana_francesa', 'Guiné Equatorial': 'guine_equatorial',
                  'Guiné-Bissau': 'guinebissau', 'Guiné-Conacri': 'guineconacri', 'Haiti': 'haiti',
                  'Honduras': 'honduras', 'Hong Kong': 'hong_kong', 'Hungria': 'hungria', 'ICAC': 'icac',
                  'Iêmen': 'iemen', 'ILHA DE BOUVET': 'ilha_de_bouvet', 'ILHA DE MAN': 'ilha_de_man',
                  'ILHA DO NATAL': 'ilha_do_natal', 'ILHA NORFOLK': 'ilha_norfolk', 'ILHAS CAYMAN': 'ilhas_cayman',
                  'ILHAS COCOS': 'ilhas_cocos', 'ILHAS COOK': 'ilhas_cook', 'ILHAS DE ÅLAND': 'ilhas_de_åland',
                  'ILHAS FAROE': 'ilhas_faroe', 'ILHAS HEARD E ILHAS McDONALD': 'ilhas_heard_e_ilhas_mcdonald',
                  'ILHAS MALVINAS (FALKLAND)': 'ilhas_malvinas_falkland',
                  'ILHAS MARIANAS DO NORTE': 'ilhas_marianas_do_norte', 'Ilhas Marshall': 'ilhas_marshall',
                  'ILHAS OUTONARES MENORES DOS ESTADOS UNIDOS': 'ilhas_outonares_menores_dos_estados_unidos',
                  'Ilhas Salomão': 'ilhas_salomao', 'ILHAS VIRGENS (BRITÂNICAS)': 'ilhas_virgens_britanicas',
                  'ILHAS VIRGENS (EUA)': 'ilhas_virgens_eua', 'Índia': 'india', 'Indonésia': 'indonesia', 'Irã': 'ira',
                  'Iraque': 'iraque', 'Irlanda': 'irlanda', 'Islândia': 'islandia', 'Israel': 'israel',
                  'Itália': 'italia', 'Jamaica': 'jamaica', 'Japão': 'japao', 'JERSEY': 'jersey',
                  'Jordânia': 'jordania', 'Kiribati': 'kiribati', 'Kuaite (Kuwait)': 'kuaite_kuwait', 'Laos': 'laos',
                  'Lesoto': 'lesoto', 'Letônia': 'letonia', 'Líbano': 'libano', 'Libéria': 'liberia', 'Líbia': 'libia',
                  'Liechtenstein': 'liechtenstein', 'Lituânia': 'lituania', 'Luxemburgo': 'luxemburgo',
                  'MACAU': 'macau', 'Macedônia do Norte': 'macedonia_do_norte', 'Madagascar': 'madagascar',
                  'Malásia': 'malasia', 'Malauí (Malawi)': 'malaui_malawi', 'Maldivas': 'maldivas', 'Mali': 'mali',
                  'Malta': 'malta', 'Marrocos': 'marrocos', 'MARTINICA': 'martinica', 'Maurício': 'mauricio',
                  'Mauritânia': 'mauritania', 'MAYOTTE': 'mayotte', 'MERCOSUL': 'mercosul', 'México': 'mexico',
                  'Mianmar (Myanmar)': 'mianmar_myanmar', 'Micronésia': 'micronesia', 'Moçambique': 'mocambique',
                  'Moldova (Moldávia)': 'moldova_moldavia', 'Mônaco': 'monaco', 'Mongólia': 'mongolia',
                  'Montenegro': 'montenegro', 'MONTSERRAT': 'montserrat', 'Namíbia': 'namibia', 'Nauru': 'nauru',
                  'Nepal': 'nepal', 'Nicarágua': 'nicaragua', 'Níger': 'niger', 'Nigéria': 'nigeria', 'NIUE': 'niue',
                  'Noruega': 'noruega', 'NOVA CALEDÔNIA': 'nova_caledonia', 'Nova Zelândia': 'nova_zelandia',
                  'OCDE': 'ocde', 'OEA': 'oea', 'OIAçúcar': 'oiacucar', 'OICacau/ICCO': 'oicacauicco',
                  'OICafé': 'oicafe', 'OIE': 'oie', 'OIV': 'oiv', 'Omã': 'oma', 'OMC': 'omc', 'OMS': 'oms',
                  'ONU': 'onu', 'Países Baixos': 'paises_baixos', 'Palau': 'palau', 'Palestina': 'palestina',
                  'Panamá': 'panama', 'Papua Nova Guiné': 'papua_nova_guine', 'Paquistão': 'paquistao',
                  'Paraguai': 'paraguai', 'Peru': 'peru', 'PITCAIRN': 'pitcairn',
                  'POLINÉSIA FRANCESA': 'polinesia_francesa', 'Polônia': 'polonia', 'PORTO RICO': 'porto_rico',
                  'Portugal': 'portugal', 'Quênia': 'quenia', 'Quirguistão': 'quirguistao',
                  'Reino Unido': 'reino_unido', 'Rep. Centro-Africana': 'rep_centroafricana',
                  'Rep. Dem. do Congo': 'rep_dem_do_congo', 'República Dominicana': 'republica_dominicana',
                  'República Tcheca': 'republica_tcheca', 'RÉUNION': 'reunion', 'Romênia': 'romenia',
                  'Ruanda': 'ruanda', 'Rússia': 'russia', 'SAARA OCIDENTAL': 'saara_ocidental',
                  'SAINT BARTHÉLEMY': 'saint_barthelemy',
                  'SAINT HELENA, ASCENSION E TRISTAN DA CUNHA': 'saint_helena_ascension_e_tristan_da_cunha',
                  'Samoa': 'samoa', 'SAMOA AMERICANA': 'samoa_americana', 'San Marino': 'san_marino',
                  'Santa Lúcia': 'santa_lucia', 'Santa Sé (Vaticano)': 'santa_se_vaticano',
                  'São Cristóvão e Névis': 'sao_cristovao_e_nevis',
                  'SÃO MARTINHO (PARTE FRANCESA)': 'sao_martinho_parte_francesa',
                  'SÃO PIERRE E MIQUELON': 'sao_pierre_e_miquelon', 'São Tomé e Principe': 'sao_tome_e_principe',
                  'São Vicente e Granadinas': 'sao_vicente_e_granadinas',
                  'Seichelles (Seychelles)': 'seichelles_seychelles', 'Senegal': 'senegal', 'Serra Leoa': 'serra_leoa',
                  'Sérvia': 'servia', 'Singapura (Cingapura)': 'singapura_cingapura',
                  'SINT MAARTEN (PARTE HOLANDESA)': 'sint_maarten_parte_holandesa', 'Síria': 'siria',
                  'Somália': 'somalia', 'Sri Lanka': 'sri_lanka', 'Suazilândia': 'suazilandia', 'Sudão': 'sudao',
                  'Sudão do Sul': 'sudao_do_sul', 'Suécia': 'suecia', 'Suíça': 'suica', 'Suriname': 'suriname',
                  'SVALBARD E JAN MAYEN': 'svalbard_e_jan_mayen', 'Tadjiquistão': 'tadjiquistao',
                  'Tailândia': 'tailandia', 'Taiwan': 'taiwan', 'Tanzânia': 'tanzania',
                  'TERRITÓRIO OCEANO BRITÂNICO (THE)': 'territorio_oceano_britanico_the',
                  'TERRITÓRIOS DO SUL FRANCÊS': 'territorios_do_sul_frances',
                  'Timor-Leste (Timor Leste)': 'timorleste_timor_leste', 'Togo': 'togo', 'TOKELAU': 'tokelau',
                  'Tonga': 'tonga', 'Trinidad e Tobago': 'trinidad_e_tobago', 'Tunísia': 'tunisia',
                  'Turcomenistão': 'turcomenistao', 'TURKS E CAICOS ISLANDS': 'turks_e_caicos_islands',
                  'Turquia': 'turquia', 'Tuvalu': 'tuvalu', 'Ucrânia': 'ucrania', 'Uganda': 'uganda',
                  'União Europeia': 'uniao_europeia', 'Uruguai': 'uruguai', 'Uzbequistão': 'uzbequistao',
                  'Vanuatu': 'vanuatu', 'VÁRIOS PAÍSES': 'varios_paises', 'Venezuela': 'venezuela', 'Vietnã': 'vietna',
                  'WALLIS E FUTUNA': 'wallis_e_futuna', 'Zâmbia': 'zambia', 'Zimbábue': 'zimbabue'}
    # ^ Dicionário com os países que aparecem no índice dos telegramas, mas com este tendo a Key como nome do país, e o Value a pasta em que o telegrama ficará armazenado.

    TELsValidos = []  # Lista com as páginas ordenadas dos telegramas de caráter Ostensivo e Reservado, desconsiderando os Secretos.

    # Lê cada página uma única vez e descarta páginas administrativas/inválidas.
    try:
        with open(filepath, 'rb') as arquivoPdf:
            leitor = PyPDF2.PdfReader(arquivoPdf)
            for indice_pdf, pagina_pdf in enumerate(leitor.pages, start=1):
                try:
                    texto = pagina_pdf.extract_text() or ""
                except Exception as erro:
                    print(f"AVISO: falha na leitura da página PDF {indice_pdf}: {erro}")
                    continue
                linhas = texto.splitlines()
                if not texto.strip() or (len(linhas) <= 4 and not re.search(r"Página\s*\d+\s*/\s*\d+", texto)) or any("Expedido" in linha for linha in linhas[:4]) or "CARAT=Secreto" in texto:
                    print(f"Página PDF {indice_pdf} descartada (expedida, secreta ou incompleta).")
                    continue
                TELsValidos.append((indice_pdf, texto))
    except Exception as e:
        print(f"Erro ao ler o PDF: {e}")
        return

    # Agrupa páginas sem descartar telegramas apenas porque a sequência está incompleta.
    # Registra avisos para que qualquer documento incompleto seja conferido manualmente.
    Dados = []
    Erros = []
    grupos_telegramas = []
    grupo_atual = []
    ultima_pagina = 0
    total_esperado = 0

    def fechar_grupo(motivo=None):
        nonlocal grupo_atual, ultima_pagina, total_esperado
        if grupo_atual:
            if motivo:
                print(f"AVISO: grupo das páginas PDF {[n for n, _ in grupo_atual]}: {motivo}. Será processado com ressalva.")
                Erros.append(f"Páginas PDF {[n for n, _ in grupo_atual]}: {motivo}")
            grupos_telegramas.append(grupo_atual)
        grupo_atual = []
        ultima_pagina = 0
        total_esperado = 0

    for indice_pdf, pagina in TELsValidos:
        match_pagina = re.search(r"Página\s*(\d+)\s*/\s*(\d+)", pagina, re.IGNORECASE)
        if not match_pagina:
            print(f"AVISO: página PDF {indice_pdf} sem numeração; conferir manualmente.")
            Erros.append(f"Página PDF {indice_pdf}: numeração ausente")
            # Não associar texto sem identificação a outro telegrama.
            fechar_grupo("sequência interrompida por página sem numeração")
            continue

        atual, total = map(int, match_pagina.groups())
        if atual < 1 or total < atual:
            print(f"AVISO: página PDF {indice_pdf} com numeração inválida: {atual}/{total}")
            fechar_grupo("numeração inválida")
            continue

        if atual == 1:
            if grupo_atual:
                fechar_grupo(f"sequência incompleta ({ultima_pagina}/{total_esperado})")
            grupo_atual = [(indice_pdf, pagina)]
            total_esperado = total
        elif grupo_atual and atual == ultima_pagina + 1 and total == total_esperado:
            grupo_atual.append((indice_pdf, pagina))
        else:
            if grupo_atual:
                fechar_grupo(f"sequência interrompida antes de {atual}/{total}")
            print(f"AVISO: página PDF {indice_pdf} inicia em {atual}/{total}, sem primeira página; não será atribuída a outro telegrama.")
            Erros.append(f"Página PDF {indice_pdf}: continuação órfã {atual}/{total}")
            continue

        ultima_pagina = atual
        if atual == total:
            fechar_grupo()

    if grupo_atual:
        fechar_grupo(f"fim do PDF antes de completar {ultima_pagina}/{total_esperado}")

    print(f"Grupos de telegramas identificados (incluindo incompletos): {len(grupos_telegramas)}")

    for grupo in grupos_telegramas:
        TEL_cabecalho = [texto for _, texto in grupo]
        TEL = "\n".join(TEL_cabecalho)
        numero_tel = "desconhecido"
        try:
            # Busca campos independentemente, pois a ordem do texto extraído varia.
            match_numero_tel = re.search(r"N\.\s*[°ºo]?\s*:\s*(\d{1,6})", TEL)
            match_recebimento = re.search(
                r"Recebido\s+em:\s*(\d{2}/\d{2}/\d{4})\s+(\d{2}:\d{2}:\d{2})", TEL
            )
            if not match_numero_tel or not match_recebimento:
                raise ValueError(f"Cabeçalho incompleto nas páginas PDF {[n for n, _ in grupo]}")
            numero_tel = int(match_numero_tel.group(1))
            data_recebimento, hora_entrada = match_recebimento.groups()

            # Mantém a estrutura original de todas as páginas.
            match_remetente = re.search(
                r"De:\s*(.*?)(?=\s*(?:Recebido\s+em:|Página\s*\d+/\d+|\n))",
                TEL_cabecalho[0], re.IGNORECASE | re.DOTALL
            )
            Remetente = match_remetente.group(1).strip() if match_remetente else "NA"
            # O cabeçalho textual do telegrama é mais preciso quando disponível.
            match_remetente_texto = re.search(
                r"De\s+(.+?)\s+para\s+Exteriores\s+em\s+(\d{2}/\d{2}/\d{4})", TEL
            )
            if match_remetente_texto:
                Remetente = match_remetente_texto.group(1).strip()
                data_expedicao = match_remetente_texto.group(2)
            else:
                data_expedicao = data_recebimento

            match_distribuicao = re.search(r'DISTR=(.*)', TEL)
            match_redistribuicao = re.search(
                r"Redistribuído para\s*(.*?)\s* em \d{2}/\d{2}/\d{4}",
                TEL
            )

            if match_redistribuicao:
                Redistribuicao = match_redistribuicao.group(1)
                prim_redistribuicao = Redistribuicao.split("/")[0]
            else:
                Redistribuicao = "NA"
                prim_redistribuicao = "NA"

            if match_distribuicao:
                Distribuicao = match_distribuicao.group(1)
            else:
                Distribuicao = "NA"
                print(f"AVISO: distribuição não identificada no TEL {numero_tel}")

            match_prioridade = re.search(r'PRIOR=([\wÀ-ÿ]+)', TEL)
            match_carater = re.search(r'CARAT=([A-Za-z]+)', TEL)
            match_indice = re.search(r'//([\s\S]*?)//', TEL)

            if match_indice:
                Indice = match_indice.group(1).replace("\n", " ").lstrip()
            else:
                Indice = "NA"
                print(f"AVISO: índice não identificado no TEL {numero_tel}")

            if not match_carater or not match_prioridade:
                raise ValueError(f"TEL {numero_tel}: CARAT ou PRIOR ausente")
            Carater = match_carater.group(1)
            Prioridade = match_prioridade.group(1)
            primeira_distribuicao = "DPAGRO"

            # Formata a data para o fluxo do Power Automate.
            data_e_hora = (
                f"{data_recebimento[6:]}-"
                f"{data_recebimento[3:5]}-"
                f"{data_recebimento[:2]}T{hora_entrada}Z"
            )

            Data = datetime.strptime(data_expedicao, "%d/%m/%Y")
            Ano = Data.year
            Documento = f"TEL {numero_tel}/{Ano}/{Remetente}"

            # Identifica o país a partir do índice.
            Pais = "NA"
            pasta_pais = "NA"
            IndicePais = Indice.split(".")
            continua = True

            for i in range(len(IndicePais)):
                for pais, nome_país in dicioDetecta.items():
                    if continua:
                        padrao = rf'\b{re.escape(pais)}\b'
                        resultado = re.search(padrao, IndicePais[i])

                        if resultado:
                            Pais = nome_país
                            pasta_pais = dicioPasta[nome_país]
                            continua = False

            # Remove apenas metadados técnicos de página; preserva o texto da mensagem.
            def limpar_pagina(texto):
                texto = re.sub(r"Página\s*\d+\s*/\s*\d+", "", texto, count=1)
                texto = re.sub(r"(?m)^\s*De:.*?Recebido em:.*?N\.\s*[°ºo]?\s*:\s*\d{1,6}\s*$", "", texto)
                texto = re.sub(r"(?m)^\s*Código de autenticação:[^\n]*$", "", texto)
                texto = re.sub(r"(?m)^\s*Distribu[ií]do em:[^\n]*$", "", texto)
                return texto.strip()

            Teor = "\n\n".join(limpar_pagina(p) for p in TEL_cabecalho)
            Teor = re.sub(r"\n[ \t]*\n(?:[ \t]*\n)+", "\n\n", Teor).strip()

            # A mensagem começa após 'Nr. X'. Não remove texto com base em um
            # resumo que possa ter engolido o corpo inteiro.
            match_corpo = re.search(r"Nr\.\s*\d+\s*", Teor)
            if not match_corpo:
                raise ValueError(f"TEL {numero_tel}: início do corpo (Nr.) não identificado")
            Corpo = Teor[match_corpo.end():].lstrip()
            Resumo = "NA"

            # Limite seguro: primeiro parágrafo numerado OU linha em branco.
            # Sem limite identificável, conserva tudo no Corpo e sinaliza.
            match_inicio_resumo = re.match(r"RESUMO=[ \t]*\n?", Corpo)
            if match_inicio_resumo:
                restante = Corpo[match_inicio_resumo.end():]
                limite_paragrafo = re.search(r"(?m)^\s*1\s*[.\-)]\s+", restante)
                limite_branco = re.search(r"\n[ \t]*\n", restante)
                limites = [m.start() for m in (limite_paragrafo, limite_branco) if m]
                if limites:
                    fim = min(limites)
                    candidato = restante[:fim].strip()
                    if candidato:
                        Resumo = " ".join(candidato.split())
                        Corpo = restante[fim:].lstrip()
                    else:
                        Corpo = restante.lstrip()
                else:
                    print(f"AVISO: TEL {numero_tel}: fim do RESUMO não identificado; corpo preservado.")
            else:
                # Quando RESUMO= aparece após retransmissões, conserva o texto
                # até haver um limite confiável, sem remoções globais.
                pass

            Corpo = re.sub(
                r"(?m)^[ \t]*(?:Retransmissão automática para|Retransmitido via clic para)[^\n]*\n?",
                "", Corpo
            )
            Corpo = re.sub(r"\n[ \t]*\n(?:[ \t]*\n)+", "\n\n", Corpo).strip()
            Teor = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]", "", Teor)
            Corpo = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]", "", Corpo)

            # Identifica referências a instruções.
            match_instrucoes = re.search(
                r"(cumpre |cumpri |cumpro )(instrução|instruções)",
                TEL,
                re.IGNORECASE
            )

            if match_instrucoes:
                Instrucoes = "Sim"
            else:
                Instrucoes = "Não"

            # Extrai referências documentais.
            match_ref_doc = re.search(r'REF/ADIT=(.*)', TEL)

            if match_ref_doc:
                refdoc = re.sub(
                    r'(TEL [0-9]+|DET [0-9]+) ([0-9]{4})',
                    r'\1/\2/<posto>',
                    match_ref_doc.group(1)
                )

                refdoc = re.sub(
                    r'(TEL [0-9]+|DET [0-9]+),',
                    r'\1/<ano>/<posto>,',
                    refdoc
                )

                refdoc = re.sub(
                    r'(TEL [0-9]+|DET [0-9]+)$',
                    r'\1/<ano>/<posto>',
                    refdoc
                )

                refdoc = refdoc.replace(
                    '<ano>', str(Ano)
                ).replace(
                    '<posto>', Remetente
                )
            else:
                refdoc = "NA"

            # Identifica números de processo.
            match_processos = re.search(
                r"(\d{5}\.\d{6}/\d{4}-\d{2})",
                TEL
            )

            if match_processos:
                Processos = match_processos.group(0)
            else:
                Processos = "NA"

            # Protege o conteúdo de telegramas reservados.
            if Carater == 'Reservado':
                Teor = "RESERVADO"
                Corpo = "RESERVADO"

            # Adiciona os dados às 22 colunas do arquivo de saída.
            if DPAgro == 1 and (
                    Distribuicao.lower().startswith("dpagro")
                    or Redistribuicao.lower().startswith("dpagro")
            ):
                print(f"TEL {numero_tel}: incluído no Excel (distribuição DPAGRO).")
                Dados.append(
                    [
                        data_e_hora, Data.date(), "TEL", numero_tel,
                        Ano, Remetente, Documento, Indice, Prioridade,
                        Carater, Distribuicao, primeira_distribuicao,
                        Redistribuicao, prim_redistribuicao, refdoc,
                        Processos, Teor, Corpo, Resumo, Pais,
                        pasta_pais, Instrucoes
                    ]
                )

            elif DPAgro == 0:
                print(f"TEL {numero_tel}: incluído no Excel (filtro DPAGRO desligado).")
                Dados.append(
                    [
                        data_e_hora, Data.date(), "TEL", numero_tel,
                        Ano, Remetente, Documento, Indice, Prioridade,
                        Carater, Distribuicao, primeira_distribuicao,
                        Redistribuicao, prim_redistribuicao, refdoc,
                        Processos, Teor, Corpo, Resumo, Pais,
                        pasta_pais, Instrucoes
                    ]
                )

            else:
                print(f"TEL {numero_tel}: fora do Excel pelo filtro DPAGRO (DISTR={Distribuicao!r}; redistribuição={Redistribuicao!r}).")

        except Exception as e:
            Erros.append(str(e))
            print(f"Erro ao processar TEL {numero_tel}: {e}")
            traceback.print_exc()

        finally:
            TEL = []

    print(f"Registros preparados: {len(Dados)} | Ocorrências: {len(Erros)}")
    if geraExcel == 1:
        gerarExcel(Dados)

    if geraCsv == 1:
        gerarCsv(Dados)

if __name__ == "__main__":
    Extracao(
        filepath=r"C:\Users\emanuelle.rodrigues\Downloads\2026-11-26 DPAGRO coleção manhã.pdf",
        geraCsv=0,
        geraExcel=1,
        DPAgro=1
            )
