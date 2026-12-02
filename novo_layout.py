from tkinter import *
from tkinter import filedialog
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.worksheet.table import Table, TableStyleInfo
import os
import re
import csv
import PyPDF2
from datetime import datetime

def gerarCsv(dados):
    try:
        pasta_downloads = os.path.join(os.path.expanduser("~"), "Downloads")
        caminho_csv = os.path.join(pasta_downloads, "COLEÇÃO.csv")
        with open(caminho_csv, mode='w', newline='', encoding='utf-8-sig') as arquivo_csv:
            escritor = csv.writer(arquivo_csv)
            escritor.writerow(["data_hora_entrada", "data_documento", "tipo_documento", "numero", "ano", "remetente", "documento", "indice", "prioridade", "carater", "distribuicao", "primdistribuicao", "redistribuicao", "primredistribuicao", "refdoc", "processos_sei", "teor", "corpo", "resumo", "paises_ois", "pasta", "apenas_cumpre_instrucoes"])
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
        cabecalhos = ["data_hora_entrada", "data_documento", "tipo_documento", "numero", "ano", "remetente", "documento", "indice", "prioridade", "carater", "distribuicao", "primdistribuicao", "redistribuicao", "primredistribuicao", "refdoc", "processos_sei", "teor", "corpo", "resumo", "paises_ois", "pasta", "apenas_cumpre_instrucoes"]

        planilha.append(cabecalhos)
        for linha in dados:
            planilha.append(linha)

        ref = f"A1:{chr(64 +len(cabecalhos))}{len(dados)+ 1}"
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
                planilha.column_dimensions[col_letter].width = min(28, max_lenght+2)
            else:
                planilha.column_dimensions[col_letter].width = max_lenght + 2

        workbook.save(caminho_arquivo)
        print(f"Arquivo Excel criado em: {caminho_arquivo}")
    except Exception as e:
        print(f"Erro ao criar o arquivo Excel: {e}")



def _limpar(texto):
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]', '', texto or '').strip()


def _campo(texto, rotulo, proximos):
    # Works with both "Distribuição:\n..." and "Distribuição: ...".
    pat = rf'(?im)^\s*{rotulo}\s*:\s*(.*)$'
    m = re.search(pat, texto)
    if not m:
        return ''
    v = m.group(1).strip()
    if v:
        return v
    linhas = texto[m.end():].splitlines()
    for l in linhas:
        l = l.strip()
        if not l:
            continue
        if any(re.match(p, l, re.I) for p in proximos):
            return ''
        return l
    return ''


def _tipo_inicio(texto):
    """Reconhece TEL e DESPTEL no cabeçalho do documento."""
    topo = texto[:1800]

    distribuicao = re.search(
        r'Distribui(?:ç|c)[aã]o\s*:',
        topo,
        re.I
    )

    if not distribuicao:
        return None

    m = re.search(
        r'(?m)(?P<tipo>DESPTEL|TEL)\s*\n\s*'
        r'(?P<num>\d{1,6})\s*\n\s*'
        r'\d{2}/\d{2}/\d{4}',
        topo
    )

    if not m:
        return None

    return m.group('tipo'), m.group('num')


def _inicio_telegrama(texto):
    inicio = _tipo_inicio(texto)
    return inicio[1] if inicio and inicio[0] == 'TEL' else None

def _cabecalho_suspeito(texto):
    """Identifica possível início de documento não reconhecido."""
    topo = texto[:1800]

    ministerio = re.search(
        r'Ministério\s+das\s+Relações\s+Exteriores',
        topo,
        re.I
    )

    titulo = re.search(
        r'\b(?:Telegrama|Despacho\s+Telegráfico)\b',
        topo,
        re.I
    )

    distribuicao = re.search(
        r'Distribui(?:ç|c)[aã]o\s*:',
        topo,
        re.I
    )

    return bool(ministerio and titulo and distribuicao)

def _grupos(leitor):
    """Agrupa TELs e ignora integralmente DESPTELs, inclusive suas continuações.

    Somente páginas sem documento reconhecido anteriormente são reportadas.
    """
    grupos, atual, orfas = [], [], []
    tipo_atual = None
    for numero_pagina, pagina in enumerate(leitor.pages, 1):
        texto = pagina.extract_text() or ''
        inicio = _tipo_inicio(texto)
        if inicio is None and _cabecalho_suspeito(texto):
            raise ValueError(
                f"Página {numero_pagina}: possível início de "
                "telegrama não reconhecido. "
                "Processamento interrompido para evitar "
                "mistura de documentos."
            )
        if inicio:
            if tipo_atual == 'TEL' and atual:
                grupos.append(atual)
            tipo_atual = inicio[0]
            atual = [(numero_pagina, texto)] if tipo_atual == 'TEL' else []
        elif tipo_atual == 'TEL':
            atual.append((numero_pagina, texto))
        elif tipo_atual == 'DESPTEL':
            # Continuação de despacho: não é órfã e não deve integrar TEL.
            continue
        else:
            orfas.append(numero_pagina)
    if tipo_atual == 'TEL' and atual:
        grupos.append(atual)
    return grupos, orfas


def _primeiro_departamento(campo):
    return campo.strip().split('/')[0].strip().upper()


def _data(texto):
    # New header sample: "29/10/2026 12:51:05".
    m = re.search(r'\b(\d{2}/\d{2}/\d{4})\s+(\d{2}:\d{2}:\d{2})\b', '\n'.join(texto.splitlines()[:40]))
    if not m:
        raise ValueError('Data/hora não encontrada no cabeçalho')
    return datetime.strptime(m.group(1) + ' ' + m.group(2), '%d/%m/%Y %H:%M:%S')


def _normalizar_remetente(remetente):
    """Padroniza nomes dos postos como no arquivo original do SharePoint."""
    import re
    import unicodedata

    nome = ' '.join(remetente.split()).strip()
    sem_acentos = ''.join(
        c for c in unicodedata.normalize('NFD', nome)
        if unicodedata.category(c) != 'Mn'
    ).upper()

    if sem_acentos in ('SERE', 'SECRETARIA DE ESTADO DAS RELACOES EXTERIORES'):
        return 'SERE'
    if (
            'DELEGACAO DO BRASIL' in sem_acentos
            and 'ORGANIZACAO MUNDIAL DO COMERCIO' in sem_acentos
            and 'GENEBRA' in sem_acentos
    ):
        return 'DELBRASOMC'
    if 'REPRESENTACAO BRASILEIRA' in sem_acentos and 'FAO' in sem_acentos and 'ROMA' in sem_acentos:
        return 'REBRASFAO'
    if (
            'REPRESENTACAO PERMANENTE DO BRASIL' in sem_acentos
            and 'ORGANISMOS INTERNACIONAIS' in sem_acentos
            and 'LONDRES' in sem_acentos
    ):
        return 'REBRASLON'

    if (
        'MISSAO DO BRASIL' in sem_acentos
        and 'UNIAO EUROPEIA' in sem_acentos
        and 'BRUXELAS' in sem_acentos
    ):
        return 'Braseuropa'
    if sem_acentos.startswith('EMBAIXADA '):
        local = re.sub(r'^EMBAIXADA\s+(?:EM|NO|NA)\s+', '', nome, flags=re.I)
        locais = {
            'ABUJA': 'Abuja', 'BANGKOK': 'Bangkok',
            'CAMBERRA': 'Camberra', 'HANOI': 'Hanói',
            'MEXICO': 'México', 'PEQUIM': 'Pequim',
            'PRETORIA': 'Pretória', 'QUITO': 'Quito',
            'TUNIS': 'Túnis',
        }
        chave = ''.join(c for c in unicodedata.normalize('NFD', local)
                        if unicodedata.category(c) != 'Mn').upper()
        return 'Brasemb ' + locais.get(chave, local.title())
    return nome


def _extrair_grupo(grupo, dicioDetecta, dicioPasta, dpagro):
    paginas = [t for _, t in grupo]
    texto = '\n'.join(paginas)
    primeira = paginas[0]
    numero = _inicio_telegrama(primeira)
    if not numero:
        raise ValueError('Número TEL não identificado')
    distribuicao = _campo(primeira, r'Distribui(?:ç|c)[aã]o', [r'Indexa',r'Índice',r'Indice',r'Redistribui'])
    redistribuicao = _campo(primeira, r'Redistribui(?:ç|c)[aã]o', [r'Indexa',r'Índice',r'Indice'])

    # Padroniza a separação dos departamentos.
    distribuicao = re.sub(r'\s*/\s*', '/', distribuicao.strip())
    redistribuicao = re.sub(r'\s*/\s*', '/', redistribuicao.strip())

    if not redistribuicao:
        m = re.search(r'(?im)Redistribu[ií]do\s+para\s*([^\n]+)', texto)
        redistribuicao = m.group(1).strip() if m else 'NA'
    if not distribuicao:
        raise ValueError('Distribuição não identificada; revisar manualmente')
    primeira_dist = _primeiro_departamento(distribuicao)
    primeira_redist = _primeiro_departamento(redistribuicao) if redistribuicao != 'NA' else 'NA'
    if dpagro and primeira_dist != 'DPAGRO' and primeira_redist != 'DPAGRO':
        return None
    data = _data(primeira)
    mi = re.search(r'(?im)^[ \t]*[ÍI]ndice\s*:', primeira)
    if not mi:
        raise ValueError('Índice não encontrado')
    indice = re.split(r'(?m)\bTEL\s*\n\s*\d+\s*\n', primeira[mi.end():], maxsplit=1)[0]
    indice = ' '.join(indice.split()).strip() or 'NA'

    # Resumo fica entre "Resumo:" e a primeira fórmula de abertura do corpo.
    mr = re.search(r'(?im)^[ \t]*Resumo\s*:', texto)
    resumo = 'NA'
    corpo_inicio = None
    abertura = (
        r'(?:Rogo\s+instruções|'
        r'Rogo\s+providências|'
        r'Peço\s+instruções|'
        r'Solicito\s+providências|'
        r'Informo|'
        r'Cumpr[ioe]\s+instruções|'
        r'Analiso\s+e\s+comento|'
        r'Dou\s+instruções|'
        r'Transmito|Comunico|Relato|'
        r'Acuso\s+recebimento)\s*\.'
    )
    if mr:
        depois = texto[mr.end():]
        mcorpo = re.search(abertura, depois, re.I)
        if mcorpo:
            resumo = ' '.join(depois[:mcorpo.start()].split()).strip() or 'NA'
            corpo_inicio = mr.end() + mcorpo.start()
        else:
            raise ValueError('Resumo presente, mas início do corpo não identificado')
    else:
        mcontrole = re.search(r'(?m)^[ \t]*Controle de Acesso\s*\n[^\n]*', primeira)
        if mcontrole:
            depois = texto[mcontrole.end():]
            mcorpo = re.search(abertura, depois, re.I)
            if mcorpo:
                corpo_inicio = mcontrole.end() + mcorpo.start()
        if corpo_inicio is None:
            raise ValueError('Início do corpo não identificado')
    prioridade = 'Normal'
    mp = re.search(r'(?im)^\s*Prioridade\s*\n\s*([^\n]+)', primeira)
    if mp:
        prioridade = mp.group(1).strip()
    # Identifica obrigatoriamente o caráter do documento.
    mc = re.search(
        r'(?im)^[ \t]*Car[aá]ter\s*:?[ \t]*\n[ \t]*([^\n]+)',
        primeira
    )

    if not mc:
        raise ValueError(
            'Caráter não identificado. Revisão obrigatória.'
        )

    carater = mc.group(1).strip()

    # Normaliza apenas classificações explicitamente reconhecidas.
    if carater.casefold() in ('não classificado', 'nao classificado'):
        carater = 'Ostensivo'

    # Impede que classificações desconhecidas sejam exportadas.
    if carater.casefold() not in ('ostensivo', 'reservado'):
        raise ValueError(
            'Classificação não reconhecida. Revisão obrigatória.'
        )
    remetente = ''
    mrem = re.search(r'(?is)\bDe\s+(.+?)\s+para\s+(.+?)(?:\n|\bDistribui)', primeira)
    if mrem:
        remetente = ' '.join(mrem.group(1).split())
    if not remetente:
        raise ValueError('Remetente não identificado')
    remetente = _normalizar_remetente(remetente)

    pais, pasta = 'NA', 'NA'
    # Reuse original Eduardo dictionaries, with longest matches prioritized.
    partes = indice.split('.')
    for parte in partes:
        achados = [(k,v) for k,v in dicioDetecta.items() if re.search(r'\b'+re.escape(k)+r'\b', parte, re.I)]
        if achados:
            k, pais = max(achados, key=lambda item: len(item[0]))
            pasta = dicioPasta.get(pais, 'NA')
            break
    # Mantém páginas de continuação, mas retira rodapés de impressão e numeração.
    partes_limpas = []
    for _, pagina_texto in grupo:
        pagina_texto = re.split(r'(?m)^\s*Impresso em\s*$', pagina_texto, maxsplit=1)[0]
        partes_limpas.append(pagina_texto)
    texto_limpo = '\n'.join(partes_limpas)
    teor = _limpar(texto_limpo)
    # Remove o cabeçalho institucional do início do teor.
    teor = re.sub(
        r'(?is)^\s*Ministério\s+das\s*'
        r'Relações\s+Exteriores\s*'
        r'(?:Telegrama|Despacho\s+Telegráfico)\s*',
        '',
        teor
    ).strip()
    # Separa o destinatário do campo Distribuição.
    teor = re.sub(
        r'(?i)\b(SERE)\s*(Distribuição\s*:)',
        r'\1\n\2',
        teor
    )
    # Padroniza o remetente na primeira linha do teor.
    teor = re.sub(
        r'(?is)\bDe\s+.+?\s+para\b',
        lambda m: f'De {remetente} para',
        teor,
        count=1
    )
    corpo = _limpar(texto_limpo[corpo_inicio:])
    ref = re.search(r'(?im)^\s*(?:REF/ADIT|Refer[eê]ncias?)\s*[:=]\s*(.+)$', texto)
    refdoc = ref.group(1).strip() if ref else 'NA'
    processos = re.findall(r'\b\d{5}\.\d{6}/\d{4}-\d{2}\b', texto)
    instrucoes = 'Sim' if re.search(r'\bcumpr(?:i|o|e)\s+instru(?:ç|c)(?:ões|oes|ão|ao)\b', corpo, re.I) else 'Não'

    data_hora = data.strftime('%Y-%m-%dT%H:%M:%SZ')
    ano = data.year
    documento = f'TEL {int(numero)}/{ano}/{remetente}'
    return [data_hora, data.date(), 'TEL', int(numero), ano, remetente, documento,
            indice or 'NA', prioridade, carater, distribuicao, primeira_dist,
            redistribuicao, primeira_redist, refdoc, processos[0] if processos else 'NA',
            teor, corpo, resumo, pais, pasta, instrucoes]


def salvar_reservados(reservados, pasta_destino):
    os.makedirs(pasta_destino, exist_ok=True)

    for linha in reservados:
        numero = linha[3]
        ano = linha[4]
        remetente = linha[5]

        nome_remetente = re.sub(
            r'[^\w-]+', '_', str(remetente)
        ).strip('_')

        nome_base = f"TEL_{numero}_{ano}_{nome_remetente}"
        caminho = os.path.join(pasta_destino, nome_base + ".txt")

        contador = 2
        while os.path.exists(caminho):
            caminho = os.path.join(
                pasta_destino,
                f"{nome_base}_{contador}.txt"
            )
            contador += 1

        with open(caminho, "x", encoding="utf-8-sig") as arquivo:
            arquivo.write(f"Documento: {linha[6]}\n")
            arquivo.write(f"Remetente: {remetente}\n")
            arquivo.write(f"Caráter: {linha[9]}\n")
            arquivo.write(f"Índice: {linha[7]}\n")
            arquivo.write(f"Distribuição: {linha[10]}\n")
            arquivo.write(f"Redistribuição: {linha[12]}\n")
            arquivo.write(f"Resumo: {linha[18]}\n\n")
            arquivo.write("===== TEXTO INTEGRAL =====\n\n")
            arquivo.write(str(linha[16]))


def Extracao(filepath, geraCsv=0, geraExcel=1, DPAgro=1):
    dicioDetecta = {'Afeganistão': 'Afeganistão', 'África do Sul': 'África do Sul', 'ALADI': 'aladi', 'Albânia': 'Albânia', 'Alemanha': 'Alemanha', 'Andorra': 'Andorra', 'Angola': 'Angola', 'ANGUILA': 'ANGUILA', 'Antígua e Barbuda': 'Antígua e Barbuda', 'Arábia Saudita': 'Arábia Saudita', 'Argélia': 'Argélia', 'Argentina': 'Argentina', 'Armênia': 'Armênia', 'Aruba': 'Aruba', 'Austrália': 'Austrália', 'Áustria': 'Áustria', 'Azerbaijão': 'Azerbaijão', 'Bahamas': 'Bahamas', 'Bahrein': 'Bahrein', 'Bangladesh': 'Bangladesh', 'Barbados': 'Barbados', 'Belarus': 'Belarus', 'Bélgica': 'Bélgica', 'Belize': 'Belize', 'Benin': 'Benin', 'BERMUDA': 'BERMUDA', 'Bolívia': 'Bolívia', 'BONAIRE, SINT EUSTATIUS E SABA': 'BONAIRE, SINT EUSTATIUS E SABA', 'Bósnia e Herzegovina': 'Bósnia e Herzegovina', 'Botsuana': 'Botsuana', 'Brunei': 'Brunei', 'Bulgária': 'Bulgária', 'Burkina Faso': 'Burkina Faso', 'Burundi': 'Burundi', 'Butão': 'Butão', 'Cabo Verde': 'Cabo Verde', 'Camboja': 'Camboja', 'Cameroun (Camarões)': 'Cameroun (Camarões)', 'Cameroun': 'Cameroun (Camarões)', 'Canadá': 'Canadá', 'CARICOM': 'CARICOM', 'Catar': 'Catar', 'Cazaquistão': 'Cazaquistão', 'CDB': 'CDB', 'CEEA': 'CEEA', 'CFC/FCPB': 'CFC/FCPB', 'Chade': 'Chade', 'Chile': 'Chile', 'China': 'China', 'Chipre': 'Chipre', 'CIPV': 'CIPV', 'Codex Alimentarius': 'Codex Alimentarius', 'COI': 'COI', 'Colômbia': 'Colômbia', 'Comores': 'Comores', 'Congo': 'Congo', 'Coreia do Norte': 'Coreia do Norte', 'Coreia do Sul': 'Coreia do Sul', 'Costa Rica': 'Costa Rica', "Côte D'Ivoire (Costa do Marfim)": "Côte D'Ivoire (Costa do Marfim)", "Côte D'Ivoire": "Côte D'Ivoire (Costa do Marfim)", 'Costa do Marfim': "Côte D'Ivoire (Costa do Marfim)", 'CPLP': 'cplp', 'Croácia': 'Croácia', 'Cuba': 'Cuba', 'CURAÇAO': 'CURAÇAO', 'Dinamarca': 'Dinamarca', 'Djibouti (Djibuti)': 'Djibouti (Djibuti)', 'Djibouti': 'Djibouti (Djibuti)', 'Djibuti': 'Djibouti (Djibuti)', 'Dominica': 'Dominica', 'Egito': 'Egito', 'El Salvador': 'El Salvador', 'Emirados Árabes': 'Emirados Árabes', 'Emirados Árabes Unidos': 'Emirados Árabes', 'EAU': 'Emirados Árabes', 'Equador': 'Equador', 'Eritreia': 'Eritreia', 'Eslováquia': 'Eslováquia', 'Eslovênia': 'Eslovênia', 'Espanha': 'Espanha', 'Estados Unidos': 'Estados Unidos', 'EUA': 'Estados Unidos', 'Estônia': 'Estônia', 'Etiópia': 'Etiópia', 'FAO': 'FAO', 'Fiji': 'Fiji', 'Filipinas': 'Filipinas', 'Finlândia': 'Finlândia', 'França': 'França', 'Gabão': 'Gabão', 'Gâmbia': 'Gâmbia', 'Gana': 'Gana', 'Geórgia': 'Geórgia', 'GEÓRGIA DO SUL E AS ILHAS SANDWICH': 'GEÓRGIA DO SUL E AS ILHAS SANDWICH', 'GIBRALTAR': 'GIBRALTAR', 'Granada': 'Granada', 'Grécia': 'Grécia', 'GROENLÂNDIA': 'GROENLÂNDIA', 'GUADALUPE': 'GUADALUPE', 'GUAM': 'GUAM', 'Guatemala': 'Guatemala', 'GUERNSEY': 'GUERNSEY', 'Guiana': 'Guiana', 'GUIANA FRANCESA': 'GUIANA FRANCESA', 'Guiné Equatorial': 'Guiné Equatorial', 'Guiné-Bissau': 'Guiné-Bissau', 'Guiné-Conacri': 'Guiné-Conacri', 'Guiné': 'Guiné-Conacri', 'Haiti': 'Haiti', 'Honduras': 'Honduras', 'Hong Kong': 'Hong Kong', 'Hungria': 'Hungria', 'ICAC': 'ICAC', 'Iêmen': 'Iêmen', 'ILHA DE BOUVET': 'ILHA DE BOUVET', 'ILHA DE MAN': 'ILHA DE MAN', 'ILHA DO NATAL': 'ILHA DO NATAL', 'ILHA NORFOLK': 'ILHA NORFOLK', 'ILHAS CAYMAN': 'ILHAS CAYMAN', 'ILHAS COCOS': 'ILHAS COCOS', 'ILHAS COOK': 'ILHAS COOK', 'ILHAS DE ÅLAND': 'ILHAS DE ÅLAND', 'ILHAS FAROE': 'ILHAS FAROE', 'ILHAS HEARD E ILHAS McDONALD': 'ILHAS HEARD E ILHAS McDONALD', 'ILHAS MALVINAS (FALKLAND)': 'ILHAS MALVINAS (FALKLAND)', 'ILHAS MARIANAS DO NORTE': 'ILHAS MARIANAS DO NORTE', 'Ilhas Marshall': 'Ilhas Marshall', 'ILHAS OUTONARES MENORES DOS ESTADOS UNIDOS': 'ILHAS OUTONARES MENORES DOS ESTADOS UNIDOS', 'Ilhas Salomão': 'Ilhas Salomão', 'ILHAS VIRGENS (BRITÂNICAS)': 'ILHAS VIRGENS (BRITÂNICAS)', 'ILHAS VIRGENS (EUA)': 'ILHAS VIRGENS (EUA)', 'Índia': 'Índia', 'Indonésia': 'Indonésia', 'Irã': 'Irã', 'Iraque': 'Iraque', 'Irlanda': 'Irlanda', 'Islândia': 'Islândia', 'Israel': 'Israel', 'Itália': 'Itália', 'Jamaica': 'Jamaica', 'Japão': 'Japão', 'JERSEY': 'JERSEY', 'Jordânia': 'Jordânia', 'Kiribati': 'Kiribati', 'Kuaite (Kuwait)': 'Kuaite (Kuwait)', 'Kuaite': 'Kuaite (Kuwait)', 'Kuwait': 'Kuaite (Kuwait)', 'Laos': 'Laos', 'Lesoto': 'Lesoto', 'Letônia': 'Letônia', 'Líbano': 'Líbano', 'Libéria': 'Libéria', 'Líbia': 'Líbia', 'Liechtenstein': 'Liechtenstein', 'Lituânia': 'Lituânia', 'Luxemburgo': 'Luxemburgo', 'MACAU': 'MACAU', 'Macedônia do Norte': 'Macedônia do Norte', 'Madagascar': 'Madagascar', 'Malásia': 'Malásia', 'Malauí (Malawi)': 'Malauí (Malawi)', 'Malauí': 'Malauí (Malawi)', 'Malawi': 'Malauí (Malawi)', 'Maldivas': 'Maldivas', 'Mali': 'Mali', 'Malta': 'Malta', 'Marrocos': 'Marrocos', 'MARTINICA': 'MARTINICA', 'Maurício': 'Maurício', 'Mauritânia': 'Mauritânia', 'MAYOTTE': 'MAYOTTE', 'MERCOSUL': 'MERCOSUL', 'México': 'México', 'Mianmar (Myanmar)': 'Mianmar (Myanmar)', 'Mianmar': 'Mianmar (Myanmar)', 'Myanmar': 'Mianmar (Myanmar)', 'Micronésia': 'Micronésia', 'Moçambique': 'Moçambique', 'Moldova (Moldávia)': 'Moldova (Moldávia)', 'Moldova': 'Moldova (Moldávia)', 'Moldávia': 'Moldova (Moldávia)', 'Mônaco': 'Mônaco', 'Mongólia': 'Mongólia', 'Montenegro': 'Montenegro', 'MONTSERRAT': 'MONTSERRAT', 'Namíbia': 'Namíbia', 'Nauru': 'Nauru', 'Nepal': 'Nepal', 'Nicarágua': 'Nicarágua', 'Níger': 'Níger', 'Nigéria': 'Nigéria', 'NIUE': 'NIUE', 'Noruega': 'Noruega', 'NOVA CALEDÔNIA': 'NOVA CALEDÔNIA', 'Nova Zelândia': 'Nova Zelândia', 'OCDE': 'OCDE', 'OEA': 'OEA', 'OIAçúcar': 'OIAçúcar', 'Organização Internacional do Açúcar': 'OIAçúcar', 'OICacau/ICCO': 'OICacau/ICCO', 'OICacau': 'OICacau/ICCO', 'ICCO': 'OICacau/ICCO', 'OICafé': 'OICafé', 'Organização Internacional do Café': 'OICafé', 'OIE': 'OIE', 'OIV': 'OIV', 'Omã': 'Omã', 'OMC': 'OMC', 'OMS': 'OMS', 'ONU': 'ONU', 'Nações Unidas': 'ONU', 'Países Baixos': 'Países Baixos', 'Palau': 'Palau', 'Palestina': 'Palestina', 'Panamá': 'Panamá', 'Papua Nova Guiné': 'Papua Nova Guiné', 'Paquistão': 'Paquistão', 'Paraguai': 'Paraguai', 'Peru': 'Peru', 'PITCAIRN': 'PITCAIRN', 'POLINÉSIA FRANCESA': 'POLINÉSIA FRANCESA', 'Polônia': 'Polônia', 'PORTO RICO': 'PORTO RICO', 'Portugal': 'Portugal', 'Quênia': 'Quênia', 'Quirguistão': 'Quirguistão', 'Reino Unido': 'Reino Unido', 'Rep. Centro-Africana': 'Rep. Centro-Africana', 'Rep. Dem. do Congo': 'Rep. Dem. do Congo', 'República Dominicana': 'República Dominicana', 'Rep. Dom.': 'República Dominicana', 'RepDom': 'República Dominicana', 'República Tcheca': 'República Tcheca', 'RÉUNION': 'RÉUNION', 'Romênia': 'Romênia', 'Ruanda': 'Ruanda', 'Rússia': 'Rússia', 'SAARA OCIDENTAL': 'SAARA OCIDENTAL', 'SAINT BARTHÉLEMY': 'SAINT BARTHÉLEMY', 'SAINT HELENA, ASCENSION E TRISTAN DA CUNHA': 'SAINT HELENA, ASCENSION E TRISTAN DA CUNHA', 'Samoa': 'Samoa', 'SAMOA AMERICANA': 'SAMOA AMERICANA', 'San Marino': 'San Marino', 'Santa Lúcia': 'Santa Lúcia', 'Santa Sé (Vaticano)': 'Santa Sé (Vaticano)', 'Santa Sé': 'Santa Sé (Vaticano)', 'Vaticano': 'Santa Sé (Vaticano)', 'São Cristóvão e Névis': 'São Cristóvão e Névis', 'SÃO MARTINHO (PARTE FRANCESA)': 'SÃO MARTINHO (PARTE FRANCESA)', 'SÃO PIERRE E MIQUELON': 'SÃO PIERRE E MIQUELON', 'São Tomé e Principe': 'São Tomé e Principe', 'São Vicente e Granadinas': 'São Vicente e Granadinas', 'Seichelles (Seychelles)': 'Seichelles (Seychelles)', 'Seichelles': 'Seichelles (Seychelles)', 'Seychelles': 'Seichelles (Seychelles)', 'Seicheles': 'Seichelles (Seychelles)', 'Senegal': 'Senegal', 'Serra Leoa': 'Serra Leoa', 'Sérvia': 'Sérvia', 'Singapura (Cingapura)': 'Singapura (Cingapura)', 'Singapura': 'Singapura (Cingapura)', 'Cingapura': 'Singapura (Cingapura)', 'SINT MAARTEN (PARTE HOLANDESA)': 'SINT MAARTEN (PARTE HOLANDESA)', 'Síria': 'Síria', 'Somália': 'Somália', 'Sri Lanka': 'Sri Lanka', 'Suazilândia': 'Suazilândia', 'Sudão': 'Sudão', 'Sudão do Sul': 'Sudão do Sul', 'Suécia': 'Suécia', 'Suíça': 'Suíça', 'Suriname': 'Suriname', 'SVALBARD E JAN MAYEN': 'SVALBARD E JAN MAYEN', 'Tadjiquistão': 'Tadjiquistão', 'Tailândia': 'Tailândia', 'Taiwan': 'Taiwan', 'Tanzânia': 'Tanzânia', 'TERRITÓRIO OCEANO BRITÂNICO (THE)': 'TERRITÓRIO OCEANO BRITÂNICO (THE)', 'TERRITÓRIOS DO SUL FRANCÊS': 'TERRITÓRIOS DO SUL FRANCÊS', 'Timor-Leste (Timor Leste)': 'Timor-Leste (Timor Leste)', 'Timor-Leste': 'Timor-Leste (Timor Leste)', 'Timor Leste': 'Timor-Leste (Timor Leste)', 'Togo': 'Togo', 'TOKELAU': 'TOKELAU', 'Tonga': 'Tonga', 'Trinidad e Tobago': 'Trinidad e Tobago', 'Tunísia': 'Tunísia', 'Turcomenistão': 'Turcomenistão', 'TURKS E CAICOS ISLANDS': 'TURKS E CAICOS ISLANDS', 'Turquia': 'Turquia', 'Tuvalu': 'Tuvalu', 'Ucrânia': 'Ucrânia', 'Uganda': 'Uganda', 'União Europeia': 'União Europeia', 'UE': 'União Europeia', 'Uruguai': 'Uruguai', 'Uzbequistão': 'Uzbequistão', 'Vanuatu': 'Vanuatu', 'VÁRIOS PAÍSES': 'VÁRIOS PAÍSES', 'Venezuela': 'Venezuela', 'Vietnã': 'Vietnã', 'WALLIS E FUTUNA': 'WALLIS E FUTUNA', 'Zâmbia': 'Zâmbia', 'Zimbábue': 'Zimbábue'}
    dicioPasta = {'Afeganistão': 'afeganistao', 'África do Sul': 'africa_do_sul', 'aladi': 'aladi', 'Albânia': 'albania', 'Alemanha': 'alemanha', 'Andorra': 'andorra', 'Angola': 'angola', 'ANGUILA': 'anguila', 'Antígua e Barbuda': 'antigua_e_barbuda', 'Arábia Saudita': 'arabia_saudita', 'Argélia': 'argelia', 'Argentina': 'argentina', 'Armênia': 'armenia', 'Aruba': 'aruba', 'Austrália': 'australia', 'Áustria': 'austria', 'Azerbaijão': 'azerbaijao', 'Bahamas': 'bahamas', 'Bahrein': 'bahrein', 'Bangladesh': 'bangladesh', 'Barbados': 'barbados', 'Belarus': 'belarus', 'Bélgica': 'belgica', 'Belize': 'belize', 'Benin': 'benin', 'BERMUDA': 'bermuda', 'Bolívia': 'bolivia', 'BONAIRE, SINT EUSTATIUS E SABA': 'bonaire_sint_eustatius_e_saba', 'Bósnia e Herzegovina': 'bosnia_e_herzegovina', 'Botsuana': 'botsuana', 'Brunei': 'brunei', 'Bulgária': 'bulgaria', 'Burkina Faso': 'burkina_faso', 'Burundi': 'burundi', 'Butão': 'butao', 'Cabo Verde': 'cabo_verde', 'Camboja': 'camboja', 'Cameroun (Camarões)': 'cameroun_camaroes', 'Canadá': 'canada', 'CARICOM': 'varios_paises', 'Catar': 'catar', 'Cazaquistão': 'cazaquistao', 'CDB': 'cdb', 'CEEA': 'ceea', 'CFC/FCPB': 'cfcfcpb', 'Chade': 'chade', 'Chile': 'chile', 'China': 'china', 'Chipre': 'chipre', 'CIPV': 'cipv', 'Codex Alimentarius': 'codex_alimentarius', 'COI': 'coi', 'Colômbia': 'colombia', 'Comores': 'comores', 'Congo': 'congo', 'Coreia do Norte': 'coreia_do_norte', 'Coreia do Sul': 'coreia_do_sul', 'Costa Rica': 'costa_rica', "Côte D'Ivoire (Costa do Marfim)": 'cote_divoire_costa_do_marfim', 'cplp': 'cplp', 'Croácia': 'croacia', 'Cuba': 'cuba', 'CURAÇAO': 'curacao', 'Dinamarca': 'dinamarca', 'Djibouti (Djibuti)': 'djibouti_djibuti', 'Dominica': 'dominica', 'Egito': 'egito', 'El Salvador': 'el_salvador', 'Emirados Árabes': 'emirados_arabes', 'Equador': 'equador', 'Eritreia': 'eritreia', 'Eslováquia': 'eslovaquia', 'Eslovênia': 'eslovenia', 'Espanha': 'espanha', 'Estados Unidos': 'estados_unidos', 'Estônia': 'estonia', 'Etiópia': 'etiopia', 'FAO': 'fao', 'Fiji': 'fiji', 'Filipinas': 'filipinas', 'Finlândia': 'finlandia', 'França': 'franca', 'Gabão': 'gabao', 'Gâmbia': 'gambia', 'Gana': 'gana', 'Geórgia': 'georgia', 'GEÓRGIA DO SUL E AS ILHAS SANDWICH': 'georgia_do_sul_e_as_ilhas_sandwich', 'GIBRALTAR': 'gibraltar', 'Granada': 'granada', 'Grécia': 'grecia', 'GROENLÂNDIA': 'groenlandia', 'GUADALUPE': 'guadalupe', 'GUAM': 'guam', 'Guatemala': 'guatemala', 'GUERNSEY': 'guernsey', 'Guiana': 'guiana', 'GUIANA FRANCESA': 'guiana_francesa', 'Guiné Equatorial': 'guine_equatorial', 'Guiné-Bissau': 'guinebissau', 'Guiné-Conacri': 'guineconacri', 'Haiti': 'haiti', 'Honduras': 'honduras', 'Hong Kong': 'hong_kong', 'Hungria': 'hungria', 'ICAC': 'icac', 'Iêmen': 'iemen', 'ILHA DE BOUVET': 'ilha_de_bouvet', 'ILHA DE MAN': 'ilha_de_man', 'ILHA DO NATAL': 'ilha_do_natal', 'ILHA NORFOLK': 'ilha_norfolk', 'ILHAS CAYMAN': 'ilhas_cayman', 'ILHAS COCOS': 'ilhas_cocos', 'ILHAS COOK': 'ilhas_cook', 'ILHAS DE ÅLAND': 'ilhas_de_åland', 'ILHAS FAROE': 'ilhas_faroe', 'ILHAS HEARD E ILHAS McDONALD': 'ilhas_heard_e_ilhas_mcdonald', 'ILHAS MALVINAS (FALKLAND)': 'ilhas_malvinas_falkland', 'ILHAS MARIANAS DO NORTE': 'ilhas_marianas_do_norte', 'Ilhas Marshall': 'ilhas_marshall', 'ILHAS OUTONARES MENORES DOS ESTADOS UNIDOS': 'ilhas_outonares_menores_dos_estados_unidos', 'Ilhas Salomão': 'ilhas_salomao', 'ILHAS VIRGENS (BRITÂNICAS)': 'ilhas_virgens_britanicas', 'ILHAS VIRGENS (EUA)': 'ilhas_virgens_eua', 'Índia': 'india', 'Indonésia': 'indonesia', 'Irã': 'ira', 'Iraque': 'iraque', 'Irlanda': 'irlanda', 'Islândia': 'islandia', 'Israel': 'israel', 'Itália': 'italia', 'Jamaica': 'jamaica', 'Japão': 'japao', 'JERSEY': 'jersey', 'Jordânia': 'jordania', 'Kiribati': 'kiribati', 'Kuaite (Kuwait)': 'kuaite_kuwait', 'Laos': 'laos', 'Lesoto': 'lesoto', 'Letônia': 'letonia', 'Líbano': 'libano', 'Libéria': 'liberia', 'Líbia': 'libia', 'Liechtenstein': 'liechtenstein', 'Lituânia': 'lituania', 'Luxemburgo': 'luxemburgo', 'MACAU': 'macau', 'Macedônia do Norte': 'macedonia_do_norte', 'Madagascar': 'madagascar', 'Malásia': 'malasia', 'Malauí (Malawi)': 'malaui_malawi', 'Maldivas': 'maldivas', 'Mali': 'mali', 'Malta': 'malta', 'Marrocos': 'marrocos', 'MARTINICA': 'martinica', 'Maurício': 'mauricio', 'Mauritânia': 'mauritania', 'MAYOTTE': 'mayotte', 'MERCOSUL': 'mercosul', 'México': 'mexico', 'Mianmar (Myanmar)': 'mianmar_myanmar', 'Micronésia': 'micronesia', 'Moçambique': 'mocambique', 'Moldova (Moldávia)': 'moldova_moldavia', 'Mônaco': 'monaco', 'Mongólia': 'mongolia', 'Montenegro': 'montenegro', 'MONTSERRAT': 'montserrat', 'Namíbia': 'namibia', 'Nauru': 'nauru', 'Nepal': 'nepal', 'Nicarágua': 'nicaragua', 'Níger': 'niger', 'Nigéria': 'nigeria', 'NIUE': 'niue', 'Noruega': 'noruega', 'NOVA CALEDÔNIA': 'nova_caledonia', 'Nova Zelândia': 'nova_zelandia', 'OCDE': 'ocde', 'OEA': 'oea', 'OIAçúcar': 'oiacucar', 'OICacau/ICCO': 'oicacauicco', 'OICafé': 'oicafe', 'OIE': 'oie', 'OIV': 'oiv', 'Omã': 'oma', 'OMC': 'omc', 'OMS': 'oms', 'ONU': 'onu', 'Países Baixos': 'paises_baixos', 'Palau': 'palau', 'Palestina': 'palestina', 'Panamá': 'panama', 'Papua Nova Guiné': 'papua_nova_guine', 'Paquistão': 'paquistao', 'Paraguai': 'paraguai', 'Peru': 'peru', 'PITCAIRN': 'pitcairn', 'POLINÉSIA FRANCESA': 'polinesia_francesa', 'Polônia': 'polonia', 'PORTO RICO': 'porto_rico', 'Portugal': 'portugal', 'Quênia': 'quenia', 'Quirguistão': 'quirguistao', 'Reino Unido': 'reino_unido', 'Rep. Centro-Africana': 'rep_centroafricana', 'Rep. Dem. do Congo': 'rep_dem_do_congo', 'República Dominicana': 'republica_dominicana', 'República Tcheca': 'republica_tcheca', 'RÉUNION': 'reunion', 'Romênia': 'romenia', 'Ruanda': 'ruanda', 'Rússia': 'russia', 'SAARA OCIDENTAL': 'saara_ocidental', 'SAINT BARTHÉLEMY': 'saint_barthelemy', 'SAINT HELENA, ASCENSION E TRISTAN DA CUNHA': 'saint_helena_ascension_e_tristan_da_cunha', 'Samoa': 'samoa', 'SAMOA AMERICANA': 'samoa_americana', 'San Marino': 'san_marino', 'Santa Lúcia': 'santa_lucia', 'Santa Sé (Vaticano)': 'santa_se_vaticano', 'São Cristóvão e Névis': 'sao_cristovao_e_nevis', 'SÃO MARTINHO (PARTE FRANCESA)': 'sao_martinho_parte_francesa', 'SÃO PIERRE E MIQUELON': 'sao_pierre_e_miquelon', 'São Tomé e Principe': 'sao_tome_e_principe', 'São Vicente e Granadinas': 'sao_vicente_e_granadinas', 'Seichelles (Seychelles)': 'seichelles_seychelles', 'Senegal': 'senegal', 'Serra Leoa': 'serra_leoa', 'Sérvia': 'servia', 'Singapura (Cingapura)': 'singapura_cingapura', 'SINT MAARTEN (PARTE HOLANDESA)': 'sint_maarten_parte_holandesa', 'Síria': 'siria', 'Somália': 'somalia', 'Sri Lanka': 'sri_lanka', 'Suazilândia': 'suazilandia', 'Sudão': 'sudao', 'Sudão do Sul': 'sudao_do_sul', 'Suécia': 'suecia', 'Suíça': 'suica', 'Suriname': 'suriname', 'SVALBARD E JAN MAYEN': 'svalbard_e_jan_mayen', 'Tadjiquistão': 'tadjiquistao', 'Tailândia': 'tailandia', 'Taiwan': 'taiwan', 'Tanzânia': 'tanzania', 'TERRITÓRIO OCEANO BRITÂNICO (THE)': 'territorio_oceano_britanico_the', 'TERRITÓRIOS DO SUL FRANCÊS': 'territorios_do_sul_frances', 'Timor-Leste (Timor Leste)': 'timorleste_timor_leste', 'Togo': 'togo', 'TOKELAU': 'tokelau', 'Tonga': 'tonga', 'Trinidad e Tobago': 'trinidad_e_tobago', 'Tunísia': 'tunisia', 'Turcomenistão': 'turcomenistao', 'TURKS E CAICOS ISLANDS': 'turks_e_caicos_islands', 'Turquia': 'turquia', 'Tuvalu': 'tuvalu', 'Ucrânia': 'ucrania', 'Uganda': 'uganda', 'União Europeia': 'uniao_europeia', 'Uruguai': 'uruguai', 'Uzbequistão': 'uzbequistao', 'Vanuatu': 'vanuatu', 'VÁRIOS PAÍSES': 'varios_paises', 'Venezuela': 'venezuela', 'Vietnã': 'vietna', 'WALLIS E FUTUNA': 'wallis_e_futuna', 'Zâmbia': 'zambia', 'Zimbábue': 'zimbabue'}
    dados = []
    reservados = []
    erros = []
    with open(filepath, 'rb') as f:
        leitor = PyPDF2.PdfReader(f)
        grupos, ignoradas = _grupos(leitor)
    if ignoradas:
        erros.append(f'Páginas sem cabeçalho reconhecido antes do primeiro documento: {ignoradas}')
    if not grupos:
        raise ValueError('Nenhum início de telegrama reconhecido. Nenhum arquivo foi gerado.')
    for grupo in grupos:
        paginas = [p for p,_ in grupo]
        try:
            linha = _extrair_grupo(grupo, dicioDetecta, dicioPasta, bool(DPAgro))
            if linha is not None:
                if str(linha[9]).strip().casefold() == 'reservado':
                    reservados.append(linha)
                else:
                    dados.append(linha)
        except Exception as e:
            erros.append(f'Páginas {paginas}: {e}')
    if erros:
        log = os.path.join(os.path.expanduser('~'), 'Downloads', 'COLEÇÃO_REVISAO.txt')
        with open(log, 'w', encoding='utf-8') as f:
            f.write('\n'.join(erros))
        print('ATENÇÃO: Há registros para revisão em', log)
        print('Para evitar importação incompleta, os arquivos COLEÇÃO NÃO foram gerados.')
        return
    if not dados and not reservados:
        print('Nenhum telegrama elegível encontrado.')
        return
    if geraExcel and dados:
        gerarExcel(dados)

    if reservados:
        pasta_reservados = os.path.join(
            os.path.expanduser("~"),
            "Downloads",
            "COLEÇÃO_RESERVADOS"
        )

        salvar_reservados(reservados, pasta_reservados)

        print(
            f"{len(reservados)} arquivo(s) reservado(s) "
            f"salvo(s) em: {pasta_reservados}"
        )
    if geraCsv:
        gerarCsv(dados)
    print(f'{len(grupos)} telegramas identificados; {len(dados)} selecionados.')
    print('Confira o resultado antes de importar ao SharePoint.')


if __name__ == '__main__':
    from tkinter import Tk, filedialog
    raiz = Tk()
    raiz.withdraw()
    arquivo = filedialog.askopenfilename(title='Selecione a coleção PDF', filetypes=[('PDF', '*.pdf')])
    raiz.destroy()
    if arquivo:
        Extracao(arquivo, geraCsv=0, geraExcel=1, DPAgro=1)
    else:
        print('Nenhum PDF selecionado.')