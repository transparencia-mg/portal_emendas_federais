"""
Prepara as planilhas do painel de Emendas Federais (não envia ao GitHub).

Fica na pasta scripts do repositório. Normalmente é chamado pelo atualizar.py
(na raiz), que também atualiza os links e envia tudo ao GitHub. Para rodar só esta etapa:

    python scripts/atualizar_bases.py

O que o script faz, nesta ordem:

 1. Lê upload/Dados Emendas - ATUALIZADO <data>.xlsx (a data no nome pode variar), se existir:
        1ª aba                          -> upload/dados_gerais_emendas.xlsx
        EXEC_TRANSFERÊNCIAS_ESPECIAIS   -> upload/execucao_transferencias_especiais_pix.xlsx
        PLANO_TRANSFERÊNCIAS_ESPECIAIS  -> upload/plano_execucao_emendas_pix.xlsx
 2. Monta a LISTA DE CÓDIGOS SIAFI DA CONSULTA, a partir da coluna CÓDIGO SIAFI de
    dados_gerais_emendas (a nova, do passo 1, ou a que já está na pasta upload).
 3. Lê upload/Emendas_Federais.xlsx (aceita também EMENDASFEDERAIS.xlsx / EMENDAS_FEDERAIS.xlsx),
    que traz a base COMPLETA do SIAFI. Exclui a primeira linha e a primeira coluna de cada aba,
    MANTÉM SÓ AS LINHAS CUJO CÓDIGO SIAFI ESTÁ NA LISTA DA CONSULTA e grava:
        datas        -> datas.xlsx                 (raiz do repositório)
        pagamento    -> upload/pagamentos.xlsx
        pagamentoRP  -> upload/pagamentosrp.xlsx
 4. Confere se cada arquivo tem as colunas que o painel usa. Se faltar alguma, para
    ANTES de gravar qualquer arquivo e de apagar os originais.
 5. Apaga os arquivos de origem
    (quando chamado pelo atualizar.py, só depois que a atualização dos links também der certo).

Se uma aba não tiver nenhuma linha da consulta (ex.: coluna CODIGO SIAFI vazia na extração),
o arquivo atual NÃO é sobrescrito e aparece um aviso no final.

Não é preciso rodar as duas partes juntas: se só um dos arquivos de origem estiver na
pasta, o script processa só ele.
"""
import re
import sys
import unicodedata
import warnings
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


# =====================================================
# CONFIGURAÇÃO
# =====================================================

BASE = Path(__file__).resolve().parent.parent   # raiz do repositório (este arquivo fica em scripts/)
PASTA_UPLOAD = BASE / "upload"

# Arquivos de origem (procurados na pasta upload e, se não estiverem lá, na raiz).
# O nome é comparado sem acento, maiúsculas, espaços, "_" ou "-":
#   Emendas_Federais.xlsx, EMENDASFEDERAIS.xlsx, EMENDAS_FEDERAIS.xlsx, Emendas Federais.xlsx -> aceitos
NOME_EMENDAS_FEDERAIS = "EMENDASFEDERAIS"
PREFIXO_DADOS_EMENDAS = "DADOSEMENDASATUALIZADO"     # "Dados Emendas - ATUALIZADO 21-09-2026.xlsx"

APAGAR_ORIGINAIS = True       # apaga os arquivos de origem ao final

# ---- Filtro pelos códigos SIAFI da consulta ----
FILTRAR_PELA_CONSULTA = True  # False = grava a base completa, sem filtro (não recomendado)
# Além de dados_gerais_emendas, considerar também os Nº SIAFI do Plano de Ação
# (Transferências Especiais que ainda não estão em Emendas Geral)?
INCLUIR_SIAFI_DO_PLANO = False

# Segurança: se a primeira linha/coluna das abas de Emendas_Federais tiver dados,
# o script para (em vez de apagar informação). Troque para True para excluir mesmo assim.
EXCLUIR_MESMO_COM_DADOS = False

# Abas de Emendas_Federais.xlsx -> arquivo de saída (filtradas pela consulta)
ABAS_EMENDAS_FEDERAIS = [
    ("datas",       BASE / "datas.xlsx"),
    ("pagamento",   PASTA_UPLOAD / "pagamentos.xlsx"),
    ("pagamentoRP", PASTA_UPLOAD / "pagamentosrp.xlsx"),
]
COLUNA_SIAFI_EMENDAS_FEDERAIS = "CODIGO SIAFI"

# Abas de "Dados Emendas - ATUALIZADO" -> arquivo de saída (gravadas como estão)
# (None = primeira aba da planilha, qualquer que seja o nome)
ARQ_DADOS_GERAIS = PASTA_UPLOAD / "dados_gerais_emendas.xlsx"
ARQ_PLANO = PASTA_UPLOAD / "plano_execucao_emendas_pix.xlsx"
ABAS_DADOS_EMENDAS = [
    (None,                             ARQ_DADOS_GERAIS),
    ("EXEC_TRANSFERÊNCIAS_ESPECIAIS",  PASTA_UPLOAD / "execucao_transferencias_especiais_pix.xlsx"),
    ("PLANO_TRANSFERÊNCIAS_ESPECIAIS", ARQ_PLANO),
]
COLUNA_SIAFI_DADOS_GERAIS = "CÓDIGO SIAFI"
COLUNA_SIAFI_PLANO = "Nº SIAFI"

# Colunas que o painel (index.html) precisa em cada arquivo.
# Os nomes são comparados sem acento, sem maiúsculas e sem pontuação.
COLUNAS_OBRIGATORIAS = {
    "datas.xlsx": ["CODIGO SIAFI", "DATA INICIO", "DATA FIM"],
    "pagamentos.xlsx": ["CODIGO SIAFI", "NUMERO EMPENHO", "DATA EMPENHO", "CODIGO FONTE",
                        "VALOR EMPENHADO", "VALOR LIQUIDADO", "VALOR PAGO"],
    "pagamentosrp.xlsx": ["CODIGO SIAFI", "NUMERO EMPENHO", "DATA EMPENHO", "CODIGO FONTE",
                          "VALOR EMPENHADO", "VALOR CANCELADO RPP", "VALOR CANCELADO RPNP",
                          "VALOR PAGO RPP", "VALOR PAGO RPNP"],
    "dados_gerais_emendas.xlsx": ["CÓDIGO SIAFI", "TIPO DE INSTRUMENTO JURÍDICO", "VALOR REPASSADO"],
    "execucao_transferencias_especiais_pix.xlsx": ["Nº SIAFI", "Nº Empenho"],
    "plano_execucao_emendas_pix.xlsx": ["codigo emenda e parlamentar"],
}
# Colunas desejáveis: se faltarem, só aparece um aviso
# (a coluna Link de dados_gerais_emendas.xlsx é preenchida depois, pelo atualizar_links.py)
COLUNAS_RECOMENDADAS = {
    "plano_execucao_emendas_pix.xlsx": ["Nº SIAFI"],
}

# Avisos importantes acumulados na execução (o atualizar.py repete no final)
AVISOS = []


# =====================================================
# FUNÇÕES AUXILIARES
# =====================================================

class ErroProcessamento(Exception):
    pass


def normalizar(texto):
    """'Nº SIAFI' e 'n siafi' viram 'N SIAFI'; 'EXEC_TRANSFERÊNCIAS' vira 'EXEC TRANSFERENCIAS'."""
    s = unicodedata.normalize("NFD", str(texto or "")).encode("ascii", "ignore").decode()
    return " ".join(re.sub(r"[^A-Za-z0-9]+", " ", s).upper().split())


def normalizar_siafi(valor):
    """9287341, '9287341', 9287341.0 e ' 9287341 ' viram '9287341'."""
    if valor is None:
        return ""
    if isinstance(valor, float):
        if valor != valor:          # NaN
            return ""
        if valor.is_integer():
            valor = int(valor)
    s = re.sub(r"[.,]0+$", "", str(valor).strip())
    return re.sub(r"\D", "", s)


def avisar(msg):
    print(f"  AVISO: {msg}")
    AVISOS.append(msg)


def vazio(v):
    return v is None or (isinstance(v, str) and not v.strip())


def limpar_valor(v):
    """Números inteiros gravados como decimal (9241504.0) voltam a ser inteiros,
    para o SIAFI não virar '9241504,0' no CSV gerado pelo GitHub."""
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str):
        v = v.strip()
        return v if v else None
    return v


def fmt(n):
    return f"{n:,}".replace(",", ".")


def ler_tabela(ws, excluir_primeira_linha=False, excluir_primeira_coluna=False,
               coluna_chave=None, chaves=None):
    """Lê a aba linha a linha (sem carregar tudo na memória).

    Se 'chaves' for informado, mantém só as linhas cuja 'coluna_chave' está em 'chaves'.
    Retorna (cabecalho, dados, estatisticas)."""
    linhas_iter = ws.iter_rows(values_only=True)
    cabecalho_bruto, dados, n_lidas = None, [], 0
    removidas_fora, removidas_sem_chave, chaves_fora = 0, 0, set()
    idx_chave = None
    primeira = True

    for r in linhas_iter:
        r = list(r)
        if primeira:
            primeira = False
            if excluir_primeira_linha:
                if any(not vazio(v) for v in r) and not EXCLUIR_MESMO_COM_DADOS:
                    raise ErroProcessamento(
                        f"A primeira linha da aba '{ws.title}' tem dados: {[v for v in r if not vazio(v)][:5]}. "
                        "Confira a planilha (ou use EXCLUIR_MESMO_COM_DADOS = True).")
                continue
        if excluir_primeira_coluna and r:
            if not vazio(r[0]) and not EXCLUIR_MESMO_COM_DADOS:
                raise ErroProcessamento(
                    f"A primeira coluna da aba '{ws.title}' tem dados (ex.: {r[0]!r}). "
                    "Confira a planilha (ou use EXCLUIR_MESMO_COM_DADOS = True).")
            r = r[1:]
        if not any(not vazio(v) for v in r):
            continue                                  # linha totalmente vazia

        if cabecalho_bruto is None:                   # primeira linha com conteúdo = cabeçalho
            cabecalho_bruto = r
            if coluna_chave is not None:
                nomes = [normalizar(c) for c in r]
                if normalizar(coluna_chave) not in nomes:
                    raise ErroProcessamento(
                        f"A aba '{ws.title}' não tem a coluna '{coluna_chave}'. Colunas: {[c for c in r if c]}")
                idx_chave = nomes.index(normalizar(coluna_chave))
            continue

        n_lidas += 1
        if chaves is not None:
            k = normalizar_siafi(r[idx_chave] if idx_chave < len(r) else None)
            if not k:
                removidas_sem_chave += 1
                continue
            if k not in chaves:
                removidas_fora += 1
                chaves_fora.add(k)
                continue
        dados.append(r)

    if cabecalho_bruto is None:
        raise ErroProcessamento(f"A aba '{ws.title}' está vazia.")

    # Remove colunas totalmente vazias (cabeçalho e dados vazios: colunas de formatação)
    largura = max([len(cabecalho_bruto)] + [len(r) for r in dados])
    cab = cabecalho_bruto + [None] * (largura - len(cabecalho_bruto))
    dados = [r + [None] * (largura - len(r)) for r in dados]
    manter = [c for c in range(largura) if not vazio(cab[c]) or any(not vazio(r[c]) for r in dados)]
    cab = [cab[c] for c in manter]
    dados = [[limpar_valor(r[c]) for c in manter] for r in dados]

    cabecalho = [str(v).strip() if not vazio(v) else "" for v in cab]
    sem_nome = [i + 1 for i, c in enumerate(cabecalho) if not c]
    if sem_nome:
        raise ErroProcessamento(f"A aba '{ws.title}' tem coluna(s) com dados mas sem cabeçalho (posição {sem_nome}).")
    repetidas = sorted({c for c in cabecalho if cabecalho.count(c) > 1})
    if repetidas:
        raise ErroProcessamento(f"A aba '{ws.title}' tem colunas com nome repetido: {repetidas}.")

    estat = {"lidas": n_lidas, "fora": removidas_fora, "sem_chave": removidas_sem_chave,
             "siafi_fora": len(chaves_fora),
             "siafi_mantidos": len(siafis_da_tabela(cabecalho, dados, coluna_chave)) if coluna_chave else 0}
    return cabecalho, dados, estat


def conferir_colunas(nome_arquivo, cabecalho):
    presentes = {normalizar(c) for c in cabecalho}
    faltando = [c for c in COLUNAS_OBRIGATORIAS.get(nome_arquivo, []) if normalizar(c) not in presentes]
    if faltando:
        raise ErroProcessamento(
            f"{nome_arquivo}: faltam colunas usadas pelo painel: {faltando}.\n"
            f"    Colunas encontradas: {cabecalho}")
    for c in COLUNAS_RECOMENDADAS.get(nome_arquivo, []):
        if normalizar(c) not in presentes:
            print(f"    AVISO: {nome_arquivo} não tem a coluna '{c}'.")


def gravar_xlsx(caminho, titulo_aba, cabecalho, dados):
    wb = Workbook()
    ws = wb.active
    ws.title = (titulo_aba or "Planilha1")[:31]
    ws.append(cabecalho)
    for linha in dados:
        ws.append(linha)
    # Datas com formato de data (sem hora), para leitura correta no painel e no CSV
    for col in ws.iter_cols(min_row=2):
        for cel in col:
            if isinstance(cel.value, datetime) and cel.value.time() == datetime.min.time():
                cel.number_format = "DD/MM/YYYY"
            elif isinstance(cel.value, date) and not isinstance(cel.value, datetime):
                cel.number_format = "DD/MM/YYYY"
    ws.freeze_panes = "A2"
    temporario = caminho.with_name(caminho.stem + ".tmp.xlsx")
    wb.save(temporario)
    temporario.replace(caminho)   # só substitui o arquivo antigo depois de gravar o novo inteiro


def achar_aba(wb, nome, arquivo):
    if nome is None:
        return wb.worksheets[0]
    alvo = normalizar(nome)
    for ws in wb.worksheets:
        if normalizar(ws.title) == alvo:
            return ws
    raise ErroProcessamento(f"Aba '{nome}' não encontrada em {arquivo}. Abas existentes: {wb.sheetnames}")


def nome_compacto(caminho):
    return normalizar(caminho.stem).replace(" ", "")


def achar_arquivo(teste, descricao):
    """Procura na pasta upload e depois na raiz um .xlsx cujo nome passa no 'teste'.
    Se houver vários, usa o mais recente."""
    for pasta in (PASTA_UPLOAD, BASE):
        achados = [p for p in pasta.glob("*.xlsx")
                   if not p.name.startswith("~$") and ".tmp" not in p.name and teste(nome_compacto(p))]
        if achados:
            achados.sort(key=lambda p: p.stat().st_mtime, reverse=True)
            if len(achados) > 1:
                print(f"  AVISO: {len(achados)} arquivos de {descricao}. Usando o mais recente: {achados[0].name}")
            return achados[0]
    return None


def abrir(origem):
    try:
        return load_workbook(origem, data_only=True, read_only=True)
    except PermissionError:
        raise ErroProcessamento(f"Não foi possível abrir {origem.name}. Feche o arquivo no Excel e rode de novo.")


def siafis_da_tabela(cabecalho, dados, coluna):
    nomes = [normalizar(c) for c in cabecalho]
    if normalizar(coluna) not in nomes:
        return set()
    i = nomes.index(normalizar(coluna))
    return {normalizar_siafi(r[i]) for r in dados} - {""}


def siafis_do_arquivo(caminho, coluna):
    """Lê os códigos SIAFI de um .xlsx já existente na pasta upload."""
    if not caminho.exists():
        return set()
    wb = abrir(caminho)
    try:
        cab, dados, _ = ler_tabela(wb.worksheets[0])
    finally:
        wb.close()
    return siafis_da_tabela(cab, dados, coluna)


# =====================================================
# ETAPAS
# =====================================================

def preparar_dados_emendas(origem):
    """Lê as abas de 'Dados Emendas - ATUALIZADO' (sem filtro). Retorna a lista a gravar."""
    print(f"\nLendo {origem.name}...")
    wb = abrir(origem)
    preparados = []
    try:
        for nome_aba, destino in ABAS_DADOS_EMENDAS:
            ws = achar_aba(wb, nome_aba, origem.name)
            cab, dados, _ = ler_tabela(ws)
            conferir_colunas(destino.name, cab)
            preparados.append({"titulo": ws.title, "destino": destino, "cab": cab, "dados": dados,
                               "info": f"{fmt(len(dados))} linhas, {len(cab)} colunas"})
    finally:
        wb.close()
    return preparados


def montar_consulta(preparados_dados):
    """Lista de códigos SIAFI da consulta: dados gerais (novo ou atual) [+ plano, se configurado]."""
    novo = {p["destino"]: p for p in preparados_dados}
    if ARQ_DADOS_GERAIS in novo:
        p = novo[ARQ_DADOS_GERAIS]
        consulta = siafis_da_tabela(p["cab"], p["dados"], COLUNA_SIAFI_DADOS_GERAIS)
        origem = f"{ARQ_DADOS_GERAIS.name} (novo)"
    else:
        consulta = siafis_do_arquivo(ARQ_DADOS_GERAIS, COLUNA_SIAFI_DADOS_GERAIS)
        origem = f"{ARQ_DADOS_GERAIS.name} (atual da pasta upload)"
    texto = f"{fmt(len(consulta))} códigos SIAFI em {origem}"

    if INCLUIR_SIAFI_DO_PLANO:
        if ARQ_PLANO in novo:
            p = novo[ARQ_PLANO]
            plano = siafis_da_tabela(p["cab"], p["dados"], COLUNA_SIAFI_PLANO)
        else:
            plano = siafis_do_arquivo(ARQ_PLANO, COLUNA_SIAFI_PLANO)
        extras = plano - consulta
        consulta |= plano
        texto += f" + {fmt(len(extras))} só do Plano de Ação"

    if not consulta:
        raise ErroProcessamento(
            f"Não foi possível montar a lista de códigos SIAFI da consulta: {ARQ_DADOS_GERAIS.name} "
            "não existe ou está sem a coluna CÓDIGO SIAFI. Sem essa lista, a base completa não é filtrada.")
    print(f"\nCódigos SIAFI da consulta: {texto}.")
    return consulta


def preparar_emendas_federais(origem, consulta):
    """Lê as abas da base completa e mantém só os códigos SIAFI da consulta."""
    print(f"\nLendo {origem.name} (base completa; pode levar alguns minutos)...")
    wb = abrir(origem)
    preparados = []
    try:
        for nome_aba, destino in ABAS_EMENDAS_FEDERAIS:
            ws = achar_aba(wb, nome_aba, origem.name)
            cab, dados, e = ler_tabela(ws, True, True, COLUNA_SIAFI_EMENDAS_FEDERAIS,
                                       consulta if FILTRAR_PELA_CONSULTA else None)
            conferir_colunas(destino.name, cab)
            info = f"{fmt(len(dados))} de {fmt(e['lidas'])} linhas, {e['siafi_mantidos']} SIAFI da consulta"
            if e["sem_chave"]:
                info += f"; {fmt(e['sem_chave'])} linhas sem código SIAFI descartadas"
            item = {"titulo": ws.title, "destino": destino, "cab": cab, "dados": dados, "info": info}

            if FILTRAR_PELA_CONSULTA and not dados:
                motivo = ("a coluna CODIGO SIAFI está vazia em todas as linhas"
                          if e["sem_chave"] == e["lidas"] else "nenhum código SIAFI da consulta foi encontrado")
                avisar(f"aba '{ws.title}' de {origem.name}: {motivo} ({fmt(e['lidas'])} linhas lidas). "
                       f"O arquivo {destino.relative_to(BASE)} NÃO foi alterado. Corrija a extração e rode de novo.")
                item["pular"] = True
            elif FILTRAR_PELA_CONSULTA and e["sem_chave"]:
                avisar(f"aba '{ws.title}': {fmt(e['sem_chave'])} linha(s) sem código SIAFI foram descartadas.")
            preparados.append(item)
    finally:
        wb.close()

    # Códigos da consulta sem nenhum empenho na base completa (informativo)
    pag = next((p for p in preparados if p["destino"].name == "pagamentos.xlsx" and not p.get("pular")), None)
    rp = next((p for p in preparados if p["destino"].name == "pagamentosrp.xlsx" and not p.get("pular")), None)
    if pag or rp:
        com_exec = set()
        for p in (pag, rp):
            if p:
                com_exec |= siafis_da_tabela(p["cab"], p["dados"], COLUNA_SIAFI_EMENDAS_FEDERAIS)
        print(f"  Códigos da consulta com execução: {fmt(len(com_exec))}; "
              f"sem nenhum empenho na base: {fmt(len(consulta - com_exec))} (o painel mostra o motivo).")
    return preparados


def gravar(preparados):
    gravados = []
    for p in preparados:
        local = p["destino"].relative_to(BASE)
        if p.get("pular"):
            print(f"  aba '{p['titulo']}' -> {local}  (MANTIDO o arquivo atual)")
            continue
        try:
            gravar_xlsx(p["destino"], p["titulo"], p["cab"], p["dados"])
        except PermissionError:
            raise ErroProcessamento(f"Não foi possível gravar {p['destino'].name}. Feche o arquivo no Excel e rode de novo.")
        print(f"  aba '{p['titulo']}' -> {local}  ({p['info']})")
        gravados.append(p["destino"])
    return gravados


# =====================================================
# EXECUÇÃO
# =====================================================

def localizar_origens():
    """Retorna (Emendas_Federais, Dados Emendas - ATUALIZADO); None para o que não existir."""
    if not PASTA_UPLOAD.is_dir():
        raise ErroProcessamento(f"Pasta upload não encontrada em {BASE}.")
    arq_federais = achar_arquivo(lambda n: n == NOME_EMENDAS_FEDERAIS, "Emendas_Federais")
    arq_dados = achar_arquivo(lambda n: n.startswith(PREFIXO_DADOS_EMENDAS), "Dados Emendas - ATUALIZADO")
    if not arq_federais:
        print("  Emendas_Federais.xlsx não encontrado: datas/pagamentos/pagamentosrp não serão atualizados.")
    if not arq_dados:
        print("  'Dados Emendas - ATUALIZADO' não encontrado: dados gerais/execução PIX/plano não serão atualizados.")
    return arq_federais, arq_dados


def executar():
    """Gera as planilhas. Retorna (arquivos_gerados, arquivos_de_origem).
    Só grava depois de ler e conferir TODAS as abas. Não apaga os originais:
    use apagar_originais() depois que tudo der certo."""
    AVISOS.clear()
    arq_federais, arq_dados = localizar_origens()

    preparados = []
    if arq_dados:
        preparados += preparar_dados_emendas(arq_dados)
    if arq_federais:
        consulta = montar_consulta(preparados) if FILTRAR_PELA_CONSULTA else None
        preparados += preparar_emendas_federais(arq_federais, consulta)

    gerados = []
    if preparados:
        print("\nGravando arquivos...")
        gerados = gravar(preparados)
    return gerados, [a for a in (arq_federais, arq_dados) if a]


def apagar_originais(origens):
    """Apaga os arquivos de origem. Retorna False se algum não pôde ser apagado."""
    ok = True
    for origem in origens:
        try:
            origem.unlink()
            print(f"  apagado: {origem.relative_to(BASE)}")
        except FileNotFoundError:
            pass
        except PermissionError:
            print(f"  ERRO: não foi possível apagar {origem.name} (está aberto no Excel?).")
            ok = False
    return ok


def imprimir_avisos():
    if AVISOS:
        print("\n" + "=" * 70)
        print("ATENÇÃO:")
        for a in AVISOS:
            print(f"  - {a}")
        print("=" * 70)


def main():
    print(f"Repositório: {BASE}")
    try:
        gerados, origens = executar()
    except ErroProcessamento as erro:
        print(f"\nERRO: {erro}")
        sys.exit("Processo interrompido. Nenhum arquivo foi gravado e os originais NÃO foram apagados.")
    if not origens:
        print("Nenhum arquivo de origem na pasta upload. Nada a fazer.")
        return
    if APAGAR_ORIGINAIS:
        print("\nApagando arquivos de origem...")
        apagar_originais(origens)
    imprimir_avisos()
    print("\nConcluído (sem envio ao GitHub; para enviar, use: python atualizar.py).")


if __name__ == "__main__":
    main()
