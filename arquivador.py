# -*- coding: utf-8 -*-
"""Arquivador v2: le os PDFs do scanner, da o nome certo e arquiva.
Painel de configuracao no navegador: http://localhost:8765
Uso:  pythonw arquivador.py          (painel + robo em segundo plano)
      python  arquivador.py --once   (processa a pasta uma vez e sai; para teste)
"""
import base64, datetime, difflib, filecmp, glob, hashlib, json, math, os, re, shutil, socket, subprocess, sys, tempfile, threading, time, traceback, unicodedata
import urllib.error, urllib.request, webbrowser, zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import pymupdf
from openpyxl import Workbook, load_workbook

VERSAO = "2.7"
ARQUIVOS_DO_PROGRAMA = ("arquivador.py", "painel.html", "LEIA-ME.txt", "arquivador.ico")
ORIGEM_PERMITIDA = os.environ.get("ARQUIVADOR_TESTE_ORIGEM") or "https://raw.githubusercontent.com/"
NASCIMENTO = datetime.date(2026, 12, 22)  # relogio antes disso esta errado
AQUI = os.path.dirname(os.path.abspath(__file__))
DADOS = os.path.join(AQUI, "dados")
os.makedirs(DADOS, exist_ok=True)
ARQ_CFG = os.path.join(DADOS, "config.json")
ARQ_VISTOS = os.path.join(DADOS, "vistos.json")
ARQ_CNPJ = os.path.join(DADOS, "cnpj_cache.json")
ARQ_COLAB = os.path.join(DADOS, "colaboradores.json")
ARQ_FILA = os.path.join(DADOS, "fila_log.json")
ARQ_ERROS = os.path.join(DADOS, "erros.txt")
ARQ_ATUALIZACAO = os.path.join(DADOS, "atualizacao.json")
EXTENSOES = (".pdf", ".jpg", ".jpeg", ".png", ".tif", ".tiff")
SIGLAS = ("PTE", "PAE", "PAD", "PMM", "PSD", "EMP", "MAQ", "CP", "CG", "CM", "CV", "DNC")
ESPERAS = (60, 300, 900, 1800)
SINAL_TORTO = 1
VOCAB = set("PARA COM QUE DATA NOME NAO POR UMA DOS DAS CLIENTE EQUIPAMENTO SERVICO EMPRESA ASSINATURA TOTAL VALOR NUMERO ENDERECO CNPJ "
            "MANAUS DESCRICAO TIPO LOCAL OBRA MODELO MARCA SERIE HORA INICIAL FINAL TECNICO RESPONSAVEL FONE CONTATO UNIDADE "
            "QUANTIDADE OBSERVACOES TELEFONE RUA CEP EMISSAO CODIGO PERIODO EMPREGADO FUNCAO SETOR MANUTENCAO RELATORIO PECAS ATIVIDADE".split())
PORTA = 8765
COLUNAS = ["Data e hora", "Arquivo original", "Tipo", "Nome novo", "Pasta de destino", "Leitura", "Situação", "Observação"]
MODELO_IA = "claude-haiku-5-5"
MESES = {"JANEIRO": 1, "FEVEREIRO": 2, "MARCO": 3, "ABRIL": 4, "MAIO": 5, "JUNHO": 6, "JULHO": 7, "AGOSTO": 8,
         "SETEMBRO": 9, "OUTUBRO": 10, "NOVEMBRO": 11, "DEZEMBRO": 12}

# tipo: (nome no log, subpasta, e documento de pessoal?)
TIPOS = {
    "nf": ("Nota fiscal", "NOTAS FISCAIS", False),
    "devolucao": ("Comprovante de devolução", "COMPROVANTES DE DEVOLUCAO", False),
    "rm": ("Relatório de manutenção", "RELATORIOS DE MANUTENCAO", False),
    "os": ("Ordem de serviço", "ORDENS DE SERVICO", False),
    "oleo": ("Certificado de óleo", "CERTIFICADOS DE OLEO", False),
    "icamento": ("Planejamento de içamento", "PLANEJAMENTOS DE ICAMENTO", False),
    "ddsms": ("DDSMS", "DDSMS", False),
    "prova": ("Prova de treinamento", "PROVAS DE TREINAMENTO", False),
    "certificados": ("Certificados de treinamento", "CERTIFICADOS DE TREINAMENTO", True),
    "ponto": ("Cartão de ponto", "CARTAO DE PONTO", True),
    "epi": ("Ficha de EPI", "FICHAS DE EPI", True),
    "atestado": ("Atestado médico", "ATESTADOS", True),
    "declaracao": ("Declaração de comparecimento", "DECLARACOES DE COMPARECIMENTO", True),
    "autorizacao": ("Autorização de entrada e saída", "AUTORIZACOES DE ENTRADA E SAIDA", True),
}

PADRAO = {"entrada": "", "destino": "", "planilha": "", "chave_api": "", "modo_teste": True, "ligado": False}
estado = {"ultimo_ciclo": "", "erro": "", "fila_log": [], "recentes": [], "erro_log": "", "erro_ia": "", "atualizacao": {}, "atualizando": False}
espera = {}    # arquivo -> [tentativas, quando tentar de novo, motivo]
medidas = {}   # arquivo -> (tamanho, data) na verificacao anterior: so le quando parou de mudar
trava = threading.RLock()
ocupado = threading.Lock()  # preso enquanto um ciclo de leitura esta em andamento
servidor = [None]


class Pendente(Exception):
    """Faltou alguma informacao: o documento vai para a pasta de pendentes com este motivo."""


class Adiar(Exception):
    """Falha passageira (internet, arquivo aberto, rede): deixa o arquivo na entrada e tenta de novo depois."""


def anotar_erro(onde):
    """Guarda o detalhe tecnico em dados/erros.txt, para suporte."""
    try:
        if os.path.exists(ARQ_ERROS) and os.path.getsize(ARQ_ERROS) > 500000:
            os.replace(ARQ_ERROS, ARQ_ERROS + ".antigo")
        with open(ARQ_ERROS, "a", encoding="utf-8") as f:
            f.write("%s v%s %s\n%s\n" % (datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S"), VERSAO, onde, traceback.format_exc()))
    except Exception:
        pass


def ler_json(caminho, padrao):
    for c in (caminho, caminho + ".bak"):  # se faltou luz no meio da gravacao, usa a copia anterior
        try:
            with open(c, encoding="utf-8-sig") as f:
                d = json.load(f)
            if isinstance(d, type(padrao)):
                return d
        except Exception:
            pass
    return padrao


def gravar_json(caminho, dado):
    with trava:
        tmp = caminho + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(dado, f, ensure_ascii=False, indent=1)
            f.flush()
            os.fsync(f.fileno())
        try:
            with open(caminho, encoding="utf-8-sig") as f:
                json.load(f)
            shutil.copyfile(caminho, caminho + ".bak")
        except Exception:
            pass
        for i in range(10):  # antivirus as vezes segura o arquivo por um instante
            try:
                os.replace(tmp, caminho)
                return
            except PermissionError:
                if i == 9:
                    raise
                time.sleep(0.2)


def config():
    c = dict(PADRAO)
    c.update(ler_json(ARQ_CFG, {}))
    if c["destino"] and not c["planilha"]:
        c["planilha"] = os.path.join(c["destino"], "LOG DO ARQUIVADOR.xlsx")
    elif c["planilha"] and os.path.isdir(c["planilha"]):  # a pessoa colou uma pasta
        c["planilha"] = os.path.join(c["planilha"], "LOG DO ARQUIVADOR.xlsx")
    elif c["planilha"] and not c["planilha"].lower().endswith(".xlsx"):
        c["planilha"] = os.path.splitext(c["planilha"])[0] + ".xlsx"
    return c


# ---------------------------------------------------------------- texto, datas e nomes
def plano(s):
    """Maiusculas sem acento, para comparar textos."""
    return "".join(c for c in unicodedata.normalize("NFD", s.upper()) if unicodedata.category(c) != "Mn")


def limpar(nome):
    nome = re.sub(r'[\\/:*?"<>|\[\]\x00-\x1f\x7f\ufffd]', " ", nome)
    return re.sub(r"\s+", " ", nome).strip(" .-,;")


def data_ok(dia, mes, ano, folga=2):
    """Devolve DD.MM.AAAA ou levanta Pendente se a data for impossivel ou fora do razoavel."""
    try:
        dia, mes, ano = int(dia), int(mes), int(ano)
        if ano < 100:
            ano += 2000
        d = datetime.date(ano, mes, dia)
    except Exception:
        raise Pendente("Data ilegível: %s/%s/%s" % (dia, mes, ano))
    hoje = datetime.date.today()
    if d > hoje + datetime.timedelta(days=folga) or d < hoje - datetime.timedelta(days=365 * 4):
        raise Pendente("Data fora do esperado: %s" % d.strftime("%d/%m/%Y"))
    return d.strftime("%d.%m.%Y")


def achar_data(texto, depois_de=None):
    """Primeira data do texto (DD/MM/AAAA ou 'DD de Mes de AAAA'), opcionalmente apos uma palavra."""
    t = plano(texto)
    if depois_de:
        i = t.find(plano(depois_de))
        if i < 0:
            return None
        t = t[i:]
    m1 = re.search(r"\b(\d{1,2})\s?/\s?(\d{1,2})\s?/\s?(\d{4})\b", t)
    m2 = re.search(r"\b(\d{1,2})\s+DE\s+([A-Z]{4,9})\s+DE\s+(\d{4})\b", t)
    if m2 and m2.group(2) in MESES and (not m1 or m2.start() < m1.start()):
        return data_ok(m2.group(1), MESES[m2.group(2)], m2.group(3))
    if m1:
        return data_ok(*m1.groups())
    return None


def todas_datas(texto):
    t, achadas = plano(texto), set()
    for d, m, a in re.findall(r"\b(\d{1,2})\s?/\s?(\d{1,2})\s?/\s?(\d{4})\b", t):
        achadas.add("%02d.%02d.%s" % (int(d), int(m), a))
    for d, m, a in re.findall(r"\b(\d{1,2})\s+DE\s+([A-Z]{4,9})\s+DE\s+(\d{4})\b", t):
        if m in MESES:
            achadas.add("%02d.%02d.%s" % (int(d), MESES[m], a))
    return achadas


def conferir_data(doc, pg, data):
    """A data tem de aparecer tambem na segunda leitura da pagina. Senao, um digito trocado passaria batido."""
    outras = todas_datas(doc.texto_conferencia(pg))
    if outras and data not in outras:
        raise Pendente("Data lida de dois jeitos (%s / %s): conferir" % (data, ", ".join(sorted(outras))[:60]))
    return data


def data_da_ia(valor):
    s = plano(str(valor or ""))
    m = re.search(r"(?<!\d)(\d{4})-(\d{1,2})-(\d{1,2})(?!\d)", s)  # a IA as vezes responde AAAA-MM-DD
    if m:
        return data_ok(m.group(3), m.group(2), m.group(1))
    m = re.search(r"(?<!\d)(\d{1,2})\s+DE\s+([A-Z]{4,9})\s+DE\s+(\d{4})(?!\d)", s)
    if m and m.group(2) in MESES:
        return data_ok(m.group(1), MESES[m.group(2)], m.group(3))
    m = re.search(r"(?<!\d)(\d{1,2})\s*[/.\- ]\s*(\d{1,2})\s*[/.\- ]\s*(\d{4}|\d{2})(?!\d)", s)
    if not m:
        raise Pendente("IA não leu a data")
    return data_ok(*m.groups())


def numero_impresso(doc, pg, cor, lido):
    """Numero carimbado em tinta colorida: a leitura pela cor e a da IA tem de concordar quando as duas existem."""
    pela_cor = doc.numero_colorido(pg, cor).lstrip("0")
    pela_ia = re.sub(r"\D", "", str(lido or "")).lstrip("0")
    if pela_cor and pela_ia and pela_cor != pela_ia:
        raise Pendente("Número lido de dois jeitos (%s / %s): conferir" % (pela_ia, pela_cor))
    numero = pela_cor or pela_ia
    if not 4 <= len(numero) <= 8:
        raise Pendente("Número do documento ilegível")
    return numero


def nome_pessoa(lido):
    """Confere o nome com a lista de colaboradores (vinda do cartao de ponto). Devolve (nome, observacao)."""
    nome = limpar(plano(str(lido or "")))
    nome = re.sub(r"[^A-Z ]", "", nome).strip()
    if len(nome.split()) < 2:
        raise Pendente("Nome da pessoa ilegível: '%s'" % lido)
    lista = ler_json(ARQ_COLAB, [])
    if nome in lista:
        return nome, ""
    perto = difflib.get_close_matches(nome, [x for x in lista if len(x.split()) == len(nome.split())], n=1, cutoff=0.9)
    if perto:
        return perto[0], "Nome ajustado pela lista de colaboradores (lido: %s)" % nome
    return nome, ("Nome fora da lista de colaboradores: conferir" if lista else "")


# ---------------------------------------------------------------- leitura das paginas
def vocabulario(texto):
    """Quantas palavras comuns de portugues a leitura tem: separa texto de verdade de rabisco (folha de cabeca para baixo)."""
    extra = plano(nome_empresa())
    return sum(1 for p in re.findall(r"[A-Z]+", plano(texto)) if p in VOCAB or p == extra)


def nome_empresa():
    """Vem da configuracao deste computador ou do nome da pasta de instalacao. Nunca fica escrito no programa."""
    nome = ler_json(ARQ_CFG, {}).get("empresa") or re.sub(r"(?i)^arquivador[ _-]*", "", os.path.basename(AQUI))
    return re.sub(r"[^\w .&-]", "", str(nome))[:40].strip()


def achar_tesseract():
    exe = shutil.which("tesseract")
    if exe:
        return exe
    for base in (os.environ.get("ProgramFiles", ""), os.environ.get("ProgramFiles(x86)", ""), os.environ.get("LOCALAPPDATA", "")):
        for sub in ("Tesseract-OCR", os.path.join("Programs", "Tesseract-OCR")):
            p = os.path.join(base, sub, "tesseract.exe")
            if base and os.path.exists(p):
                return p
    return None


def _tess(args, timeout=180):
    exe = achar_tesseract()
    if not exe:
        raise Adiar("leitor de texto (Tesseract) não encontrado")
    td = os.path.join(AQUI, "tessdata")
    if os.path.exists(os.path.join(td, "por.traineddata")):
        args = args + ["--tessdata-dir", td]
    flags = 0x08000000 if os.name == "nt" else 0  # sem janela preta no Windows
    r = subprocess.run([exe] + args, capture_output=True, timeout=timeout, creationflags=flags)
    return r.stdout.decode("utf-8", "replace")


class Documento:
    """Um PDF aberto: le paginas sob demanda, ja desvirando as que vieram deitadas ou de cabeca para baixo."""

    def __init__(self, caminho):
        with open(caminho, "rb") as f:  # le para a memoria: nao deixa o arquivo preso no Windows
            dados = f.read()
        self.marca = hashlib.sha1(dados).hexdigest()  # para saber se o arquivo mudou durante a leitura
        ext = os.path.splitext(caminho)[1].lower().lstrip(".")
        self.doc = pymupdf.open(stream=dados, filetype=ext)
        self.convertido = not self.doc.is_pdf
        self.reparado = bool(getattr(self.doc, "is_repaired", False))  # PDF chegou com defeito (pode estar incompleto)
        if self.convertido:  # scanner configurado para imagem: vira PDF
            self.doc = pymupdf.open(stream=self.doc.convert_to_pdf(), filetype="pdf")
        if self.doc.needs_pass:
            raise Pendente("PDF protegido por senha")
        self.n = len(self.doc)
        if not self.n:
            raise ValueError("PDF sem páginas")
        self.tmp = tempfile.mkdtemp(prefix="arq_")
        self._texto, self._conf, self._esparso, self.giro, self.torto = {}, {}, {}, {}, {}

    def fechar(self):
        self.doc.close()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _pix(self, i, dpi, cinza=True):
        maior = max(self.doc[i].rect.width, self.doc[i].rect.height, 1)
        dpi = min(dpi, 5200 * 72 / maior)  # pagina gigante nao pode travar o computador
        m = pymupdf.Matrix(dpi / 72, dpi / 72).prerotate(self.giro.get(i, 0) + SINAL_TORTO * self.torto.get(i, 0))
        return self.doc[i].get_pixmap(matrix=m, colorspace=pymupdf.csGRAY if cinza else pymupdf.csRGB)

    def _inclinacao(self, i):
        """Graus para endireitar uma pagina levemente torta (ate 6 graus). 0 se nao houver certeza."""
        guarda, self.torto[i] = self.torto.get(i, 0), 0
        pm = self._pix(i, 50)
        self.torto[i] = guarda
        w, h, s, passo = pm.width, pm.height, pm.samples, pm.stride
        pts = [(x, y) for y in range(h) for x in range(0, w, 2) if s[y * passo + x] < 128]
        if len(pts) < 200:
            return 0
        if len(pts) > 12000:
            pts = pts[::len(pts) // 12000 + 1]

        def nota(a):
            tg, hist = math.tan(math.radians(a)), [0] * (h + 2 * w)
            for x, y in pts:
                hist[int(y + x * tg) + w] += 1
            return sum(v * v for v in hist)

        a = max(range(-6, 7), key=nota)
        a = max((a + k / 4 for k in range(-3, 4)), key=nota)
        return a if abs(a) >= 0.7 and nota(a) > nota(0) * 1.15 else 0

    def texto(self, i):
        if i in self._texto:
            return self._texto[i]
        img = os.path.join(self.tmp, "p%d.png" % i)
        self.giro[i], self.torto[i] = 0, 0
        amostra = self._pix(i, 50).samples
        if sum(1 for k in range(0, len(amostra), 3) if amostra[k] < 128) < 40:  # folha em branco: nem tenta ler
            self._texto[i] = ""
            return ""
        self._pix(i, 150).save(img)
        m = re.search(r"Rotate: (\d+)", _tess([img, "stdout", "--psm", "0"], 60))
        sugerido = int(m.group(1)) if m and int(m.group(1)) in (90, 180, 270) else 0

        def tentar(giro):
            self.giro[i], self.torto[i] = giro, 0
            t = self._ler(i, img)
            angulo = self._inclinacao(i)
            if angulo:  # folha torta: le tambem endireitada e fica com a melhor
                self.torto[i] = angulo
                t2 = self._ler(i, img)
                if vocabulario(t2) >= vocabulario(t) * 0.4:  # a medida do angulo e precisa: so recusa se piorar muito
                    t = t2
                else:
                    self.torto[i] = 0
            return [vocabulario(t), giro, self.torto[i], t]

        melhor = tentar(0)
        ordem = ([sugerido] if sugerido else []) + [g for g in (180, 90, 270) if g != sugerido]
        for k, g in enumerate(ordem):
            if melhor[0] >= 4 and (k or not sugerido):
                break  # ja le bem: nao precisa testar as outras posicoes
            cand = tentar(g)  # o detector erra as vezes: so aceita o giro se a leitura ficar claramente melhor
            if cand[0] > melhor[0] * 1.3 and cand[0] >= melhor[0] + 3:
                melhor = cand
        _, self.giro[i], self.torto[i], self._texto[i] = melhor
        return self._texto[i]

    def _ler(self, i, img):
        self._pix(i, 300).save(img)
        t = _tess([img, "stdout", "-l", "por", "--psm", "4"])
        if len(t) < 1000:  # formulario manuscrito costuma confundir o modo normal: le tambem em modo esparso
            t += "\n" + _tess([img, "stdout", "-l", "por", "--psm", "11"])
        return t

    def texto_conferencia(self, i):
        """Segunda leitura da mesma pagina, por outro metodo, para conferir numeros importantes."""
        if i not in self._conf:
            self.texto(i)  # garante que a pagina ja foi desvirada
            img = os.path.join(self.tmp, "c%d.png" % i)
            self._pix(i, 250).save(img)
            self._conf[i] = _tess([img, "stdout", "-l", "por", "--psm", "6"])
        return self._conf[i]

    def texto_esparso(self, i):
        """Terceira leitura, palavra por palavra: desempata quando as outras duas discordam."""
        if i not in self._esparso:
            self.texto(i)
            img = os.path.join(self.tmp, "e%d.png" % i)
            self._pix(i, 300).save(img)
            self._esparso[i] = _tess([img, "stdout", "-l", "por", "--psm", "11"])
        return self._esparso[i]

    def png(self, i, dpi=130):
        pm = self._pix(i, dpi, cinza=False)
        dado = pm.tobytes("png")
        return dado if len(dado) < 3000000 else pm.tobytes("jpeg", jpg_quality=88)

    def embutido(self, i=0):
        return self.doc[i].get_text()

    def numero_colorido(self, i, cor):
        """Le numero carimbado em tinta verde ou vermelha no canto superior direito.
        Faz duas leituras em resolucoes diferentes e so aceita se as duas derem o mesmo numero. Senao devolve ''."""
        lidos = []
        for dpi in (200, 300):
            pm = self._pix(i, dpi, cinza=False)
            x0, y1 = pm.width // 2, pm.height // 3
            w, s, n = pm.width - x0, pm.samples, pm.n
            saida = bytearray(b"\xff" * (w * y1))
            for y in range(y1):
                base = (y * pm.width + x0) * n
                linha = s[base:base + w * n]
                r, g, b = linha[0::n], linha[1::n], linha[2::n]
                off = y * w
                for x in range(w):
                    if cor == "verde":
                        tinta = g[x] > r[x] + 22 and g[x] > b[x] + 11
                    else:
                        tinta = r[x] > g[x] + 60 and r[x] > b[x] + 60
                    if tinta:
                        saida[off + x] = 0
            img = os.path.join(self.tmp, "cor%d_%d.png" % (i, dpi))
            pymupdf.Pixmap(pymupdf.csGRAY, w, y1, bytes(saida), False).save(img)
            txt = _tess([img, "stdout", "-l", "por", "--psm", "11", "-c", "tessedit_char_whitelist=0123456789"], 60)
            achados = re.findall(r"\d{6,8}", txt)
            lidos.append(achados[0] if achados else "")
        return lidos[0] if lidos[0] and lidos[0] == lidos[1] else ""

    def salvar_em(self, destino):
        """Grava o PDF no destino com as paginas ja na posicao de leitura."""
        if self.convertido or any(self.giro.values()):
            for i, g in self.giro.items():
                if g:
                    self.doc[i].set_rotation((self.doc[i].rotation + g) % 360)
            self.doc.save(destino, garbage=0, deflate=False)
            return True
        return False


def chave_valida(ch):
    if len(ch) != 44 or not ch.isdigit():
        return False
    soma, peso = 0, 2
    for c in reversed(ch[:43]):
        soma += int(c) * peso
        peso = 2 if peso == 9 else peso + 1
    resto = soma % 11
    return str(0 if resto < 2 else 11 - resto) == ch[43]


def razao_social(cnpj):
    """Consulta publica (BrasilAPI). Devolve '' se nao conseguir. Guarda o que ja consultou."""
    cnpj = re.sub(r"\D", "", cnpj or "")
    if len(cnpj) != 14:
        return ""
    cache = ler_json(ARQ_CNPJ, {})
    if cnpj in cache:
        return cache[cnpj]
    try:
        req = urllib.request.Request("https://brasilapi.com.br/api/cnpj/v1/" + cnpj, headers={"User-Agent": "Arquivador/2"})
        with urllib.request.urlopen(req, timeout=10) as r:
            nome = (json.load(r).get("razao_social") or "").strip()
    except Exception:
        return ""
    if nome:
        cache[cnpj] = nome
        gravar_json(ARQ_CNPJ, cache)
    return nome


def ler_com_ia(png, campos, cfg, opcionais=()):
    """Pede a IA os campos manuscritos de uma pagina. campos = {nome: descricao}. Devolve dict."""
    if not cfg.get("chave_api"):
        raise Pendente("Manuscrito: precisa da chave da IA no painel")
    lista = "; ".join('"%s": %s' % kv for kv in campos.items())
    pedido = ("Esta imagem é um formulário escaneado da empresa %s, com campos" % (nome_empresa() or "do usuário") + "  preenchidos à mão. "
              "Responda SOMENTE com um objeto JSON com estes campos: {%s}. "
              "Datas no formato DD/MM/AAAA. Use null no campo que não conseguir ler com segurança; não invente." % lista)
    corpo = {"model": MODELO_IA, "max_tokens": 4000, "messages": [{"role": "user", "content": [
        {"type": "image", "source": {"type": "base64", "media_type": "image/png" if png[:4] == b"\x89PNG" else "image/jpeg", "data": base64.b64encode(png).decode()}},
        {"type": "text", "text": pedido}]}]}
    req = urllib.request.Request("https://api.anthropic.com/v1/messages", data=json.dumps(corpo).encode(),
                                 headers={"x-api-key": cfg["chave_api"], "anthropic-version": "2023-06-01", "content-type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            resp = json.load(r)
        # o modelo pode mandar um bloco de raciocinio antes: vale so o que for texto
        texto = "".join(b.get("text", "") for b in resp.get("content", []) if b.get("type") == "text")
        achado = re.search(r"\{.*\}", texto, re.S)
        if not achado:
            raise ValueError("resposta sem os campos (%s)" % resp.get("stop_reason"))
        d = json.loads(achado.group(0))
    except urllib.error.HTTPError as e:
        try:
            msg = json.loads(e.read())["error"]["message"]
        except Exception:
            msg = ""
        if e.code in (408, 429) or e.code >= 500:
            raise Adiar("IA ocupada (erro %d)" % e.code)
        motivo = ("chave inválida, confira no painel" if e.code == 401 else "sem crédito na conta da Anthropic" if "credit" in msg.lower()
                  else "erro %d %s" % (e.code, msg[:80]))
        if e.code == 401 or "credit" in msg.lower():
            estado["erro_ia"] = "IA parada: %s. Os papéis escritos à mão estão indo para PENDENTES." % motivo
        raise Pendente("IA falhou: " + motivo)
    except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
        raise Adiar("sem conexão com a IA (%s)" % str(getattr(e, "reason", e))[:60])
    except Exception as e:
        raise Pendente("IA falhou: %s" % str(e)[:80])
    estado["erro_ia"] = ""
    vazio = lambda v: isinstance(v, bool) or not isinstance(v, (str, int)) or len(str(v)) > 120 or plano(str(v)).strip(" .-?") in ("", "NULL", "NONE", "N/A", "ILEGIVEL", "NAO LEGIVEL", "DESCONHECIDO")
    faltou = [k for k in campos if k not in opcionais and vazio(d.get(k))]
    d = {k: (None if vazio(d.get(k)) else d.get(k)) for k in campos}
    if faltou:
        raise Pendente("IA não leu: " + ", ".join(faltou))
    return d


# ---------------------------------------------------------------- regras por tipo
MARCAS = [
    ("rm", r"RELATORIO DE MANUTEN"), ("devolucao", r"COMPROVANTE DE DEVOLU"),
    ("os", r"COMPROVANTE DE EXECU|EXECUCAO\s+DO SERVICO"), ("oleo", r"COLETA DE OLEO"),
    ("icamento", r"PLANEJAMENTO DE ICAMENTO"), ("ddsms", r"DIALOGO DIARIO DE SEGURAN|\bDDSMS\b"),
    ("ponto", r"CARTAO PONTO"), ("epi", r"ENTREGA DE EQUIPAMENTO DE\s+PROTECAO|FICHA DE CONTROLE E ENTREGA"),
    ("atestado", r"ATESTADO MEDICO"), ("declaracao", r"DECLARACAO DE COMPARECIMENTO"),
    ("autorizacao", r"AUTORIZACAO DE ENTRADA E SAIDA"), ("prova", r"\bPROVA\b.{0,40}(OPERADOR|TREINAMENTO|NR)|\bALUNO:"),
    ("certificados", r"\bCERTIFICADO\b"),
]
UNICOS = ("nf", "devolucao", "rm", "os", "oleo")  # papeis que vem um por arquivo


def tipo_da_pagina(doc, i, a_fundo=False):
    """Tipo pelo titulo impresso na pagina, ou ''. A fundo: procura o titulo tambem nas outras duas leituras."""
    t = plano(doc.texto(i))
    if a_fundo:
        t += "\n" + plano(doc.texto_conferencia(i)) + "\n" + plano(doc.texto_esparso(i))
    junto = t + "\n" + doc.embutido(i)
    tem_chave, danfe = bool(chaves_da_nota(junto)), "DANFE" in junto
    if (tem_chave and danfe) or (i == 0 and (tem_chave or danfe)):
        return "nf"
    for tipo, padrao in MARCAS:
        if re.search(padrao, t, re.S):
            return tipo
    return ""


def identificar(doc):
    """Devolve (tipo, numero da pagina onde esta o titulo)."""
    for i in range(min(doc.n, 3)):
        tipo = tipo_da_pagina(doc, i)
        if tipo:
            return tipo, i
    for i in range(min(doc.n, 2)):  # titulo mal impresso ou folha torta: tenta de novo com as outras leituras
        tipo = tipo_da_pagina(doc, i, a_fundo=True)
        if tipo:
            return tipo, i
    return "", 0


def chaves_da_nota(texto):
    """Chaves de acesso de 44 digitos com digito verificador certo, com ou sem espacos entre os numeros."""
    achadas = []
    for m in re.finditer(r"\d(?:[ .\-\n]{0,2}\d){43,}", texto):
        d = re.sub(r"\D", "", m.group(0))
        for i in range(len(d) - 43):
            c = d[i:i + 44]
            if chave_valida(c) and c[20:22] in ("55", "57", "65", "67") and 1 <= int(c[4:6]) <= 12 and c not in achadas:
                achadas.append(c)
    return achadas


def regra_nf(doc, pg, cfg):
    junto = doc.texto(pg) + "\n" + doc.embutido(pg)
    chaves = chaves_da_nota(junto) or chaves_da_nota(doc.texto_conferencia(pg))
    if not chaves:
        raise Pendente("Chave de acesso ilegível")
    ch = chaves[0]
    if ch[20:22] in ("57", "67"):
        raise Pendente("É um conhecimento de transporte (CT-e), não uma nota fiscal")
    for i in (k for k in range(min(doc.n, 6)) if k != pg):
        t = doc.texto(i)
        outras = [c for c in chaves_da_nota(t) if c not in chaves]
        if outras and "DANFE" in plano(t):
            raise Pendente("Há mais de uma nota no mesmo arquivo (NF %d e NF %d): escaneie separado" % (int(ch[25:34]), int(outras[0][25:34])))
    cnpj, numero = ch[6:20], int(ch[25:34])
    nome, obs = razao_social(cnpj), ""
    if not nome:
        m = re.search(r"RECEBEMOS DE (.+?) OS PRODUTOS", junto)
        nome = m.group(1) if m else ""
        obs = "Nome lido da própria nota (consulta de CNPJ indisponível)"
    if not nome:
        raise Pendente("NF %d: não achei o nome do emitente (CNPJ %s)" % (numero, cnpj))
    return "NF %d - %s" % (numero, limpar(nome)), "regra", obs


def regra_devolucao(doc, pg, cfg):
    t = doc.texto(pg)
    # P.. plataformas, EMP empilhadeira, MAQ maquina de telha, CP/CG/CM/CV caminhoes e cavalo, DNC modulos
    codigos = lambda x: list(dict.fromkeys("%s %s" % (a, re.sub(r"\s", "", b)) for a, b in
                                           re.findall(r"[(\[{]\s?([A-Z]{2,4})\s?(\d+(?:\s?-\s?\d)?)\s?[)\]}]", x)))
    conhecido = lambda c: re.match(r"(?:P[A-Z]{2}|EMP|MAQ|CP|CG|CM|CV) \d+(?:-\d)?$|DNC \d{6}-\d$", c)
    acha = lambda x: [c for c in codigos(x) if conhecido(c)]
    estranhos = [c for c in codigos(t) if not conhecido(c)]
    # codigo com letra no lugar de numero (ex.: PTE 2O3): le errado, nao pode sumir do nome
    estranhos += [c for c in re.findall(r"[(\[{]\s?((?:P[A-Z]{2}|EMP|MAQ|DNC|CP|CG|CM|CV)\s?[\dA-Z-]{1,9})\s?[)\]}]", t)
                  if re.search(r"\d", c) and not re.match(r"[A-Z]+\s?[\d-]+$", c)]
    if estranhos:  # nunca arquivar deixando um item de fora do nome
        raise Pendente("Código de patrimônio que não conheço: %s" % ", ".join(estranhos))
    siglas = "|".join(SIGLAS)
    leituras = [t, doc.texto_conferencia(pg), doc.texto_esparso(pg)]
    achados = [acha(x) for x in leituras]
    # leitura tolerante, com sujeira entre a sigla e o numero, ex.: "(PTE E 303)". So serve para confirmar, nunca sozinha
    frouxos = [{"%s %s" % p for p in re.findall(r"[(\[{]\s?(%s)\b[^)\]}\n\d]{0,6}(\d+(?:-\d)?)\s?[)\]}]" % siglas, plano(x))} for x in leituras]
    outras = set()
    for i in range(min(doc.n, 3)):
        if i != pg:
            outras.update(acha(doc.texto(i)))
    n = max(len(a) for a in achados)  # quantos equipamentos a leitura mais completa viu
    todos = list(dict.fromkeys(max(achados, key=len) + [c for a in achados for c in a]))
    pats = [c for c in todos if sum(c in a or c in f for a, f in zip(achados, frouxos)) >= 2 or c in outras]  # vale o que 2 das 3 leituras viram
    if len(pats) > n:  # codigos demais: ficam so os confirmados nas outras paginas
        pats = [c for c in pats if c in outras]
    parecido = lambda a, b: len(a) == len(b) and a.split()[0] == b.split()[0] and sum(x != y for x, y in zip(a, b)) <= 2
    sobra = [c for c in todos if c not in pats]
    # sobra so e aceitavel se for engano de leitura de um codigo confirmado em outra pagina (ex.: 293 lido como 203)
    if len(pats) != n or any(not any(parecido(c, p) and p in outras for p in pats) for c in sobra):
        raise Pendente("Patrimônio lido de dois jeitos (%s): conferir" % " / ".join(", ".join(a) or "nada" for a in achados))

    def equipamentos(x):
        i, j = x.find("Equipamento"), x.find("Motorista")
        area = plano(x[max(i, 0):j if j > i else len(x)])
        junto = lambda v: re.sub(r"[^A-Z0-9]", "", v)[:40]  # a mesma linha pode vir repetida na leitura: conta uma vez
        nomes = {junto(l) for l in re.findall(r"(?m)^.{0,25}\b(?:PLT|PLATAFORMA|EMPILHADEIRA|CAMINHAO|CAVALO)\b.*", area)}
        return max(len(nomes), len({junto(c) for c in re.findall(r"[(\[{]\s?((?:%s)\b[^)\]}\n]{0,12})" % siglas, area)}))
    precisa = max(equipamentos(x) for x in leituras)
    if pats and len(pats) < precisa:  # um item da lista ficou sem patrimonio: nao pode sumir do nome
        raise Pendente("A lista tem %d equipamentos, mas só li %d patrimônio(s) (%s): conferir" % (precisa, len(pats), ", ".join(pats)))
    conf_t = doc.texto_conferencia(pg)
    num = lambda x: re.findall(r"\b(0\d{5}-\d{2})\b", x)
    for i in range(min(doc.n, 6)):
        if i != pg and "COMPROVANTE DE DEVOLU" in plano(doc.texto(i)) and num(t) and num(doc.texto(i)) and num(t)[0] != num(doc.texto(i))[0]:
            raise Pendente("Há mais de um comprovante no mesmo arquivo (%s e %s): escaneie separado" % (num(t)[0], num(doc.texto(i))[0]))
    re_cl, re_dt = r"Cliente\s*[:;.]\s*(\S.+)", r"Data\s*Entrada\s*[:;.]?\s*(\d\d)\s?/\s?(\d\d)\s?/\s?(\d{4})"
    cl = re.search(re_cl, t) or re.search(re_cl, conf_t)
    dt = re.search(re_dt, t) or re.search(re_dt, conf_t)
    falta = [n for n, v in (("patrimônio", pats), ("cliente", cl), ("data de entrada", dt)) if not v]
    if falta:
        raise Pendente("Não li: " + ", ".join(falta))
    cliente, obs = limpar(cl.group(1)), ""
    cn = re.search(r"CNPJ/CPF:\s*([\d./ -]{14,20})", t)
    oficial = razao_social(cn.group(1)) if cn else ""
    if oficial:
        if difflib.SequenceMatcher(None, cliente.upper(), limpar(oficial).upper()).ratio() >= 0.85:
            cliente = limpar(oficial)
        else:
            obs = "Conferir cliente: Receita diz '%s'" % oficial
    lista, resto = " + ".join(pats), " - %s - %s" % (cliente, conferir_data(doc, pg, data_ok(*dt.groups())))
    if len(lista + resto) > 170 and len(pats) > 3:  # nome grande demais para o Windows: resume, e a lista vai no log
        obs = (obs + " | " if obs else "") + "Itens: " + ", ".join(pats)
        lista = " + ".join(pats[:3]) + " + mais %d" % (len(pats) - 3)
    return lista + resto, "regra", obs


def regra_rm(doc, pg, cfg):
    d = ler_com_ia(doc.png(pg), {
        "tipo": 'qual caixa está marcada: "PREVENTIVA" ou "CORRETIVA"',
        "numero": "número impresso em verde no canto superior direito, só dígitos",
        "cliente": "campo Cliente, em maiúsculas",
        "patrimonio": "campo Patrimônio e/ou Placa, no formato sigla, espaço e número (ex.: PAD 151, EMP 18). Siglas usadas: " + ", ".join(SIGLAS),
        "data": "campo Data Inicial"}, cfg)
    pat = re.match(r"\s*([A-Z]{2,3})\W*(\d{1,4})\s*$", plano(str(d["patrimonio"])))
    if not pat or pat.group(1) not in SIGLAS:
        raise Pendente("Patrimônio ilegível: %s" % d["patrimonio"])
    if not re.search("PREV|CORR", plano(str(d["tipo"]))):
        raise Pendente("Não deu para ver se é preventiva ou corretiva")
    sigla = "RMP" if "PREV" in plano(str(d["tipo"])) else "RM"
    numero = numero_impresso(doc, pg, "verde", d["numero"])
    return "%s %s - %s %s - %s - %s" % (pat.group(1), pat.group(2), sigla, numero, limpar(plano(str(d["cliente"]))),
                                        data_da_ia(d["data"])), "IA", "Lido de letra de mão: conferir"


def regra_os(doc, pg, cfg):
    d = ler_com_ia(doc.png(pg), {"data": "campo Data", "empresa": "campo EMPRESA, em maiúsculas",
                                 "numero": "número impresso em verde no canto superior direito, só dígitos"}, cfg)
    numero = numero_impresso(doc, pg, "verde", d.get("numero"))
    return "OS %s - %s - %s" % (numero, limpar(plano(str(d["empresa"]))), data_da_ia(d["data"])), "IA", "Empresa lida de letra de mão: conferir"


def regra_oleo(doc, pg, cfg):
    t = plano(doc.texto(pg))
    m = re.search(r"DADOS DA COLETORA:?\s*\n+\s*([A-Z0-9&. ]+?)\s+-\s", t)
    campos = {"data": "campo DATA, escrito à mão", "numero": "número impresso em vermelho depois de 'CONTAMINADO Nº', só dígitos"}
    if not m:
        campos["coletora"] = "primeiro nome da empresa em 'DADOS DA COLETORA', em maiúsculas"
    d = ler_com_ia(doc.png(pg), campos, cfg)
    numero = numero_impresso(doc, pg, "vermelho", d.get("numero"))
    coletora = limpar(m.group(1) if m else plano(str(d["coletora"])))
    return "CERTIFICADO DE OLEO %s - %s - %s" % (numero, coletora, data_da_ia(d["data"])), "IA", ""


def regra_icamento(doc, pg, cfg):
    t = doc.texto(pg)
    m = re.search(r"DESCRI[ÇC][ÃA]O DE CARGA:\s*(.+)", t, re.I)
    if not m:
        raise Pendente("Não li a descrição da carga")
    carga = limpar(re.sub(r"[()]", " ", m.group(1)).upper())
    return "PLANEJAMENTO DE IÇAMENTO - %s" % carga, "regra", ""


def regra_ddsms(doc, pg, cfg):
    def datas(txt):
        achadas = set()
        for d, m, a in re.findall(r"\b(\d{2})/(\d{2})/(\d{4}|\d{2})\b", txt):
            try:
                achadas.add(datetime.date(int(a) + (2000 if len(a) == 2 else 0), int(m), int(d)))
            except ValueError:
                pass
        return achadas
    ds = datas(doc.texto(pg)) | datas(doc.texto_conferencia(pg))
    semanas = [d - datetime.timedelta(days=d.weekday()) for d in ds]
    if len(ds) < 2:
        raise Pendente("Não li o período do DDSMS")
    seg = max(set(semanas), key=semanas.count)  # a folha vai de segunda a domingo: vale a semana onde cairam as datas
    fora = len(semanas) - semanas.count(seg)
    if semanas.count(seg) < 2 or fora > 1 or (fora == 1 and semanas.count(seg) < 3):
        raise Pendente("DDSMS com datas de semanas diferentes: conferir")
    dom = seg + datetime.timedelta(days=6)
    return "DDSMS - %s - %s" % (data_ok(seg.day, seg.month, seg.year), data_ok(dom.day, dom.month, dom.year, 10)), "regra", ""


def regra_ponto(doc, pg, cfg):
    re_p = r"PERIODO\s*:?\s*(\d{2})/(\d{2})/(\d{4})\s*A\s*(\d{2})/(\d{2})/(\d{4})"
    lidos = [m.groups() for m in (re.search(re_p, plano(doc.texto(i))) for i in range(min(doc.n, 3))) if m]
    if doc.n == 1:
        lidos += [m.groups() for m in [re.search(re_p, plano(doc.texto_conferencia(0)))] if m]
    if not lidos:
        raise Pendente("Não li o período do cartão de ponto")
    g = max(set(lidos), key=lidos.count)  # o periodo se repete em toda pagina: vale o da maioria
    if len(lidos) > 1 and lidos.count(g) < 2:
        raise Pendente("Período lido de jeitos diferentes nas páginas: conferir")
    nomes = set(ler_json(ARQ_COLAB, []))
    antes = len(nomes)
    for i in range(doc.n):  # cada pagina e um colaborador: alimenta a lista de nomes
        e = re.search(r"EMPREGADO:?\s*\d+[\s|'.:;-]+([A-Z ]{8,60})", plano(doc.texto(i)))
        if e and len(e.group(1).split()) >= 2:
            nomes.add(limpar(e.group(1)))
    gravar_json(ARQ_COLAB, sorted(nomes))
    obs = "%d páginas; lista de colaboradores com %d nomes (%d novos)" % (doc.n, len(nomes), len(nomes) - antes)
    return "PONTO - %s - %s" % (data_ok(*g[:3]), data_ok(*g[3:], folga=35)), "regra", obs


def regra_epi(doc, pg, cfg):
    t = doc.texto(pg)
    m = re.search(r"NOME:\s*(.+?)\s*(?:N[º°o]\s*DA|MATR|\n)", t)
    ano = re.search(r"EPI\W{0,6}(20\d\d)", plano(t))
    if not m or not ano:
        raise Pendente("Não li o nome ou o ano da ficha de EPI")
    nome, obs = nome_pessoa(m.group(1))
    return "%s - FICHA DE EPI %s" % (nome, ano.group(1)), "regra", obs


def regra_atestado(doc, pg, cfg):
    t = doc.texto(pg)
    m = re.search(r"Sr\.?\s*\(?a\)?\s*[:.]?\s*([A-ZÀ-Ú][A-ZÀ-Ú ]{6,60}?)\s+(?:compareceu|esteve|portador|,)", t)
    data = achar_data(t, "Manaus,") or achar_data(t)
    if m and data:
        nome, obs = nome_pessoa(m.group(1))
        return "ATESTADO MÉDICO - %s - %s" % (nome, conferir_data(doc, pg, data)), "regra", obs
    d = ler_com_ia(doc.png(pg), {"paciente": "nome completo do paciente", "data": "data de emissão do atestado"}, cfg)
    nome, obs = nome_pessoa(d["paciente"])
    return "ATESTADO MÉDICO - %s - %s" % (nome, data_da_ia(d["data"])), "IA", obs or "Lido pela IA: conferir"


def regra_declaracao(doc, pg, cfg):
    t = doc.texto(pg)
    m = re.search(r"Sr\.?\s*\(?a\)?\s*[:.]?\s*([A-ZÀ-Ú][A-ZÀ-Ú ]{6,60}?)\s*(?:\n|no hor|,)", t)
    data = achar_data(t, "Manaus,") or achar_data(t)
    if m and data:
        nome, obs = nome_pessoa(m.group(1))
        return "DECLARAÇÃO DE COMPARECIMENTO - %s - %s" % (nome, conferir_data(doc, pg, data)), "regra", obs
    d = ler_com_ia(doc.png(pg), {"pessoa": "nome completo de quem compareceu", "data": "data da declaração"}, cfg)
    nome, obs = nome_pessoa(d["pessoa"])
    return "DECLARAÇÃO DE COMPARECIMENTO - %s - %s" % (nome, data_da_ia(d["data"])), "IA", obs or "Lido pela IA: conferir"


def regra_certificados(doc, pg, cfg):
    t = doc.texto(pg)
    m = re.search(r"Declaramos que\s+([A-ZÀ-Ú][A-ZÀ-Ú ]{6,60}?)\s*,", t)
    data = achar_data(t, "Manaus,") or achar_data(t, "Realizado no dia")
    if not m or not data:
        raise Pendente("Não li o nome ou a data do certificado")
    nome, obs = nome_pessoa(m.group(1))
    data = conferir_data(doc, pg, data)
    extra = "Arquivo com %d páginas; data do primeiro certificado" % doc.n if doc.n > 2 else ""
    return "CERTIFICADOS - %s - %s" % (nome, data), "regra", "; ".join(x for x in (obs, extra) if x)


def regra_prova(doc, pg, cfg):
    d = ler_com_ia(doc.png(pg), {"aluno": "campo Aluno, nome completo em maiúsculas",
                                 "empresa": "campo Empresa, em maiúsculas", "data": "campo Data"}, cfg)
    nome, obs = nome_pessoa(d["aluno"])
    return "%s - %s - %s" % (nome, limpar(plano(str(d["empresa"]))), data_da_ia(d["data"])), "IA", "Lido de letra de mão: conferir"


def regra_autorizacao(doc, pg, cfg):
    campo = {"data": "campo Data, escrito à mão"}
    primeira = data_da_ia(ler_com_ia(doc.png(0, 150), campo, cfg)["data"])
    if doc.n == 1:
        return "%s - AUTORIZAÇÃO DE ENTRADA E SAÍDA" % primeira, "IA", "Data lida de letra de mão: conferir"
    doc.texto(doc.n - 1)  # so para descobrir se a ultima pagina esta girada
    ultima = data_da_ia(ler_com_ia(doc.png(doc.n - 1, 150), campo, cfg)["data"])
    return "%s - %s - AUTORIZAÇÃO DE ENTRADA E SAÍDA" % (primeira, ultima), "IA", "%d fichas; datas da primeira e da última" % doc.n


REGRAS = {"nf": regra_nf, "devolucao": regra_devolucao, "rm": regra_rm, "os": regra_os, "oleo": regra_oleo,
          "icamento": regra_icamento, "ddsms": regra_ddsms, "ponto": regra_ponto, "epi": regra_epi,
          "atestado": regra_atestado, "declaracao": regra_declaracao, "certificados": regra_certificados,
          "prova": regra_prova, "autorizacao": regra_autorizacao}


def interpretar(doc, cfg):
    """Devolve dict: tipo, nome (sem extensao) ou None, leitura, obs. Pode levantar Adiar."""
    tipo, pg = identificar(doc)
    if not tipo:
        tudo = plano(" ".join(doc.texto(i) for i in range(min(doc.n, 3))))
        if len(re.findall(r"[A-Z]{4,}", tudo)) < 5:
            return {"tipo": "", "nome": None, "leitura": "", "obs": "Folha em branco, virada ou ilegível: escaneie de novo"}
        pessoal = bool(re.search(r"\bATESTADO|\bPACIENTE|\bCRM\b|\bCID\b|\bEMPREGADO|\bRESCISAO|\bFERIAS\b", tudo))
        return {"tipo": "", "nome": None, "leitura": "", "obs": "Tipo de documento ainda sem regra", "pessoal": pessoal}
    if tipo in UNICOS:  # dois papeis diferentes no mesmo arquivo: o segundo ficaria escondido
        for i in range(min(doc.n, 6)):
            outro = tipo_da_pagina(doc, i) if i != pg else ""
            if outro in UNICOS and outro != tipo:
                return {"tipo": tipo, "nome": None, "leitura": "", "obs": "Há dois papéis diferentes no mesmo arquivo (%s e %s): escaneie separado"
                        % (TIPOS[tipo][0], TIPOS[outro][0])}
    try:
        nome, leitura, obs = REGRAS[tipo](doc, pg, cfg)
        if any(not re.search(r"\w", parte) for parte in nome.split(" - ")):
            raise Pendente("Faltou uma parte do nome: '%s'" % nome)
        if tipo in ("devolucao", "rm", "os", "oleo", "prova", "atestado", "declaracao"):
            for d, m, a in re.findall(r"\b(\d\d)\.(\d\d)\.(20\d\d)\b", nome):
                if (datetime.date.today() - datetime.date(int(a), int(m), int(d))).days > 90:
                    obs = "; ".join(x for x in (obs, "Data com mais de 90 dias: conferir") if x)
                    break
        return {"tipo": tipo, "nome": limpar(nome), "leitura": leitura, "obs": obs}
    except Pendente as e:
        return {"tipo": tipo, "nome": None, "leitura": "", "obs": str(e)}


# ---------------------------------------------------------------- arquivo e log
def encurtar(nome, limite):
    """Diminui a maior parte do nome (cliente, descricao), sem perder numero nem data."""
    partes = nome.split(" - ")
    while len(" - ".join(partes)) > limite:
        i = max(range(len(partes)), key=lambda k: len(partes[k]))
        if len(partes[i]) <= 12:
            break
        partes[i] = partes[i][:-1].rstrip()
    return limpar(" - ".join(partes))[:max(limite, 20)].rstrip(" .-")


def nome_seguro(pasta, nome):
    """Nome que cabe no limite de 260 letras do Windows e nao e palavra reservada."""
    nome = encurtar(nome, min(180, 245 - len(os.path.abspath(pasta))))
    return "_" + nome if re.match(r"(CON|PRN|AUX|NUL|COM\d|LPT\d)$", nome.upper()) else nome


def caminho_livre(pasta, nome, ext=".pdf"):
    """Nunca sobrescreve: acrescenta (2), (3)..."""
    nome = nome_seguro(pasta, nome)
    base, n = os.path.join(pasta, nome + ext), 2
    while os.path.exists(base):
        base = os.path.join(pasta, "%s (%d)%s" % (nome, n, ext))
        n += 1
    return base


def registrar(linha):
    limpa = lambda v: re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", " ", str(v or ""))[:2000]
    linha = [limpa(v) for v in linha]
    with trava:
        estado["fila_log"].append(linha)
        estado["recentes"] = ([linha] + estado["recentes"])[:40]
        gravar_json(ARQ_FILA, estado["fila_log"])  # se o computador desligar, a linha nao se perde


def descarregar_log(cfg):
    """Grava as linhas pendentes na planilha. Se ela estiver aberta no Excel, tenta de novo no proximo ciclo."""
    with trava:
        linhas = list(estado["fila_log"])
    if not linhas or not cfg["planilha"]:
        estado["erro_log"] = ""
        return
    alvo = cfg["planilha"]
    trinco, tmp, dono = alvo + ".trava", alvo + ".gravando", False
    try:
        os.makedirs(os.path.dirname(alvo), exist_ok=True)
        try:  # dois computadores na mesma planilha: um grava de cada vez
            if os.path.exists(trinco) and time.time() - os.path.getmtime(trinco) > 180:
                os.remove(trinco)
            os.close(os.open(trinco, os.O_CREAT | os.O_EXCL))
            dono = True
        except FileExistsError:
            return
        if os.path.exists(alvo):
            try:
                wb = load_workbook(alvo)
            except (zipfile.BadZipFile, KeyError, ValueError):  # planilha estragada: guarda e comeca outra
                os.replace(alvo, alvo[:-5] + " (estragada %s).xlsx" % datetime.datetime.now().strftime("%d-%m-%Y %Hh%M"))
                wb = None
        else:
            wb = None
        if wb:
            ws = wb["Log"] if "Log" in wb.sheetnames else wb.active
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "Log"
            ws.append(COLUNAS)
            ws.freeze_panes = "A2"
            for col, larg in zip("ABCDEFGH", (18, 42, 26, 62, 48, 9, 22, 60)):
                ws.column_dimensions[col].width = larg
        for l in linhas:
            ws.append(l)
            for c in ws[ws.max_row]:  # texto que comeca com "=" nao pode virar formula
                if c.data_type == "f":
                    c.data_type = "s"
        wb.save(tmp)
        if os.path.exists(alvo):
            with open(alvo, "r+b"):  # aberta no Excel? entao falha aqui, sem estragar nada
                pass
        os.replace(tmp, alvo)  # troca de uma vez: queda de luz nao deixa planilha pela metade
        with trava:
            del estado["fila_log"][:len(linhas)]
            gravar_json(ARQ_FILA, estado["fila_log"])
        estado["erro_log"] = ""
    except PermissionError:
        estado["erro_log"] = "A planilha de log está aberta em outro programa ou sem permissão. Feche para o robô gravar (%d linhas na fila)." % len(linhas)
    except Exception as e:
        anotar_erro("planilha")
        estado["erro_log"] = "Não consegui gravar a planilha de log: %s (%d linhas na fila)" % (str(e)[:80], len(linhas))
    finally:
        if dono:
            try:
                os.remove(trinco)
            except OSError:
                pass


def sufixo():
    return ".arquivando-" + re.sub(r"\W", "", socket.gethostname() or "pc")


def devolver(preso, origem):
    """Volta o arquivo para a fila. Se o scanner ja gravou outro com o mesmo nome, nao passa por cima."""
    if os.path.exists(origem):
        base, ext = os.path.splitext(os.path.basename(origem))
        origem = caminho_livre(os.path.dirname(origem), base, ext)
    os.rename(preso, origem)


def recuperar(cfg):
    """Desligou no meio de um arquivamento? Devolve o arquivo para a fila."""
    for preso in glob.glob(os.path.join(glob.escape(cfg["entrada"]), "*" + sufixo())):
        try:
            devolver(preso, preso[:-len(sufixo())])
        except OSError:
            pass


def ja_guardado(arquivo, raiz):
    """Copia identica deste arquivo em ORIGINAIS (mes atual ou anterior), ou None."""
    hoje = datetime.date.today()
    tam = os.path.getsize(arquivo)
    for mes in (hoje.strftime("%Y-%m"), (hoje.replace(day=1) - datetime.timedelta(days=1)).strftime("%Y-%m")):
        try:
            with os.scandir(os.path.join(raiz, "ORIGINAIS", mes)) as it:
                for e in it:
                    if not e.name.endswith(".parcial") and e.is_file() and e.stat().st_size == tam and filecmp.cmp(e.path, arquivo, shallow=False):
                        return e.path
        except OSError:
            pass
    return None


def copiar_inteiro(origem, alvo, gravar=None):
    """Grava com nome provisorio e so depois da o nome definitivo: nunca fica arquivo pela metade com nome bom."""
    parcial = alvo + ".parcial"
    try:
        if gravar:
            gravar(parcial)
        else:
            shutil.copy2(origem, parcial)
        if (gravar and not os.path.getsize(parcial)) or (not gravar and os.path.getsize(parcial) != os.path.getsize(origem)):
            raise OSError("cópia incompleta")
        os.rename(parcial, alvo)
    except BaseException:
        try:
            os.remove(parcial)
        except OSError:
            pass
        raise


def guardar(origem, doc, r, raiz, pasta):
    """Reserva o arquivo, guarda o original e grava o final. Devolve (caminho final, reservado, repetido).
    Se qualquer passo falhar, desfaz tudo e o arquivo volta para a entrada."""
    nome, ext = os.path.splitext(os.path.basename(origem))
    preso, feitos = origem + sufixo(), []
    try:
        os.rename(origem, preso)
    except FileNotFoundError:
        return None  # outro computador ja pegou
    except OSError:
        raise Adiar("o arquivo está aberto em outro programa")
    try:
        if doc:
            with open(preso, "rb") as f:
                if hashlib.sha1(f.read()).hexdigest() != doc.marca:
                    raise Adiar("o arquivo mudou durante a leitura")
        guarda = os.path.join(raiz, "ORIGINAIS", datetime.date.today().strftime("%Y-%m"))
        os.makedirs(guarda, exist_ok=True)
        os.makedirs(pasta, exist_ok=True)
        final_ext = ".pdf" if doc else ext.lower()
        igual = ja_guardado(preso, raiz)
        primeiro = os.path.join(pasta, nome_seguro(pasta, r["nome"] or nome) + final_ext)
        if igual and os.path.exists(primeiro) and (r["nome"] or filecmp.cmp(primeiro, preso, shallow=False)):
            return primeiro, preso, True  # este mesmo arquivo ja foi arquivado
        if not igual:
            orig = caminho_livre(guarda, nome, ext.lower())
            feitos.append(orig)
            copiar_inteiro(preso, orig)
        alvo = caminho_livre(pasta, r["nome"] or nome, final_ext)
        if r["nome"] and alvo != primeiro:
            r["obs"] = "; ".join(x for x in (r["obs"], "Já existia um arquivo com esse nome: conferir se é repetido") if x)
        feitos.append(alvo)
        if doc and (doc.convertido or any(doc.giro.values())):
            copiar_inteiro(preso, alvo, gravar=doc.salvar_em)
            r["obs"] = "; ".join(x for x in (r["obs"], "Imagem convertida para PDF" if doc.convertido else "Páginas desviradas") if x)
        else:
            copiar_inteiro(preso, alvo)
    except Exception as e:
        if not isinstance(e, Adiar):
            anotar_erro("guardar " + nome)
        for f in feitos:
            try:
                os.remove(f)
            except OSError:
                pass
        devolver(preso, origem)
        if isinstance(e, Adiar):
            raise
        raise Adiar("não consegui gravar no destino (%s)" % (getattr(e, "strerror", None) or str(e))[:60])
    return alvo, preso, False


def soltar(preso):
    for i in range(10):
        try:
            os.remove(preso)
            return
        except FileNotFoundError:
            return
        except OSError:
            time.sleep(0.3)


def processar_arquivo(nome, origem, cfg, tentativas):
    pend = lambda obs: {"tipo": "", "nome": None, "leitura": "", "obs": obs}
    doc, r, preso = None, None, None
    try:
        try:
            doc = Documento(origem)
        except Pendente as e:
            r = pend(str(e))
        except PermissionError:
            raise Adiar("o arquivo está aberto em outro programa")
        except FileNotFoundError:
            return None
        except Exception as e:
            anotar_erro("abrir " + nome)
            if tentativas < 2:  # pode ser escaneamento ainda chegando pela rede
                raise Adiar("arquivo incompleto ou com defeito")
            r = pend("Arquivo com defeito, escaneie de novo (%s)" % str(e)[:80])
        if doc and doc.reparado and tentativas < 1:
            doc.fechar()
            doc = None
            raise Adiar("arquivo chegou incompleto")
        if doc:
            try:
                r = interpretar(doc, cfg)
                if doc.reparado:
                    r["obs"] = "; ".join(x for x in (r["obs"], "PDF veio com defeito do scanner: confira se as páginas estão todas") if x)
            except Adiar as e:
                if tentativas < len(ESPERAS):
                    raise
                r = pend("Tentei %d vezes: %s" % (tentativas + 1, e))
            except subprocess.TimeoutExpired:
                r = pend("A leitura demorou demais: arquivo muito pesado")
            except Exception as e:
                anotar_erro("regra " + nome)
                r = pend("Erro interno do robô neste papel (%s %s): avise o responsável pelo programa" % (type(e).__name__, str(e)[:60]))
        rotulo, subpasta, pessoal = TIPOS.get(r["tipo"], ("Não identificado", "", r.get("pessoal", False)))
        raiz = os.path.join(cfg["destino"], "PESSOAL") if pessoal else cfg["destino"]
        pasta = os.path.join(raiz, subpasta if r["nome"] else "PENDENTES")
        if cfg["modo_teste"]:
            situacao, final = ("TESTE: arquivaria" if r["nome"] else "TESTE: iria para pendentes"), pasta
        else:
            feito = guardar(origem, doc, r, raiz, pasta)
            if not feito:
                return None
            final, preso, repetido = feito
            situacao = "Repetido: já estava arquivado" if repetido else "Arquivado" if r["nome"] else "Pendente"
    finally:
        if doc:
            doc.fechar()
    novo = (os.path.basename(final) if not cfg["modo_teste"] else r["nome"] + ".pdf") if r["nome"] else ""
    registrar([datetime.datetime.now().strftime("%d/%m/%Y %H:%M"), nome, rotulo, novo, final, r["leitura"], situacao, r["obs"]])
    if preso:  # so apaga da entrada depois de anotado: se faltar luz aqui, nada se perde
        soltar(preso)
    return True


def processar_pasta(cfg):
    vistos = ler_json(ARQ_VISTOS, {})
    recuperar(cfg)
    presentes = set()
    for nome in sorted(os.listdir(cfg["entrada"])):
        origem = os.path.join(cfg["entrada"], nome)
        if not nome.lower().endswith(EXTENSOES) or nome.startswith((".", "~")):
            continue
        try:
            if not os.path.isfile(origem):
                continue
            st = os.stat(origem)
        except OSError:
            continue
        presentes.add(nome)
        medida = (st.st_size, int(st.st_mtime))
        if medidas.get(nome) != medida:  # ainda chegando: espera parar de mudar
            medidas[nome] = medida
            espera.pop(nome, None)
            continue
        marca = "%s|%d|%d" % ((nome,) + medida)
        if cfg["modo_teste"] and marca in vistos:
            continue
        tentativas, quando, _ = espera.get(nome, [0, 0, ""])
        if time.monotonic() < quando:
            continue
        try:
            processar_arquivo(nome, origem, cfg, tentativas)
            espera.pop(nome, None)
            if cfg["modo_teste"]:
                vistos[marca] = 1
                gravar_json(ARQ_VISTOS, vistos)
        except Adiar as e:
            espera[nome] = [tentativas + 1, time.monotonic() + ESPERAS[min(tentativas, len(ESPERAS) - 1)], str(e)]
        except Exception as e:  # um arquivo ruim nunca pode parar os outros
            anotar_erro("processar " + nome)
            espera[nome] = [tentativas + 1, time.monotonic() + ESPERAS[min(tentativas, len(ESPERAS) - 1)], str(e)[:80]]
        estado["ultimo_ciclo"] = datetime.datetime.now().strftime("%d/%m %H:%M:%S")
    for d in (medidas, espera):
        for nome in [n for n in d if n not in presentes]:
            del d[nome]
    descarregar_log(cfg)


def checar(cfg):
    """Problemas que impedem o robo de rodar (lista de textos)."""
    p = []
    if not cfg["entrada"] or not os.path.isdir(cfg["entrada"]):
        p.append("Pasta do scanner não encontrada")
    if not cfg["destino"] or not os.path.isdir(cfg["destino"]):
        p.append("Pasta de destino não encontrada")
    if cfg["entrada"] and cfg["destino"] and os.path.normcase(os.path.abspath(cfg["entrada"])) == os.path.normcase(os.path.abspath(cfg["destino"])):
        p.append("A pasta do scanner e a de destino precisam ser diferentes")
    if not achar_tesseract():
        p.append("Tesseract (leitor de texto) não está instalado")
    if datetime.date.today() < NASCIMENTO:
        p.append("O relógio do computador está com a data errada (%s)" % datetime.date.today().strftime("%d/%m/%Y"))
    try:
        if not p and shutil.disk_usage(cfg["destino"]).free < 200 * 1024 * 1024:
            p.append("O disco da pasta de destino está quase cheio")
    except OSError:
        pass
    return p


def avisos():
    lista = [estado["erro"], estado["erro_ia"], estado["erro_log"]]
    lista += ["%s: %s. Vou tentar de novo sozinho." % (n, e[2]) for n, e in list(espera.items())[:3]]
    return " · ".join(x for x in lista if x)


def laco():
    proxima = time.monotonic() + 90
    while True:
        try:
            with ocupado:
                cfg = config()
                if cfg["ligado"] and not checar(cfg):
                    processar_pasta(cfg)
                    estado["ultimo_ciclo"] = datetime.datetime.now().strftime("%d/%m %H:%M:%S")
            estado["erro"] = ""
        except Exception as e:
            anotar_erro("ciclo")
            estado["erro"] = "Erro no ciclo: %s. Vou tentar de novo sozinho." % str(e)[:150]
        if time.monotonic() > proxima:  # so avisa que existe versao nova; quem decide atualizar e a pessoa
            proxima = time.monotonic() + 6 * 3600
            procurar_atualizacao()
        time.sleep(5)


# ---------------------------------------------------------------- atualizacao pela internet
def numero_versao(v):
    return tuple(int(x) for x in re.findall(r"\d+", str(v))[:3])


def endereco_atualizacao():
    u = str(ler_json(ARQ_CFG, {}).get("atualizacao") or "").strip()
    return u if u.startswith(ORIGEM_PERMITIDA) and u.endswith("/") else ""


def baixar(url, limite):
    req = urllib.request.Request(url + "?t=%d" % time.time(), headers={"User-Agent": "Arquivador/2", "Cache-Control": "no-cache"})
    with urllib.request.urlopen(req, timeout=30) as r:
        dado = r.read(limite + 1)
    if len(dado) > limite:
        raise ValueError("arquivo grande demais")
    return dado


def procurar_atualizacao():
    """Pergunta ao repositorio qual e a versao mais recente. Devolve a lista de arquivos se houver versao nova."""
    base, agora = endereco_atualizacao(), datetime.datetime.now().strftime("%d/%m %H:%M")
    if not base:
        estado["atualizacao"] = {"situacao": "sem_endereco"}
        return None
    try:
        m = json.loads(baixar(base + "versao.json", 100000).decode("utf-8"))
        arqs = m["arquivos"]
        if not isinstance(arqs, dict) or "arquivador.py" not in arqs or any(
                n not in ARQUIVOS_DO_PROGRAMA or not re.fullmatch(r"[0-9a-f]{64}", str(h)) for n, h in arqs.items()):
            raise ValueError("lista de arquivos inválida")
        nova = numero_versao(m["versao"]) > numero_versao(VERSAO)
        estado["atualizacao"] = {"situacao": "nova" if nova else "em_dia", "versao": ".".join(map(str, numero_versao(m["versao"]))),
                                 "novidades": re.sub(r"[\x00-\x1f<>]", " ", str(m.get("novidades") or ""))[:300], "quando": agora}
        return m if nova else None
    except Exception as e:
        estado["atualizacao"] = {"situacao": "erro", "detalhe": "Não consegui consultar as atualizações (%s)" % str(getattr(e, "reason", e))[:80], "quando": agora}
        return None


def aplicar_atualizacao():
    """Baixa, confere e ensaia a versao nova. So depois chama a troca. Devolve (deu certo, mensagem)."""
    if estado["atualizando"]:
        return False, "Já estou atualizando."
    m = procurar_atualizacao()
    if not m:
        return False, estado["atualizacao"].get("detalhe") or "Não há versão nova."
    base, versao, novos = endereco_atualizacao(), estado["atualizacao"]["versao"], {}
    ensaio = tempfile.mkdtemp(prefix="arqnovo_")
    try:
        for nome, sha in m["arquivos"].items():
            dado = baixar(base + nome, 5000000)
            if hashlib.sha256(dado).hexdigest() != sha:
                return False, "O arquivo %s chegou diferente do esperado. Tente de novo mais tarde." % nome
            novos[nome] = dado
            with open(os.path.join(ensaio, nome), "wb") as f:
                f.write(dado)
        laudo = os.path.join(ensaio, "laudo.txt")  # liga a versao nova em separado, so para ver se ela funciona neste computador
        subprocess.run([sys.executable, os.path.join(ensaio, "arquivador.py"), "--ensaio", laudo], timeout=120,
                       stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        with open(laudo, encoding="utf-8") as f:
            visto = re.match(r"ENSAIO OK (\S+)", f.read())
        if not visto or numero_versao(visto.group(1)) != numero_versao(versao):
            raise ValueError("ensaio")
    except Exception as e:
        anotar_erro("ensaio da atualizacao")
        return False, "A versão %s não passou no teste neste computador (%s). Continuo na %s." % (versao, str(getattr(e, "reason", e))[:50] or type(e).__name__, VERSAO)
    finally:
        shutil.rmtree(ensaio, ignore_errors=True)
    estado["atualizando"] = True
    threading.Thread(target=religar, args=(novos, versao)).start()
    return True, "Atualizando para a versão %s." % versao


def iniciar_outro():
    return subprocess.Popen([sys.executable, os.path.join(AQUI, "arquivador.py"), "--silencioso"], cwd=AQUI, close_fds=True,
                            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                            creationflags=getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0))


def versao_no_ar():
    try:
        with urllib.request.urlopen("http://127.0.0.1:%d/api/status" % PORTA, timeout=5) as r:
            return json.load(r).get("versao", "")
    except Exception:
        return ""


def religar(novos, versao):
    """Troca os arquivos e passa o servico para a versao nova. Se ela nao ligar em 1 minuto, volta para a anterior."""
    time.sleep(1)  # deixa a resposta chegar ao painel
    ocupado.acquire()  # espera terminar o papel em andamento; daqui em diante este processo nao le mais nada
    antigos, fechou, erro = {}, False, ""
    try:
        for nome, dado in novos.items():
            alvo = os.path.join(AQUI, nome)
            if os.path.isfile(alvo):
                with open(alvo, "rb") as f:
                    antigos[nome] = f.read()
            with open(alvo + ".novo", "wb") as f:
                f.write(dado)
                f.flush()
                os.fsync(f.fileno())
            os.replace(alvo + ".novo", alvo)
        servidor[0].shutdown()
        servidor[0].server_close()
        fechou = True
        filho = iniciar_outro()
        fim = time.monotonic() + 60
        while time.monotonic() < fim:
            if numero_versao(versao_no_ar()) == numero_versao(versao):
                os._exit(0)  # a versao nova assumiu
            time.sleep(1)
        erro = "A versão %s não ligou neste computador. Voltei para a %s, que continua funcionando." % (versao, VERSAO)
        filho.kill()
        filho.wait(15)
    except Exception as e:
        anotar_erro("atualizar")
        erro = erro or "Não consegui trocar os arquivos (%s). Continuo na versão %s." % (str(e)[:60], VERSAO)
    for nome, dado in antigos.items():
        try:
            with open(os.path.join(AQUI, nome), "wb") as f:
                f.write(dado)
        except OSError:
            anotar_erro("devolver " + nome)
    falha = {"situacao": "erro", "detalhe": erro, "quando": datetime.datetime.now().strftime("%d/%m %H:%M")}
    if not fechou:  # nem chegou a desligar: segue normalmente
        estado["atualizacao"], estado["atualizando"] = falha, False
        ocupado.release()
        return
    gravar_json(ARQ_ATUALIZACAO, falha)
    iniciar_outro()
    os._exit(0)


# ---------------------------------------------------------------- painel
class Servidor(ThreadingHTTPServer):
    """No Windows a porta precisa ser exclusiva, senao cada clique no icone ligaria mais um robo."""
    allow_reuse_address = os.name != "nt"
    daemon_threads = True

    def server_bind(self):
        if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()


def ja_ligado():
    try:
        with urllib.request.urlopen("http://127.0.0.1:%d/api/status" % PORTA, timeout=5) as r:
            return "versao" in json.load(r)
    except Exception:
        return False


def contar(pasta):
    try:
        return len([f for f in os.listdir(pasta) if f.lower().endswith(EXTENSOES)])
    except OSError:
        return 0


class Painel(BaseHTTPRequestHandler):
    def _local(self):
        """So a propria pagina do painel pode falar com o robo, nunca um site aberto no navegador."""
        return self.headers.get("Host", "").split(":")[0] in ("localhost", "127.0.0.1")

    def log_message(self, *a):
        pass

    def _json(self, dado, cod=200):
        corpo = json.dumps(dado, ensure_ascii=False).encode("utf-8")
        self.send_response(cod)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(corpo)))
        self.end_headers()
        self.wfile.write(corpo)

    def do_GET(self):
        if not self._local():
            return self._json({"erro": "acesso negado"}, 403)
        if self.path == "/api/status":
            cfg = config()
            n_pend = sum(contar(os.path.join(cfg["destino"], *p)) for p in (("PENDENTES",), ("PESSOAL", "PENDENTES"))) if cfg["destino"] else 0
            n_fila = contar(cfg["entrada"]) if cfg["entrada"] else 0
            visivel = dict(cfg, chave_api="", tem_chave=bool(cfg["chave_api"]))
            return self._json({"cfg": visivel, "problemas": checar(cfg), "pendentes": n_pend, "na_entrada": n_fila, "versao": VERSAO,
                               "empresa": nome_empresa(), "atualizacao": estado["atualizacao"], "atualizando": estado["atualizando"],
                               "colaboradores": len(ler_json(ARQ_COLAB, [])),
                               "ultimo_ciclo": estado["ultimo_ciclo"], "erro": avisos(), "recentes": estado["recentes"]})
        with open(os.path.join(AQUI, "painel.html"), "rb") as f:
            corpo = f.read()
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(corpo)))
        self.end_headers()
        self.wfile.write(corpo)

    def do_POST(self):
        if not self._local() or "application/json" not in self.headers.get("Content-Type", ""):
            return self._json({"erro": "acesso negado"}, 403)
        try:
            dado = json.loads(self.rfile.read(int(self.headers.get("Content-Length", 0)) or 0) or b"{}")
            assert isinstance(dado, dict)
        except Exception:
            return self._json({"erro": "pedido inválido"}, 400)
        cfg = ler_json(ARQ_CFG, {})
        if self.path == "/api/config":
            for k in ("entrada", "destino", "planilha"):
                if k in dado:
                    cfg[k] = str(dado[k]).strip().strip('"')
            if dado.get("chave_api"):
                cfg["chave_api"] = re.sub(r"\s", "", str(dado["chave_api"])).strip("\"'")
                estado["erro_ia"] = ""
            for k in ("modo_teste", "ligado"):
                if k in dado:
                    cfg[k] = bool(dado[k])
            gravar_json(ARQ_CFG, cfg)
            return self._json({"ok": True})
        if self.path == "/api/atualizar":
            if dado.get("acao") == "aplicar":
                certo, msg = aplicar_atualizacao()
                return self._json({"ok": certo, "msg": msg})
            procurar_atualizacao()
            return self._json({"ok": True})
        if self.path == "/api/abrir":
            c = config()
            alvo = {"planilha": c["planilha"], "pendentes": os.path.join(c["destino"], "PENDENTES"), "destino": c["destino"]}.get(dado.get("o"))
            if alvo and os.path.exists(alvo) and hasattr(os, "startfile"):
                os.startfile(alvo)
                return self._json({"ok": True})
            return self._json({"ok": False, "erro": "Ainda não existe"})
        self._json({"erro": "?"}, 404)


def main():
    if "--ensaio" in sys.argv:  # chamado pela versao anterior antes de trocar: prova que esta versao abre neste computador
        with open(sys.argv[sys.argv.index("--ensaio") + 1], "w", encoding="utf-8") as f:
            f.write("ENSAIO OK " + VERSAO if os.path.isfile(os.path.join(AQUI, "painel.html")) else "falta o painel")
        return 0
    if "--once" in sys.argv:
        cfg = config()
        prob = checar(cfg)
        if prob:
            print("Problemas:", prob)
            return 1
        estado["fila_log"] = ler_json(ARQ_FILA, [])
        processar_pasta(cfg)  # a primeira passada so mede os arquivos
        processar_pasta(cfg)
        for l in reversed(estado["recentes"]):
            print(" | ".join(str(x) for x in l))
        return 0
    srv = None
    for _ in range(15):
        if ja_ligado():  # ja esta rodando: so abre o painel
            if "--silencioso" not in sys.argv:
                webbrowser.open("http://localhost:%d" % PORTA)
            return 0
        try:
            srv = Servidor(("127.0.0.1", PORTA), Painel)
            break
        except OSError:
            time.sleep(2)
    if not srv:
        anotar_erro("porta %d ocupada por outro programa" % PORTA)
        return 1
    for velho in glob.glob(os.path.join(tempfile.gettempdir(), "arq_*")):  # sobras de quando desligou no meio
        shutil.rmtree(velho, ignore_errors=True)
    estado["fila_log"] = ler_json(ARQ_FILA, [])
    servidor[0] = srv
    if os.path.exists(ARQ_ATUALIZACAO):  # recado da ultima tentativa de atualizacao
        estado["atualizacao"] = ler_json(ARQ_ATUALIZACAO, {})
        os.remove(ARQ_ATUALIZACAO)
    threading.Thread(target=laco, daemon=True).start()
    if "--silencioso" not in sys.argv:
        webbrowser.open("http://localhost:%d" % PORTA)
    srv.serve_forever()
    if estado["atualizando"]:  # o painel foi desligado para a troca de versao: quem encerra este processo e o religar()
        threading.Event().wait()


if __name__ == "__main__":
    sys.exit(main())
